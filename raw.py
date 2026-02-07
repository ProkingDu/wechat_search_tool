"""
微信批量搜索手机号工具
- 支持 CSV / Excel 输入，自动转换后按现有逻辑处理
- 配置文件控制打字间隔、搜索间隔、批次参数等
- GUI 界面：左侧设置、右侧实时日志
"""
import csv
import json
import queue
import threading
import time
from pathlib import Path
from datetime import datetime

import uiautomation as auto

try:
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
except ImportError:
    tk = None

try:
    from openpyxl import load_workbook
except ImportError:
    load_workbook = None

# 常量
NOT_FOUND_TEXT = "无法找到该用户，请检查你填写的账号是否正确。"
FREQUENCY_LIMIT_TEXT = "操作过于频繁，请稍后再试"
CONFIG_PATH = Path(__file__).resolve().parent / "find_search_config.json"

DEFAULT_CONFIG = {
    "type_interval": 0.1,
    "search_interval": 4,
    "batch_size": 10,
    "batch_interval": 10,
    "max_to_process": 520,
}


class FrequencyLimitError(Exception):
    """检测到微信频繁操作限制时抛出"""
    pass


def load_config() -> dict:
    """从 JSON 文件加载配置"""
    if CONFIG_PATH.exists():
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                cfg = json.load(f)
                return {**DEFAULT_CONFIG, **cfg}
        except Exception:
            pass
    return DEFAULT_CONFIG.copy()


def save_config(cfg: dict) -> None:
    """保存配置到 JSON 文件"""
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=4)


def excel_to_csv(excel_path: Path, csv_path: Path) -> None:
    """将 Excel 第一列转为 CSV，格式与 test.csv 一致：手机号,结果"""
    if load_workbook is None:
        raise RuntimeError("请安装 openpyxl: pip install openpyxl")
    wb = load_workbook(excel_path, read_only=True, data_only=True)
    ws = wb.active
    with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        for row in ws.iter_rows(values_only=True):
            vals = list(row) if row else []
            if not vals or vals[0] is None:
                writer.writerow(["", ""])
                continue
            phone = str(vals[0]).strip().replace(" ", "")
            result = vals[1] if len(vals) > 1 and vals[1] is not None else ""
            writer.writerow([phone, str(result).strip() if result else ""])
    wb.close()


def _is_phone_cell(val) -> bool:
    """判断第一列是否为手机号：纯数字且长度 7~15"""
    if val is None:
        return False
    s = str(val).strip().replace(" ", "")
    return bool(s) and s.isdigit() and 7 <= len(s) <= 15


def _is_header_row(row: list) -> bool:
    """判断是否为表头行：第一列不是纯数字手机号"""
    if not row:
        return False
    return not _is_phone_cell(row[0])


def get_csv_path_from_input(input_path: Path) -> Path:
    """输入为 Excel 则转为 CSV 并返回 CSV 路径，否则返回原路径"""
    suf = input_path.suffix.lower()
    if suf in (".xlsx", ".xls"):
        csv_path = input_path.parent / (input_path.stem + "_converted.csv")
        excel_to_csv(input_path, csv_path)
        return csv_path
    return input_path


def _get_add_friend_window() -> auto.WindowControl:
    window = auto.WindowControl(Name="添加朋友", searchDepth=1)
    if not window.Exists(maxSearchSeconds=1):
        raise RuntimeError("未找到“添加朋友”窗口：请先打开该窗口并置于前台")
    window.SetActive()
    return window


def _get_search_edit(window: auto.WindowControl) -> auto.EditControl:
    edit = window.EditControl(Name="搜索", searchDepth=8)
    if not edit.Exists(maxSearchSeconds=2):
        edit = window.EditControl(searchDepth=8)
    if not edit.Exists(maxSearchSeconds=2):
        raise RuntimeError("未找到“搜索”输入框：请先打开该窗口并置于前台")
    return edit


def _trigger_search(window: auto.WindowControl) -> None:
    window.SendKeys("{ENTER}")


def search_phone(
    window: auto.WindowControl,
    edit: auto.EditControl,
    phone: str,
    type_interval: float,
    enter_interval: float,
) -> bool:
    """
    返回 True 表示找到用户，False 表示未找到。
    若检测到“操作过于频繁”，抛出 FrequencyLimitError。
    """
    edit.SetFocus()
    time.sleep(0.05)
    edit.GetValuePattern().SetValue("")
    time.sleep(0.05)
    edit.SendKeys("{Ctrl}a{Delete}")
    time.sleep(0.1)
    edit.SendKeys(phone, interval=type_interval)
    time.sleep(enter_interval)
    _trigger_search(window)

    time.sleep(3)
    err = window.TextControl(Name=NOT_FOUND_TEXT, searchDepth=4)
    if not err.Exists(maxSearchSeconds=1):
        limit = window.TextControl(Name=FREQUENCY_LIMIT_TEXT, searchDepth=4)
        if limit.Exists(maxSearchSeconds=1):
            raise FrequencyLimitError(FREQUENCY_LIMIT_TEXT)
        return True
    return False


def run_search_worker(
    input_path: Path,
    output_path: Path,
    config: dict,
    log_queue: queue.Queue,
    stop_event: threading.Event,
) -> None:
    """在工作线程中执行批量搜索"""
    type_interval = float(config.get("type_interval", 0.1))
    search_interval = float(config.get("search_interval", 4))
    batch_size = int(config.get("batch_size", 10))
    batch_interval = float(config.get("batch_interval", 10))
    max_to_process = int(config.get("max_to_process", 520))
    enter_interval = 0.3

    def log(msg: str) -> None:
        ts = datetime.now().strftime("%H:%M:%S")
        log_queue.put((ts, msg))

    try:
        csv_path = get_csv_path_from_input(input_path)
    except Exception as e:
        log_queue.put(("ERROR", str(e)))
        return

    try:
        window = _get_add_friend_window()
        edit = _get_search_edit(window)
    except RuntimeError as e:
        log_queue.put(("ERROR", str(e)))
        return

    count = 0
    processed = 0

    def _open_csv_read(path: Path):
        """按 utf-8-sig -> utf-8 -> gbk -> gb18030 尝试打开 CSV"""
        for enc in ("utf-8-sig", "utf-8", "gbk", "gb18030"):
            f = None
            try:
                f = open(path, "r", encoding=enc)
                f.readline()  # 触发解码以验证编码
                f.seek(0)
                return f
            except (UnicodeDecodeError, UnicodeError):
                if f is not None:
                    f.close()
                continue
        raise RuntimeError("无法识别文件编码，请将 CSV 转换为 UTF-8 或 GBK 后重试")

    try:
        f_in = _open_csv_read(csv_path)
        with f_in, open(
            output_path, "w", encoding="utf-8-sig", newline=""
        ) as f_out:
            reader = csv.reader(f_in)
            writer = csv.writer(f_out)
            rows_remaining = []
            for row in reader:
                if stop_event.is_set():
                    log("用户手动停止，保存当前结果...")
                    writer.writerow([row[0] if row else "", row[1] if row and len(row) > 1 else ""])
                    rows_remaining = list(reader)
                    break
                if not row:
                    writer.writerow(["", ""])
                    continue
                if _is_header_row(row):
                    writer.writerow([row[0], row[1] if len(row) > 1 else ""])
                    log("检测到表头行，已跳过并保留")
                    continue
                if count >= batch_size:
                    log(f"批次间隔 {batch_interval} 秒...")
                    time.sleep(batch_interval)
                    count = 0
                phone = row[0]
                result = row[1] if len(row) > 1 else ""
                if processed < max_to_process:
                    count += 1
                    try:
                        found = search_phone(
                            window, edit, phone, type_interval, enter_interval
                        )
                        result = "1" if found else "0"
                        processed += 1
                        log(f"第{processed}个 手机号={phone} 结果={'1(有)' if found else '0(无)'}")
                        time.sleep(search_interval)
                    except FrequencyLimitError:
                        writer.writerow([row[0], result])
                        for r in reader:
                            writer.writerow([r[0], r[1] if len(r) > 1 else ""])
                        log("检测到：操作过于频繁，请稍后再试。保存结果并停止。")
                        log_queue.put(("FREQUENCY_LIMIT", str(output_path)))
                        return
                writer.writerow([row[0], result])
            for r in rows_remaining:
                writer.writerow([r[0], r[1] if len(r) > 1 else ""])
        log(f"完成：已处理 {processed} 个手机号，结果已写入 {output_path}")
    except Exception as e:
        log_queue.put(("ERROR", str(e)))
    finally:
        log_queue.put(("DONE", ""))  # 通知 GUI 恢复按钮状态


def build_gui() -> None:
    """构建 GUI：左侧设置 + 右侧日志"""
    root = tk.Tk()
    root.title("微信批量搜索手机号")
    root.minsize(720, 480)
    root.geometry("900x560")

    config = load_config()
    input_path_var = tk.StringVar()
    output_path_var = tk.StringVar()
    stop_event = threading.Event()
    log_queue = queue.Queue()

    # ========== 左侧面板 ==========
    left = ttk.Frame(root, padding=10)
    left.pack(side=tk.LEFT, fill=tk.Y)

    ttk.Label(left, text="数据文件:").grid(row=0, column=0, sticky=tk.W, pady=2)

    def select_file():
        p = filedialog.askopenfilename(
            filetypes=[("CSV/Excel", "*.csv *.xlsx *.xls"), ("CSV", "*.csv"), ("Excel", "*.xlsx *.xls")]
        )
        if p:
            input_path_var.set(p)
            out = Path(p).parent / (Path(p).stem + "_result.csv")
            output_path_var.set(str(out))

    ttk.Entry(left, textvariable=input_path_var, width=36).grid(row=1, column=0, columnspan=2, sticky=tk.EW, pady=2)
    ttk.Button(left, text="选择文件", command=select_file).grid(row=2, column=0, sticky=tk.W, pady=2)

    ttk.Label(left, text="输出路径:").grid(row=3, column=0, sticky=tk.W, pady=(12, 2))
    ttk.Entry(left, textvariable=output_path_var, width=36).grid(row=4, column=0, columnspan=2, sticky=tk.EW, pady=2)

    ttk.Separator(left, orient=tk.HORIZONTAL).grid(row=5, column=0, columnspan=2, sticky=tk.EW, pady=12)

    ttk.Label(left, text="打字间隔(秒):").grid(row=6, column=0, sticky=tk.W, pady=2)
    type_interval_var = tk.StringVar(value=str(config["type_interval"]))
    ttk.Entry(left, textvariable=type_interval_var, width=12).grid(row=6, column=1, sticky=tk.W, pady=2)

    ttk.Label(left, text="每次搜索间隔(秒):").grid(row=7, column=0, sticky=tk.W, pady=2)
    search_interval_var = tk.StringVar(value=str(config["search_interval"]))
    ttk.Entry(left, textvariable=search_interval_var, width=12).grid(row=7, column=1, sticky=tk.W, pady=2)

    ttk.Label(left, text="每批次处理数量:").grid(row=8, column=0, sticky=tk.W, pady=2)
    batch_size_var = tk.StringVar(value=str(config["batch_size"]))
    ttk.Entry(left, textvariable=batch_size_var, width=12).grid(row=8, column=1, sticky=tk.W, pady=2)

    ttk.Label(left, text="每批次处理间隔(秒):").grid(row=9, column=0, sticky=tk.W, pady=2)
    batch_interval_var = tk.StringVar(value=str(config["batch_interval"]))
    ttk.Entry(left, textvariable=batch_interval_var, width=12).grid(row=9, column=1, sticky=tk.W, pady=2)

    ttk.Label(left, text="最大处理数量:").grid(row=10, column=0, sticky=tk.W, pady=2)
    max_to_process_var = tk.StringVar(value=str(config["max_to_process"]))
    ttk.Entry(left, textvariable=max_to_process_var, width=12).grid(row=10, column=1, sticky=tk.W, pady=2)

    def get_config_from_gui() -> dict:
        try:
            return {
                "type_interval": float(type_interval_var.get()),
                "search_interval": float(search_interval_var.get()),
                "batch_size": int(batch_size_var.get()),
                "batch_interval": float(batch_interval_var.get()),
                "max_to_process": int(max_to_process_var.get()),
            }
        except ValueError:
            return None

    start_btn = ttk.Button(left, text="开始搜索")
    start_btn.grid(row=11, column=0, pady=16)
    stop_btn = ttk.Button(left, text="停止", state=tk.DISABLED)

    def do_start():
        inp = input_path_var.get().strip()
        if not inp:
            messagebox.showwarning("提示", "请先选择数据文件")
            return
        inp_path = Path(inp)
        if not inp_path.exists():
            messagebox.showerror("错误", f"文件不存在: {inp_path}")
            return
        cfg = get_config_from_gui()
        if cfg is None:
            messagebox.showerror("错误", "参数格式有误，请检查数字")
            return
        out_path = output_path_var.get().strip()
        if not out_path:
            out_path = str(inp_path.parent / (inp_path.stem + "_result.csv"))
            output_path_var.set(out_path)
        save_config(cfg)
        stop_event.clear()
        start_btn.config(state=tk.DISABLED)
        stop_btn.config(state=tk.NORMAL)
        log_text.delete("1.0", tk.END)
        worker = threading.Thread(
            target=run_search_worker,
            args=(inp_path, Path(out_path), cfg, log_queue, stop_event),
            daemon=True,
        )
        worker.start()

    def do_stop():
        stop_event.set()
        stop_btn.config(state=tk.DISABLED)
        start_btn.config(state=tk.NORMAL)  # 允许立即重新开始

    def on_closing():
        stop_event.set()
        root.destroy()

    start_btn.config(command=do_start)
    stop_btn.config(command=do_stop)
    stop_btn.grid(row=11, column=1, pady=16)
    root.protocol("WM_DELETE_WINDOW", on_closing)

    # ========== 右侧日志 ==========
    right = ttk.Frame(root, padding=10)
    right.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    ttk.Label(right, text="运行日志").pack(anchor=tk.W)
    log_frame = ttk.Frame(right)
    log_frame.pack(fill=tk.BOTH, expand=True)
    log_text = tk.Text(log_frame, wrap=tk.WORD, state=tk.NORMAL)
    scroll = ttk.Scrollbar(log_frame, command=log_text.yview)
    log_text.configure(yscrollcommand=scroll.set)
    log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    scroll.pack(side=tk.RIGHT, fill=tk.Y)

    def poll_log():
        try:
            while True:
                item = log_queue.get_nowait()
                if isinstance(item, tuple):
                    ts, msg = item[0], item[1]
                    if ts == "ERROR":
                        log_text.insert(tk.END, f"[错误] {msg}\n", "error")
                    elif ts == "FREQUENCY_LIMIT":
                        log_text.insert(tk.END, f"[频繁限制] 结果已保存至: {msg}\n", "limit")
                        messagebox.showwarning("操作过于频繁", "检测到微信频繁操作限制，已保存当前结果并停止。请稍后再试。")
                        start_btn.config(state=tk.NORMAL)
                        stop_btn.config(state=tk.DISABLED)
                    elif ts == "DONE":
                        start_btn.config(state=tk.NORMAL)
                        stop_btn.config(state=tk.DISABLED)
                    else:
                        log_text.insert(tk.END, f"[{ts}] {msg}\n")
                log_text.see(tk.END)
        except queue.Empty:
            pass
        root.after(200, poll_log)

    log_text.tag_config("error", foreground="red")
    log_text.tag_config("limit", foreground="orange")
    root.after(200, poll_log)
    root.mainloop()


if __name__ == "__main__":
    if tk:
        build_gui()
    else:
        print("需要 tkinter 支持，请使用带 GUI 的 Python 环境")
