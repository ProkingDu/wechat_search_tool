import csv
import queue
import threading
import time
from pathlib import Path
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from .config import ConfigManager
from .data_handler import DataHandler
from .wechat_automation import WeChatAutomation, FrequencyLimitError

class SearchAppGUI:
    def __init__(self, root, config_manager: ConfigManager):
        self.root = root
        self.config_manager = config_manager
        self.stop_event = threading.Event()
        self.log_queue = queue.Queue()
        
        self.input_path_var = tk.StringVar()
        self.output_path_var = tk.StringVar()
        
        self._setup_ui()
        self._load_config_to_vars()

    def _setup_ui(self):
        self.root.title("微信批量搜索手机号")
        self.root.minsize(720, 480)
        self.root.geometry("900x560")

        # ========== 左侧面板 ==========
        left = ttk.Frame(self.root, padding=10)
        left.pack(side=tk.LEFT, fill=tk.Y)

        ttk.Label(left, text="数据文件:").grid(row=0, column=0, sticky=tk.W, pady=2)
        ttk.Entry(left, textvariable=self.input_path_var, width=36).grid(row=1, column=0, columnspan=2, sticky=tk.EW, pady=2)
        ttk.Button(left, text="选择文件", command=self._select_file).grid(row=2, column=0, sticky=tk.W, pady=2)

        ttk.Label(left, text="输出路径:").grid(row=3, column=0, sticky=tk.W, pady=(12, 2))
        ttk.Entry(left, textvariable=self.output_path_var, width=36).grid(row=4, column=0, columnspan=2, sticky=tk.EW, pady=2)

        ttk.Separator(left, orient=tk.HORIZONTAL).grid(row=5, column=0, columnspan=2, sticky=tk.EW, pady=12)

        # 配置项
        self.type_interval_var = tk.StringVar()
        self.search_interval_var = tk.StringVar()
        self.batch_size_var = tk.StringVar()
        self.batch_interval_var = tk.StringVar()
        self.max_to_process_var = tk.StringVar()

        fields = [
            ("打字间隔(秒):", self.type_interval_var),
            ("每次搜索间隔(秒):", self.search_interval_var),
            ("每批次处理数量:", self.batch_size_var),
            ("每批次处理间隔(秒):", self.batch_interval_var),
            ("最大处理数量:", self.max_to_process_var),
        ]

        for i, (label, var) in enumerate(fields):
            ttk.Label(left, text=label).grid(row=6+i, column=0, sticky=tk.W, pady=2)
            ttk.Entry(left, textvariable=var, width=12).grid(row=6+i, column=1, sticky=tk.W, pady=2)

        self.start_btn = ttk.Button(left, text="开始搜索", command=self._do_start)
        self.start_btn.grid(row=11, column=0, pady=16)
        self.stop_btn = ttk.Button(left, text="停止", state=tk.DISABLED, command=self._do_stop)
        self.stop_btn.grid(row=11, column=1, pady=16)

        # ========== 右侧日志 ==========
        right = ttk.Frame(self.root, padding=10)
        right.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        ttk.Label(right, text="运行日志").pack(anchor=tk.W)
        log_frame = ttk.Frame(right)
        log_frame.pack(fill=tk.BOTH, expand=True)
        self.log_text = tk.Text(log_frame, wrap=tk.WORD, state=tk.NORMAL)
        scroll = ttk.Scrollbar(log_frame, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scroll.set)
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll.pack(side=tk.RIGHT, fill=tk.Y)

        self.log_text.tag_config("error", foreground="red")
        self.log_text.tag_config("limit", foreground="orange")

        self.root.protocol("WM_DELETE_WINDOW", self._on_closing)
        self.root.after(200, self._poll_log)

    def _load_config_to_vars(self):
        self.type_interval_var.set(str(self.config_manager.get("type_interval")))
        self.search_interval_var.set(str(self.config_manager.get("search_interval")))
        self.batch_size_var.set(str(self.config_manager.get("batch_size")))
        self.batch_interval_var.set(str(self.config_manager.get("batch_interval")))
        self.max_to_process_var.set(str(self.config_manager.get("max_to_process")))

    def _select_file(self):
        p = filedialog.askopenfilename(
            filetypes=[("CSV/Excel", "*.csv *.xlsx *.xls"), ("CSV", "*.csv"), ("Excel", "*.xlsx *.xls")]
        )
        if p:
            self.input_path_var.set(p)
            out = Path(p).parent / (Path(p).stem + "_result.csv")
            self.output_path_var.set(str(out))

    def _get_config_from_gui(self) -> dict:
        try:
            return {
                "type_interval": float(self.type_interval_var.get()),
                "search_interval": float(self.search_interval_var.get()),
                "batch_size": int(self.batch_size_var.get()),
                "batch_interval": float(self.batch_interval_var.get()),
                "max_to_process": int(self.max_to_process_var.get()),
            }
        except ValueError:
            return None

    def _log(self, msg: str, tag=None):
        ts = datetime.now().strftime("%H:%M:%S")
        self.log_queue.put((ts, msg, tag))

    def _do_start(self):
        inp = self.input_path_var.get().strip()
        if not inp:
            messagebox.showwarning("提示", "请先选择数据文件")
            return
        inp_path = Path(inp)
        if not inp_path.exists():
            messagebox.showerror("错误", f"文件不存在: {inp_path}")
            return
        cfg = self._get_config_from_gui()
        if cfg is None:
            messagebox.showerror("错误", "参数格式有误，请检查数字")
            return
        out_path = self.output_path_var.get().strip()
        if not out_path:
            out_path = str(inp_path.parent / (inp_path.stem + "_result.csv"))
            self.output_path_var.set(out_path)
        
        self.config_manager.save_config(cfg)
        self.stop_event.clear()
        self.start_btn.config(state=tk.DISABLED)
        self.stop_btn.config(state=tk.NORMAL)
        self.log_text.delete("1.0", tk.END)
        
        worker = threading.Thread(
            target=self._run_search_worker,
            args=(inp_path, Path(out_path), cfg),
            daemon=True,
        )
        worker.start()

    def _do_stop(self):
        self.stop_event.set()
        self.stop_btn.config(state=tk.DISABLED)
        self.start_btn.config(state=tk.NORMAL)

    def _on_closing(self):
        self.stop_event.set()
        self.root.destroy()

    def _poll_log(self):
        try:
            while True:
                item = self.log_queue.get_nowait()
                ts, msg, tag = item
                if ts == "SYSTEM":
                    if msg == "DONE":
                        self.start_btn.config(state=tk.NORMAL)
                        self.stop_btn.config(state=tk.DISABLED)
                    elif msg == "FREQUENCY_LIMIT":
                        messagebox.showwarning("操作过于频繁", "检测到微信频繁操作限制，已保存当前结果并停止。请稍后再试。")
                        self.start_btn.config(state=tk.NORMAL)
                        self.stop_btn.config(state=tk.DISABLED)
                else:
                    self.log_text.insert(tk.END, f"[{ts}] {msg}\n", tag)
                self.log_text.see(tk.END)
        except queue.Empty:
            pass
        self.root.after(200, self._poll_log)

    def _run_search_worker(self, input_path: Path, output_path: Path, config: dict):
        automation = WeChatAutomation()
        try:
            csv_path = DataHandler.get_csv_path_from_input(input_path)
            automation.connect()
        except Exception as e:
            self._log(str(e), "error")
            self.log_queue.put(("SYSTEM", "DONE", None))
            return

        processed = 0
        count = 0
        batch_size = config["batch_size"]
        batch_interval = config["batch_interval"]
        search_interval = config["search_interval"]
        type_interval = config["type_interval"]
        max_to_process = config["max_to_process"]

        try:
            f_in = DataHandler.open_csv_read(csv_path)
            with f_in, open(output_path, "w", encoding="utf-8-sig", newline="") as f_out:
                reader = csv.reader(f_in)
                writer = csv.writer(f_out)
                rows_remaining = []
                for row in reader:
                    if self.stop_event.is_set():
                        self._log("用户手动停止，保存当前结果...")
                        writer.writerow([row[0] if row else "", row[1] if row and len(row) > 1 else ""])
                        rows_remaining = list(reader)
                        break
                    if not row:
                        writer.writerow(["", ""])
                        continue
                    if DataHandler.is_header_row(row):
                        writer.writerow([row[0], row[1] if len(row) > 1 else ""])
                        self._log("检测到表头行，已跳过并保留")
                        continue
                    
                    if count >= batch_size:
                        self._log(f"批次间隔 {batch_interval} 秒...")
                        time.sleep(batch_interval)
                        count = 0
                    
                    phone = row[0]
                    result = row[1] if len(row) > 1 else ""
                    
                    if processed < max_to_process:
                        count += 1
                        try:
                            found = automation.search_phone(phone, type_interval)
                            result = "1" if found else "0"
                            processed += 1
                            self._log(f"第{processed}个 手机号={phone} 结果={'1(有)' if found else '0(无)'}")
                            time.sleep(search_interval)
                        except FrequencyLimitError:
                            writer.writerow([row[0], result])
                            for r in reader:
                                writer.writerow([r[0], r[1] if len(r) > 1 else ""])
                            self._log("检测到：操作过于频繁，请稍后再试。保存结果并停止。", "limit")
                            self.log_queue.put(("SYSTEM", "FREQUENCY_LIMIT", None))
                            return
                    writer.writerow([row[0], result])
                
                for r in rows_remaining:
                    writer.writerow([r[0], r[1] if len(r) > 1 else ""])
            
            self._log(f"完成：已处理 {processed} 个手机号，结果已写入 {output_path}")
        except Exception as e:
            self._log(f"运行时错误: {str(e)}", "error")
        finally:
            self.log_queue.put(("SYSTEM", "DONE", None))
