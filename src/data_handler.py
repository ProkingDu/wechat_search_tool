import csv
from pathlib import Path

try:
    from openpyxl import load_workbook
except ImportError:
    load_workbook = None

class DataHandler:
    @staticmethod
    def excel_to_csv(excel_path: Path, csv_path: Path) -> None:
        """将 Excel 第一列转为 CSV，格式：手机号,结果"""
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

    @staticmethod
    def is_phone_cell(val) -> bool:
        """判断第一列是否为手机号：纯数字且长度 7~15"""
        if val is None:
            return False
        s = str(val).strip().replace(" ", "")
        return bool(s) and s.isdigit() and 7 <= len(s) <= 15

    @classmethod
    def is_header_row(cls, row: list) -> bool:
        """判断是否为表头行：第一列不是纯数字手机号"""
        if not row:
            return False
        return not cls.is_phone_cell(row[0])

    @classmethod
    def get_csv_path_from_input(cls, input_path: Path) -> Path:
        """输入为 Excel 则转为 CSV 并返回 CSV 路径，否则返回原路径"""
        suf = input_path.suffix.lower()
        if suf in (".xlsx", ".xls"):
            csv_path = input_path.parent / (input_path.stem + "_converted.csv")
            cls.excel_to_csv(input_path, csv_path)
            return csv_path
        return input_path

    @staticmethod
    def open_csv_read(path: Path):
        """尝试多种编码打开 CSV"""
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
