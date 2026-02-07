import time
import uiautomation as auto

# 常量
NOT_FOUND_TEXT = "无法找到该用户，请检查你填写的账号是否正确。"
FREQUENCY_LIMIT_TEXT = "操作过于频繁，请稍后再试"

class FrequencyLimitError(Exception):
    """检测到微信频繁操作限制时抛出"""
    pass

class WeChatAutomation:
    def __init__(self):
        self.window = None
        self.edit = None

    def connect(self):
        """连接到“添加朋友”窗口"""
        self.window = auto.WindowControl(Name="添加朋友", searchDepth=1)
        if not self.window.Exists(maxSearchSeconds=1):
            raise RuntimeError("未找到“添加朋友”窗口：请先打开该窗口并置于前台")
        self.window.SetActive()
        
        self.edit = self.window.EditControl(Name="搜索", searchDepth=8)
        if not self.edit.Exists(maxSearchSeconds=2):
            self.edit = self.window.EditControl(searchDepth=8)
        
        if not self.edit.Exists(maxSearchSeconds=2):
            raise RuntimeError("未找到“搜索”输入框：请先打开该窗口并置于前台")

    def search_phone(self, phone: str, type_interval: float, enter_interval: float = 0.3) -> bool:
        """
        搜索手机号
        返回 True 表示找到用户，False 表示未找到。
        若检测到“操作过于频繁”，抛出 FrequencyLimitError。
        """
        if not self.window or not self.edit:
            self.connect()

        self.edit.SetFocus()
        time.sleep(0.05)
        self.edit.GetValuePattern().SetValue("")
        time.sleep(0.05)
        self.edit.SendKeys("{Ctrl}a{Delete}")
        time.sleep(0.1)
        self.edit.SendKeys(phone, interval=type_interval)
        time.sleep(enter_interval)
        
        self.window.SendKeys("{ENTER}")

        time.sleep(3)
        err = self.window.TextControl(Name=NOT_FOUND_TEXT, searchDepth=4)
        if not err.Exists(maxSearchSeconds=1):
            limit = self.window.TextControl(Name=FREQUENCY_LIMIT_TEXT, searchDepth=4)
            if limit.Exists(maxSearchSeconds=1):
                raise FrequencyLimitError(FREQUENCY_LIMIT_TEXT)
            return True
        return False
