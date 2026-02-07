# WeChat Search Tool

基于 UI 自动化的微信自动搜索手机号工具。

## 项目结构

- `main.py`: 程序入口
- `src/`: 源代码目录
  - `config.py`: 配置管理模块
  - `data_handler.py`: 数据处理模块（Excel/CSV 转换与读取）
  - `wechat_automation.py`: 微信 UI 自动化核心逻辑
  - `gui.py`: 基于 Tkinter 的图形界面实现

## 依赖项

- `uiautomation`: 用于 UI 自动化
- `openpyxl`: 用于处理 Excel 文件
- `tkinter`: 用于 GUI 界面（通常 Python 自带）

安装依赖：
```bash
pip install uiautomation openpyxl
```

## 使用说明

1. 确保微信已登录。
2. 打开微信的“添加朋友”窗口，并保持在最前。
3. 运行 `python main.py`。
4. 选择包含手机号的 CSV 或 Excel 文件。
5. 点击“开始搜索”。
