import sys
import tkinter as tk
from pathlib import Path

# 将当前目录添加到 sys.path 以便导入 src 模块
current_dir = Path(__file__).resolve().parent
sys.path.append(str(current_dir))

from src.config import ConfigManager
from src.gui import SearchAppGUI

def main():
    # 配置文件路径
    config_path = current_dir / "find_search_config.json"
    
    # 初始化配置管理
    config_manager = ConfigManager(config_path)
    
    # 创建 Tkinter 根窗口
    root = tk.Tk()
    
    # 初始化 GUI 应用
    app = SearchAppGUI(root, config_manager)
    
    # 启动主循环
    root.mainloop()

if __name__ == "__main__":
    main()
