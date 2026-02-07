# WeChat Search Tool


![GUI](./img/gui.png)



基于 UI 自动化的微信自动搜索手机号工具。
本工具可读取excel/csv文件来批量搜索手机号，查询是否有绑定微信，并将结果写回文件。
约定表格文件只包含两列：手机号列和结果列，第一列存放手机号，第二列用于标准结果，若此手机号已绑定微信，则标记1，否则标记0。


项目使用的控件树只适用于微信4.1.1.19版本，其他版本不适用，安装包： [微信4.1.1.19](https://github.com/ProkingDu/wechat_search_tool/releases/download/wechat/WeChatWin.exe)


执行完毕会在excel文件中标注结果：

![GUI](./img/res.png)


已经打包为.exe文件，可以直接下载运行：

[点击下载](https://github.com/ProkingDu/wechat_search_tool/releases/download/exe/search.exe)

## **注意事项**

由于微信会检测频繁搜索，因此在搜索框输入文字、点击搜索按钮、搜索下一个的时候设置了间隔，并且设置批量查询最大数量和每批次最大数量，这些参数在GUI中可以修改，也可以在配置文件中修改，一般使用默认值即可，经过测试查询50个以上才有可能出现频繁提示，频繁一般会在20分钟到一个小时解除。

**使用前点击微信主页面搜索框旁边的+图表，点击添加朋友打开添加朋友的窗口。**

如果已经打开窗口仍然提示控件不存在，前往系统设置打开**讲述人**模式。

**本项目仅供学习研究使用，使用者实际用途所产生的后果与本人无关。**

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


## Todo

有空会加入获取搜索结果控件来提取该手机号绑定微信的头像和名称以及其他可见信息。

