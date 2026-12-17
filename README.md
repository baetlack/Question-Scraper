# Question-Scraper

Question-Scraper 是面向 Windows x64 的可视化网页题库整理工具，支持多题型识别、题目及选项图片、公式、参考答案和解析提取，并可导出 Excel、Word 和 JSON 文件。

本项目的代码、界面和文档由 OpenAI ChatGPT 根据开发者的需求和反馈生成并迭代。

## 核心思路

使用 Tkinter 提供桌面操作界面，Selenium 驱动 Chrome 浏览器。用户手动登录并进入练习题页面后，程序尝试逐题读取内容、识别参考答案并进入下一题。

抓取任务在后台运行，支持实时预览、成功与失败统计、失败重试、自动保存、断点续抓及独立运行日志。图片保存至本地，公式优先提取 LaTeX 等可用文本，结果按需导出为 Excel、Word 或 JSON。

程序依赖目标网页的结构，不保证兼容所有题库。自动点击选项及提交答案可能改变网站上的练习记录。

## 环境与依赖

| 项目 | 说明 |
| --- | --- |
| 适用系统 | Windows 10/11 x64 |
| 推荐开发环境 | Python 3.11 x64 |
| 界面与打包 | Tkinter、PyInstaller |
| 网页自动化 | Selenium、Selenium Manager |
| 浏览器驱动 | 内置 Windows x64 ChromeDriver 151.0.7922.75；不匹配时尝试自动获取兼容驱动 |
| 数据导出 | openpyxl、python-docx、Python 标准库 JSON |
| EXE 内置 | Python 运行组件、Tkinter、运行依赖及 ChromeDriver |
| 外部依赖 | Google Chrome；驱动更新及网页访问可能需要联网 |

便携版无需另外安装 Python 或 Chrome 插件。源码包包含驱动压缩包和依赖清单，但不包含全部预下载的 Python wheel 或 Chrome 安装包。

## 使用便携版

1. 如 [Releases](../../releases) 已提供 Windows x64 发布包，下载并完整解压，双击 `题库抓取工具.exe`。未发布时可按下文自行构建。
2. 确保已安装 Google Chrome，可点击「检测 Chrome」检查浏览器环境。
3. 填写题库网址、抓取题数（1–500）和保存目录，选择输出格式及图片、公式、解析提取选项。
4. 点击「启动浏览器」，在新打开的 Chrome 中完成登录（如需要），手动进入第一道待整理的练习题。
5. 返回软件，点击「登录完成，开始抓取」。可实时查看结果、运行日志，或停止任务。
6. 任务结束后点击「打开输出目录」，查看导出的文件。

中断后，使用相同网址和保存目录重新启动任务，可按提示恢复断点。继续前需手动核对浏览器当前题号。

![软件界面](docs/images/gui-home.png)

截图为 Tkinter 实际运行界面，Windows 主题及字体可能有所不同。

## 从源码运行与构建

安装 Python 3.11 和 Google Chrome，在仓库首页选择 Code → Download ZIP，解压项目。

| 文件 | 用途 |
| --- | --- |
| `run_windows.bat` | 创建虚拟环境、安装依赖并启动 GUI |
| `build_windows.bat` | 自动安装构建依赖并生成 Windows EXE |
| `prepare_offline.bat` | 联网预下载离线依赖 |
| `run_offline.bat` | 使用已准备的离线依赖启动 GUI |
| `build_offline.bat` | 使用已准备的离线依赖构建 EXE |

双击 `build_windows.bat` 即可构建。产物位于 `dist/`，包括 EXE、Windows x64 发布 ZIP 和 SHA-256 校验文件。也可通过仓库的 Actions 页面手动运行 Windows 构建工作流。

如需手动运行源码，可在项目目录执行：

```powershell
py -3.11 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe main.py
```

## 本地演示

仓库提供五道原创示例题，涵盖单选、多选、判断、填空及简答题，无需真实题库账户。

在项目目录运行：

```powershell
py -3 demo/serve.py
```

保持终端开启，在软件中输入 `http://127.0.0.1:8765/`，抓取题数填写 5，选择输出目录和所需格式，启动浏览器后确认开始。演示页面用于了解操作流程，不代表所有网站均可兼容。

## 输出格式

| 格式 | 说明 |
| --- | --- |
| Excel (.xlsx) | 题库表格，便于筛选、编辑和统计 |
| Word (.docx) | 按题型整理，尝试嵌入题目及选项图片 |
| JSON (.json) | 结构化数据，保留媒体和公式详情 |
| 日志 (.log) | 运行记录及异常排查信息 |

启用图片提取后，需将媒体目录与结果文件一起保留。公式提取不保证原样排版；主观题可能没有可见参考答案。

## 文档

- [零基础使用手册](docs/USER_GUIDE.md)
- [依赖与离线安装](docs/DEPENDENCIES.md)
- [本地演示指南](demo/README.md)
- [输出格式说明](docs/OUTPUT_FORMATS.md)
- [开发维护指南](docs/DEVELOPMENT.md)
- [构建与发布指南](docs/RELEASE_GUIDE.md)
- [版本更新记录](CHANGELOG.md)

## 使用限制

仅用于有权自动化操作和保存内容的练习题库，不得用于正式考试、未经授权的内容抓取或绕过访问限制。配置、日志、断点和输出文件可能包含个人信息或认证相关地址，提交问题前请先脱敏。

项目尚未声明开源许可证；第三方依赖遵循各自的许可证。
