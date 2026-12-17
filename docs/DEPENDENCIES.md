# 依赖、驱动与安装说明

[返回项目首页](../README.md)

## 普通用户：不需要 Python 或浏览器插件

使用维护者在 Releases 发布的 Windows x64 完整 ZIP。完整解压、安装 Google Chrome，然后双击 `题库抓取工具.exe` 即可。EXE 会内置 Python 运行时、Tkinter、Selenium、Selenium Manager、openpyxl、python-docx、它们打包所需的依赖以及随附的 ChromeDriver。无需手动配置环境变量或安装 Chrome 扩展程序。使用网络题库本身仍需要网络和有效访问权限。

| 组件 | 用途 | 获取方式 |
| --- | --- | --- |
| Python 3.11 x64（推荐） | 源码运行与构建；3.10+ x64 为脚本最低要求 | [官网](https://www.python.org/downloads/)；普通 EXE 用户无需安装 |
| Tkinter / Tcl/Tk | GUI 界面 | Windows 官方 Python 安装包中的 Tcl/Tk 选项；无需 pip 安装 |
| Selenium | 浏览器自动化 | `requirements.txt`，pip 自动安装 |
| Selenium Manager | 自动查找或下载驱动 | 随 Selenium 一起安装及打包 |
| ChromeDriver 151.0.7922.75 | Windows x64 浏览器驱动 | 原始 ZIP 已随源码提供；详见 [驱动说明](../drivers/README.md) |
| Google Chrome | 真正打开网页 | [官网](https://www.google.com/chrome/)；未随项目分发浏览器 |
| openpyxl | Excel 导出 | `requirements.txt` |
| python-docx | Word 导出 | `requirements.txt`，pip 会安装 lxml 等传递依赖 |
| json | JSON 导出 | Python 标准库 |
| PyInstaller | Windows EXE 构建 | `requirements-build.txt`；不需要用户单独安装 |

`requirements.txt` 定义直接运行依赖的版本范围，`requirements-build.txt` 引用它并增加 PyInstaller。其他传递依赖（如 urllib3、trio、lxml、et_xmlfile 等）由 pip 根据目标 Python 环境自动解析，不需要逐个手动安装。这不是精确锁定文件；构建产物会附上实际安装的版本清单及收集到的许可文件。

## 一键运行或打包源码（需联网）

1. 安装 Python 3.11 x64，保留 pip、Tcl/Tk、Python Launcher，并勾选 PATH；安装 Chrome。
2. 完整解压项目。双击 `run_windows.bat` 可直接启动源码 GUI；双击 `build_windows.bat` 或 `build_windows.cmd` 可构建 EXE。
3. 脚本自动建立项目内独立的 `.venv`，安装相应依赖并执行 `pip check`，不会要求全局安装 Python 包。若更换 Python 大版本/小版本，删除旧 `.venv` 后重试。
4. 构建完成后得到 `dist/题库抓取工具.exe`、完整 Release ZIP、ZIP 的 SHA-256 和第三方许可文件。推荐向普通用户提供 ZIP，而不是单独 EXE。

## 离线安装 / 构建（提前准备 wheelhouse）

源码包目前已包含 ChromeDriver 原始 ZIP，但没有预下载全部 Windows Python wheel，也没有 Python 或 Chrome 安装包。若目标机器无法访问 PyPI，可以提前准备：

1. 在**有网络的 Windows x64 电脑**安装 Python 3.11 x64，解压项目并双击 `prepare_offline.bat`。它会下载运行与构建依赖及传递依赖的 wheel 到 `wheelhouse/`，生成 Python 版本标记。
2. 复制完整项目（包括 `wheelhouse/`）到目标机器。目标机器应已安装相同 Python 主/次版本及架构，并安装 Chrome。
3. 双击 `run_offline.bat` 启动源码，或双击 `build_offline.bat` 生成 EXE。pip 使用 `--no-index --find-links`，不从 PyPI 安装。
4. 如使用 GitHub Actions，也可直接下载成功构建的 `Question-Scraper-wheelhouse-py311-win64` artifact，将其中的 wheel 文件和版本标记解压到 `wheelhouse/`。

这里的“离线”仅指 Python 依赖安装和 EXE 构建。内置 ChromeDriver 只有在和已安装 Chrome 兼容时，浏览器启动才不需要额外下载；使用线上题库当然仍需要网络。不要为匹配旧驱动而禁用浏览器安全更新。

## ChromeDriver 是如何选择的？

环境检测与正式抓取共用 `driver_manager.py`：优先查找项目内或 EXE 旁边的手动驱动，再尝试内置驱动；读取版本，如果主版本明显不匹配则跳过。版本预检通过后还需要真正建立 Chrome 会话；如果失败，则尝试其他候选，最终调用 Selenium Manager（可能使用缓存、PATH 或在线下载）。因此无需安装第三方驱动管理 Python 插件。

对于 Chrome 升级后的问题，请查看 GUI 日志中的 Chrome 版本、驱动版本、驱动来源及启动异常。网络不允许自动下载时，可从 [Chrome for Testing](https://googlechromelabs.github.io/chrome-for-testing/) 下载适配的驱动并按 [驱动说明](../drivers/README.md) 放置。若 PATH 中还有陈旧驱动，也需检查并在允许情况下清理旧配置。

## 发布前核查

- 使用真实 Windows x64 构建和本地演示页验证完整流程；构建 ZIP 不代表已运行测试。
- 验证上传的 ChromeDriver 来源与安全性，核对版本和许可证；项目附有原始许可及声明。
- 检查 `third_party/` 中的实际依赖版本、Python/Tcl/Tk 及第三方许可文件；自动收集不代替完整许可合规审查。
- 公开项目仍需作者选择项目本身的许可证；依赖各自的许可不等于项目已获开放源码授权。
