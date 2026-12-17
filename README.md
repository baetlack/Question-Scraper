<div align="center">

# 题库抓取工具 · Question Scraper

**将有权整理的网页练习题，转换为可离线阅读、编辑和二次处理的题库文件。**

![版本](https://img.shields.io/badge/version-v7.0-2563eb)
![平台](https://img.shields.io/badge/platform-Windows-0078d4)
![Python](https://img.shields.io/badge/Python-3.11_recommended-3776ab)
![界面](https://img.shields.io/badge/GUI-Tkinter-64748b)
![输出](https://img.shields.io/badge/export-Excel%20%7C%20Word%20%7C%20JSON-16803c)
![AI 生成](https://img.shields.io/badge/AI-generated-412991)

本项目的代码、界面和文档由 OpenAI ChatGPT 根据开发者的需求和反馈生成并迭代。

[快速开始](#快速开始) · [依赖与安装](#依赖与安装) · [软件界面](#软件界面) · [功能介绍](#功能介绍) · [使用演示](#使用演示) · [常见问题](#常见问题) · [开发说明](#开发说明)

</div>

> 本项目用于个人学习、题库整理及已获授权的网页内容归档。它使用 Selenium 操作真实 Chrome 浏览器，可能自动点击选项、提交答案和进入下一题，从而改变网站上的练习记录。请勿在正式考试、计分测验、未经授权的题库或禁止自动化的网站中使用。软件不提供登录、付费或访问权限绕过，也不能保证适配所有网站。

## 项目简介

如果你需要将一个支持逐题浏览的网页练习题库整理成文档，不必手动逐条复制题目、选项、答案和解析。本软件提供中文桌面窗口，登录由你亲自完成，之后程序尝试按照页面中的题干、选项、答案及“下一题”元素逐题读取数据，实时展示抓取结果并保存到本地。

- **普通使用者**：如果仓库维护者已发布 Windows EXE，下载运行即可，无须安装 Python。
- **愿意自行构建的用户**：下载安装 Python 后双击 `build_windows.bat`，生成 EXE。
- **开发者**：可直接运行 Python 源码、修改网页选择器和导出逻辑。

## 快速开始

> **发布状态：** Windows EXE 尚未上传至 Releases；仓库子目录仍待补齐。当前请勿将源码下载包当作完整便携版，待维护者完成文件上传和构建后再下载正式发布包。

### 方式 A：使用已发布的 EXE（最简单）

1. 打开本仓库首页右侧的 **Releases**（发布版本）；如果已有正式发布，打开相应版本，在 **Assets** 中下载完整 Windows x64 ZIP（推荐，含 EXE 与第三方声明）。不要误下载 `Source code`，那是源码。
2. 安装 Google Chrome。完整解压 ZIP，然后双击 `题库抓取工具.exe`；不需要安装 Python 或任何浏览器插件。
3. 在软件中填写网址、题数（1–500）、保存目录；至少勾选一种输出格式。
4. 点击 **启动浏览器**。软件会先检测 Chrome 环境，再打开正式的 Chrome 窗口。
5. 在新窗口中登录（如需要），手动进入准备抓取的第一道练习题。确认题目已加载。
6. 回到软件，点击 **登录完成，开始抓取**。等待结果，随时可查看预览或点击停止。
7. 结束后点击 **打开输出目录** 查看结果。

**仓库尚未发布 EXE？** 请使用方式 B 自行生成，或请维护者按照 [发布指南](docs/RELEASE_GUIDE.md) 发布。源码 ZIP 不等于已构建的 EXE。

### 方式 B：从源码一键生成 Windows EXE

推荐 Windows 10/11 64 位、Python 3.11 64 位（构建脚本提示 3.10 或更新版本）、Google Chrome，以及可访问依赖下载服务的网络。

1. 在本仓库点击绿色 **Code → Download ZIP**，完整解压到一个本地文件夹（建议如 `C:\QuestionScraper`）。
2. 从 [Python 官网](https://www.python.org/downloads/) 安装 Python，安装界面勾选 **Add python.exe to PATH**；从 [Chrome 官网](https://www.google.com/chrome/) 安装 Chrome。
3. 在解压目录双击 `build_windows.bat`；也可运行 `build_windows.cmd`。这会创建独立 `.venv`，安装依赖及 PyInstaller，并自动校验、解压、集成随附 ChromeDriver。
4. 看到 `[OK] Completed successfully.` 后打开 `dist`，双击 `题库抓取工具.exe`。

```text
项目目录/
└── dist/
    ├── 题库抓取工具.exe
    ├── Question-Scraper-v7.0-Windows-x64.zip
    ├── Question-Scraper-v7.0-Windows-x64.sha256
    └── third_party/
```

生成的单文件窗口版 EXE 自带 Python 运行组件和 ChromeDriver 151.0.7922.75（Windows x64），但目标电脑仍需要 Chrome。驱动与 Chrome 不匹配或启动失败时，会尝试 Selenium Manager，可能需要联网。请不要在打包完成前关闭窗口。构建脚本会清理旧的 `build`、`dist` 文件夹，请勿将个人文件放进去。

> 更详细的安装步骤、断点续抓示例和排错方法见 [零基础使用手册](docs/USER_GUIDE.md)。

## 依赖与安装

| 想做什么 | 双击的文件 | 说明 |
| --- | --- | --- |
| 直接运行源码 | `run_windows.bat` | 自动创建虚拟环境并安装运行依赖 |
| 生成 EXE | `build_windows.bat` | 自动安装构建依赖、集成驱动，生成 Release ZIP |
| 预下载离线依赖 | `prepare_offline.bat` | 联网 Windows x64 上下载全部所需 wheel |
| 离线运行源码 | `run_offline.bat` | 使用准备好的 `wheelhouse/` |
| 离线构建 EXE | `build_offline.bat` | 使用准备好的 `wheelhouse/`，不从 PyPI 下载 |

**已经随源码提供**：完整 Python 项目、依赖清单、自动安装脚本、Windows x64 ChromeDriver 原始 ZIP（含许可证及第三方声明）、自动构建配置和演示页面。Python wheel 由脚本下载或从 GitHub Actions artifact 获取；本源码 ZIP 不包含所有 wheel、Python 安装包或 Chrome 浏览器安装包。普通用户只需下载维护者已验证的 Release ZIP、安装 Chrome 即可。

详见 [完整依赖与离线安装手册](docs/DEPENDENCIES.md) 和 [ChromeDriver 说明](drivers/README.md)。驱动文件来源和签名仍需维护者公开发布前确认。

## 软件界面

![软件主界面](docs/images/gui-home.png)

*实际 Tkinter 窗口截图（Linux 预览环境，示例网址及目录；Windows 的主题和字体可能略有差异）。*

| 区域 | 用途 |
| --- | --- |
| 抓取设置 | 填写网页地址、1–500 题、选择保存目录 |
| 输出格式 | 选择 Excel、Word、JSON，可同时选择 |
| 内容增强 | 分别开启图片、公式及解析提取 |
| 操作按钮 | 启动浏览器、停止任务、检测 Chrome、打开输出目录 |
| 运行状态 | 显示进度、已处理、成功、失败和成功率 |
| 抓取结果预览 | 实时查看题目、答案、解析等；双击记录查看详情 |
| 运行日志 | 查看运行细节；界面清空不会删除磁盘日志 |
| 底部区域 | 版本、作者、打开日志及关于信息 |

<details>
<summary>查看结果预览示例</summary>

![结果预览](docs/images/gui-preview.png)

*实际 GUI 中填入的原创模拟数据，不代表真实网站抓取测试。*

</details>

## 功能介绍

| 模块 | v7.0 已实现能力 |
| --- | --- |
| 稳定性 | 每题写断点；每 10 条记录定期尝试保存；单题与下一题操作最多重试 3 次；停止时尽量保存已有数据 |
| 操作体验 | GUI、后台工作线程、实时预览、成功率统计、Chrome/Selenium 检测、独立日志 |
| 题型 | 尝试识别单选、多选、判断、填空、简答/主观题 |
| 内容 | 题干、选项、可见参考答案、解析、题目/选项图片及公式 |
| 图片 | 尝试保存可见 `img`、部分 `canvas` 的截图；Word 尝试嵌入，Excel 保存相对路径 |
| 公式 | 尝试提取 MathJax、KaTeX、MathML、`data-latex` 等信息；导出为文本或 LaTeX，不保证原样排版 |
| 输出 | `.xlsx`、`.docx`、`.json` 可自由勾选，JSON 保留结构化媒体和公式详情 |
| 本地配置 | 记住上次的 URL、题数、输出目录和功能选项 |

单选/多选/判断题需要识别到答案才会被视为成功；填空和简答题允许只取得题目而没有参考答案。因此“成功”表示通过当前程序的完整性检查，不代表答案已人工校验。多选题可能因网站要求特定选择组合而无法显示答案。

## 使用演示

仓库包含一个 **原创 5 题本地练习页**，无需真实账户，适合首次了解流程。它是为现有选择器设计的演示，不是对任意第三方网站的兼容承诺。

安装 Python 后，在项目根目录打开终端运行：

```powershell
py -3 demo/serve.py
```

保持该终端打开。启动 EXE（或源码 GUI），填写：

| 参数 | 演示值 |
| --- | --- |
| 题库网址 | `http://127.0.0.1:8765/` |
| 抓取题数 | `5` |
| 保存目录 | 任选空目录，如 `C:\QuestionScraper\results` |
| 输出格式 | Excel、Word、JSON 全选 |
| 内容增强 | 图片、公式、解析全选 |

点击启动浏览器，确认演示页面显示第 1 题后回到软件确认开始（演示无需登录）。检查预览与输出。完成后在演示服务终端按 `Ctrl+C` 退出。

详细操作和预期数据：[本地演示指南](demo/README.md)。演示页面已完成离线交互检查，本地 HTTP 服务也通过请求检查；本次环境未安装 Selenium，且浏览器访问本地 HTTP 受限，尚未完成抓取器与浏览器的端到端联调。

## 输出文件说明

每次新任务以时间戳命名结果，断点续抓沿用原来的结果文件。下例假设三种格式及图片均开启：

```text
所选输出目录/
├── 题库_20261217_160000.xlsx         # Excel 数据表
├── 题库_20261217_160000.docx         # 按题型整理的 Word 文档
├── 题库_20261217_160000.json         # JSON 结构化数据
├── 题库_20261217_160000_media/       # 图片截图（PNG）
├── logs/
│   └── 题库_20261217_160000_123.log   # 本次任务日志
└── _题库抓取断点_<网址摘要>.json     # 中断时可能存在；完成且导出成功后清理
```

| 格式 | 适合用途 |
| --- | --- |
| Excel | 筛选题型、查看答案、统计失败题；选项分列，图片为路径 |
| Word | 直接阅读或打印，按题型分组并尽量嵌入图片 |
| JSON | 数据库导入前处理、脚本分析、题库二次开发 |

Excel、JSON 通常每 10 条记录自动刷新；若仅选 Word，则 Word 也定期刷新。所选格式会在结束时尝试完整导出。请保留结果与对应的媒体目录一起移动，避免图片相对路径失效。具体字段与示例见 [输出格式说明](docs/OUTPUT_FORMATS.md)。

## 断点续抓

例如计划抓取 100 题，处理完 35 题后停止：

1. 等程序保存完成，勿强制结束进程。
2. 下次填入**完全相同的网址和保存目录**，点击启动浏览器。
3. 弹出“发现未完成任务”时选择 **是**，恢复原计划题数及已有数据。
4. 登录后根据提示手动确认浏览器当前是第 36 题，再点击确认开始。

程序可能保存之前的页面 URL，不能保证自动定位到准确题号；尤其在网址不随题目变化的网站上，必须亲自核对。选择 **否** 会删除旧断点并重新抓取；若重要请先备份。已经记录为失败的题不一定会在续抓时重新处理。

## 常见问题

| 现象 | 处理方法 |
| --- | --- |
| 找不到 EXE | 先看 Releases；若未发布，按方式 B 构建 |
| `[ERROR] Python 3 was not found` | 安装 Python 并启用 PATH，重新打开终端或双击 BAT |
| BAT 出现 `'?echo'` 或乱码 | 重新解压；本仓库 BAT/CMD 使用 ASCII + CRLF，勿用会改变编码的编辑器另存 |
| 检测不到 Chrome / ChromeDriver 启动失败 | 安装或更新 Chrome；查看日志中的驱动版本/来源；不匹配时允许 Selenium Manager 下载或按驱动说明手动更换 |
| 浏览器打开后不抓取 | 在新开的 Chrome 中登录并进入题目，再回软件点击确认 |
| 答案缺失、题目重复或下一题失败 | 停止任务，核对实际网页；可能是 DOM 不兼容或页面不显示参考答案；先用演示页排查 |
| Excel 或 Word 保存失败 | 关闭占用文件的软件，确认目录可写及磁盘空间充足，然后尝试恢复 |
| 图片或公式不完整 | 确认功能已开启；复杂自绘页面、隐藏媒体或无公式元数据的网页不保证完整 |

更多问题见 [使用手册](docs/USER_GUIDE.md)。提交 Issue 前请先脱敏日志、网址、截图和输出内容。

## 开发说明

建议 Python 3.11。Windows PowerShell 中运行：

```powershell
py -3.11 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe main.py
```

不需要激活虚拟环境即可执行这些命令。如果本机仅安装其他兼容 Python 3 版本，可将第一行改为 `py -3 -m venv .venv`。Linux/macOS 的源码运行还需对应系统的 Tk 与 Chrome 环境，未作完整兼容测试；Windows EXE 必须在 Windows 构建。

```text
Question-Scraper/
├── main.py                  # Tkinter 界面、任务线程、日志及配置
├── scraper.py               # Selenium 抓取、重试、断点、导出
├── chrome_env.py            # Chrome / Selenium 环境检测
├── installer.py             # 原项目依赖安装辅助模块
├── driver_manager.py        # 内置驱动校验、解压、匹配和回退
├── drivers/                 # 原始 ChromeDriver ZIP、许可（ZIP 内）与说明
├── requirements.txt         # Python 运行依赖
├── requirements-build.txt   # 构建依赖
├── setup_windows.py         # 虚拟环境与离线 wheelhouse
├── run_windows.bat          # 一键启动源码 GUI
├── prepare_offline.bat      # 下载离线依赖
├── run_offline.bat          # 离线运行源码
├── build_offline.bat        # 离线构建 EXE
├── tests/                   # 驱动选择与原始包校验测试
├── build_exe.py             # PyInstaller 构建入口
├── build_windows.bat/.cmd   # Windows 一键打包
├── version_info.txt         # Windows EXE 版本与作者信息
├── demo/                    # 原创演示题库及本地 HTTP 服务
├── docs/                    # 手册、输出字段、发布指南和截图
└── .github/                 # Issue 模板与手动 Windows 构建工作流
```

技术实现和选择器适配见 [开发维护指南](docs/DEVELOPMENT.md)。版本变化见 [CHANGELOG.md](CHANGELOG.md)；提交反馈或改进前请参阅 [CONTRIBUTING.md](CONTRIBUTING.md)。

## 适用范围与隐私

只在你有权自动化操作和保存内容的练习环境使用。不要用于考试作弊、访问受限题库、批量转售题目或公开他人版权内容。不要尝试绕过网站限制。若网站要求停止自动化操作，请立即停止。

配置、断点、JSON 及日志可能含题库 URL、题目、答案、个人路径或带认证信息的图片地址，请勿直接上传到 GitHub。程序不会要求在 GUI 中填写密码，登录发生在 Chrome 内，但不能据此推断所有运行数据均不含敏感信息。公开仓库只应包含你有权发布的源码和原创演示数据。

## 项目授权

本仓库尚未声明开源许可证。未声明开放源代码许可证前，不应将公开可见误认为已获得复制、修改、再分发许可。依赖包遵循各自许可证。
