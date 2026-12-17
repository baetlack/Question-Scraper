# GitHub 仓库上传与 EXE 发布指南（作者用）

[返回项目首页](../README.md)

本项目已整理为 GitHub 仓库结构；尚未替你创建仓库或上传到 GitHub，也没有预先生成 Windows EXE。

## 1. 创建仓库

建议仓库名：`Question-Scraper`（可自行修改）。Description 建议：

> 基于 Python、Selenium 与 Tkinter 的题库整理工具，支持断点续抓、图片/公式/解析提取和 Excel、Word、JSON 导出。

建议 Topics：`python`、`selenium`、`tkinter`、`windows`、`pyinstaller`、`question-bank`、`excel`、`docx`、`json`。

在 GitHub 登录后创建新仓库。初次可先设为 Private，核查所有文件及发布权利后再自行决定是否公开。不勾选初始化 README、.gitignore 或 License，因为本地已有前两者，许可证尚待你确认。

## 2. 上传完整文件结构

将交付 ZIP 完整解压，在包含 `README.md` 的根目录操作；**不要仅上传 ZIP 文件本身**。推荐 GitHub Desktop 或 Git 命令行，因为可确保隐藏的 `.github`、`.gitignore` 和 `.gitattributes` 一同上传。

### Git 命令行（推荐）

安装 [Git for Windows](https://git-scm.com/download/win)。从项目根目录打开 Git Bash 或 PowerShell。把下面 `<你的仓库地址>` 替换为新建仓库 Quick Setup 页面提供的完整 HTTPS 地址（不要保留尖括号）。

```bash
git init -b main
git add .
git status
git diff --cached --stat
git commit -m "Publish Question Scraper v7.0"
git remote add origin <你的仓库地址>
git push -u origin main
```

如果 Git 提示需配置提交者，使用你自己的名称和 GitHub 关联邮箱（也可在 GitHub 设置中查看 noreply 邮箱）。按 GitHub 登录提示完成身份验证。先检查 `git status`，确保没有真实题库、日志、配置、凭据或不应公开的文件。

### 不使用命令行

可用 [GitHub Desktop](https://desktop.github.com/) 将这个本地目录添加/初始化为仓库，再提交并 Publish repository。若已经建立远程仓库，则可先 clone 空仓库，将所有文件复制到克隆目录（不覆盖 `.git`），提交和 Push。

也可在 GitHub 空仓库网页选择上传现有文件，将解压后的目录内容上传；请额外核对点号开头的文件夹和文件是否都保留。仓库只保留约 18 MiB 的原始驱动 ZIP（小于浏览器单文件 25 MiB 上限），不要额外上传解压后的约 41 MiB EXE、虚拟环境或 wheelhouse。推荐 Git/GitHub Desktop。源码上传完成后，回到 Code 首页应能看到自动渲染的 `README.md` 与图片。

GitHub 官方文档：[上传已有代码](https://docs.github.com/en/migrations/importing-source-code/using-the-command-line-to-import-source-code/adding-locally-hosted-code-to-github)、[添加文件](https://docs.github.com/en/repositories/working-with-files/managing-files/adding-a-file-to-a-repository)。

## 3. 生成 EXE

**方式 A：** Windows 本地双击 `build_windows.bat`，完成后从 `dist` 取出 `Question-Scraper-v7.0-Windows-x64.zip` 和 `.sha256` 文件。

**方式 B：** 在 GitHub 仓库打开 Actions，选择 `Windows EXE build` → Run workflow（如 Actions 被禁用，需维护者启用）；完成后打开该次运行，在 Artifacts 区域下载 `Question-Scraper-Windows-x64`。同时还会上传 `Question-Scraper-wheelhouse-py311-win64` 离线依赖 artifact。工作流使用下载好的 wheelhouse 构建，手动触发、只读仓库权限、上传临时产物；不会自动创建 Release。运行环境为 Windows Server runner，Python 3.11。实际是否可构建取决于 GitHub Actions、依赖网络和运行环境。本交付未在 GitHub 上实测。

两种方式都应把产物下载到真实 Windows 电脑进行启动、Chrome 检测和本地演示测试，再考虑发布。没有签名的 EXE 可能触发 Windows 安全提示，发布前可记录 SHA-256：

```powershell
Get-FileHash -Algorithm SHA256 '.\dist\Question-Scraper-v7.0-Windows-x64.zip'
```

Actions 下载的 ZIP 先解压，命令中的路径按实际位置调整。构建脚本已经生成含 EXE、简要说明和第三方许可的完整 Release ZIP，并附 SHA-256 文件。核对后直接使用；不要把真实结果或日志放入 ZIP。

## 4. 创建 Release

打开仓库的 Releases → Draft a new release，选择或新建标签 `v7.0`（目标为本次源码所在提交），标题建议 `v7.0 能力增强版`。填写发布说明（可参考 [RELEASE_NOTES_v7.0.md](RELEASE_NOTES_v7.0.md)），上传已实测的完整 ZIP 与 `.sha256` 文件；核对后再 Publish release。

普通用户以后只需打开 Releases 的 Assets 下载程序，不需要编译源代码。GitHub 自动生成的 Source code ZIP/TAR 是源码，不是 EXE。发布前不要在 README 宣称已发布、已签名或兼容所有网站。

## 5. 公开前检查

- [ ] README 的截图、相对链接和各目录在 GitHub 首页正常显示。
- [ ] EXE 本地实测；演示页五种题型、解析、图片、公式、三种导出与断点恢复逐项核对。
- [ ] 核查原始代码和素材是否拥有公开发布权利，依赖许可是否合规；审查 Chrome 自动化标识相关设置和 Excel 不可信文本风险。
- [ ] 选择许可证（例如 MIT、Apache-2.0 或其他符合作者意愿的许可证），确认后再添加 LICENSE；本次未代替作者作出授权决定。
- [ ] 不上传真实题库、日志、断点、配置、Cookie、账户信息或 EXE 构建缓存。
- [ ] 核实随附 ChromeDriver 的官方来源、签名、安全性与许可证，并核对 `third_party/` 的第三方许可完整性。
- [ ] 如发布二进制，说明 Windows 架构、Chrome 需求、是否签名、测试范围和 SHA-256。
- [ ] 将仓库可见性从 Private 改为 Public（仅在你确定希望公开时）。
