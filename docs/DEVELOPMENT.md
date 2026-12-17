# 开发维护指南

[返回项目首页](../README.md)

## 技术结构

```text
Tkinter GUI (main.py)
    │ 任务线程 / 登录与停止事件 / 队列回调
    ├─ Chrome 环境检查 (chrome_env.py)
    └─ QuestionScraper (scraper.py)
         ├─ Selenium / Chrome：题干、选项、答案、下一题
         ├─ 图片截图 / 公式与解析提取
         ├─ 重试 / 断点 JSON / 进度回调
         └─ openpyxl / python-docx / json 导出
```

`installer.py` 是原项目依赖辅助模块，GUI 正常启动不要求单独运行它。依赖见 `requirements.txt` / `requirements-build.txt`，共用驱动选择模块为 `driver_manager.py`；安装和离线依赖详见 [依赖说明](DEPENDENCIES.md)。构建入口为 `build_exe.py`，Windows 元数据由 `version_info.txt` 提供。

## 本地开发

在 Windows PowerShell 中，从项目根目录执行：

```powershell
py -3.11 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m compileall -q main.py scraper.py chrome_env.py installer.py build_exe.py demo/serve.py
.\.venv\Scripts\python.exe main.py
```

开启 GUI 前可用 `py -3 -m tkinter` 验证 Tk，使用本地演示页验证抓取。依赖是最低版本约束而非锁定文件；在正式发布前记录实际验证过的 Python、依赖与 Chrome 版本。

## 适配新的授权练习页面

现有 `scraper.py` 中的 `QUESTION_SELECTORS`、`OPTION_SELECTORS`、`RESULT_SELECTORS` 使用原站点常见 `yxt*` 类名与通用后备 CSS/XPath 选择器。新的网页不一定兼容。先在有授权的演示/测试环境中通过 Chrome 开发者工具查看可见题干、选项、参考答案、解析与导航的 DOM，保持选择器范围精确，避免将整个页面文字误作题干。

| 方法或常量 | 职责 |
| --- | --- |
| `get_complete_question_stem` / `QUESTION_SELECTORS` | 提取题干和图片占位 |
| `detect_question_type` | 题型分类 |
| `get_choice_options` / `OPTION_SELECTORS` | 提取可见选项 |
| `get_real_correct_answer` / `RESULT_SELECTORS` | 读取已展示的参考答案 |
| `get_answer_analysis` | 提取解析 |
| `capture_question_images` / `extract_formulas` | 图片与公式 |
| `click_next_question` / `NEXT_KEYWORDS` | 尝试推进到下一题 |
| `_process_question_with_retry` / `_save_checkpoint` | 重试与进度存档 |
| `_write_excel` / `_write_word` / `_write_json` | 导出各格式 |

保持手动登录与用户确认，不增加访问控制绕过功能。不要在正式考试或未经授权的网站进行验证。现有源码包含隐藏自动化标识的 Chrome 设置；公开发布前作者应评估是否删除这些设置，并确保目标服务允许自动化访问。依赖整合仅调整 Chrome 启动与驱动选择，不改变题目抓取和导出逻辑。

## 驱动选择回归测试

```powershell
py -3 -m unittest discover -s tests -v
```

测试原始驱动 ZIP 及 EXE 哈希、许可文件保留、主版本匹配/不匹配、驱动启动失败回退。Selenium 调用为模拟，不会执行上传的驱动，也不能替代真实 Chrome 测试。

## 回归验证清单

- 启动 GUI、选择输出路径、环境检测成功与失败时按钮恢复。
- 本地原创演示页 5 题，核对每行序号、答案、解析、媒体与公式；核对无重复题。
- 中途停止、使用相同 URL/路径恢复，核对提示题号后继续。
- 导出三种格式并检查文件结构；关闭 Excel/Word 后重试占用导致的失败。
- Windows 构建 EXE，最好在干净的 Windows 机器验证启动及实际 Chrome 驱动获取。
- 检查日志和输出文件无意外隐私泄露；公开发布前审查未经信任网页文本的 Excel 公式注入风险。

## GitHub 构建

仓库含手动触发的 `.github/workflows/windows-build.yml`。在 GitHub Actions 中选择 `Windows EXE build` 后运行，会将完整 Release ZIP、SHA-256 及 Windows Python 3.11 x64 wheelhouse 分别作为临时 artifact 上传供维护者验证。不会自动发布 Release，不会写入仓库，也不需要提供真实网站或登录凭据。工作流尚未在真实 GitHub runner 上执行验证。实际发布步骤见 [发布指南](RELEASE_GUIDE.md)。
