题库抓取工具 v7.0 — Windows x64
作者：昊炀BAETLACK

普通用户：
1. 完整解压发布 ZIP，安装 Google Chrome（https://www.google.com/chrome/）。
2. 双击“题库抓取工具.exe”。不需要安装 Python 或浏览器扩展。
3. 填写授权练习题库的网址、题数、输出目录，选择导出格式。
4. 点击“启动浏览器”，在 Chrome 中手动登录、进入第一题后回到工具确认开始。
5. 完成后打开输出目录；停止时会尝试保存现有结果。仅用于获授权的练习内容整理。

ChromeDriver：
- EXE 内置 Windows x64 ChromeDriver 151.0.7922.75。
- 软件优先尝试兼容本地驱动，版本不符或启动失败时会尝试 Selenium Manager，可能需要联网。
- 若无法下载匹配驱动，请从 https://googlechromelabs.github.io/chrome-for-testing/ 获取适配的 Windows x64 驱动，完整解压到 EXE 旁的 drivers/chromedriver-win64/ 文件夹，并保留许可文件。
- ChromeDriver 不是 Chrome 本身；使用网上题库仍需网络。请不要为了匹配旧驱动关闭 Chrome 安全更新。

源码构建：安装 Python 3.11 x64 后双击 build_windows.bat。离线方案见源码 docs/DEPENDENCIES.md。构建结果在 dist/，包含 EXE、完整发布 ZIP、SHA-256 和 third_party/。

许可：third_party/ 保留随附驱动及构建环境收集到的第三方声明与实际安装版本。原始项目授权由作者另行确认。
