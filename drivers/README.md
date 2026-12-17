# ChromeDriver 随附组件

本目录中的 `chromedriver-win64.zip` 是作者本次提供的原始压缩包，保留了原始二进制文件及其 `LICENSE.chromedriver`、`THIRD_PARTY_NOTICES.chromedriver`。

| 项目 | 内容 |
| --- | --- |
| 平台 | Windows x64 |
| 版本 | 151.0.7922.75（通过 EXE 内版本字符串静态读取） |
| ZIP SHA-256 | `81bf3c0fbf5ef54854ccd611c2a3c9ca951b5d9136d46f7aa828bc45e92c5ae8` |
| EXE SHA-256 | `59a5f389fe4930a356cdf132dac39408d6552c1c9de1f23cc72033889b43e543` |

哈希用于核对本次收到的文件是否改变，不代表已验证 Google 官方来源、数字签名或安全性。公开发布前请从 [Chrome for Testing 官方页面](https://googlechromelabs.github.io/chrome-for-testing/) 核对或重新下载相同版本，并检查安全扫描和许可要求。

- 源码运行时首次需要本地驱动会自动校验并解压至 `drivers/chromedriver-win64/`。
- 构建 EXE 时会校验并将原始驱动及许可文件一起打包到 EXE 内部；Release ZIP 也附带许可文件。
- 若 Chrome 主版本不一致或本地驱动启动失败，程序跳过或尝试 Selenium Manager；可能需要网络。
- 已安装 Chrome 不需要浏览器插件。ChromeDriver 不是浏览器，不能替代 Chrome。
- 若环境不能联网自动取得驱动，请从官方渠道获取与你的 Chrome 匹配的 Windows x64 驱动，解压到项目根目录或 EXE 所在目录的 `drivers/chromedriver-win64/`。完整保留随附许可文件。运行日志会显示选用的驱动来源及版本。

更新仓库内置原始 ZIP 时，需同时更新 `driver_manager.py` 中两个 SHA-256 常量、本页版本/哈希及测试，再重新构建。仅替换本地解压后的驱动无需修改源码；本地替换的文件不会进入仓库，也不会改变下一次内置驱动构建。请勿从未知渠道获取驱动。
