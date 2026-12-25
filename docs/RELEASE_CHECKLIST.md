# PPT Sentinel v0.6.0 架构交接与发布验收清单

检查高规格视频、子集字体、字族匹配、图表与母版继承、EOT 许可。运行 scripts/test.ps1 与 scripts/package.ps1 -Zip -AllWindows。解压到独立目录后运行 tests/addin.ps1 -Folder <解压目录>/addin，核对两次启动、点击和卸载结果。PowerPoint 16.0 x64 通过，WPS 12.0 x86 未加载按钮。

本文档列出 v0.6.0 双语验收步骤，并保留 v0.4.0 的模块架构、跨机排雷规则和历史核验记录。

## v0.6.0 双语验收

- 运行 `scripts/test.ps1`。确认中文回归、英文报告和目录名、临时语言覆盖、界面切换、独立 EXE 与命令行全部通过。
- 对照 `docs/images/en-*.png` 检查 1190×806 与 902×590 的界面，区分原稿标题、媒体名称和程序标签。
- 运行 `scripts/package.ps1 -Zip`，按实际构建目标数逐项核对 `SHA256SUMS.txt` 摘要。保留单文件 EXE，不附加语言 DLL。
- 下文的 v0.4.0 核验记录仅供历史对照。

## 1. 模块架构与职责划分

项目采用零第三方运行时依赖架构，直接基于 64 位 Windows 10/11 系统自带 `.NET Framework 4.8`（WPF + `System.IO.Compression` + `System.Xml.Linq` + `System.Drawing` + `System.Runtime.Serialization` + `System.Windows.Forms` + Office 晚绑定 COM）编译为单文件免安装可执行程序 `dist\PPT Sentinel.exe`。

| 层级 | 文件路径 | 核心职责 |
|---|---|---|
| 桌面与 CLI 层 (`src/App`) | `Program.cs`, `Window.cs`, `Actions.cs`, `Dashboard.cs`, `Inspector.cs`, `Batch.cs`, `Kit.cs` | 单文件主入口、`--stage` 子进程分流与 `--cli` 无头命令行模式；单稿 5 标签页工作台、多文稿/收稿文件夹「批量巡检工作台」、一键无损解除 `Zone.Identifier` 锁定、可移动 U 盘自动识别打包入口、高清预览弹窗与单页即时重测 |
| 静态排雷、指纹与打包层 (`src/Core`) | `Models.cs`, `Package.cs`, `Scanner.cs`, `MediaProbe.cs`, `FontCheck.cs`, `Fingerprint.cs`, `Ole2.cs`, `Crypto.cs`, `VenueEnv.cs`, `Export.cs` | 安全 OPC 包解析、旧版 OLE2 `.ppt/.pps` 沙箱转换衔接、真实放映页序（`sldIdLst`）、双重媒体去重、PUA 私用区方框乱码/损坏字符/残缺内嵌字重检测、Windows 标准安全字库白名单跨机比对、图片字节头（HEIC/AVIF/PDF/TIFF/WebP/纯 SVG/伪装文本）与媒体字节头（MP4 分辨率/4K 预警、ProRes/MOV、Flash SWF、WAV、CBR/VBR/大封面 MP3）直读、画布外/隐藏不可点击媒体排雷、64×36 颜色、亮度和局部梯度网格跨机画面差异对比、控台节目单 HTML 及带磁盘回读 SHA-256 校验的现场放映包导出 |
| 真机彩排与转换层 (`src/Playback`) | `Runner.cs`, `PowerPointStage.cs` | 只读隔离会话、旧版 `.ppt` 禁用宏静默转 `.pptx`、转场声效副本自动净化静音、STA 线程 `IOleMessageFilter` 消息筛选器与瞬时 COM 拒绝（`0x80010001` / `0x8001010A`）原地重试、普通/编组/占位符媒体强制静音、四种彩排粒度（快速全稿 / 仅测媒体页 / 全长至片尾 / 单页即时重测） |
| 内嵌资源 (`assets`) | `Theme.xaml`, `Logo.xaml`, `Artwork.xaml`, `sentinel.ico`, `Sample.pptx` | 编译期通过 `/resource` 嵌入 EXE 内部，全部为原创合成资源，零私有素材 |
| 构建、测试与 CI (`scripts`, `tests`, `.github`) | `build.ps1`, `icon.ps1`, `test.ps1`, `package.ps1`, `Verify.cs`, `Regression.cs`, `Surface.cs`, `fixtures.py`, `report_check.py`, `portable.ps1`, `ci.yml` | 矢量图标渲染、`/warn:4 /warnaserror+` 零警告构建、35+ 种合成正常/故障文稿生成、96 项核心与安全回归、旧版 `.ppt` 转换与彩排验证、WPF 单稿+批量 UI 自动化、离线 HTML/390px/A4 打印校验、独立空白目录单文件真机实测及 GitHub Actions Windows 自动流水线 |

## 2. v0.4.0 发布门槛逐项核验

- [x] **跨机差异与乱码专项排雷**：覆盖 Unicode 私用区符号（`U+E000–U+F8FF`）与 `<a:sym>` 未内嵌方框乱码、`U+FFFD` 解码损坏字符、内嵌字体数据损坏或缺失粗体字重、**本机虽已安装但不在标准 Windows + Office 自带字库白名单内的换机变形预警**；内置 `Sample.pptx`（1 注意 + 1 提示）与 `no-risks.pptx`（0 发现）保持 **0 误报**。
- [x] **跨平台（Mac / WPS → Windows）图像红叉与黑屏媒体排雷**：按二进制文件头识别 `HEIC/AVIF`、`PDF` 图片、`TIFF`、`WebP`、无位图后备的纯 `SVG`、损坏或伪装成图片/视频的 `HTML` 错误文本、Mac `QuickTime / ProRes (.mov)` 及淘汰的 `Flash (.swf)`。
- [x] **六种演示文稿格式全入口兼容**：支持 `.pptx`、`.ppsx`、`.pptm`、`.ppsm`、`.ppt`、`.pps` 拖入、多选、收稿文件夹递归扫描与 CLI 检查；宏格式完整开放静态检查与媒体提取；有效 OLE2 旧版 `.ppt` 在独立子进程禁用宏只读转换为 `.pptx` 完成检查、彩排与双稿打包，原 `.ppt` 字节哈希不变，非法伪造 `.ppt` 准确拒绝。
- [x] **跨机渲染画面指纹对比**：`Fingerprint.cs` 采用 64×36 彩色网格与局部梯度；实测同机重打包并再次彩排 5 个可见页 **0 误报**，局部画面变动精准触发「渲染画面与原机基准存在差异」告警。
- [x] **四模真机彩排、U 盘回读防损打包与多稿批量工作台**：快速全稿、仅测媒体页、全长播至片尾、单页即时重测全部真机通过；已有活跃放映窗口保护锁通过；U 盘打包强制 `Flush(true)` 并从磁盘逐文件回读校验 `SHA-256`；`902×590` 窄窗口无文本裁切。
- [x] **可重复零警告构建、GitHub CI 与零隐私洁净度**：`csc.exe /warn:4 /warnaserror+` 零警告通过；所有 `.ps1` 均带 UTF-8 BOM 兼容 Windows PowerShell 5.1；`.github/workflows/ci.yml` 已配置；全仓无任何用户私人文稿信息、临时构建文件夹或残留进程。

## 3. 可重复构建与全量验收命令

```powershell
# 1. 执行全套端到端真机自动化测试（自动清理临时 build/ 与 qa/）
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\test.ps1

# 2. 无 Office / 无浏览器环境（如 GitHub Actions CI）下执行核心回归、WPF 界面与便携启动测试
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\test.ps1 -SkipPowerPoint -SkipBrowser

# 3. 构建正式版单文件 EXE 与 SHA256SUMS.txt（附加 -Zip 生成 GitHub Releases 便携压缩包）
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\package.ps1
```

## 补充验收

- 双引擎分别记录预览页数与媒体进度，WPS 静音失败时检查降级提示。
- 用合成 Standard 和 PowerPoint Agile 验证正确及错误密码、CLI 输出、WPF 提示及会话清理。
- 检查宏、控件、OLE 和本地链接仅在副本变化，核对两次点击前后的实际放映帧。
- 发布前另用不同显示缩放、语言包和真实双屏测试画面差异。
