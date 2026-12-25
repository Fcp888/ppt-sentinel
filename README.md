**简体中文** · [English](README_EN.md)

![Version](https://img.shields.io/badge/version-v0.6.0-295CE5) ![Platforms](https://img.shields.io/badge/Windows%20%7C%20macOS%20%7C%20Linux-0078D4) [![Preflight](https://github.com/Fcp888/ppt-sentinel/actions/workflows/ci.yml/badge.svg)](https://github.com/Fcp888/ppt-sentinel/actions/workflows/ci.yml) [![License](https://img.shields.io/badge/license-MIT-green)](LICENSE)

# PPT Sentinel —— PPT 放映事故预检与现场控台助手

**“在我电脑上明明好好的，一拿到现场大屏上就播不了、变乱码、自己乱翻页。”**

学校元旦晚会、毕业答辩、商业发布会、演讲比赛、学术会议、婚礼与企业年会，几乎每年都在重复同样的现场翻车：视频只建了外链没拷源文件、Mac 导出的 `ProRes (.mov)` 或 `HEIC/PDF` 图片在现场 Windows 上直接黑屏变红叉、用了特殊图标字体换台电脑全变 `□□□` 方框乱码、把音频小喇叭拖出画布外却忘了设自动播放导致现场鼠标根本点不响、微信传来的 PPT 卡在黄色「受保护的视图」按 F5 没反应……

**PPT Sentinel** 是一款专为活动现场控台与演讲者打造的 **零依赖、免安装、单文件放映预检与控台打包工具**：
- **全格式直接拖入（`.pptx` / `.ppsx` / `.pptm` / `.ppsm` / `.ppt` / `.pps`）**：不仅查当前电脑能不能播，更内置 **「跨机可移植性基线」**——哪怕在你自己电脑上显示和播放一切正常，也能提前揪出换到另一台标准 Windows 现场电脑就会崩掉的字体、乱码、图片、编码与外链差异。
- **PowerPoint 真机静音彩排 + 跨机画面差异雷达**：调用本机 **Microsoft PowerPoint 桌面版** 在隔离副本中真实静音放映、记录播放器毫秒级进度、导出逐页渲染图；支持与制作机导出的 **64×36 感知画面基准指纹** 自动逐页对比，直接抓出哪一页在现场电脑上发生了错行、乱码或丢图。
- **控台节目单 + U 盘回读校验打包 + 文件夹批量巡检**：单份大晚会 PPT 一键生成《控台节目播放清单》并打包无锁文稿、按页备用音视频与截图到 U 盘（**写完自动从 U 盘逐字节回读复核 SHA-256 防劣质扩容盘丢数据**）；几十份答辩/比赛选手 PPT 支持整个收稿文件夹直接拖入批量排雷。

![PPT Sentinel 首页](docs/images/home.png)

<details>
<summary>v0.6.0 跨机预检更新说明</summary>

- 识别高位深和 4:2:2 / 4:4:4 H.264，提示转为 8-bit 4:2:0。
- 检查字体子集嵌入、EOT 损坏及授权限制，优先匹配完整字体名再识别字重。
- 将图表和 SmartArt 中的异常字符与字体定位到引用页，按受影响页汇总版式与母版的自动换页、声音和动画。
- Windows [使用指南](docs/images/help.png) 可添加或移除文件及文件夹右键菜单，也可使用 `--register-menu` / `--unregister-menu`。只写当前用户，移动程序前先移除。
- **可选 PowerPoint 按钮**。按 Office 位数解压完整 Windows ZIP，关闭 Office，运行 `addin/Install-Addin.cmd`。保存到本地后在“开始”中点击 PPT Sentinel。移动前关闭 Office 并运行 `addin/Uninstall-Addin.cmd`。实测 PowerPoint 16.0 x64 两次启动均能打开当前文稿。WPS 演示 12.0 x86 未加载按钮，请用右键菜单。默认安装不修改 WPS 白名单。

</details>

感谢 stoatworks-labs/pptx-font-manager 与 ueponx/pptx-font-checker 提供的 [MIT 规则参考与许可声明](ATTRIBUTIONS.md)。

## 下载 · v0.6.0

| 平台 | 压缩包 | 功能 |
| --- | --- | --- |
| Windows 10/11 x64 | [win-x64](https://github.com/Fcp888/ppt-sentinel/releases/download/v0.6.0/PPT-Sentinel-v0.6.0-win-x64.zip) | GUI + CLI · .NET Framework 4.8 |
| Windows 10 x86 | [win-x86](https://github.com/Fcp888/ppt-sentinel/releases/download/v0.6.0/PPT-Sentinel-v0.6.0-win-x86.zip) | GUI + CLI · .NET Framework 4.8 |
| Windows 11 ARM64 | [win-arm64](https://github.com/Fcp888/ppt-sentinel/releases/download/v0.6.0/PPT-Sentinel-v0.6.0-win-arm64.zip) | GUI + CLI · .NET Framework 4.8.1 AnyCPU |
| macOS Apple Silicon | [osx-arm64](https://github.com/Fcp888/ppt-sentinel/releases/download/v0.6.0/PPT-Sentinel-v0.6.0-osx-arm64.zip) | 独立命令行 |
| macOS Intel | [osx-x64](https://github.com/Fcp888/ppt-sentinel/releases/download/v0.6.0/PPT-Sentinel-v0.6.0-osx-x64.zip) | 独立命令行 |
| Linux x64 | [linux-x64](https://github.com/Fcp888/ppt-sentinel/releases/download/v0.6.0/PPT-Sentinel-v0.6.0-linux-x64.tar.gz) | 独立命令行 |
| Linux ARM64 | [linux-arm64](https://github.com/Fcp888/ppt-sentinel/releases/download/v0.6.0/PPT-Sentinel-v0.6.0-linux-arm64.tar.gz) | 独立命令行 |

Windows 单文件约 538 KiB，支持双语界面、PowerPoint/WPS 静音彩排、画面对比和 U 盘打包。Windows 11 ARM64 使用 AnyCPU IL，由 .NET Framework 4.8.1 原生 ARM64 CLR 运行。

macOS 和 Linux 的命令行程序自带 .NET 8，无需另装运行时，仍需常规系统库。可检查 Windows 字体兼容性、私用区符号、编解码与加密文稿，导出 HTML 节目单和 SHA-256 回读校验放映包。旧版 PPT/PPS 仅支持静态初筛与报告导出。实机彩排与预览生成需要 Windows。

下载后先比对 [SHA256SUMS.txt](https://github.com/Fcp888/ppt-sentinel/releases/download/v0.6.0/SHA256SUMS.txt) 再解压。Linux 执行 `chmod +x ppt-sentinel`。macOS 仅在确认文件可信且被 Gatekeeper 拦截时执行 `chmod +x ppt-sentinel && xattr -d com.apple.quarantine ppt-sentinel`。

```sh
mkdir -p kit
./ppt-sentinel --lang zh deck.pptx --report report.html --pack kit
```

---

## 为什么现场需要 PPT Sentinel？（10 大真实翻车事故对照）

| 现场高频翻车场景 | 为什么在制作者自己电脑上看不出来 | PPT Sentinel 如何提前筛出差异并兜底 |
|---|---|---|
| **文字与图标突然变成 `□□□` 方框或天书乱码** | 制作者电脑装了 `iconfont`、WPS 特殊符号或自定义符号字体，Unicode 落在私用区（`U+E000–U+F8FF`） | 扫描全部文本与 `<a:sym>` 符号码位，揪出**未内嵌私有编码符号**、解码损坏符 `` (`U+FFFD`) 及缺粗体字重的残缺内嵌字体 |
| **标题换行错位、艺术字变形** | 制作者电脑装了《苹方》《思源》《汉仪》等网红/Mac 字体，本机打开当然不缺字 | 内置 **Windows 10/11 + 标准中文 Office 原生安全字库白名单**：即使本机已安装，只要非系统标配且未嵌入，照样预警 **「换机变形风险」** 并附上涉及的具体句子 |
| **Mac 做的 PPT 到现场图片变红叉、视频黑屏** | Mac 原生支持 `HEIC/AVIF`、`PDF` 矢量图、`TIFF` 与 `QuickTime ProRes (.mov)`，Windows Office 默认不支持 | 不看扩展名，直接读取包内资源真实字节头（Magic Bytes），精准拦截红叉图片、`ProRes/MOV` 及已淘汰的 `Flash (.swf)` |
| **高清宣传片黑屏 / 只有声音 / 卡成幻灯片** | 制作机有独显或第三方解码包，现场核显办公机解不开 `HEVC (H.265)` / `AV1` / `E-AC-3` 或扛不住 `4K` 高码率 | 直读容器头识别音视频轨编码、像素分辨率（如 `3840×2160`）与码率；**调用现场机真实 PowerPoint 放映实测解码进度** |
| **背景音乐在现场怎么点都不响** | 把小喇叭拖到了幻灯片画布外，或勾选了「放映时隐藏」，却忘了把触发方式从「单击对象」改为「自动」 | 几何坐标 + 动画时间线联合分析，精准检出 **「媒体不可见且可能无法点击触发」**，并在彩排中区分「自动播放」与「主动试播」 |
| **微信 / 网盘刚收到的 PPT 按 F5 没反应** | Windows 给下载文件附加了 `Zone.Identifier` 锁定流，双击默认卡在 Office「受保护的视图」阻断放映 | 自动检出下载锁定标记（不误杀锁死彩排），支持 **一键无损解除锁定**，打包 U 盘时自动输出纯净无锁副本 |
| **老教师 / 嘉宾交上来 2003 旧版 `.ppt`** | 旧二进制格式跨版本极易排版漂移或媒体失灵 | 支持 `.ppt` / `.pps` 直接拖入：自动在独立隔离进程中禁用宏只读转换为 `.pptx` 完成全套排雷与彩排，打包时同时保留原稿与高兼容 `.pptx` |
| **两台电脑排版看着差不多，某页其实跑版了** | 几十页 PPT 换机后肉眼逐页盯很难发现某页多折了一行或少了一张图 | **跨机渲染画面指纹对比**：打包时生成每页 64×36 颜色、亮度和局部梯度网格指纹（`.sentinel-fp.json`），现场机彩排后自动逐页比对并标出画面差异页码 |
| **开场前半小时收上来 30 份答辩 / 比赛 PPT** | 志愿者根本来不及一份份打开点完每一页 | **整个收稿文件夹直接拖入「批量巡检工作台」**，自动忽略 `~$` 锁文件，一屏汇总故障/注意/无风险清单并支持一键批量彩排 |
| **现场 PPT 突然崩溃 / 劣质扩容 U 盘丢帧** | 媒体藏在 `.pptx` 内部无法直接播放；劣质 U 盘拷大视频静默坏块 | **一键打包现场放映目录到 U 盘**：按 `P002_节目标题_01_视频_名称.mp4` 排好应急音视频与逐页截图，**写完强制从 U 盘回读每个文件校验 SHA-256** |

---

## 界面与核心工作流预览

| 多文稿 / 收稿文件夹批量巡检台 | PowerPoint 真机静音彩排（快速 / 仅媒体页 / 全长） |
|---|---|
| ![批量巡检工作台](docs/images/batch.png) | ![真机静音彩排](docs/images/stage-played.png) |

| 放映顺序、节目单快速筛选与缩略图 | 单页高清预览、控台备注与「单独彩排本页」 |
|---|---|
| ![放映顺序与节目单](docs/images/slides-gallery.png) | ![单页预览与单页重测](docs/images/slide-preview.png) |

| 一键打包到 U 盘（含 SHA-256 磁盘回读校验） | 风险分级筛选与离线可打印控台节目单 |
|---|---|
| ![导出与现场打包](docs/images/export-usb.png) | ![离线报告与节目单](docs/images/offline-report.png) |

---

## v0.6.0 现场操作

内置中英双语界面。点击顶部 **EN / 中文** 一键切换，保留已加载的文稿、筛选和搜索条件。报告、节目单和放映包随界面语言切换，原稿中的标题、备注与文件名保持原文。偏好保存在 `%LOCALAPPDATA%\PptSentinel\lang.txt`。首次启动时，中文系统使用简体中文，其他系统使用英语。

界面与命令行均支持 `--lang zh|en|auto`，只影响本次启动。例如 `"PPT Sentinel.exe" --cli --lang zh deck.pptx --report report.html` 生成中文报告。`auto` 可临时忽略已保存的偏好并按系统界面语言选择。

### ① 收稿时，先把打不开的文件找出来

把一份文稿或整个收稿文件夹拖进窗口。看到锁定标记时，点开对应条目，在桌面密码框中输入文稿密码。加密的 Open XML 文稿支持 Agile AES-CBC 和 Standard AES-ECB。旧版 RC4 文件请先用 Office 解密。OLE 容器上限为 512 MiB。

![批量检查收稿文件夹，逐份处理受保护的文稿](docs/images/batch.png)

> **保护答辩材料**　会话结束时软件会清理解密副本，打包的正式原稿仍保留密码保护。报告、画面指纹、截图和提取的媒体可能透露内容，请按原稿的保密要求保管。命令行支持 `--password <密码>`，但参数可能留在终端历史或进程列表中，敏感材料请使用桌面密码框。

### ② 到达控台后，先确认这台电脑能播

在「自动彩排」中选择模式。软件优先使用 PowerPoint，缺少时尝试 WPS 演示。若无法确认静音，WPS 只导出预览，**请另行手动试播音视频**。两种引擎都没有时，旧版 PPT/PPS 只能按二进制记录初筛，历史保存记录可能影响页数和文字归属。命令行可用 `--engine auto|powerpoint|wps` 指定引擎。

![查看每段音视频的实测结果](docs/images/stage-played.png)

> **只彩排来源可信的文稿**　软件会从临时副本中移除宏、控件、启动动作和转场音效，尽量保留 OLE 对象的静态图，请手动核对。可用的本机外链音视频和图片会嵌入副本。远程、缺失或经过重解析点的资源会阻止彩排。原稿仍可能包含活动内容，独立进程无法提供系统沙箱级隔离。

### ③ 放映前，核对动画和换机后的排版

看到小型放映窗口时，请让软件自行推进点击动画。快速模式最多步进 8 次，全长和单页模式最多 40 次。打开页面详情，在初始帧、动画终帧和红框标出的差异之间切换。长动画可能还未结束，细微变化也可能漏检，请人工复核关键页。使用旧版指纹的文稿，请先在制作机重新打包，生成新版基准。

![打开单页详情，检查画面并按需重测](docs/images/slide-preview.png)

### ④ 观众入场前，去台下看一眼、听一遍

打开「现场确认」，查看系统报告的显示区域数和输出音量。复制投屏时，两块屏幕可能只显示一个区域。软件只读系统音量，请到观众席确认大屏内容正确、现场音箱有声。

## 全格式支持矩阵

| 拖入格式 | 静态乱码 / 编码 / 外链排雷 | 离线报告与备用媒体提取 | PowerPoint 真机静音彩排与画面预览 |
|---|---|---|---|
| **`.pptx`、`.ppsx`** | 完整支持（无需安装 Office） | 完整支持 | 安全检查通过后直接支持（含转场声效副本自动净化静音） |
| **`.pptm`、`.ppsm`** | 完整支持（无需安装 Office） | 完整支持 | 在临时副本中剥离宏后彩排 |
| **`.ppt`、`.pps`** | 无演示引擎可进行基础静态初筛，有 PowerPoint 或 WPS 可转换 | 转换后支持（打包同时输出原 `.ppt` 与转换后的 `.pptx`） | 转换后直接支持全套静音彩排与跨机画面对比 |

---

## 四种真机彩排粒度 & 跨机画面比对流程

1. **快速彩排（全稿巡检）**：走完所有可见页、跳过隐藏页，导出全稿静态预览图并抽测每一段音视频的播放器推进。
2. **仅测媒体页（极速排雷）**：跳过纯文字页，仅精准定位含音视频的可见页测完播放器进度——60 页晚会 PPT 十几秒即可测完所有视频。
3. **全长彩排（播至片尾）**：预先展示已知媒体总时长，逐段静音观察至接近片尾，内置 COM `IOleMessageFilter` 消息筛选器防止长视频中途繁忙中断。
4. **单独彩排本页（即时复测）**：临开场刚替换某一页视频后，在单页详情窗点一下 **「单独彩排本页」**，3 秒增量刷新该页实测记录与最新预览图。

**跨电脑渲染差异对比用法**：
- 在**制作机**上完成一次彩排后，点击「导出 → 一键打包现场放映目录」拷入 U 盘（自动生成 `01-正式放映文稿/<文件名>.sentinel-fp.json` 画面基准指纹）；
- 将 U 盘插到**现场控台电脑**，打开包内文稿再跑一次彩排，软件按原稿 `SHA-256` 自动匹配基准指纹并逐页比对渲染画面（平均网格差异 `> 2%` 、单格 `> 8%` 或至少三格 `> 4%` 即精准标出页码，提示核对字体错行、乱码或图像丢失）。

---

## 一键打包到 U 盘（现场救命包目录结构）

```text
2027元旦晚会_现场放映包/
├── 00-放映预检与控台节目单.html      # 离线可打印报告 + 含主持词备注/换页/点击次数/时长的控台流程单
├── 01-正式放映文稿/                  # 自动清除 Zone.Identifier 锁定的正式稿 + 同目录本地外链 + .sentinel-fp.json 画面基准
├── 02-备用音视频/                    # 按 P002_节目标题_01_视频_名称.mp4 排序导出 + 00-应急播放顺序单.txt
├── 03-逐页画面截图/                  # 按 P001_节目标题.jpg 导出的高清静态预览（极端情况可直接看图投屏翻页救场）
└── SHA256校验清单.txt                # Flush(true) 强制刷盘后从目标 U 盘逐字节回读复核通过的 SHA-256 指纹清单
```

---

## 快速开始与命令行（CLI）

### 1. 免安装双击即用

- **系统环境**：64 位 Windows 10 / Windows 11（基于系统自带 `.NET Framework 4.8`，零额外安装、无需联网、无需管理员权限）。
- 双击运行正式发行版 [`PPT.Sentinel.exe`](https://github.com/Fcp888/ppt-sentinel/releases/download/v0.6.0/PPT.Sentinel.exe)（GitHub Release 会把文件名中的空格规范化为点；校验时请使用上方的发行页 `SHA256SUMS.txt`；仓库内 `dist/PPT Sentinel.exe` 仅对应 `dist/SHA256SUMS.txt`），点击 **「体验示例」** 或直接拖入任意 PPT 文件 / 收稿文件夹即可开始。
> **首次运行提示**　PPT Sentinel 是免费开源项目，未购买商业 EV 代码签名证书。浏览器下载后首次双击 `PPT Sentinel.exe`，如果 Windows Defender SmartScreen 显示蓝色的“Windows 已保护你的电脑”提示，请先确认来自本仓库正式发布页并核对 SHA-256。确认可信后，点击 **「更多信息 → 仍要运行」**。也可以下载源码，在仓库根目录运行 `powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\package.ps1`，用 Windows 自带编译器在本地构建（约 3 秒，视电脑而定），再双击 `dist\PPT Sentinel.exe`。

- **快捷键**：`Ctrl + O` 打开文稿　|　`Ctrl + R` 重新检查　|　`Ctrl + E` 导出与打包　|　`F1` 使用指南　|　`Esc` 关闭或安全停止

### 2. 无界面命令行（CLI）批处理

```powershell
# 查看命令行帮助
& ".\dist\PPT Sentinel.exe" --cli --help

# 单稿执行「仅媒体页极速彩排」，导出控台节目单并打包到 E 盘（含磁盘回读 SHA-256 校验）
& ".\dist\PPT Sentinel.exe" --cli "D:\晚会终版.pptx" --media-only --report "D:\预检报告.html" --pack "E:\"

# 对整个答辩收稿文件夹执行批量静态排雷并生成汇总报告（存在故障文稿时退出码为 1）
& ".\dist\PPT Sentinel.exe" --cli "D:\2027毕业答辩收稿\" --report "D:\答辩预检汇总.html"
```

### 3. 从源码零依赖编译与自动化测试

发布构建不依赖 Visual Studio、NuGet 或任何第三方 DLL，直接调用 Windows 系统内置 `csc.exe` 几秒内即可编出单文件 EXE：

```powershell
# 编译单文件 dist\PPT Sentinel.exe、生成 SHA256SUMS.txt（加 -Zip 同时生成便携发布压缩包）
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\package.ps1

# 运行全量自动化验证套件（中英双语核心回归 + 旧版 .ppt 转换 + WPF 界面自动化 + 4 套真机全长彩排 + 跨机指纹复验 + Edge 离线 A4 打印校验 + 隔离目录便携实测）
# 测试前置依赖：Python 3 (python-pptx, lxml, playwright, pymupdf)、带 drawtext 的 FFmpeg、Microsoft PowerPoint、Edge
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\test.ps1

# 在无 Office 或无浏览器的 CI 环境（如 GitHub Actions windows-latest）中运行回归与便携启动验证
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\test.ps1 -SkipPowerPoint -SkipBrowser
```

---

## 安全承诺与能力边界

1. **纯本地离线与负载隔离**：静态检查不请求网络、不上传任何文稿内容、不修改原文件（仅在用户主动点击「解除锁定」时移除 Windows 下载标记备用流）；旧版 `.ppt` 转换通过独立子进程禁用宏只读完成，请仅对可信来源文稿执行转换与彩排。
2. **明确人工确认边界**：软件验证的是文件规范、跨机基线差异、PowerPoint 解码进度与静态渲染画面，**不能替代现场物理设备检查**。正式开场前，请务必对照软件内 6 项「现场确认」清单实地核查投影仪画面方向（防演讲者视图投反）、HDMI 信号线及现场调音台音响输出。

---

## 开源许可

本项目采用 [MIT License](LICENSE) 开源发布。如果它帮你的晚会、答辩或发布会避开了一次现场事故，欢迎点亮一颗 **Star**！
