[简体中文](README.md) · **English**

![Version](https://img.shields.io/badge/version-v0.6.0-295CE5) ![Platforms](https://img.shields.io/badge/Windows%20%7C%20macOS%20%7C%20Linux-0078D4) [![Preflight](https://github.com/Fcp888/ppt-sentinel/actions/workflows/ci.yml/badge.svg)](https://github.com/Fcp888/ppt-sentinel/actions/workflows/ci.yml) [![License](https://img.shields.io/badge/license-MIT-green)](LICENSE)

# PPT Sentinel — PowerPoint Live-Show Preflight & Stage Cue Assistant

**"It played fine on my laptop—why did it break on the venue screen?"**

Graduations, stage galas, keynote launches, pitch competitions, and academic conferences fail in the same predictable ways: linked videos left behind on the author's desktop, `HEVC` / `ProRes (.mov)` clips or `HEIC` / `PDF` images from macOS showing black screens or red X boxes on a Windows venue PC, private-use icon fonts turning into `□□□` tofu blocks, off-canvas audio icons that nobody can click during the show, or files downloaded from chat apps stuck in Office *Protected View* when pressing `F5`.

**PPT Sentinel** checks PowerPoint decks locally on Windows, macOS and Linux. The Windows desktop app also rehearses shows in PowerPoint or WPS.

**Full Bilingual UI (English / Simplified Chinese) with auto-detection & instant top-bar toggle**

Choose **EN** or **中文** to switch without reopening your deck. The interface, reports and stage kit follow that choice. Slide titles, notes and filenames retain their original language. The app remembers your choice in `%LOCALAPPDATA%\PptSentinel\lang.txt`. With no saved preference, Chinese Windows display languages select Simplified Chinese and all others select English.

Use `--lang zh|en|auto` for one launch. For example, `"PPT Sentinel.exe" --lang en` opens the English interface. Run `"PPT Sentinel.exe" --cli --lang en deck.pptx --report report.html` for an English report. The `auto` option ignores the saved preference for that run.

![PPT Sentinel Home](docs/images/en-home.png)

<details>
<summary>New in v0.6.0</summary>

- Flag high-bit-depth and 4:2:2 / 4:4:4 H.264. Re-encode to 8-bit 4:2:0.
- Check subset embedding, EOT integrity and license restrictions. Match exact font families before removing style suffixes.
- Trace chart and SmartArt text issues to slides. Group inherited advance timers, sounds and animations by affected slides.
- In Windows [Guide](docs/images/en-help.png), add or remove Explorer actions for decks and folders. The equivalent flags are `--register-menu` and `--unregister-menu`. Registration is per user. Remove before moving the executable.
- **Optional PowerPoint button**. Extract the Windows ZIP matching Office bitness, close Office and run `addin/Install-Addin.cmd`. Save locally and select PPT Sentinel on Home. Close Office and run `addin/Uninstall-Addin.cmd` before moving it. PowerPoint 16.0 x64 opened the active deck on two consecutive launches. WPS Presentation 12.0 x86 did not load the button. Use Explorer there. Default installation leaves the WPS allowlist unchanged.

</details>

Thanks to stoatworks-labs/pptx-font-manager and ueponx/pptx-font-checker for [MIT rule references and license notices](ATTRIBUTIONS.md).

## Downloads · v0.6.0

| Platform | Archive | Interface |
| --- | --- | --- |
| Windows 10/11 x64 | [win-x64](https://github.com/Fcp888/ppt-sentinel/releases/download/v0.6.0/PPT-Sentinel-v0.6.0-win-x64.zip) | GUI + CLI · .NET Framework 4.8 |
| Windows 10 x86 | [win-x86](https://github.com/Fcp888/ppt-sentinel/releases/download/v0.6.0/PPT-Sentinel-v0.6.0-win-x86.zip) | GUI + CLI · .NET Framework 4.8 |
| Windows 11 ARM64 | [win-arm64](https://github.com/Fcp888/ppt-sentinel/releases/download/v0.6.0/PPT-Sentinel-v0.6.0-win-arm64.zip) | GUI + CLI · .NET Framework 4.8.1 AnyCPU |
| macOS Apple Silicon | [osx-arm64](https://github.com/Fcp888/ppt-sentinel/releases/download/v0.6.0/PPT-Sentinel-v0.6.0-osx-arm64.zip) | Self-contained CLI |
| macOS Intel | [osx-x64](https://github.com/Fcp888/ppt-sentinel/releases/download/v0.6.0/PPT-Sentinel-v0.6.0-osx-x64.zip) | Self-contained CLI |
| Linux x64 | [linux-x64](https://github.com/Fcp888/ppt-sentinel/releases/download/v0.6.0/PPT-Sentinel-v0.6.0-linux-x64.tar.gz) | Self-contained CLI |
| Linux ARM64 | [linux-arm64](https://github.com/Fcp888/ppt-sentinel/releases/download/v0.6.0/PPT-Sentinel-v0.6.0-linux-arm64.tar.gz) | Self-contained CLI |

Windows includes the bilingual GUI, muted PowerPoint/WPS rehearsal, visual comparison and USB kit in a single executable (about 538 KiB). Windows 11 ARM64 uses the native .NET Framework 4.8.1 CLR with AnyCPU IL.

The macOS and Linux CLI bundles .NET 8. No separate .NET installation is needed. Standard OS libraries still apply. Check Windows font portability, private-use symbols, codecs and encrypted Office files, export offline HTML cue sheets and verify stage kits by SHA-256 readback. Legacy PPT/PPS uses a static scan with report export only. Live rehearsal and preview generation require Windows.

After verifying the archive against [SHA256SUMS.txt](https://github.com/Fcp888/ppt-sentinel/releases/download/v0.6.0/SHA256SUMS.txt), extract it. On Linux use `chmod +x ppt-sentinel`. On macOS, only for a verified, trusted binary blocked by Gatekeeper, use `chmod +x ppt-sentinel && xattr -d com.apple.quarantine ppt-sentinel`.

```sh
mkdir -p kit
./ppt-sentinel --lang en deck.pptx --report report.html --pack kit
```

![Inspect findings](docs/images/en-findings.png)

---

## v0.6.0 operator guide

### ① Check submissions as they arrive

Drop a deck or a whole folder into the window. Select a locked row to enter the password for that deck. Encrypted Open XML files support Agile AES-CBC and Standard AES-ECB. Open legacy RC4 files in Office and remove the password there first. The OLE container limit is 512 MiB.

![Review incoming decks and select a locked file](docs/images/en-batch.png)

> **Keep submissions private.** Decrypted copies are cleaned up at the end of the session. Packed originals retain their encryption. Reports, fingerprints, extracted media and previews can still reveal content. Use the desktop password dialog for sensitive decks. The CLI accepts `--password <password>`, which can appear in shell history or process listings.

### ② Rehearse on the computer that will run the show

Choose a rehearsal mode. Auto tries PowerPoint first, then WPS Presentation. If muting cannot be verified, WPS exports previews only. **Play each clip manually in that case.** A still image cannot confirm playback. Without either engine, legacy PPT/PPS checks read binary records. Older edits may affect slide counts and text placement. CLI users can select `--engine auto|powerpoint|wps` with `--cli`.

![Check playback evidence for each media item](docs/images/en-stage-played.png)

> **Rehearse trusted decks only.** The temporary copy removes macros, active controls, launch actions and transition sounds. Check preserved OLE preview images manually. Available local linked images and media are embedded in the copy. Remote, missing or reparse-point targets block rehearsal. The original can still contain active content. A separate worker provides no OS sandbox.

### ③ Review the final animation frame and layout changes

Let the small slideshow window step through click animations. Quick mode advances up to 8 steps, full and single-slide modes up to 40. Open a slide to switch between the initial frame, final frame and red difference boxes. Check key slides yourself because long animations may still be running and small changes can escape detection. Rebuild older fingerprint baselines by packing the deck again on the authoring PC.

![Inspect a slide and repeat its rehearsal](docs/images/en-slide-preview.png)

### ④ Check the audience’s view and sound

The venue tab shows logical displays and Windows output volume. Mirrored screens may appear as one display. The app leaves system volume unchanged. Check the projection and listen through the venue speakers from the audience area.

## Common Stage Failure Scenarios

| Symptom on Venue Screen | Why It Looked Fine on the Author's PC | How PPT Sentinel Catches It Early |
| --- | --- | --- |
| **`□□□` tofu boxes or garbled icons** | Custom icon/symbol fonts mapped to Private Use Area (`U+E000–U+F8FF`) | Scans text runs and `<a:sym>` for unembedded PUA symbols, `U+FFFD`, and broken/incomplete embedded fonts |
| **Reflowed headings & shifted layouts** | Non-default fonts (e.g. PingFang, Source Han) installed locally only | Checks fonts against a built-in Windows 10/11 + Office safe baseline even when installed on the author's PC |
| **Red-X images or black-screen videos** | macOS `HEIC/AVIF`, `PDF`, `TIFF`, `ProRes (.mov)` or legacy `SWF` | Reads raw container magic bytes rather than file extensions |
| **4K / H.265 video stutters or plays audio only** | Venue PC lacks discrete GPU or optional codec packs | Flags high-bit-depth / 4:2:2 / 4:4:4 H.264, `HEVC`, `AV1`, `E-AC-3` and `>35 Mbps` bitrate; verifies playback in PowerPoint |
| **Background audio won't play on click** | Speaker icon dragged off-canvas or hidden without auto-start | Combines geometry and animation timeline to flag unreachable click-triggered media |
| **Faulty/counterfeit USB drops data** | Large video silently corrupted on copy | Flushes writes and re-reads every byte from the target drive to verify SHA-256 |

## Key Capabilities

### 1. Cross-Machine Portability & Mojibake (Garbled Text) Scanner — *Works without Office*
- **Garbled Text & Font Baseline Check**: Scans text runs and `<a:sym>` symbol nodes for Unicode Private Use Area (`U+E000–U+F8FF`) tofu risks, decoding replacement characters (`U+FFFD`), and incomplete embedded font weights. Compares fonts against a built-in **standard Windows 10/11 + Office safe font baseline**—flagging third-party or macOS fonts that aren't embedded **even if they are installed on the author's own PC**.
- **Magic-Byte Image & Codec Inspection**: Reads raw container headers without loading external codecs. Flags cross-platform image traps (`HEIC/AVIF`, `PDF` pictures, `TIFF`, `WebP`, SVG without raster fallback, or HTML error pages masquerading as media), macOS `QuickTime / ProRes (.mov)`, legacy `Flash (.swf)`, `HEVC / AV1 / Dolby Vision / E-AC-3` codec risks, `4K / >35 Mbps` stutter risks, and accurate `MP4 / WAV / CBR & VBR MP3` durations.
- **Stage Control Trap Detection**: Catches off-canvas or hidden-during-show media icons without auto-start triggers, muted or `<20%` low-volume clips, cross-slide background audio, timed auto-advance slides, disabled mouse clicks, and `Zone.Identifier` (Mark of the Web) locks (with one-click lossless unblocking).

### 2. Automated Muted Rehearsal in Real Desktop PowerPoint & Cross-PC Visual Diff
- Launches **Microsoft PowerPoint** in an isolated worker process (`msoAutomationSecurityForceDisable`, read-only copy, `IOleMessageFilter` COM retry) without changing system volume or disturbing existing Office windows.
- **4 Rehearsal Granularities**: *Quick Full-Deck Walk*, *Media-Slides Only* (skips text-only pages for 60+ slide decks), *Full-Duration Playback* (verifies playback to the end of each clip), and *Single-Slide Instant Re-test*.
- **Author PC vs. Venue PC Visual Fingerprint Diff**: Exports a versioned `64×36` RGB, luminance and edge grid fingerprint (`.sentinel-fp.json`) alongside packed decks. Rehearsing on the venue PC automatically compares rendered slide previews against the author's baseline to pinpoint pages with font reflow, garbled glyphs, or missing graphics.

### 3. Batch Folder Triage, Cue Sheet & Read-Back Verified USB Kit
- **All Formats Accepted**: Drag in `.pptx`, `.ppsx`, `.pptm`, `.ppsm`, legacy binary `.ppt` / `.pps` (auto-converted in an isolated macro-disabled PowerPoint or WPS worker without touching the original file), or **an entire submission folder** of dozens of speaker decks.
- **USB Stage Kit with Disk Read-Back SHA-256 Verification**: One-click export of an unlocked presentation copy (plus local relative linked media), an offline printable HTML **Stage Cue Sheet** (with speaker notes, click counts, and media timings), page-ordered emergency media files (`P002_SlideTitle_01_Video.mp4`), slide JPEGs, and a `SHA-256` manifest verified by **flushing and reading every written byte back from the target USB drive** to defeat counterfeit/faulty flash drives.

| Multi-Deck Submission Folder Triage | Real PowerPoint Muted Rehearsal |
|---|---|
| ![Batch Triage](docs/images/en-batch.png) | ![Muted Rehearsal](docs/images/en-stage-played.png) |

| USB Stage Kit Packer | Single-Slide Preview & Instant Re-test |
|---|---|
| ![Export & USB Kit](docs/images/en-export-usb.png) | ![Slide Preview](docs/images/en-slide-preview.png) |

---

## Quick Start

On 64-bit Windows 10 or 11, extract the portable ZIP or download the standalone EXE. Double-click `PPT Sentinel.exe` and drop in a deck or folder.

- **Keyboard shortcuts**: `Ctrl+O` open deck · `Ctrl+R` re-check · `Ctrl+E` export & pack · `F1` guide · `Esc` close or cancel

> **First launch on Windows.** This free, open-source project has no commercial EV code-signing certificate. If Microsoft Defender SmartScreen shows “Windows protected your PC” after a browser download, verify the official release and SHA-256 first. If you trust the file, select **More info → Run anyway**. Alternatively, run `powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\package.ps1` from the source root. The built-in compiler takes about three seconds on a typical development PC. Timing varies. Launch `dist\PPT Sentinel.exe` afterwards.

## Build, CLI & Automated Verification

No Visual Studio or NuGet packages required—compiles in seconds using the inbox `.NET Framework 4.8` `csc.exe` compiler:

```powershell
# Build standalone dist\PPT Sentinel.exe and dist\SHA256SUMS.txt (-Zip for release archive)
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\package.ps1 -Zip

# Headless CLI mode (single file or entire submission directory)
& ".\dist\PPT Sentinel.exe" --cli ".\assets\Sample.pptx" --media-only --report ".\report.html" --pack ".\usb-kit"

# Run static + WPF + portable EXE tests in CI environments without Office/Browser
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\test.ps1 -SkipPowerPoint -SkipBrowser

# Run full end-to-end verification (bilingual regression checks + legacy .ppt + live PowerPoint + Edge A4 PDF print)
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\test.ps1
```

---

## Security & Boundaries

- **100% Offline & Read-Only**: Static inspection stays local. Unlocking removes the download marker only on request. Legacy `.ppt` conversion invokes desktop PowerPoint with macros disabled—only convert and rehearse files from trusted sources.
- **Physical Hardware Still Requires Human Check**: Player millisecond progression proves PowerPoint can decode the stream on the machine, **not** that the HDMI cable, projector aspect/Presenter View routing, or venue audio mixer is live. Always complete the built-in 6-point venue hardware checklist before showtime.

## License

Released under the [MIT License](LICENSE).
