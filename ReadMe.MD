# Screenshot To Word

从 Excel 逐条执行测试用例，把标注后的截图按验证点整理成 Word 报告，并把进度写回原表。下次打开同一份工作簿，可以接着处理剩余步骤。

[下载安装包](https://github.com/DavisDing/screenshot-to-word/releases) · [获取示例 Excel](docs/examples/旅行回归测试.xlsx) · [快速上手](#快速上手) · [常见问题](#常见问题) · [开发与构建](#开发与构建)

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/screenshots/home-dark.png">
  <img src="docs/screenshots/home-light.png" alt="Screenshot To Word 主窗口，包含选择 Excel、输入输出文件夹、设置和运行日志">
</picture>

本文介绍当前源码。截图来自开发版 Qt 窗口，使用示例数据和演示页面。不同系统和已发布版本的界面、可用安装包可能有差异。

## 下载安装

在 [Releases](https://github.com/DavisDing/screenshot-to-word/releases) 展开目标版本的 **Assets**，按系统选择文件。使用成品包无需另装 Python。若该版本提供 `SHA256SUMS.txt`，可用它核对下载文件。

| 平台 | 文件 | 安装与启动 |
| --- | --- | --- |
| Windows x64 | `DesktopTestTool-windows-setup.exe` | 安装向导允许更改目录，可选当前用户有写权限的 D 盘文件夹。安装后从开始菜单启动 |
| Windows 免安装 | `DesktopTestTool-windows.zip` | 完整解压到可写目录，保留随附文件，运行 `DesktopTestTool.exe` |
| macOS | `DesktopTestTool-macos.zip` | 解压后把 `DesktopTestTool.app` 拖入“应用程序”。首次截图时按系统提示授权屏幕录制 |
| 统信 UOS / 银河麒麟，x86_64 | `DesktopTestTool-linux-amd64.deb` | 适用于满足下方条件的 Debian 系桌面 |
| 统信 UOS / 银河麒麟，ARM64 | `DesktopTestTool-linux-arm64.deb` | 目标包含飞腾、鲲鹏 ARM64，具体系统和机型需实机验证 |

Windows 首次安装默认使用 `%LOCALAPPDATA%\Programs\DesktopTestTool`。安装位置与业务文件夹可以分别选择。更换安装目录前请备份设置和报告，安装器不会自动搬迁这些数据。

<details>
<summary><strong>统信 UOS / 银河麒麟安装、截图授权与卸载</strong></summary>

当前 DEB 包要求 glibc 2.41 或更高版本。部分统信 UOS、银河麒麟版本可能不满足要求，下载前请先在终端检查 CPU 架构和 glibc 版本。

```bash
dpkg --print-architecture
getconf GNU_LIBC_VERSION
```

仅当第一行输出 `amd64` 或 `arm64`，且 glibc 版本符合要求时，下载对应包。可用系统软件安装器打开，也可在下载目录执行以下命令。

```bash
sudo apt install "./DesktopTestTool-linux-$(dpkg --print-architecture).deb"
```

从应用菜单打开“截图测试报告”，或运行 `/opt/screenshot-to-word/DesktopTestTool`。日常使用普通账号即可。内网安装要提前准备[系统依赖](scripts/make_deb.py)和中文字体。两个包均不适用于 RPM 系统或 LoongArch，请勿为安装应用手动替换系统 libc。

X11 默认截取主屏。Wayland 和 Wayland 会话中的 XWayland 通过 `xdg-desktop-portal` 请求截图，需要桌面提供截图后端。截图范围及窗口置顶受桌面限制。取消授权会返回当前项。无法授权时可检查桌面后端或使用 X11 会话。

运行 `sudo apt remove screenshot-to-word` 卸载，用户目录中的数据保留。

</details>

## 快速上手

> **请先使用工作簿副本。** 保存截图会把所选原文件对应行的“测试结果”覆盖为“已执行”。如果还要保留通过、失败等业务结论，请单独建一列“截图状态”，在映射时将“测试结果”手动指向它。

### 1. 选一份 Excel

下载 [旅行回归测试.xlsx](docs/examples/旅行回归测试.xlsx) 的副本，关闭正在编辑它的表格软件，点击主窗口的 **选择 Excel**。示例有一张“目的地”工作表，包含三个步骤。也可以试用仓库里的 [基础版](excel_input/基础版.xlsx) 或 [步骤版](excel_input/步骤版.xlsx)。

在 **确认 Excel 列含义** 中核对列号和样例值。示例的“测试结果”应指向 F 列。每张非空工作表都要确认，包含隐藏表。取消任一张会中止整次加载。

![旅行回归测试的列映射，测试结果对应 F 列](docs/screenshots/mapping.png)

### 2. 执行并截图

切换到被测页面，完成面板提示的操作。点击 **截图并标注**，或在执行面板获得焦点时按 **F8**。截图前应用会隐藏主窗口和面板。试用时可用任意不含敏感信息的页面。

<p align="center">
  <img width="430" src="docs/screenshots/execution.png" alt="悬浮执行面板显示第 1 步收藏目的地、操作描述和预期结果">
</p>

### 3. 标注并预览

用矩形圈出按钮，用序号和箭头标出操作顺序。选中标注可移动、缩放或删除，双击文字和气泡可修改内容。工具下拉菜单中还有直线、椭圆、马赛克和模糊，“更多”里有放大镜、聚光灯、气泡、印章和取色器。

![在截图标注窗口用矩形、序号和箭头标记收藏结果，并遮挡账号](docs/screenshots/editor.png)

按住 `Shift` 拖动可画正方形、正圆、沿 45° 倍数对齐的线段或水平荧光笔线条。裁剪时可以移动选区或拖动四角调整范围。点击缩放百分比恢复原始大小。

点击 **报告预览** 检查本次新增的步骤、文字和截图。**返回标注** 可继续编辑。预览只显示当前项，完整报告的字体和分页以文档阅读器为准。

<p align="center">
  <img width="580" src="docs/screenshots/preview.png" alt="报告预览展示目的地收藏、添加收藏验证点、步骤说明和标注后的截图">
</p>

**涉及隐私时请用实色遮挡完整覆盖，并检查预览。** 实色遮挡会合成到输出图片中。模糊和马赛克仅弱化细节。原图在编辑期间存在临时目录，异常退出可能残留。Linux 系统截图服务也可能另外保存原图。

### 4. 保存并核对结果

点击 **保存到报告**。程序先写 Word，再更新 Excel。两者成功后点击 **下一条**。完成或点击 **结束** 后返回主窗口，点击 **Word 输出** 打开报告目录。

用示例和空输出目录试跑时，第一步保存后可看到 `目的地收藏.docx`，Excel 的 `F2` 变为“已执行”。此时结束再打开同一份副本，还会看到两个待执行步骤。

- **跳过** 直接前进，不产生新的写入。未保存项下次仍会出现。
- **结束** 返回主窗口，已保存的内容保留。
- **重试保存** 适用于当前保存失败。若提示 Word 已保存，请保留面板、解除占用后点击重试，避免重复插图。重新截图或结束后重新执行会开始一次新的保存。

## 准备自己的工作簿

支持 `.xlsx` 和 `.xlsm`。把表头放在前 15 行，优先使用下表列名。每个字段独占一列，列的顺序可以调整。

| 字段 | 必填列 | 示例或常见别名 |
| --- | --- | --- |
| 测试名称 | 是 | 用例名称、案例名、Case Name |
| 验证点 | 是 | 检查点、校验点、Checkpoint |
| 测试结果 | 是 | 状态、执行结果、Result、Status。须允许覆盖 |
| 步骤名称 | 否 | 操作步骤、Step Name |
| 步骤描述 | 否 | 操作说明、Step Description |
| 预期结果 | 否 | 期望结果、Expected Result |

- 只映射三列必填字段即可按基础用例执行。映射任一步骤字段后按步骤处理。测试名称和验证点支持纵向合并，结果列的数据区不能有合并单元格、公式或覆盖该列的公式区域。
- 按工作表标签顺序、表内行号执行。空行及仅有格式的工作表会跳过。请从工作副本移出非用例说明表，隐藏它仍会要求映射。
- 只有 `已执行` 和 `executed` 会被视为完成，忽略首尾空白和英文大小写。`通过`、`Pass`、`failed` 等仍会进入队列。
- 工作簿回写保留原有图片和 VBA 宏，不运行宏。执行期间请避免同时编辑工作簿和报告。

### Word 如何归档

在同一个输出目录中，**工作表名和测试名称**共同决定追加到哪份报告。验证点标题只写一次，后续步骤与图片归入相应标题，插图宽度为 142.24 毫米。文件名中的不支持字符会被替换，重名时可能附加摘要。

工作簿文件名不参与报告区分。两个项目如果使用相同的表名和测试名称，请给它们设置不同的 Word 输出目录。

## 设置与快捷键

点击主窗口右上角 **设置**，macOS 也可按 `⌘,`。在 **通用 → 文件夹** 中分别选择输入和输出目录，再点 **保存**。主窗口的两个文件夹按钮用于打开位置。

- **Excel 输入** 决定文件选择器从哪里打开。状态始终写回实际选择的文件。
- **Word 输出** 决定新建和追加报告的位置。切换目录不会移动原报告。
- **恢复默认目录** 将两项恢复到数据目录下的 `excel_input` 和 `word_output`，保存后生效。外接盘断开时请重新连接或更换目录。
- **执行与标注** 可设置默认工具、每张图的起始编号（1–9999）和面板不透明度（60%–100%）。关闭样式记忆并保存后，工具样式会恢复默认值。

<p align="center">
  <img width="550" src="docs/screenshots/settings.png" alt="通用设置中的 Excel 输入、Word 输出、默认工具、起始编号、面板不透明度和样式记忆">
</p>

| 操作 | 默认快捷键 |
| --- | --- |
| 面板截图 | `F8` |
| 选择、矩形、椭圆、箭头、直线 | `V`、`R`、`O`、`A`、`L` |
| 文字、序号、画笔、荧光笔 | `T`、`N`、`P`、`H` |
| 实色遮挡、裁剪、删除标注 | `M`、`C`、`Delete` |
| 撤销、重做 | `Ctrl+Z`、`Ctrl+Shift+Z` |
| 报告预览、保存到报告 | `Ctrl+P`、`Ctrl+S` |

macOS 用 `⌘` 代替上表中的 `Ctrl`。在 **设置 → 快捷键** 中可改键、清空解绑或恢复本页默认值。输入文字时暂停工具快捷键，按回车确认、Esc 放弃输入。未编辑文字时 Esc 取消标注。

## 常见问题

### 为什么 F8 无效或画面不对？

F8 只在执行面板激活时生效。也可点面板按钮，或更改与系统冲突的按键。Windows、macOS 和 X11 请把被测页面放在主屏。macOS 检查系统隐私权限，Wayland 检查桌面截图授权。

### 无法保存或提示文件已变化怎么办？

确认所选文件和所在目录可写，关闭占用文件的编辑器。新建 Word 还需要输出文件系统支持硬链接，遇到问题可换本地可写目录。若映射、用例或状态已变化，请先核对已有报告，再重新加载工作簿。目录内出现锁文件属正常现象，文件存在不代表正在保存。

### 如何查日志和反馈问题？

主窗口保留本次最近 1000 条记录。点击“运行日志”折叠，右侧展开按钮可放大列表。可搜索、筛选警告或错误、双击查看详情。复制优先使用选中行，未选中时复制当前筛选结果。文件夹图标打开磁盘日志，常规记录在 `output.log`，启动失败时查看 `crash.log`。

提交 [Issue](https://github.com/DavisDing/screenshot-to-word/issues) 时请附应用版本、系统与 CPU、复现步骤及脱敏后的错误信息。请先移除真实账号、路径和业务数据。

<details>
<summary><strong>设置、日志和临时截图存在哪里？</strong></summary>

| 运行方式 | 数据目录，含 settings.json | 日志目录 | 临时截图 |
| --- | --- | --- | --- |
| Windows 成品 | 程序所在目录 | 数据目录下的 `logs` | 数据目录下的 `Temp` |
| macOS 成品 | `~/Documents/Screenshot To Word` | `~/Library/Logs/Screenshot To Word` | `~/Library/Caches/Screenshot To Word/Temp` |
| Linux 成品与源码 | `~/.local/share/screenshot-to-word` | `~/.local/state/screenshot-to-word/logs` | `~/.cache/screenshot-to-word/Temp` |
| Windows / macOS 源码 | 项目根目录 | `logs` | `Temp` |

Linux 分别遵循绝对路径形式的 `XDG_DATA_HOME`、`XDG_STATE_HOME`、`XDG_CACHE_HOME`。运行日志按 2 MiB 轮转，保留 3 份备份。取消标注或离开已保存项时程序尝试清理临时截图。截图服务首次初始化时还会清理其临时目录下超过 7 天的 PNG。

</details>

## 开发与构建

Windows 和 macOS 使用 Python 3.14.11，Linux 使用 Python 3.12。在项目根目录激活对应虚拟环境后运行以下命令。

```bash
python -m pip install -r requirements.txt
python -m pip check
python main.py
```

- [需求与验收](docs/REQUIREMENT.md) · [当前设计](docs/DESIGN.md) · [项目结构、测试及打包命令](docs/AI_CONTEXT.md)
- [GitHub Actions](https://github.com/DavisDing/screenshot-to-word/actions) · [工作流配置](.github/workflows/build.yml) · [历史打包记录](docs/history/packaging.md)
