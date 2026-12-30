# GitHub Actions 打包阻塞修复

日期：2026-10-25。基线提交：d290fd23b26424292457d39f761882b153d304f4。

## 目标与边界

恢复 Windows/macOS 的 smoke、完整回归、PyInstaller 构建及 artifact 上传。沿用现有 UI、依赖与打包 spec；本次不更改业务规则、不发布 Release。仓库没有 AGENTS.md、AI_CONTEXT.md 或 REQUIREMENT.md，本设计以用户确认的任务与当前配置为依据。

## 已核实的问题

- Actions #108（40182863307）的 Windows job 121137464451 在 smoke 临时目录清理时触发 WinError 32，output.log 的 RotatingFileHandler 仍持有打开的文件。
- Actions #107（40174218570）的 Windows job 121111339449 在并发保存测试中触发 WinError 5：测试在 ZIP 复制过程中替换打开的源文件，不能在 Windows 上按预期到达并发修改检查。源保存实现本身是在关闭 ZIP 句柄后替换。
- 新增同名跨表 Qt 测试调用最后一项的 finish_current，会打开模态完成提示框，没有模拟该调用，offscreen 测试仍会进入嵌套事件循环。#108 macOS 在查询时停留回归步骤；该原因由代码定位，尚未获取已完成的 macOS job 日志证明。

## 修改入口与职责

1. AppLogger.close 明确终止实例，并保持重复调用安全。关闭后的 log 不重开文件。main 在事件循环退出或启动失败收尾时恢复异常钩子、移除 UI sink、关闭日志。
2. smoke 使用 ExitStack 注册服务与日志释放，退出顺序先释放服务、再日志、最后删除临时目录。Qt 测试也明确关闭 logger 并在清理窗口后释放 UI sink。
3. 并发保存测试把外部替换注入到 ZIP 句柄关闭后的 stat 检查前。仍断言外部文件保留、内存未误标、临时文件被清理且重试成功；不跳过 Windows 测试、不放宽异常断言。
4. Qt 自动化测试模拟信息提示框，意外错误框直接使测试失败。业务提示框及 UI 保持原样。
5. workflow 为回归步骤设置 5 分钟、构建 job 设置 30 分钟上限，失败仍阻止打包与发布，避免无人确认的对话框长期占用 runner。

## 验收与剩余风险

- 本地运行 logger 生命周期及轮转回归、Excel 并发故障注入、Qt 跨表与失败重试流程、全部 unittest、smoke、编译和 diff 检查。
- 原生 Windows 文件锁最终需由修复提交上的 Actions 证明；macOS 本地通过不能替代 Windows runner 结果。
- 两个平台均须通过同一修复提交的测试、成品检查、压缩、上传，才能声称远程打包恢复。
- 不把普通分支构建的 release skipped 当作故障；发布仍只由版本标签或显式手动 release_tag 触发。
- 截图权限、F8、原生标注等 UI 验收不在本次自动化修复范围；本次无视觉布局变更。

长期上下文建议：未来建立 AI_CONTEXT.md 时记录 logger 生命周期、自动化测试不能等待模态对话框、Windows 并发文件操作边界与现有打包入口，勿将本次未执行的远程验收写成已通过事实。

## 本轮本地验证

隔离环境 `/private/tmp/s2w-packaging-20261025` 按 requirements 安装独立依赖后，完整 50 项 unittest 通过（含 4 项 Qt offscreen 流程）；服务 smoke、compileall、git diff --check 通过。PyInstaller 6.22.3 / PySide6 6.12.0 的本地 macOS arm64 构建通过，check_bundle 检查通过（284 个文件入口，108.31 MiB 唯一文件字节）。产物位于 `/private/tmp/s2w-packaging-20261025-artifacts`，未创建项目 dist。原生 Windows Actions、远程上传与真实截图验收仍需单独核实，本地构建通过不代表远程已恢复。

## 2026-12-17 依赖与打包升级

以提交 `934df51` 的 Actions #119 为升级前基线。原清单只给出下限，表中列出两端实际解析的版本。最新版本按本次核对的稳定发行版记录。范围包括直接导入的库、构建工具和工作流引用。沿用现有界面、报告格式、安装位置和发布触发条件。

| 组件 | 升级前 | 最新稳定版 | 本次选择和影响 |
| --- | --- | --- | --- |
| Python | 3.12.10 | 3.15.3 | 以本机已有的 3.14.11 正式打包，3.15.3 另做兼容性构建。检查延迟求值注解、UTF-8 默认编码和二进制扩展。 |
| PySide6 / shiboken6 | 6.12.1 | 6.12.1 | 固定完整 PySide6，由它约束 shiboken6。用离屏操作验证缩放坐标、裁剪后标注、PNG、SVG 和应用图标。 |
| Pillow | 13.0.0 | 13.0.0 | 保留图像解码修复。按内容读取根目录的 PNG 格式 icon.ico，关闭源文件后生成十种 PNG，隔离并自动清理 iconset。 |
| lxml | 6.2.1 | 6.2.1 | 包含 6.2.0 解析器回归修复。ExcelService 直接使用 etree，改为显式依赖，继续禁止实体展开和外部网络请求。 |
| openpyxl | 3.1.5 | 3.1.5 | 保留稀疏工作表的 `_cells` 扫描，通过远端格式尾行、合并区域、宏、图片和并发保存回归约束私有 API。 |
| python-docx | 1.2.0 | 1.2.0 | 保留段落定位及 `_inline.docPr` 图片标记，验证跨次追加、去重和并发写入。 |
| PyInstaller | 6.22.3 | 6.22.3 | 用当前解释器执行 `python -m PyInstaller`，沿用两端共用的 spec 和真实成品检查。 |
| pyinstaller-hooks-contrib | 2026.11 | 2026.11 | 固定收集规则。应用保留 SVG、图像和 Word 模板，继续排除未使用的 WebEngine 等模块。 |
| setuptools | 84.2.1 | 84.2.1 | PyInstaller 间接依赖，保留解析方式，由 pip list 记录实际版本。 |
| pip | 26.3 | 26.3.1 | 修复部分 wheel 安装问题。由 setup-python 指定版本，安装后运行 pip check。 |
| actions/checkout | v4 | v7.0.1 | 使用 Node 24。发布仍检出指定 SHA 和完整标签历史。 |
| actions/setup-python | v5 | v7.1.0 | 使用 Node 24。按矩阵选择标准 CPython 和 pip。 |
| actions/upload-artifact | v4 | v7.0.2 | 使用 Node 24。保留默认归档和各平台产物名称，避免两个解释器重复上传。 |
| actions/download-artifact | v4 | v8.0.2 | 使用 Node 24。默认解开外层归档，摘要不一致时失败，内层 ZIP 交给安装器及发布任务。 |
| Inno Setup | 6.7.1 | 7.1.1 | Windows runner 使用指定的 x64 编译器，显式生成 x64 安装器。保留当前用户安装、文件哈希比对和开始菜单快捷方式检查。 |

版本依据为 Python 官方发布记录、PyPI 元数据、各 Action 发行标签的 action.yml 和微软 winget 的 JRSoftware.InnoSetup.7 x64 清单。requirements.txt 固定直接依赖和打包 hooks，间接依赖仍由 pip 解析。升级 Inno Setup 时同步核对版本、下载地址和 SHA-256。

**验收条件**

- Windows 和 macOS 各自用两套 Python 执行依赖检查、冒烟、回归、打包和 scripts/check_bundle.py。四组全部通过后，安装器任务复用 3.14.11 的 Windows ZIP。任一兼容性构建失败都会阻止安装器和发布。
- 在执行下载的 Inno Setup 前校验哈希和 Authenticode 签名，编译前通过 ISCC --version 核对版本。校验失败立即停止。只让发布任务使用两个 ZIP 和一个安装器。
- 本机离屏测试只涵盖自动化流程。仍需在同一提交上验证完整依赖、两端原生产物、Windows 静默安装与文件一致性。截图权限、真实 F8 和原生输入法需单独验收。
本地验证记录（2026-12-17）：Python 3.14.11 编译、服务冒烟、62 项测试和工作流 YAML 静态检查通过。离线环境使用 PySide6 6.12.1 的绘图相关模块、openpyxl 3.1.5、python-docx 1.2.0、Pillow 12.3.0、lxml 6.1.3 和 pip 26.3。缺少 PySide6 的 PDF 与 WebEngine 包，pip check 未通过。十张 PNG 尺寸符合要求，iconutil 报 Invalid Iconset。目标版本组合、真实打包、远程 Actions 和原生交互尚未验证。

建议后续在 AI_CONTEXT.md 记录正式打包解释器、兼容性矩阵、依赖清单和成品检查入口。
