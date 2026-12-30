# 项目上下文

[使用说明](../ReadMe.MD) · [需求与验收](REQUIREMENT.md) · [当前实现](DESIGN.md) · [历史打包记录](history/packaging.md)

## 项目边界

Screenshot To Word 是一个 PySide6 桌面应用。主流程为选择工作簿、逐表映射、按步骤截图标注、生成 Word 报告、原位回写 Excel。无独立后端或数据库。项目处于开发阶段，按 [AGENTS.md](../AGENTS.md) 使用新数据测试，不为历史数据新增兼容分支。

| 入口 | 职责 |
| --- | --- |
| [main.py](../main.py)、[qt_app/version.py](../qt_app/version.py) | 启动、数据路径、异常钩子及版本显示 |
| [qt_app/ui](../qt_app/ui) | 主窗口、设置、目录与日志、列映射、悬浮面板、画布与预览 |
| [qt_app/services](../qt_app/services) | 工作簿解析及回写、报告追加、截图、Portal、路径、日志 |
| [TestItem](../qt_app/models/test_case.py)、[Excel 字段](../utils/excel_schema.py) | 单行执行项、表头别名和映射规则 |
| [tests](../tests) | 服务冒烟、unittest 回归、Qt 离屏流程及平台测试 |
| [工作流](../.github/workflows/build.yml)、[scripts](../scripts)、[installer](../installer) | 版本、构建、成品检查、安装和发布 |

## 变更时需要保留的行为

- 三端共用界面和业务流程。主窗口保留选择 Excel、输入输出文件夹、设置、可搜索筛选的日志。macOS 保留原生设置菜单和窗口级设置。现有[界面截图](screenshots)供对照，未另行指定像素级冻结范围。
- 结果列是写入目标。改动字段时同时核对手动映射、冲突校验、原工作表和原行号。工作簿与报告分别提交，当前操作重试需要保留图片与操作编号。
- 自动化使用临时副本，避免直接回写仓库样例或用户文件。Qt 离屏测试需处理模态对话框，避免无人值守时挂起。测试结束先释放工作簿和日志句柄，再清理临时目录。
- [示例工作簿](examples/旅行回归测试.xlsx) 和截图放在 docs 下。打包配置会收集整个 assets 目录，文档素材不放入该目录。
- 测试通过、原生成品验证和远程发布分别记录。历史故障记录保留当时环境和结论，当前版本以仓库配置为准。

## 开发环境与验证

使用对应平台的独立虚拟环境，在项目根目录运行。直接依赖见 [requirements.txt](../requirements.txt)，矩阵以工作流为准。

| 构建目标 | Python | PySide6 |
| --- | --- | --- |
| Windows、macOS 发行构建 | 3.14.11 | 6.12.1 |
| Windows、macOS 兼容性构建 | 3.15.3 | 6.12.1 |
| Linux amd64、arm64 | 3.12 | 6.8.0.1 |

```bash
python --version
python -m pip install -r requirements.txt
python -m pip check
python main.py
```

关闭应用后可单独运行检查。无显示器的环境可为测试进程设置 `QT_QPA_PLATFORM=offscreen`，实机截图时使用目标桌面的原生插件。

```bash
python -m compileall -q main.py qt_app scripts tests pyinstaller_hooks utils
python tests/smoke_test_services.py
python -m unittest discover -s tests -p 'test_*.py' -v
git diff --check
```

测试模块与验收条目的对应关系见 [需求文档](REQUIREMENT.md)。服务冒烟会实际生成和读取文档。离屏测试、模拟授权和检查成品内容均不能证明原生权限、输入法或安装向导已验收。

## 本地打包

使用 [DesktopTestTool.spec](../DesktopTestTool.spec) 生成目录式成品。以下命令会更新本地构建目录，请先保留需要的旧产物。

### Windows

```powershell
python -m PyInstaller --noconfirm --clean DesktopTestTool.spec
python scripts/check_bundle.py dist/DesktopTestTool
```

安装器另由 [Inno Setup 脚本](../installer/windows.iss) 从解压后的 Windows ZIP 制作，目录层次与工作流中的 package 保持一致。

### macOS

```bash
python scripts/make_icns.py icon.ico icon.icns
python -m PyInstaller --noconfirm --clean DesktopTestTool.spec
python scripts/check_bundle.py dist/DesktopTestTool.app
```

### Linux

工作流的 linux 任务在 amd64 和 arm64 上使用按摘要固定的 Debian 13（Trixie）镜像 `python:3.12-slim-trixie`。仅在临时容器中执行 [build_linux.sh](../scripts/build_linux.sh)，脚本会安装系统软件包、创建测试账号并安装 DEB，不能直接在日常工作机运行。

目标通过 `DEB_ARCH` 与 `BUILD_VERSION` 传入。构建脚本检查架构和 glibc 2.41，[make_deb.py](../scripts/make_deb.py) 再核对 ELF 架构并声明 `libc6 (>= 2.41)`。

[安装冒烟](../scripts/smoke_linux.py) 用普通账号在 Xvfb 下检查已安装程序的窗口和版本日志，另用截图服务验证 X11 抓图、用隔离的 D-Bus 测试服务验证 Portal 通信。统信 UOS、银河麒麟的真实桌面授权和目标 CPU 需另验。

### 成品内容

[检查脚本](../scripts/check_bundle.py) 读取成品模块索引和资源清单，检查延迟导入的业务模块、Qt 平台插件、SVG、Pillow、shiboken6、lxml、图标和 Word 模板。Linux 另需 QtDBus、Portal、X11 和 Wayland 插件。

保留完整 PySide6 安装依赖，打包时排除未使用的 WebEngine、QML/Quick、3D 和多媒体等组件。[QtGui hook](../pyinstaller_hooks/hook-PySide6.QtGui.py) 排除虚拟键盘插件引入的额外依赖。需要新组件时同时调整 spec 和成品检查，避免直接批量删除动态库。

## CI 与发布

1. [prepare_build.py](../scripts/prepare_build.py) 解析事件。分支推送、PR 和留空 `release_tag` 的手动任务只构建，版本为 `dev-<七位提交号>`。本地无注入时显示“开发版”。环境变量 `APP_VERSION` 优先于构建生成的版本文件。
2. Windows 和 macOS 各跑两套 Python 的测试、构建和检查，仅发行构建上传 ZIP。四组通过后，Windows 安装器任务复用同次 ZIP，核对 Inno Setup 下载哈希、签名和编译器版本，测试默认与含空格的自定义安装目录、文件及快捷方式。
3. Linux 在两种架构的 runner 上独立构建、安装并检查 DEB。普通构建从对应运行的 Artifacts 获取文件，先解开工作流外层归档。
4. 推送 `vX.Y.Z` 形式的合法标签，或在默认分支手动运行 **Build Desktop Apps and Release** 并填写 `release_tag` 才进入发布流程。支持 `-rc.1` 等后缀。发布前先核对目标提交和标签，避免重用已发行版本号。
5. [publish_release.sh](../scripts/publish_release.sh) 检查 Windows EXE、两份 ZIP、两份 DEB 均存在且非空，生成 `SHA256SUMS.txt`。已有标签必须指向构建提交，手动创建新版本也以该提交为目标。发布结果以对应提交的 Actions 日志及 Release 实际文件为准。
