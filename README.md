# PPT 字体打包工具

扫描 PowerPoint `.pptx` 中实际使用的字体，与当前电脑可读取的字体文件进行匹配，并生成字体清单与可安装的打包结果。

## 当前支持范围

目前源码与 GUI 面向 Windows 10/11。字体扫描按运行程序的电脑进行，因此在另一台电脑运行时要重新扫描，结果可能不同。当前便携版为 Windows x64，尚未提供 macOS、Linux 或 Windows ARM64 构建。

## 下载和运行

在 GitHub 仓库的 Releases 页面下载 Windows x64 便携 ZIP。将 ZIP 完整解压，双击 `启动字体打包工具.bat` 或 `PPT字体打包工具.exe`。便携版不需要单独安装 Python。运行时需保留 EXE 旁边的 `_internal` 文件夹。

## 从源码运行

需要 Python 3.10 或更高版本。Windows 上建议使用 python.org 的 64 位 Python 安装包，并确保安装 Tkinter。

```powershell
python -m pip install -r requirements.txt
python pptx-font-packager-gui.py
```

命令行扫描示例：

```powershell
python pptx-font-packager.py "示例.pptx" --no-network --json
```

常用选项包括 `--fonts-dir` 添加额外字体目录、`--out` 指定输出目录、`--local-fonts-json` 缓存本机字体索引，以及 `--no-network` 仅匹配本机字体。

## GUI 操作

选择或拖入 `.pptx` 文件，然后点“开始扫描”。扫描结果包括字体名称、出现次数、页码和本机匹配状态。选择打包后，程序在演示文稿同目录生成报告及打包文件。

缺失字体的网页搜索需要联网。GUI 会在点击对应字体的搜索操作后访问字体网站，CLI 默认会为缺失字体执行搜索和下载。如需只扫描本机并完全跳过网站访问，请使用 `--no-network`。搜索请求只发送字体名称，不会上传 PPT 文件。搜索结果不代表字体允许免费使用或再分发。分享任何字体文件前，请自行核对对应许可。

## 便携版构建

在 Windows x64、已安装 Python 3.10+ 的环境中安装源码依赖和 PyInstaller，再从项目根目录执行：

```powershell
python -m pip install -r requirements.txt pyinstaller
pyinstaller --noconfirm --clean --windowed --onedir --name "PPT字体打包工具" --collect-all tkinterdnd2 --collect-submodules fontTools pptx-font-packager-gui.py
```

构建结果位于 `dist/PPT字体打包工具/`。请将整个文件夹连同 `_internal` 一起压缩发布。

## 安全与授权

请只处理你有权访问的 PPT 文件和字体。此工具不绕过字体站登录或付费限制，也不提供字体再分发授权。发布或转发打包结果前，请检查其中字体的许可。

## 许可证与第三方组件

本项目源码采用 MIT License，见 [LICENSE](LICENSE)。便携构建内含 Python 和第三方运行组件，各组件仍受各自许可证约束，见 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)。字体文件的许可证由原字体权利人决定。

## 反馈

欢迎通过 GitHub Issues 提交可复现的问题，并注明 Windows 版本、Python 或便携版版本，以及不含隐私内容的错误信息。
