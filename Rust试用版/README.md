# Markdown → Word 批量转换器 · Rust 试用版

本目录独立于原 Python 工程。版本为 2.0.0-alpha.3，适用于 Windows x64。

## 启动

双击 `dist\MDWord-Rust.exe`。不需要运行任何 YAML、构建脚本或命令。程序会在启动 EXE 所在目录建立 `MDWordRust-Data`。请放在有写入权限的文件夹中，为首次解压和运行预留至少 300 MB 空间。若程序所在目录不可写，启动器将报错，程序不会改用系统临时目录存放这些组件。

| 相对启动 EXE 的路径 | 用途 |
|---|---|
| `MDWordRust-Data\runtime` | 已校验的运行组件、加载器及许可文件 |
| `MDWordRust-Data\pandoc` | 按组件内容复用 Pandoc，更新界面无需再解压同一版本 |
| `MDWordRust-Data\WebView2` | 应用自己的 WebView2 用户数据，包括排版设置与渲染缓存 |
| `MDWordRust-Data\temp` | 临时文档、公式、分页及转换工作目录 |

当前交付目录已预先放入 runtime 和 pandoc。首次正常启动后会生成 WebView2 和 temp。若需要在本机移动程序并保留排版设置，请先关闭程序，再一起移动 EXE 和数据文件夹。发给其他人时只发 EXE，避免附带个人设置或临时文件。清理缓存请先关闭程序。删除 runtime 和 pandoc 后再启动会自动恢复。不要直接删除 WebView2，里面保存了排版设置。

首次运行会尝试从旧版在本机的应用专属 WebView2 数据目录接续排版设置。旧设置不会被删除，接续是否成功取决于旧数据是否可读和完整。旧版的 `%TEMP%\MDWordRust` 和 `%LOCALAPPDATA%\cn.mdword.rusttrial` 目录不会自动清除。Windows、Office 及系统组件自行维护的数据仍遵循它们的设置。

应用包含 Pandoc 3.8.2、程序文件和 WebView2 加载组件。运行需要系统安装的 Microsoft Edge WebView2 Runtime。使用“Word 实际分页”还需要桌面版 Microsoft Word 和允许 Word 自动化的环境。正常使用无需 Python、Rust 或 Node.js。

## 试用步骤

1. 在左侧粘贴 Markdown。输入本地图片相对路径时，在“排版设置”中选择图片目录。
2. 选择“排版设置”，可选“默认文档”或“本科毕业设计（论文）· 2019 手册”。两套预设均可修改并分别保存。依次设置正文与标题、表格、公式与引用、图片与题注、页边距。字号按 Word 中文字号显示，也可选“其他字号”。
3. 选择“转换并复制”，右侧查看 A4 快速预览。在 Word 中选择“保留源格式”（依次按 Alt、H、V、K）。两套预设下，公式里的数字默认使用 Times New Roman 正体，包括求和上下限和指数。核对字体时请单独选中数字。求和符号等仍可使用数学字体。需要嵌入图片和可刷新的交叉引用域时，优先选择“导出 Word”。
4. 选择“双向编辑”，双击段落、标题、单元格或公式进行修改。按 Ctrl + Enter 完成，按 Esc 取消。公式支持边输入边预览。
5. 在排版设置中启用自动编号，双击公式右侧的编号即可调整。若将同章第 2 条改为 (2.5)，该章前三条会依次显示 (2.4)、(2.5)、(2.6)。编号和引用联动，自动编号不会写入左侧 LaTeX。单篇文档的编号调整仅保留在当前会话中。
6. 在“批量转换与设置”中添加 Markdown 文件或文件夹。可选择递归、保留目录、输出目录和覆盖策略。已有同名目标默认跳过。同批同名文件自动另存，保留原文件。失败后修正输入，再点“重试失败项”。

### 双向定位

在“格式预览”中使用左右两栏之间的箭头。

- **→ 定位到预览**。把光标放在左侧原文中，点击右箭头。右侧会滚动到对应文字、公式、图片或表格单元格并短暂高亮。还没有预览或原文已修改时，程序先更新排版，保留剪贴板内容。
- **← 定位到原文**。在右侧单击目标，再点左箭头。也可以直接双击 A4 预览中的内容，左侧会高亮对应行并把光标移到原文。未点选目标时，左箭头按当前预览窗口中部的内容定位。
- **双向编辑**。双击右侧内容时，左侧同步定位，右侧仍可直接编辑。只想跳转时，用单击和左箭头。正在编辑时请先按 Ctrl + Enter 完成或按 Esc 取消，再从左侧发起定位。

定位适用于当前 Markdown 对应的 A4 快速预览和双向编辑。批量输出和 Word 实际分页不提供原文定位。自动生成的编号、空行或复杂标记可能定位到邻近正文。

### Ctrl + 滚轮缩放

鼠标移到要看的区域，按住 Ctrl 向上滚动放大，向下滚动缩小。无需先点击。松开 Ctrl 后照常滚动。点击该区域顶部的百分比或按 Ctrl + 0 可恢复 100%。

- 左侧 Markdown 输入区可调至 70%～200%，行号、高亮和光标同步对齐。
- 右侧 A4 快速预览和双向编辑共用 50%～300% 的缩放比例。A4 的 100% 表示自动适配窗口。放大后可用底部横向滚动条查看页面两侧。Word 实际分页使用内置 PDF 阅读器的缩放控件。

两侧的比例相互独立，在本次运行中保留。缩放只改变屏幕显示，复制和导出仍使用排版设置中的字号。

## 可粘贴的示例

```markdown
# 第2章 速度估计

由式 \eqref{eq:fd} 可计算多普勒频移。实验数据见 \ref{tbl:data}。

$$f_d=\frac{2v_r}{\lambda}\label{eq:fd}$$

$$v_r=\frac{f_d\lambda}{2}$$

| 信噪比 / dB | 检测概率 / % |
| ---: | ---: |
| 0 | 82.43 |
| 5 | 91.68 |

: 检测结果 {#tbl:data}
```

## 实现及限制

- Rust 与 Tauri 负责窗口、文件、转换进程、Windows 剪贴板和 DOCX 后处理。编辑器与预览采用本地 HTML、CSS 和 JavaScript。公式沿用 Pandoc 和 Lua，打印预览通过 PowerShell 调用 Microsoft Word。
- 原版配置与试用版配置分开保存。试用版使用系统 WebView2，未集成旧版的备用预览引擎。界面遵循原版操作流程，各系统字体和缩放比例可能影响实际显示。
- 快速预览与 Word 打印分页可能有差异。批量输入使用 UTF-8。预览建议使用本地 PNG、JPEG、GIF、BMP 或 WebP 文件。附加参数可用 `--参数=值` 或 `--参数 值`，含空格的值用双引号。输出路径、格式和默认设置文件由程序管理。过滤器会执行本地代码，请仅使用自己信任的过滤器。
- 验收记录见 `tests`。自测不会覆盖当前系统剪贴板。实际粘贴到不同 Office 版本的效果需要在相应环境核对。

## 开发与复测

在本目录用 PowerShell 运行下列命令。普通使用无需执行。

```powershell
.\verify.ps1
.\build.ps1 -Test
.\pack.ps1
```

第一条命令使用发行包副本做桌面测试，结果写入 `tests\verify.json` 和 `tests\validation.docx`，有未通过的项目时返回错误。第二条运行 Rust 单元测试，第三条重新构建单文件版。构建工具采用 x86_64-pc-windows-gnu Rust 与 MinGW，需可用的 Cargo 依赖和 Pandoc。可用 `-Pandoc` 指定 pandoc.exe 的绝对路径。若还需独立检查 DOCX，可运行 `python -B -X utf8 tests\check_docx.py`。

### 与 Python 版对照

在原工程目录结构下，开发者可运行以下命令。对照脚本使用上一级 Python 工程的开发环境和同版 Pandoc。样本、剪贴板包和临时文档均放在 `target\accept` 内。可在 `--prepare` 后用 `--radar` 指定本文测试的 77 GHz 雷达论文 Markdown。未找到论文时仍会运行其他样本。

```powershell
python -B -X utf8 tests\sync_assets.py
.\build.ps1
python -B -X utf8 tests\compare.py --prepare
Start-Process -FilePath .\target\accept\mdword-rust.exe -ArgumentList '--verify' -WindowStyle Hidden -Wait
python -B -X utf8 tests\compare.py
```

脚本检查预处理文本、预览主体、富文本剪贴板字节偏移、MathML、Office 数学公式分支、Word 正文、样式、编号、设置和图片。生成的书签名按出现顺序映射，引用必须指向相同目标。桌面功能、实际 Word 分页另查 `target\accept\verify.json`。不同机器上的 Office 粘贴选项和已安装字体也会影响显示。

随附的第三方组件声明保留在 vendor 和发行包内。vendor 中的 GitHub 工作流属于第三方组件，与软件启动无关。
