# Markdown → Word 批量转换器 · Rust 试用版

本目录独立于原 Python 工程。版本为 2.0.0-alpha.1，适用于 Windows x64。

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
2. 选择“排版设置”，按需要选择默认文档、通用学位论文、南昌航空大学研究生或继续教育本科预设。学校预设用于正文参考，封面、声明和学院特殊要求仍需单独核对。
3. 选择“转换并复制”，右侧查看 A4 快速预览。在 Word 中粘贴时选择“保留源格式”。需要原生公式、图片和可刷新的交叉引用域时，优先选择“导出 Word”。
4. 选择“双向编辑”，双击段落、标题、单元格或公式进行修改。按 Ctrl + Enter 完成，按 Esc 取消。公式支持边输入边预览。
5. 在排版设置中启用自动编号，双击公式右侧的编号即可调整。若将同章第 2 条改为 (2.5)，该章前三条会依次显示 (2.4)、(2.5)、(2.6)。编号和引用联动，自动编号不会写入左侧 LaTeX。单篇文档的编号调整仅保留在当前会话中。
6. 在“批量转换与设置”中添加 Markdown 文件或文件夹。可选择递归、保留目录、输出目录和覆盖策略。已有同名目标默认跳过。失败后修正输入，再点“重试失败项”。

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
- 快速预览与 Word 打印分页可能有差异。批量输入使用 UTF-8。预览建议使用本地 PNG、JPEG、GIF、BMP 或 WebP 文件。额外 Pandoc 参数限于程序允许的选项，带值的参数使用 `--参数=值`。
- 验收记录见 `tests`。自测不会覆盖当前系统剪贴板。实际粘贴到不同 Office 版本的效果需要在相应环境核对。

## 开发与复测

在本目录用 PowerShell 运行下列命令。普通使用无需执行。

```powershell
.\verify.ps1
.\build.ps1 -Test
.\pack.ps1
```

第一条命令使用发行包副本做桌面测试，结果写入 `tests\verify.json` 和 `tests\validation.docx`，有未通过的项目时返回错误。第二条运行 Rust 单元测试，第三条重新构建单文件版。构建工具采用 x86_64-pc-windows-gnu Rust 与 MinGW，需可用的 Cargo 依赖和 Pandoc。可用 `-Pandoc` 指定 pandoc.exe 的绝对路径。若还需独立检查 DOCX，可运行 `python -B -X utf8 tests\check_docx.py`。

随附的第三方组件声明保留在 vendor 和发行包内。vendor 中的 GitHub 工作流属于第三方组件，与软件启动无关。