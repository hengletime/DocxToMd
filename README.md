# DocxToMd — Word → Markdown 无损转换器

> 精准还原 Word 排版 · 支持 .doc / .docx · 智能双模式表格 · 自动提取图片 · 一键打包独立 exe

**版本**：v1.3.1 | **运行环境**：Windows / Python 3.9+

---

## 功能特性

| 功能 | 说明 |
| --- | --- |
| **格式支持** | `.docx`（原生）+ `.doc`（通过 COM 自动转 .docx） |
| 标题层级 | H1~H6 精准识别，# 标记完整还原 |
| 富文本格式 | **加粗** / *斜体* / <u>下划线</u> / ~~删除线~~ 逐字还原 |
| 有序/无序列表 | 支持多级嵌套，自动识别 bullet / decimal 类型 |
| 引用块 | Quote / Block Text 样式 → `> 引用` |
| 分割线 | 横线段落 → `---` |
| 表格（双模式） | 简单表格 → GFM Markdown；复杂合并（跨≥4列）→ 完整 HTML 页面 |
| 图片 | 自动提取到 `img/` 目录，md 内生成相对路径链接，位置与原文一致 |
| 超链接 | `[文字](URL)` 格式完整保留 |
| 代码段 | 等宽字体段落 → `` `内联代码` `` |
| 缩进 | 多级缩进自动转换为 `>` 引用层次 |
| 软换行 | Word 段落独立分行 → `<br>` 强制换行（全渲染器兼容） |
| 页面分隔 | 分页符 → `---` |

### 表格双模式策略说明

由于 GFM（GitHub Flavored Markdown）标准表格**不支持** `colspan` / `rowspan`，程序采用智能分流：

| 场景 | 输出格式 | 判定条件 |
| --- | --- | --- |
| 普通表格 / 轻度合并 | `.md`（GFM 表格） | 最大 gridSpan < 4 |
| 复杂合并单元格 | `.html`（完整 HTML 文件） | 最大 gridSpan ≥ 4 |

复杂表格输出为独立 `.html` 文件，内含完整的 `<table>` 结构与 CSS 样式，可直接在浏览器中查看。

---

## 快速开始

### 1. 安装 Python

下载并安装 Python 3.9+（推荐 3.11）：https://www.python.org/downloads/

安装时 **务必勾选 "Add Python to PATH"**

### 2. 安装依赖

打开命令提示符（Win+R → `cmd`），执行：

```bash
pip install -r requirements.txt
```

各依赖用途详见文末 [依赖清单](#依赖清单)。

### 3. 运行程序

```bash
python docx2md.py
```

---

## 使用说明

### GUI 界面操作

1. **添加文件**：点击 "➕ 添加文件" 选择单个或多个 `.doc` / `.docx` 文件
2. **添加文件夹**：点击 "📁 添加文件夹" 批量导入文件夹内所有文档
3. **拖拽导入**（需 tkinterdnd2）：直接将文件拖拽到中间区域
4. **设置输出目录**：默认与源文件同目录；点击 "浏览" 指定自定义目录
5. **一键转换**：点击 "⚡ 一键转换" 开始转换，进度条实时显示
6. **完成提示**：转换完成后弹窗告知成功数量和输出位置

### 输出文件结构

```
your-folder/
├── document.docx          ← 原始文件
├── document.md            ← 转换输出的 Markdown
├── document.html          ← [仅复杂表格] 合并单元格较多的表格输出为 HTML
└── img/
    ├── image1.png         ← 自动提取的图片
    ├── image2.jpg
    └── ...
```

> **注意**：仅当文档包含复杂合并单元格（最大跨列数 ≥ 4）时才会生成 `.html` 文件；普通文档只输出 `.md`。

---

## 打包为独立 exe（无需安装 Python）

### 安装打包工具

```bash
pip install pyinstaller
```

### 方法一：使用 spec 文件（推荐）

spec 文件已配置体积优化（模块排除 + 符号剥离 + 字节码优化），直接执行：

```bash
pyinstaller docx2md.spec
```

### 方法二：UPX 深度压缩（更小）

如需进一步减小 exe 体积（可再减 ~10-20%），可启用 UPX 压缩：

#### 步骤 1：下载 UPX

从 GitHub 下载 UPX 并解压：
- 下载地址：https://github.com/upx/upx/releases
- 选择 `upx-x.x.x-win64.zip`
- 解压后将 `upx.exe` 放入系统 PATH，或记住其路径

#### 步骤 2：使用 UPX 打包

```bash
# 方式 A：指定 upx 目录打包（推荐）
pyinstaller docx2md.spec --upx-dir=C:\path\to\upx

# 方式 B：先正常打包，再手动压缩
pyinstaller docx2md.spec
upx --best --lzma --force dist\DocxToMarkdown.exe
```

> **注**：`--force` 参数用于绕过 Windows Guard CF 保护限制。Python 3.12+ 编译的 exe 默认开启此保护。

### 体积对比

| 打包方式 | exe 大小 | 说明 |
| --- | --- | --- |
| 默认打包（PyInstaller 原始） | ~35 MB | 无任何优化 |
| **优化 spec（当前默认）** | **~20 MB** | 排除无用模块 + optimize=2 + strip + UPX |
| UPX 深度压缩 | ~18-20 MB | 需单独安装 UPX 工具 |

### 方法三：单命令打包（不使用 spec）

```bash
pyinstaller --onefile --windowed --icon=DocxToMd.ico --name=DocxToMarkdown docx2md.py
```

参数说明：
- `--onefile`：打包成单个 exe 文件
- `--windowed`：不显示黑色命令行窗口
- `--icon=DocxToMd.ico`：使用项目自带图标
- `--name=DocxToMarkdown`：输出文件名

### 打包完成

打包成功后，exe 文件在 `dist/DocxToMarkdown.exe`，可直接复制到任意 Windows 电脑运行。

> **注意**：打包后首次启动约需 3~5 秒解压，属正常现象。`.doc` 格式支持需要目标机器安装了 Microsoft Word、WPS Office 或 LibreOffice。

---

## 常见问题

**Q：转换后图片显示不出来？**
A：确认 `img/` 目录与 `.md` 文件在同一目录，不要单独移动 md 文件。

**Q：为什么有些文档转换后生成了 `.html` 文件而不是 `.md`？**
A：当文档中的表格存在复杂的合并单元格（跨列数 ≥ 4）时，由于 Markdown 表格标准不支持 colspan/rowspan，程序会自动将整个文档以完整 HTML 格式输出，保留所有表格结构。这是正常行为，HTML 文件可直接用浏览器打开查看。

**Q：表格内容错乱？**
A：对于轻度合并的表格（跨列 < 4），程序已做最大程度的合并展开。深度嵌套合并的内容在 GFM 规范下无法完美表达，建议改用 HTML 输出模式。

**Q：`.doc` 文件转换失败？**
A：`.doc` 转换依赖 COM 接口，需要系统安装以下任一软件：
- Microsoft Word（2010+）
- WPS Office（2019+）
- LibreOffice（作为备选方案）
>
> 如果均未安装，可先用 Word/WPS 手动将 `.doc` 另存为 `.docx` 再进行转换。

**Q：中文乱码？**
A：程序强制使用 UTF-8 编码输出，Typora/VS Code 默认支持。若用记事本打开乱码，切换编码为 UTF-8 即可。

**Q：打包后 exe 报毒/被拦截？**
A：为 PyInstaller 打包的通病，在杀毒软件中添加信任即可，源码完全透明。

**Q：拖拽功能不可用？**
A：安装 `pip install tkinterdnd2` 后重新运行即可启用。

**Q：部分文字出现多余的 `*` 或粗体不完整？**
A：这是由 Word/WPS 中 run 边界截断导致的半粗体问题（如 `**前半段**后半段`）。程序内置 `_clean_markers()` 多轮清洗逻辑已处理绝大多数场景，如有遗漏欢迎提 Issue。

**Q：转换后文字全部挤在一起没有换行？**
A：程序使用 `<br>` HTML 标签确保跨渲染器兼容的换行效果。如果仍出现问题，请确认使用的 Markdown 渲染器是否支持基本 HTML 标签。已知兼容：Typora、VS Code、MarkBin、Obsidian、浏览器预览。

**Q：如何让 exe 更小？**
A：项目已内置 PyInstaller 优化配置（排除无用模块、字节码优化、符号剥离）。如需进一步压缩，请参考上方「UPX 深度压缩」章节。

---

## 技术架构

```
docx2md.py （v1.3.1 | ~1900 行）
├── DocxToMarkdown（核心转换引擎）
│   ├── __init__()              初始化 + .doc 检测 + 复杂表标记
│   ├── _convert_doc_to_docx()  .doc → .docx (COM/LibreOffice)
│   ├── _extract_images()       图片提取至 img/ 目录
│   ├── _process_body()         文档主体递归遍历
│   ├── _process_paragraph()    段落 → Markdown（含 <br> 强制换行）
│   │   └── _detect_list()      列表类型与层级识别
│   ├── _process_runs()         run 遍历 + 同格式合并
│   │   └── _apply_inline_format()  加粗/斜体/下划线/删除线包装
│   ├── _clean_markers()        多轮标记清洗（断桥修复/奇数清理）
│   ├── _process_table()        表格 → GFM / HTML 双模式分发
│   │   ├── _table_has_complex_merge()  复杂合并判定（gridSpan ≥ 4）
│   │   ├── _table_to_gfm()            GFM 标准表格生成
│   │   ├── _table_to_html()           HTML 表格生成
│   │   └── _wrap_html_document()      完整 HTML 文档包裹
│   └── _write_output()        UTF-8 写入文件
└── App（tkinter GUI + i18n 中英双语）
    ├── I18N 国际化字典（~50 键 × zh/en）
    ├── 拖拽区（支持 tkinterdnd2 / Win32 原生）
    ├── 文件列表框（右键删除/清空）
    ├── 文件添加 / 清空控制
    ├── 输出目录选择
    ├── 进度条 + 状态栏
    ├── 语言切换按钮（EN / 中）
    └── 子线程转换（非阻塞 UI）
```

---

## 依赖清单

### 运行时必需

| 包 | 版本要求 | 用途 |
| --- | --- | --- |
| python-docx | ≥ 0.8.11 | 解析 docx 文档结构 |
| lxml | ≥ 4.9.0 | XML 处理引擎（OOXML 解析） |

### 运行时可选（增强功能）

| 包 | 版本要求 | 用途 |
| --- | --- | --- |
| Pillow | ≥ 9.0.0 | 图片格式兼容性增强 |
| tkinterdnd2 | ≥ 0.3.0 | GUI 拖拽文件到窗口 |
| comtypes | — | .doc COM 转换（备选，pywin32 亦可） |
| pywin32 | — | .doc COM 转换（备选，comtypes 亦可） |

> **注**：`comtypes` / `pywin32` 二选一即可，用于 `.doc` 格式的 COM 接口调用。未安装时 `.doc` 功能自动降级并提示用户。

### 构建时（打包 exe 时需要）

| 包 | 版本要求 | 用途 |
| --- | --- | --- |
| PyInstaller | ≥ 6.0 | 打包为单文件 exe |
| UPX | ≥ 4.0（可选） | 进一步压缩 exe 体积 |

---

## 项目文件说明

| 文件/目录 | 说明 |
| --- | --- |
| `docx2md.py` | 主程序（核心引擎 + GUI + i18n，~1900 行） |
| `docx2md.spec` | PyInstaller 打包配置（含体积优化、图标设置、UPX 支持） |
| `requirements.txt` | Python 依赖声明 |
| `README.md` | 本文件 |
| `DocxToMd.ico` | 应用程序图标 |
| `test/` | 测试用例文档 |
| `Old/` | 旧版本存档 |
| `dist/` | 打包后的 exe 输出目录 |

---

## License

MIT License — 自由使用、修改、分发
