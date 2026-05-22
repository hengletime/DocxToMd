# DocxToMd 项目长期记忆

## 项目概况
- **路径**：`D:\Software\DocxToMd\`
- **主程序**：`docx2md.py`（约 2080+ 行 Python/tkinter 桌面应用）
- **功能**：Word (.docx/.doc) → Markdown/HTML 转换工具，支持拖拽、批量、双语界面
- **打包产物**：`dist\DocxToMarkdown.exe`

## 用户偏好
- 输出质量要求高，偏好专业详尽的逐步执行方式
- 文件交付后需通过 deliver_attachments 工具回传到微信小程序
- 转换后的 Markdown 要求干净无残留标记（**、<br> 等）
- 图片提取到 img/ 文件夹（非 base64 内嵌）

## 关键技术决策（2026-05-22 确认）
1. **图片处理**：zipfile 提取至 `img/` 目录（已从 base64 回退）
2. **表格策略**：max_span >= 4 → HTML table；否则 GFM `|` table
3. **复杂合并表格**：自动输出 .html 文件而非嵌入 .md
4. **硬换行**：使用 `<br>` 标签（非双空格），跨渲染器兼容性最佳
5. **残留标记清理**：多轮迭代 _clean_markers() + 长度阈值智能解包(>50字符去外层)
6. **窗口图标**：三重保障方案（wm_iconbitmap → PIL PhotoImage → WM_SETICON + GetParent）
7. **拖拽**：优先 tkinterdnd2 → Windows 原生 OLE → 点击降级
8. **.doc 支持**：Word COM / WPS COM / LibreOffice CLI 三引擎备选

## 已知限制
- GFM Markdown 不支持 colspan/rowspan → 大跨度合并表格走 HTML 输出
- tkinterdnd2 需要 Tcl 层 tkdnd 包可用 → 不可用时自动降级 Windows 原生拖放
- PyInstaller 打包体积约 33-46MB（取决于排除策略）
