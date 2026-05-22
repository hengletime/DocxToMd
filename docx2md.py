#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
DOCX / DOC 无损转 Markdown 转换器
作者：AI 工程师
版本：1.3.0
功能：精准还原 docx/doc 所有排版，支持批量转换，GUI 界面
"""

import os
import re
import sys
import shutil
import zipfile
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
from typing import Optional
import threading

# ─────────────────────────────────────────────
# 依赖检测与友好提示
# ─────────────────────────────────────────────
# 检测是否运行在 PyInstaller 打包后的环境中
# 打包后所有依赖已嵌入 exe，无需再检测
_IS_FROZEN = getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS')

MISSING_DEPS = []

if not _IS_FROZEN:
    # 仅在开发环境（未打包）中检测依赖
    try:
        from docx import Document
        from docx.oxml.ns import qn
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        import lxml.etree as etree
    except ImportError:
        MISSING_DEPS.append("python-docx")

    try:
        from PIL import Image
    except ImportError:
        pass  # Pillow 可选，不影响主功能
else:
    # 打包环境：直接导入（已嵌入）
    from docx import Document
    from docx.oxml.ns import qn
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt
    import lxml.etree as etree
    try:
        from PIL import Image
    except ImportError:
        pass


# ─────────────────────────────────────────────
# 核心转换引擎
# ─────────────────────────────────────────────

class DocxToMarkdown:
    """DOCX / DOC → Markdown 核心转换引擎

    对于 .doc 文件，会先通过 Word COM 接口转为临时 .docx，再执行转换。
    """

    # 支持的文件扩展名
    SUPPORTED_EXTENSIONS = {".docx", ".doc"}

    HEADING_MAP = {
        "Heading 1": 1, "Heading 2": 2, "Heading 3": 3,
        "Heading 4": 4, "Heading 5": 5, "Heading 6": 6,
        "标题 1": 1, "标题 2": 2, "标题 3": 3,
        "标题 4": 4, "标题 5": 5, "标题 6": 6,
        "heading 1": 1, "heading 2": 2, "heading 3": 3,
        "heading 4": 4, "heading 5": 5, "heading 6": 6,
    }

    def __init__(self, docx_path: str, output_dir: Optional[str] = None):
        self.original_path = Path(docx_path)
        self.output_dir = Path(output_dir) if output_dir else self.original_path.parent
        self.img_dir_name = "img"
        self.img_counter = 0
        self.img_map: dict = {}       # rid -> 保存路径
        self._temp_docx: Optional[Path] = None  # .doc 转换后的临时文件

        # ── .doc 文件预转换为 .docx ──
        if self.original_path.suffix.lower() == ".doc":
            self.docx_path = self._convert_doc_to_docx(str(self.original_path))
            self._temp_docx = Path(self.docx_path)
        else:
            self.docx_path = self.original_path

        self.doc = Document(str(self.docx_path))
        self.md_lines: list[str] = []
        self._has_complex_table = False  # 是否包含需要 HTML 输出的复杂合并表格

    # ── 入口 ─────────────────────────────────
    def convert(self) -> str:
        """执行转换，返回输出 md 文件路径"""
        try:
            self._extract_images()
            self._process_body()
            return self._write_output()
        finally:
            # 清理 .doc 转换产生的临时文件
            self._cleanup_temp()

    # ── 图片提取 ──────────────────────────────
    def _extract_images(self):
        """从 docx zip 包中提取所有嵌入图片到 img/ 目录"""
        img_save_dir = self.output_dir / self.img_dir_name
        with zipfile.ZipFile(str(self.docx_path), "r") as zf:
            media_files = [f for f in zf.namelist() if f.startswith("word/media/") and f != "word/media/"]
            if not media_files:
                return
            img_save_dir.mkdir(parents=True, exist_ok=True)
            for media_path in media_files:
                filename = Path(media_path).name
                target = img_save_dir / filename
                with zf.open(media_path) as src, open(str(target), "wb") as dst:
                    dst.write(src.read())

        # 建立 rId -> 文件名映射
        rels = self.doc.part.rels
        for rid, rel in rels.items():
            if "image" in rel.reltype:
                try:
                    img_filename = Path(rel.target_ref).name
                    self.img_map[rid] = img_filename
                except Exception:
                    pass

    # ── 主体处理 ──────────────────────────────
    def _process_body(self):
        """按文档流顺序处理段落与表格"""
        body = self.doc.element.body
        prev_was_blank = False

        for child in body:
            tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag

            if tag == "p":
                para_obj = self._find_paragraph(child)
                if para_obj is not None:
                    line = self._process_paragraph(para_obj)
                    if line is None:
                        # 保留空行（最多连续一个）
                        if not prev_was_blank:
                            self.md_lines.append("")
                        prev_was_blank = True
                    else:
                        self.md_lines.append(line)
                        prev_was_blank = False

            elif tag == "tbl":
                tbl_obj = self._find_table(child)
                if tbl_obj is not None:
                    tbl_md = self._process_table(tbl_obj)
                    if tbl_md:
                        self.md_lines.append("")
                        self.md_lines.extend(tbl_md)
                        self.md_lines.append("")
                    prev_was_blank = False

    def _find_paragraph(self, element):
        """从 XML 元素找到对应 Paragraph 对象"""
        for para in self.doc.paragraphs:
            if para._element is element:
                return para
        return None

    def _find_table(self, element):
        """从 XML 元素找到对应 Table 对象"""
        for tbl in self.doc.tables:
            if tbl._element is element:
                return tbl
        return None

    # ── 段落处理 ──────────────────────────────
    def _process_paragraph(self, para) -> Optional[str]:
        """将单个段落转换为 markdown 字符串"""
        style_name = para.style.name if para.style else ""

        # ── 标题检测（四层策略）────────────────────────
        heading_level = None

        # 策略1: 通过样式名匹配（标准 Word 内置样式）
        heading_level = self.HEADING_MAP.get(style_name)

        # 策略2: 通过 XML outlineLvl 属性
        if heading_level is None:
            try:
                pPr = para._element.find(qn("w:pPr"))
                if pPr is not None:
                    ol = pPr.find(qn("w:outlineLvl"))
                    if ol is not None:
                        val = int(ol.get(qn("w:val"), 9))
                        if val < 6:
                            heading_level = val + 1
            except Exception:
                pass

        # 策略3: **核心修复** — 通过字体大小 + 加粗启发式检测
        #   大量中文文档不使用标准标题样式，而是直接设置大字号+加粗
        if heading_level is None:
            heading_level = self._detect_heading_by_font(para)

        # 获取段落内联内容（含图片）
        inline_content = self._process_runs(para)

        # 空段落
        if not inline_content.strip():
            return None

        # 标题：纯 Markdown # 前缀格式
        # 标题内去除所有行内格式标记（* ~ <u>），标题本身已够醒目
        if heading_level:
            clean = inline_content.strip()
            clean = self._strip_inline_formatting(clean)
            # 将内部换行替换为空格，防止标题跨多行
            clean = re.sub(r'\s+', ' ', clean).strip()
            return f"{'#' * heading_level} {clean}"

        # 引用块
        if "Quote" in style_name or "Block Text" in style_name:
            return f"> {inline_content.strip()}"

        # 分割线：仅包含连字符/下划线/星号
        stripped = inline_content.strip()
        if re.fullmatch(r"[-_*]{3,}", stripped):
            return "---"

        # 列表检测
        list_md = self._detect_list(para, inline_content)
        if list_md is not None:
            return list_md

        # 代码块（Courier New 字体或 Code 样式）
        if "Code" in style_name or self._is_code_para(para):
            return f"`{inline_content}`"

        # 缩进 → 引用
        indent = self._get_indent_level(para)
        if indent > 0:
            prefix = "> " * indent
            return f"{prefix}{inline_content.strip()}"

        # 普通正文段落：按条件追加 <br> 确保强制换行
        # 防止连续短段落（如简历条目、信息行）被渲染器合并为一整段
        # 使用 <br> 而非尾部双空格，因为部分渲染器（Windows预览/某些阅读器）不支持空格硬换行
        text = inline_content.strip()
        # 将 Word 中的 Tab 对齐转换为 Markdown 可读格式（保留视觉分隔感）
        if '\t' in text:
            # 连续 Tab（用于两列对齐）→ 转换为 "  |  " 分隔符
            text = re.sub(r'\t{2,}', '  |  ', text)
            text = re.sub(r'\t', '  |  ', text)
        # 不对以特殊标记开头的行加 <br>（标题/引用/列表/代码/粗体/表格/分割线 已自带分行语义）
        _no_br_prefixes = ('#', '>', '- ', '* ', '`', '---', '|', '**')
        # 额外排除：含中文标点结尾的短信息行（如"姓名：xxx"、电话行等）、纯字母数字短标签
        _should_skip_br = (
            not text or
            text.startswith(_no_br_prefixes) or
            (len(text) <= 80 and '<br>' in text) or  # 已包含换行符的行不再追加
            (len(text) <= 40 and ('：' in text or ':' in text))  # 短键值对行不加br
        )
        if not _should_skip_br:
            return text + "<br>"
        # 对 ** 开头的行，去掉尾部空格和残留的空粗体标记 **text    ** → **text**
        if text and text.startswith('**'):
            text = re.sub(r'\s+\*\*$', '**', text)
            text = re.sub(r'^(\*\*[^*]+)\s+\*\*$', r'\1**', text)
        return text

    def _process_runs(self, para) -> str:
        """处理段落内所有 run，还原加粗/斜体/下划线/图片。
        
        核心策略：先收集所有 (text, fmt_tuple) 片段，再合并相邻格式相同的片段，
        最后统一包裹标记，彻底消除 **词1****词2** 这类重复符号。
        """
        # 每个元素收集为 (text_or_special, fmt) 的列表
        # fmt = (bold, italic, underline, strike)  —— None 表示非文本片段（图片/链接）
        segments: list[tuple[str, tuple | None]] = []

        for elem in para._element:
            tag = elem.tag.split("}")[-1] if "}" in elem.tag else elem.tag

            if tag == "r":
                img_md = self._extract_run_image(elem)
                if img_md:
                    # 图片不参与格式合并，作为独立片段
                    segments.append((img_md, None))

                run_text = self._extract_run_text(elem)
                if run_text:
                    fmt = self._get_run_format(elem)
                    segments.append((run_text, fmt))

            elif tag == "hyperlink":
                href = ""
                for k, v in elem.attrib.items():
                    if "id" in k.lower():
                        try:
                            href = self.doc.part.rels[v].target_ref
                        except Exception:
                            pass
                link_text = "".join(
                    c.text or "" for c in elem.iter() if c.tag.split("}")[-1] == "t"
                )
                if href and link_text:
                    segments.append((f"[{link_text}]({href})", None))
                elif link_text:
                    segments.append((link_text, None))

        # ── 合并相邻格式相同的纯文本片段 ────────────────────────────────
        merged: list[tuple[str, tuple | None]] = []
        for text, fmt in segments:
            if fmt is None:
                # 特殊片段（图片/链接）不合并
                merged.append((text, None))
            elif merged and merged[-1][1] == fmt:
                # 与上一段格式相同 → 合并文本
                merged[-1] = (merged[-1][0] + text, fmt)
            else:
                merged.append((text, fmt))

        # ── 逐段应用格式标记 ─────────────────────────────────────────────
        result = ""
        for text, fmt in merged:
            if fmt is None:
                result += text
            else:
                bold, italic, underline, strike = fmt
                result += self._apply_inline_format(text, bold, italic, underline, strike)

        return result

    def _extract_run_text(self, run_elem) -> str:
        """提取 run 中的纯文本"""
        texts = []
        for child in run_elem:
            tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
            if tag == "t":
                texts.append(child.text or "")
            elif tag == "tab":
                texts.append("\t")
            elif tag == "br":
                br_type = child.get(qn("w:type"), "")
                if br_type == "page":
                    texts.append("\n\n---\n\n")
                else:
                    texts.append("  \n")  # 软换行
        return "".join(texts)

    def _get_run_format(self, run_elem):
        """获取 run 格式：返回 (bold, italic, underline, strike)"""
        rpr = run_elem.find(qn("w:rPr"))
        if rpr is None:
            return False, False, False, False

        def has(tag_name):
            el = rpr.find(qn(f"w:{tag_name}"))
            if el is None:
                return False
            val = el.get(qn("w:val"), "1")
            return val not in ("0", "false", "False")

        bold = has("b") or has("bCs")
        italic = has("i") or has("iCs")
        underline = rpr.find(qn("w:u")) is not None and rpr.find(qn("w:u")).get(qn("w:val"), "") not in ("none", "0")
        strike = has("strike") or has("dstrike")
        return bold, italic, underline, strike

    def _apply_inline_format(self, text: str, bold: bool, italic: bool, underline: bool, strike: bool) -> str:
        """应用内联格式标记。
        
        规则：
        1. 纯空白文本不包裹任何标记（避免 ** ** 出现）
        2. 首尾空格剥离到标记外部，防止 Markdown 渲染器忽略格式
        3. 格式优先级：下划线 > 删除线 > 粗斜体 > 粗体 > 斜体
        """
        if not bold and not italic and not underline and not strike:
            return text
        inner = text.strip()
        if not inner:
            # 全是空白，直接返回原文
            return text
        # 首尾空格保留在标记外
        leading = text[: len(text) - len(text.lstrip())]
        trailing = text[len(text.rstrip()):]

        t = inner
        if underline:
            t = f"<u>{t}</u>"
        if strike:
            t = f"~~{t}~~"
        if bold and italic:
            t = f"***{t}***"
        elif bold:
            t = f"**{t}**"
        elif italic:
            t = f"*{t}*"
        return leading + t + trailing

    def _extract_run_image(self, run_elem) -> str:
        """从 run 中提取图片，返回 markdown 图片链接"""
        for child in run_elem.iter():
            tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
            if tag == "blip":
                rid = child.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
                if rid and rid in self.img_map:
                    filename = self.img_map[rid]
                    rel_path = f"{self.img_dir_name}/{filename}"
                    return f"![图片]({rel_path})"
        return ""

    # ── 列表检测 ──────────────────────────────
    def _detect_list(self, para, inline_content: str) -> Optional[str]:
        """检测有序/无序列表，返回 markdown 格式"""
        style_name = para.style.name if para.style else ""

        # 通过样式名判断
        is_unordered = "List Bullet" in style_name or "列表段落" in style_name
        is_ordered = "List Number" in style_name

        # 通过 numPr 判断
        pPr = para._element.find(qn("w:pPr"))
        if pPr is not None:
            numPr = pPr.find(qn("w:numPr"))
            if numPr is not None:
                ilvl_el = numPr.find(qn("w:ilvl"))
                numId_el = numPr.find(qn("w:numId"))
                ilvl = int(ilvl_el.get(qn("w:val"), 0)) if ilvl_el is not None else 0
                numId = int(numId_el.get(qn("w:val"), 0)) if numId_el is not None else 0

                if numId > 0:
                    indent = "  " * ilvl
                    # 判断有序/无序：从 numbering.xml 读取
                    try:
                        num_type = self._get_num_type(numId, ilvl)
                        if num_type in ("bullet", "none"):
                            return f"{indent}- {inline_content.strip()}"
                        else:
                            return f"{indent}1. {inline_content.strip()}"
                    except Exception:
                        return f"{indent}- {inline_content.strip()}"

        if is_unordered:
            return f"- {inline_content.strip()}"
        if is_ordered:
            return f"1. {inline_content.strip()}"

        return None

    def _get_num_type(self, numId: int, ilvl: int) -> str:
        """从 numbering.xml 获取编号类型"""
        try:
            numbering_part = self.doc.part.numbering_part
            if numbering_part is None:
                return "bullet"
            root = numbering_part._element

            # 找 abstractNumId
            abstract_num_id = None
            for num in root.findall(qn("w:num")):
                if num.get(qn("w:numId")) == str(numId):
                    an = num.find(qn("w:abstractNumId"))
                    if an is not None:
                        abstract_num_id = an.get(qn("w:val"))
                    break

            if abstract_num_id is None:
                return "bullet"

            # 找 numFmt
            for abn in root.findall(qn("w:abstractNum")):
                if abn.get(qn("w:abstractNumId")) == abstract_num_id:
                    for lvl in abn.findall(qn("w:lvl")):
                        if lvl.get(qn("w:ilvl")) == str(ilvl):
                            nf = lvl.find(qn("w:numFmt"))
                            if nf is not None:
                                return nf.get(qn("w:val"), "bullet")
        except Exception:
            pass
        return "bullet"

    # ── 表格处理 ──────────────────────────────
    def _process_table(self, table) -> list[str]:
        """
        将 docx 表格转换为 Markdown。

        策略选择：
          - 简单表格（无/少合并）：GFM markdown 表格，紧凑
          - 复杂合并表格（含 colspan>=4）：标记需 HTML 输出，返回 HTML <table>
        """
        if not table.rows:
            return []

        # 分析表格是否有复杂合并结构
        has_complex_merge = self._table_has_complex_merge(table)
        if has_complex_merge:
            self._has_complex_table = True  # 标记：此文档需要 HTML 输出

        if has_complex_merge:
            return self._table_to_html(table)
        else:
            return self._table_to_gfm(table)

    def _table_has_complex_merge(self, table) -> bool:
        """检测表格是否有需要用 HTML 还原的复杂合并结构。

        阈值策略：
          - 最大 gridSpan >= 4：跨多列的复杂合并（如标题行跨7列），
            GFM 无 colspan 语义，渲染后会出现大量散乱的空列，必须用 HTML
          - vMerge 纵向合并：不单独触发 HTML，因为 GFM 模式下通过
            id() 去重已可正确处理（重复 id 的单元格输出空字符串即可）
          - 否则用 GFM 即可（小 span 合并 + vMerge 均在 GFM 可处理范围）
        """
        try:
            tbl = table._element
            ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
            max_span = 1

            for tc in tbl.iter(f"{ns}tc"):
                tcPr = tc.find(f"{ns}tcPr")
                if tcPr is not None:
                    gs = tcPr.find(f"{ns}gridSpan")
                    if gs is not None:
                        val = int(gs.get(f"{ns}val", "1"))
                        if val > max_span:
                            max_span = val

            return max_span >= 4
        except Exception:
            pass
        return False

    def _table_to_gfm(self, table) -> list[str]:
        """简单表格 → GFM Markdown（无合并或仅有 python-docx 层面的合并）"""
        rows_data = []
        for row in table.rows:
            cells = []
            seen_cell_ids = set()
            for cell in row.cells:
                cell_id = id(cell)
                if cell_id in seen_cell_ids:
                    cells.append("")
                else:
                    seen_cell_ids.add(cell_id)
                    cells.append(self._extract_cell_text(cell))

            # 裁剪尾部连续空单元格
            while cells and not cells[-1].strip():
                cells.pop()

            if cells:
                rows_data.append(cells)

        if not rows_data:
            return []

        max_cols = max(len(r) for r in rows_data)
        for row in rows_data:
            while len(row) < max_cols:
                row.append("")

        lines = []
        header = rows_data[0]
        sep = [" --- " for _ in header]

        lines.append("| " + " | ".join(self._escape_cell(c) for c in header) + " |")
        lines.append("|" + "|".join(sep) + "|")

        for row in rows_data[1:]:
            lines.append("| " + " | ".join(self._escape_cell(c) for c in row) + " |")

        return lines

    def _table_to_html(self, table) -> list[str]:
        """复杂合并表格 → HTML <table>（支持 colspan 和 vMerge）"""
        ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        tbl = table._element

        # 预先收集所有纵向合并信息
        vmerge_map = {}  # (row_idx, col_pos) -> rowspan
        self._analyze_vmerge(tbl, vmerge_map)

        lines = ['<table>']
        for ri, row in enumerate(table.rows):
            tr = row._element
            tcs = tr.findall(f"{ns}tc")
            if not tcs:
                continue

            tag = "th" if ri == 0 else "td"
            lines.append("  <tr>")

            col_pos = 0
            for tc in tcs:
                tcPr = tc.find(f"{ns}tcPr")

                # gridSpan (横向合并)
                colspan = 1
                if tcPr is not None:
                    gs = tcPr.find(f"{ns}gridSpan")
                    if gs is not None:
                        colspan = int(gs.get(f"{ns}val", "1"))

                # 检查是否被上方 vMerge 覆盖
                vmerge_key = (ri, col_pos)
                if vmerge_key in vmerge_map:
                    col_pos += colspan
                    continue

                rowspan = vmerge_map.get((ri, col_pos), 1)

                # 提取单元格文本
                cell_text = self._extract_text_from_tc(tc)

                # 构建 HTML 属性
                attrs = []
                if colspan > 1:
                    attrs.append(f'colspan="{colspan}"')
                if rowspan > 1:
                    attrs.append(f'rowspan="{rowspan}"')

                attr_str = " " + " ".join(attrs) if attrs else ""
                escaped = self._escape_html(cell_text)
                lines.append(f"    <{tag}{attr_str}>{escaped}</{tag}>")

                col_pos += colspan

            lines.append("  </tr>")

        lines.append('</table>')
        return lines

    def _extract_text_from_tc(self, tc) -> str:
        """从 XML tc 元素提取文本"""
        try:
            from docx.table import _Cell
            cell = _Cell(tc, tc)
            return self._extract_cell_text(cell)
        except Exception:
            parts = []
            for p in tc.iter(f"{self._qn('w')}p"):
                para_texts = [t.text for t in p.iter() if t.text and t.text.strip()]
                if para_texts:
                    parts.append(" ".join(para_texts))
            return " ".join(parts)

    @staticmethod
    def _escape_html(text: str) -> str:
        """HTML 转义"""
        return (text
                .replace("&", "&amp;")
                .replace("<", "&lt;")
                .replace(">", "&gt;"))

    @staticmethod
    def _analyze_vmerge(tbl_element, vmerge_map: dict):
        """分析表格中所有纵向合并(vMerge)，建立 (行,列) -> rowspan 映射"""
        ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

        rows_tcs = []
        for tr in tbl_element.findall(f"{ns}tr"):
            row_info = []
            for tc in tr.findall(f"{ns}tc"):
                tcPr = tc.find(f"{ns}tcPr")
                vm_val = None
                gs_val = 1
                if tcPr is not None:
                    vm = tcPr.find(f"{ns}vMerge")
                    if vm is not None:
                        vm_val = vm.get(f"{ns}val", "continue")
                    gs = tcPr.find(f"{ns}gridSpan")
                    if gs is not None:
                        gs_val = int(gs.get(f"{ns}val", "1"))
                row_info.append((vm_val, gs_val))
            rows_tcs.append(row_info)

        for ri, row_info in enumerate(rows_tcs):
            col_pos = 0
            for ci, (vm_val, gs_val) in enumerate(row_info):
                if vm_val == "restart" or (vm_val is None and ci < len(row_info)):
                    span = 1
                    for nr in range(ri + 1, len(rows_tcs)):
                        if ci < len(rows_tcs[nr]):
                            if rows_tcs[nr][ci][0] == "continue":
                                span += 1
                            else:
                                break
                        else:
                            break
                    if span > 1:
                        vmerge_map[(ri, col_pos)] = span
                col_pos += gs_val

    def _extract_cell_text(self, cell) -> str:
        """提取单元格文本（保留内联格式，但清理可能破坏表格结构的标记）"""
        parts = []
        for para in cell.paragraphs:
            content = self._process_runs(para).strip()
            if content:
                # 清理单元格内的行内格式标记，防止 ** 跨格破坏 GFM 表格
                content = self._strip_inline_formatting(content)
                parts.append(content)
        return " ".join(parts)

    def _escape_cell(self, text: str) -> str:
        """转义单元格内的管道符和换行"""
        return text.replace("|", "\\|").replace("\n", "<br>")

    # ── 辅助判断 ──────────────────────────────
    def _is_code_para(self, para) -> bool:
        """检测是否为代码段落（等宽字体）"""
        for run in para.runs:
            if run.font.name and run.font.name.lower() in (
                "courier new", "consolas", "lucida console",
                "monaco", "source code pro", "fira code"
            ):
                return True
        return False

    def _get_indent_level(self, para) -> int:
        """获取段落缩进级别"""
        try:
            pPr = para._element.find(qn("w:pPr"))
            if pPr is not None:
                ind = pPr.find(qn("w:ind"))
                if ind is not None:
                    left = int(ind.get(qn("w:left"), 0))
                    if left >= 720:
                        return min(left // 720, 4)
        except Exception:
            pass
        return 0

    def _detect_heading_by_font(self, para) -> Optional[int]:
        """
        通过段落内字体大小 + 加粗状态启发式判断标题（策略3）。

        大量中文 Word 文档不使用标准「标题 1」样式，
        而是直接对文本设置大字号 + 加粗。

        字体大小单位处理：
          - python-docx 的 run.font.size 返回值可能为 EMU (1pt = 12700 EMU)
          - XML w:sz 属性值为半点(half-point, 如 24 = 12pt)
          - 需要自动检测单位并统一转为 pt

        判定规则：
          - >= 22pt 且加粗 → h1
          - >= 18pt 且加粗 → h2
          - >= 15pt 且加粗 → h3
          - >= 13.5pt 且加粗 → h4
          - > 12pt 且加粗 → h5（仅略大于正文）
        """
        EMU_PER_PT = 12700.0
        max_size_pt = 0.0
        has_bold = False

        for run in para.runs:
            if not run.text or not run.text.strip():
                continue

            size_pt = None

            # ── 方式A：从 XML rPr/w:sz 直接读取（半点单位，最可靠）──
            try:
                rpr = run._element.find(qn("w:rPr"))
                if rpr is not None:
                    for sz_tag in ("w:sz", "w:szCs"):
                        sz_el = rpr.find(qn(sz_tag))
                        if sz_el is not None:
                            val = sz_el.get(qn("w:val"))
                            if val:
                                half_pt = float(val)
                                # 合理范围：半点值通常在 10~80 之间（5pt~40pt）
                                if 8 <= half_pt <= 200:
                                    size_pt = half_pt / 2.0
                                    break
            except Exception:
                pass

            # ── 方式B：从 run.font.size 获取（EMU 单位）──
            if size_pt is None:
                try:
                    emu = run.font.size
                    if emu is not None and emu > 0:
                        if emu > 1000:   # 大概率是 EMU
                            size_pt = emu / EMU_PER_PT
                        elif emu < 300:    # 半点格式
                            size_pt = emu / 2.0
                        else:
                            size_pt = emu / EMU_PER_PT  # fallback
                except Exception:
                    pass

            if size_pt is not None and 4 <= size_pt <= 200:
                max_size_pt = max(max_size_pt, size_pt)

            # 检测加粗
            if run.bold:
                has_bold = True

        # 无有效字号信息 → 不是标题
        if max_size_pt <= 0:
            return None

        # 根据字号(pt) + 加粗判定标题级别
        # 策略：大字号(显著大于正文12pt)本身就是强信号，不强制要求加粗
        #       中等字号需要配合加粗才能判定为标题，避免误判正文加粗标签
        if max_size_pt >= 22:             # 显著大于正文 → 一定是大标题
            return 1
        if max_size_pt >= 18:             # 明显大于正文 → 二级标题
            return 2
        if max_size_pt >= 15.5:           # 大于正文 → 三级标题
            return 3
        if max_size_pt >= 13.5 and has_bold:  # 略大且加粗 → 四级标题
            return 4
        if max_size_pt > 12 and has_bold:     # 仅略大于正文但加粗 → 五级标题
            return 5

        return None

    # ── 输出 ──────────────────────────────────
    def _write_output(self) -> str:
        """写入文件，返回输出路径。

        根据内容自动选择输出格式：
          - 含复杂合并表格 → 完整 .html 文件（浏览器可读）
          - 普通文档 → .md 文件（Markdown 可读）
        """
        content = "\n".join(self.md_lines)
        content = self._clean_markers(content)
        content = re.sub(r"\n{3,}", "\n\n", content).strip()

        out_stem = self.original_path.stem

        if self._has_complex_table:
            # ── HTML 模式：生成完整网页 ──
            out_name = out_stem + ".html"
            out_path = self.output_dir / out_name
            html = self._wrap_html_document(content)
            out_path.write_text(html, encoding="utf-8")
        else:
            # ── MD 模式：标准 Markdown ──
            out_name = out_stem + ".md"
            out_path = self.output_dir / out_name
            out_path.write_text(content + "\n", encoding="utf-8")

        return str(out_path)

    def _wrap_html_document(self, body_content: str) -> str:
        """将正文内容包裹为完整的 HTML 文档（含样式）"""
        title = self.original_path.stem
        return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>{self._escape_html(title)}</title>
  <style>
    /* table */
    body {{
      font-family: -apple-system, "Segoe UI", "Microsoft YaHei", sans-serif;
      max-width: 960px;
      margin: 20px auto;
      padding: 0 20px;
      line-height: 1.6;
      color: #333;
    }}
    table {{
      border-collapse: collapse;
      width: 100%;
      margin: 16px 0;
      font-size: 14px;
    }}
    th, td {{
      border: 1px solid #666;
      padding: 8px 12px;
      text-align: left;
      vertical-align: top;
    }}
    th {{
      background-color: #f5f5f5;
      font-weight: bold;
    }}
    p, div {{
      margin: 8px 0;
    }}
    strong, b {{
      font-weight: bold;
    }}
    em, i {{
      font-style: italic;
    }}
  </style>
</head>
<body>
{body_content}
</body>
</html>"""

    def _cleanup_temp(self):
        """清理 .doc 转换产生的临时 .docx 文件"""
        if self._temp_docx and self._temp_docx.exists():
            try:
                self._temp_docx.unlink()
            except Exception:
                pass

    # ── .doc → .docx 转换 ─────────────────────
    @staticmethod
    def _convert_doc_to_docx(doc_path: str) -> str:
        """
        将 .doc 文件转换为临时 .docx 文件。

        转换策略（按优先级）：
          1. Windows COM 接口 — 依次尝试 Microsoft Word → WPS Office（效果最好）
          2. LibreOffice 命令行（soffice --headless）— 备选方案

        Args:
            doc_path: .doc 文件的绝对路径

        Returns:
            转换后的临时 .docx 文件路径

        Raises:
            RuntimeError: 所有转换方式均不可用时抛出
        """
        doc_path = os.path.abspath(doc_path)

        # 策略1: COM 接口（Windows 优先，依次尝试 Word / WPS）
        if sys.platform == "win32":
            try:
                return DocxToMarkdown._convert_via_word_com(doc_path)
            except Exception as e:
                print(f"[DOC] COM 接口转换失败: {e}，尝试其他方式...")

        # 策略2: LibreOffice 命令行
        try:
            return DocxToMarkdown._convert_via_libreoffice(doc_path)
        except Exception as e:
            print(f"[DOC] LibreOffice 转换失败: {e}")

        raise RuntimeError(
            f"无法转换 .doc 文件：{doc_path}\n\n"
            f"请安装以下任一软件后重试：\n"
            f"  • Microsoft Word（推荐，排版还原最佳）\n"
            f"  • WPS Office（免费，支持 .doc 转换）\n"
            f"  • LibreOffice（免费开源）"
        )

    @staticmethod
    def _convert_via_word_com(doc_path: str) -> str:
        """
        通过 Windows COM 接口将 .doc 转为 .docx。

        按优先级依次尝试以下办公软件：
          1. Microsoft Word（"Word.Application"）
          2. WPS Office（"Kwps.Application"）
        """
        import ctypes

        # 使用动态导入，避免未安装 COM 库时直接报错
        try:
            import comtypes.client as com_client
        except ImportError:
            try:
                import win32com.client as com_client
            except ImportError:
                raise RuntimeError("需要 comtypes 或 pywin32 库来调用办公软件 COM 接口")

        # 输出到源文件同目录（避免跨盘符问题）
        temp_dir = os.path.dirname(doc_path)
        docx_path = os.path.join(temp_dir, Path(doc_path).stem + "__temp_converted__.docx")

        if os.path.exists(docx_path):
            os.remove(docx_path)

        # ── 尝试多种办公软件的 COM 组件 ──
        #   (组件名称, 软件显示名, SaveAs 格式参数)
        com_candidates = [
            ("Word.Application",    "Microsoft Word", 12),  # wdFormatXMLDocument = .docx
            ("Kwps.Application",     "WPS Office",      16),  # wpsFormatDocument = .docx
        ]

        last_error = None

        for prog_id, display_name, file_format in com_candidates:
            app = None
            doc_obj = None
            try:
                app = com_client.Dispatch(prog_id)
                app.Visible = False
                # WPS 也支持 DisplayAlerts 属性
                try:
                    app.DisplayAlerts = 0
                except Exception:
                    pass

                doc_obj = app.Documents.Open(doc_path, Visible=False, ReadOnly=True)
                doc_obj.SaveAs2(docx_path, FileFormat=file_format)
                doc_obj.Close(SaveChanges=0)

                if not os.path.exists(docx_path):
                    raise RuntimeError(f"{display_name} 保存文件失败: {docx_path}")

                print(f"[DOC] 已通过 {display_name} 成功转换: {Path(doc_path).name} → .docx")
                return docx_path

            except Exception as e:
                last_error = e
                print(f"[DOC] {display_name} ({prog_id}) 不可用: {e}")
                # 确保清理当前候选的资源
                if doc_obj is not None:
                    try: doc_obj.Close(SaveChanges=0)
                    except Exception: pass
                if app is not None:
                    try: app.Quit()
                    except Exception: pass
                try:
                    del doc_obj
                    del app
                except Exception: pass
                continue  # 尝试下一个候选

        # 所有 COM 候选都失败
        raise RuntimeError(
            f"未找到可用的办公软件 COM 接口\n"
            f"已尝试: {', '.join(c[1] for c in com_candidates)}\n"
            f"最后错误: {last_error}"
        )

    @staticmethod
    def _convert_via_libreoffice(doc_path: str) -> str:
        """通过 LibreOffice 命令行将 .doc 转为 .docx"""
        import subprocess
        import shutil

        # 查找 soffice 可执行文件
        soffice = shutil.which("soffice")
        if not soffice:
            # Windows 上常见安装路径
            for candidate in [
                r"C:\Program Files\LibreOffice\program\soffice.exe",
                r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
            ]:
                if os.path.isfile(candidate):
                    soffice = candidate
                    break

        if not soffice:
            raise RuntimeError("未找到 LibreOffice (soffice)")

        # 输出目录
        temp_dir = os.path.dirname(doc_path)
        docx_path = os.path.join(temp_dir, Path(doc_path).stem + "__temp_converted__.docx")

        if os.path.exists(docx_path):
            os.remove(docx_path)

        cmd = [
            soffice,
            "--headless",
            "--convert-to", "docx", "--outdir", temp_dir,
            doc_path
        ]

        result = subprocess.run(
            cmd, capture_output=True, text=True, timeout=120
        )
        if result.returncode != 0:
            raise RuntimeError(f"LibreOffice 转换失败: {result.stderr.strip()}")

        if not os.path.exists(docx_path):
            raise RuntimeError(f"LibreOffice 未生成输出文件: {docx_path}")

        return docx_path

    @staticmethod
    def _strip_inline_formatting(text: str) -> str:
        """去除文本中所有 Markdown 行内格式标记（用于标题等不需要内部格式的场景）"""
        # 按从外到内顺序剥离：*** > ** > *  和  ~~  和  <u>
        # 使用循环处理嵌套如 ***粗斜***
        for _ in range(3):
            text = re.sub(r'\*\*\*(.+?)\*\*\*', r'\1', text)
            text = re.sub(r'\*\*(.+?)\*\*', r'\1', text)
            text = re.sub(r'(?<!\*)\*([^\*]+)\*(?!\*)', r'\1', text)
            text = re.sub(r'~~(.+?)~~', r'\1', text)
            text = re.sub(r'<u>(.+?)</u>', r'\1', text)
        return text

    @staticmethod
    def _clean_markers(text: str) -> str:
        """后处理：清理因 run 边界产生的多余格式符号。

        策略：多轮迭代精确合并，直到文本稳定不变。
        """
        def _round(t):
            """执行一轮清理，返回是否发生了变更"""
            orig = t

            # ── 第一步：相邻同类标记完整合并 ────────────────────────────────
            #   **A****B**    →  **AB**
            #   ***A*****B*** → ***AB***
            for marker in ('***', '**', '~~'):
                m = re.escape(marker)
                inner = '[^*' + ('~' if '*' not in marker else '') + ']*?'
                pattern = rf'({m})({inner})({m})({m})({inner})({m})'
                repl = rf'\1\2\5\6'
                for _ in range(5):
                    new = re.sub(pattern, repl, t)
                    if new == t:
                        break
                    t = new

            # ── 第二步：断开标记桥接合并（核心修复）──────────────────────────
            #   **A、**B**     →  **A、B**
            #   ***A、***B*** → ***A、B***
            #   **A**B（到行尾）→ **AB**    ← 粗体 run 边界截断在行中间
            # 使用 [+*~] 允许内容中出现其他标记字符（中文场景常见）
            # 加上 ? 使中间内容可选，处理 **A**B** → **AB** 模式
            t = re.sub(r'\*\*(.+?)(?:\*\*)(.+?)\*\*', r'**\1\2**', t)
            t = re.sub(r'\*\*\*(.+?)(?:\*\*\*)(.+?)\*\*\*', r'***\1\2***', t)

            # 处理 **A**B（粗体闭标记后紧跟普通文本直到行尾）
            # 场景：Word 中整行加粗但 run 边界导致只有前半段有 <w:bCs/>，
            #       转换后产生 **前半部分**后半部分 的半粗体
            lines = t.split('\n')
            bridged = []
            for line in lines:
                # 匹配 **...**后紧跟非 * 非空白 字符直到行尾（不含末尾闭合标记）
                line = re.sub(
                    r'\*\*([^*]+)\*\*([^\s*][^*\n]*)$',
                    r'**\1\2**',
                    line,
                )
                bridged.append(line)
            t = '\n'.join(bridged)

            # ── 第二步补充：处理 <br> 与粗体标记交叉的残留模式 ─────────────
            lines = t.split('\n')
            cleaned = []
            for line in lines:
                # 模式1: **text<br>**  → 去掉外层粗体标记，保留 text<br>
                #        Word 中整段标题式加粗 + 段尾换行符产生
                line = re.sub(r'^\*\*(.+?)<br>\*\*$', r'\1<br>', line)

                # 模式2: **text<br>（无闭合**）→ 去掉开头的 **
                #        不配对的粗体开头+换行
                line = re.sub(r'^\*\*(.+)<br>$', r'\1<br>', line)

                # 模式3: ...text<br>**  → 行尾孤立闭标记
                line = re.sub(r'<br>\*\*$', '<br>', line)

                # 模式4: **text    **  → 去掉尾部空格和闭合 **
                #        Word 粗体 run 结束处带尾部空格/制表符
                line = re.sub(r'^(\*\*[^*]+?)\s+\*\*$', r'\1**', line)

                # 模式5: 行首 ** 后紧跟大量空格再接内容 → 压缩空格
                line = re.sub(r'^\*\* {2,}', '** ', line)

                cleaned.append(line)
            t = '\n'.join(cleaned)

            # ── 第三步：孤立/不配对标记清理 ────────────────────────────────
            # 模式A: 内容紧接闭标记 + 文字 + 闭标记（缺少开标记）
            #   文字**更多**  这种中间断开的
            # 模式B: 开标记在行首无对应闭标记
            #   **开头的文字（行尾无**）
            # 模式C: 闭标记在行尾无对应开标记
            #   文字结尾**
            # 使用更精确的方式：统计每行中 ** 的数量，奇数则移除最后一个

            lines = t.split('\n')
            cleaned_lines = []
            for line in lines:
                # 只处理含 ** 的行
                if line.count('**') >= 1:
                    # 简单策略：如果不配对（奇数个），删除最后一个 **
                    count = line.count('**')
                    if count % 2 == 1:
                        # 从右向左找最后一个 ** 并删除
                        last_idx = line.rfind('**')
                        line = line[:last_idx] + line[last_idx+2:]
                cleaned_lines.append(line)
            t = '\n'.join(cleaned_lines)

            # 同理处理 ***
            lines = t.split('\n')
            cleaned_lines = []
            for line in lines:
                if line.count('***') % 2 == 1:
                    last_idx = line.rfind('***')
                    line = line[:last_idx] + line[last_idx+3:]
                cleaned_lines.append(line)
            t = '\n'.join(cleaned_lines)

            # ── 第三步补充：整行粗体包裹处理 ────────────────────────────────
            # 模式A: **...<br>...** （整段内容被粗体包裹，中间有换行符）
            #        Word 中"标题段落+加粗"的典型产物，去掉外层 **
            # 模式B: **超长文本...** （整段超长文字被粗体包裹，无 <br>）
            #        Word 中正文段落整体加粗 run 产生的，去掉外层 **
            #        但保留短的标签式行如 **标题：**（<40字符且以冒号结尾）
            lines = t.split('\n')
            unwrapped = []
            for line in lines:
                if line.startswith('**') and line.endswith('**'):
                    strip_len = len(line.strip('*').strip())
                    # 模式A: 包含 <br> → 直接去外层
                    if '<br>' in line:
                        inner = line[2:-2]
                        inner = re.sub(r'^\*\*', '', inner)
                        inner = re.sub(r'\*\*$', '', inner)
                        unwrapped.append(inner)
                    # 模式B: 超长行(>50字符) → 去外层（正文误加粗）
                    elif strip_len > 50:
                        inner = line[2:-2]
                        inner = re.sub(r'^\*\*', '', inner)
                        inner = re.sub(r'\*\*$', '', inner)
                        unwrapped.append(inner)
                    else:
                        unwrapped.append(line)
                else:
                    unwrapped.append(line)
            t = '\n'.join(unwrapped)

            # ── 第四步：仅清理确认为无效的空标记对 ─────────────────────────
            t = re.sub(r'\*{2,3}(?:\s+)\*{2,3}', ' ', t)
            t = re.sub(r'~~(?:\s+)~~', ' ', t)

            # ── 第五步：尾部 <br> 智能清理 ───────────────────────────────
            # 清理普通段落末尾残留的 <br>，仅保留 GFM 表格单元格内的 <br>
            lines = t.split('\n')
            br_cleaned = []
            for line in lines:
                stripped = line.rstrip()
                # 判断是否为 GFM 表格行（以 | 开头和/或结尾，含分隔符 ---）
                is_gfm_table = (
                    stripped.startswith('|') and stripped.endswith('|') and '---' in stripped
                ) or (
                    stripped.startswith('|') and '|' in stripped[1:]
                )
                if is_gfm_table and '<br>' in stripped:
                    br_cleaned.append(line)
                    continue
                # 行尾独立 <br> → 去掉（普通段落不需要强制换行符）
                if stripped.endswith('<br>') or stripped.endswith('<br/>') or stripped.endswith('<br>'):
                    cleaned_end = re.sub(r'<br\s*/?\s*>$', '', stripped).rstrip()
                    if cleaned_end:
                        br_cleaned.append(cleaned_end)
                    else:
                        br_cleaned.append('')
                else:
                    br_cleaned.append(line)
            t = '\n'.join(br_cleaned)

            return t != orig, t

        # 迭代多轮直到稳定（最多10轮防止死循环）
        for _ in range(10):
            changed, text = _round(text)
            if not changed:
                break

        return text


# ─────────────────────────────────────────────
# GUI 界面
# ─────────────────────────────────────────────

class App:
    """主窗口 — 接受外部传入的 root，避免多继承冲突"""

    BG = "#1e1e2e"
    FG = "#cdd6f4"
    ACCENT = "#89b4fa"
    BTN_BG = "#313244"
    BTN_HOVER = "#45475a"
    SUCCESS = "#a6e3a1"
    ERROR = "#f38ba8"
    BORDER = "#585b70"

    # ── 国际化文本字典 ──────────────────────
    I18N = {
        "zh": {
            "title": "Word → Markdown 转换器  v1.3",
            "header_main": "📄  Word → Markdown  无损转换器",
            "header_sub": "支持 .doc / .docx · 批量转换 · 精准还原排版 · 自动提取图片",
            "drop_text": "🗂  拖拽 Word 文件 (.doc / .docx) 到此区域\n\n或点击下方按钮选择文件",
            "drop_text_dnd_win32": "🗂  拖拽 Word 文件 (.doc / .docx) 到此窗口\n\n   （Windows 原生拖放，支持多选）或点击下方按钮选择文件",
            "drop_text_dnd_tkdnd": "🗂  拖拽 Word 文件 (.doc / .docx) 到此窗口\n\n   （支持多选）或点击下方按钮选择文件",
            "drop_fallback": "📂  点击此区域选择 Word 文件\n\n   或使用下方按钮添加文件",
            "btn_add_file": "➕ 添加文件",
            "btn_add_folder": "📁 添加文件夹",
            "btn_clear": "🗑 清空列表",
            "lbl_output_dir": "输出目录：",
            "output_default": "与源文件相同目录",
            "btn_browse": "浏览",
            "btn_reset": "重置",
            "status_ready": "就绪 — 请添加 Word 文件 (.doc / .docx) 后点击转换",
            "status_list_cleared": "就绪 — 列表已清空",
            "btn_convert": "⚡  一键转换",
            "status_added": "已添加 {} 个文件，请点击「一键转换」",
            "msg_no_files": "请先添加 Word 文件 (.doc / .docx)！",
            "msg_title_warn": "提示",
            "status_converting": "正在转换 ({}/{})：{}",
            "status_all_done": "✅ 全部转换完成！共 {} 个文件 → {}",
            "msg_title_success": "转换完成 🎉",
            "msg_success_body": "成功转换 {}/{} 个文件\n\n输出位置：{}\n\n图片已提取至 img/ 文件夹",
            "msg_title_partial": "部分文件转换失败",
            "msg_partial_body": "成功：{} 个  失败：{} 个\n\n失败文件：\n{}",
            "status_partial": "⚠️ 完成：{} 成功，{} 失败",
            "ctx_delete": "🗑 删除选中项",
            "ctx_clear_all": "🗑 清空列表",
            "status_deleted_some": "已删除 {} 个文件，剩余 {} 个",
            "status_deleted_all": "已删除 {} 个文件，列表已清空",
            "dlg_select_files": "选择 Word 文档",
            "dlg_select_folder": "选择包含 Word 文件的文件夹",
            "dlg_output_dir": "选择输出目录",
            "lang_btn": "EN",
        },
        "en": {
            "title": "DocxToMd Converter  v1.3",
            "header_main": "📄  Word → Markdown  Lossless Converter",
            "header_sub": "Supports .doc / .docx · Batch Convert · Precise Layout · Auto Extract Images",
            "drop_text": "🗂  Drag & Drop Word files (.doc / .docx) here\n\nor click buttons below to select files",
            "drop_text_dnd_win32": "🗂  Drag & Drop Word files (.doc / .docx) here\n\n   (Windows native DnD, multi-select supported)",
            "drop_text_dnd_tkdnd": "🗂  Drag & Drop Word files (.doc / .docx) here\n\n   (Multi-select supported)",
            "drop_fallback": "📂  Click this area to select Word files\n\n   or use buttons below to add files",
            "btn_add_file": "➕ Add Files",
            "btn_add_folder": "📁 Add Folder",
            "btn_clear": "🗑 Clear List",
            "lbl_output_dir": "Output Dir:",
            "output_default": "Same as source file",
            "btn_browse": "Browse",
            "btn_reset": "Reset",
            "status_ready": "Ready — Add Word files (.doc / .docx), then click Convert",
            "status_list_cleared": "Ready — List cleared",
            "btn_convert": "⚡  Convert All",
            "status_added": "{} files added. Click 'Convert' to start.",
            "msg_no_files": "Please add Word files (.doc / .docx) first!",
            "msg_title_warn": "Notice",
            "status_converting": "Converting ({}/{}): {}",
            "status_all_done": "✅ All done! {} files → {}",
            "msg_title_success": "Conversion Complete 🎉",
            "msg_success_body": "Successfully converted {}/{} files\n\nOutput: {}\n\nImages embedded in Markdown (no separate img/ folder needed)",
            "msg_title_partial": "Partial Failure",
            "msg_partial_body": "Success: {}  Failed: {}\n\nFailed files:\n{}",
            "status_partial": "⚠️ Done: {} OK, {} failed",
            "ctx_delete": "🗑 Delete Selected",
            "ctx_clear_all": "🗑 Clear All",
            "status_deleted_some": "Deleted {} files, {} remaining",
            "status_deleted_all": "Deleted {} files, list cleared",
            "dlg_select_files": "Select Word Documents",
            "dlg_select_folder": "Select Folder with Word Files",
            "dlg_output_dir": "Select Output Directory",
            "lang_btn": "中",
        },
    }

    def __init__(self, root=None):
        """
        Args:
            root: 外部传入的 tkinter 根窗口。
                  为 None 时自动创建 tk.Tk()（普通模式）；
                  传入时使用该根（拖拽模式）。
        """
        if root is None:
            self.root = tk.Tk()
            self._owns_root = True
        else:
            self.root = root
            self._owns_root = False

        # ── 语言设置（默认中文）──
        self._lang = "zh"

        self.title(self.I18N[self._lang]["title"])
        self.geometry("680x520")
        self.resizable(True, True)
        self.minsize(560, 420)
        self.configure(bg=self.BG)

        # ── 设置窗口图标 ──
        self._set_window_icon()

        self._files: list[str] = []
        self._output_dir = tk.StringVar(value=self.I18N[self._lang]["output_default"])
        self._custom_output: Optional[str] = None
        self._build_ui()
        self._setup_dnd()

    # ── 属性代理：兼容原代码中直接调用 .title / .geometry 等 ──
    def title(self, text):       return self.root.title(text)
    def geometry(self, spec):    return self.root.geometry(spec)
    def resizable(self, *a):     return self.root.resizable(*a)
    def minsize(self, w, h):     return self.root.minsize(w, h)
    def configure(self, **kw):   return self.root.configure(**kw)
    def update_idletasks(self):  return self.root.update_idletasks()
    def after(self, ms, fn=None):return self.root.after(ms, fn)

    # ── 国际化快捷访问 ──
    def _t(self, key: str) -> str:
        """获取当前语言的翻译文本"""
        return self.I18N[self._lang].get(key, key)

    # ── 窗口图标设置（含任务栏图标）──
    # 方案：wm_iconbitmap 初始化 → PIL iconphoto(True) 设置 → WM_SETICON 兜底
    def _set_window_icon(self):
        """设置窗口图标和任务栏图标为 DocxToMd.ico（三重保障）"""
        icon_path = self._resource_path("DocxToMd.ico")
        if not os.path.isfile(icon_path):
            return

        try:
            import ctypes
            from ctypes import wintypes

            # ── 第一步：用 wm_iconbitmap 初始化窗口图标系统（必须最先调用）──
            try:
                self.root.wm_iconbitmap(icon_path)
            except Exception:
                pass

            # ── 第二步：用 PIL 加载 ICO 并通过 iconphoto(True) 设置所有窗口图标 ──
            # iconphoto(True) 理论上应同时作用于标题栏和任务栏
            try:
                from PIL import Image, ImageTk
                self._icon_image = ImageTk.PhotoImage(file=icon_path)
                self.root.iconphoto(True, self._icon_image)
            except Exception:
                pass

            # ── 第三步：通过 Windows API WM_SETICON 强制设置任务栏图标 ──
            # 关键：使用 GetParent() 获取顶层窗口句柄，而非 tkinter 的 winfo_id()
            def _do_set_taskbar(try_count=0):
                try:
                    LoadImageW = ctypes.windll.user32.LoadImageW
                    LoadImageW.restype = wintypes.HANDLE
                    LoadImageW.argtypes = [wintypes.HINSTANCE, wintypes.LPCWSTR,
                                           wintypes.UINT, wintypes.INT, wintypes.INT, wintypes.UINT]
                    IMAGE_ICON = 1
                    LR_LOADFROMFILE = 0x10

                    SendMessageW = ctypes.windll.user32.SendMessageW
                    SendMessageW.restype = wintypes.LPARAM
                    SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT,
                                             wintypes.WPARAM, wintypes.LPARAM]
                    WM_SETICON = 0x80
                    ICON_BIG = 1
                    ICON_SMALL = 0

                    GetParent = ctypes.windll.user32.GetParent
                    GetParent.restype = wintypes.HWND
                    GetParent.argtypes = [wintypes.HWND]

                    # 加载不同尺寸的图标（共享加载，LR_SHARED=0）
                    h_big = LoadImageW(None, icon_path, IMAGE_ICON, 48, 48, LR_LOADFROMFILE)
                    h_small = LoadImageW(None, icon_path, IMAGE_ICON, 16, 16, LR_LOADFROMFILE)

                    # 获取顶层窗口 hwnd（关键！不能用 winfo_id()）
                    hwnd = GetParent(self.root.winfo_id())

                    if hwnd and hwnd != 0:
                        ok = False
                        if h_big:
                            r = SendMessageW(hwnd, WM_SETICON, ICON_BIG, h_big)
                            if r: ok = True
                        if h_small:
                            r = SendMessageW(hwnd, WM_SETICON, ICON_SMALL, h_small)
                            if r: ok = True

                        if not ok and try_count < 3:
                            # 窗口可能还没完全映射，延迟重试
                            self.root.after(200 + try_count * 300,
                                            lambda: _do_set_taskbar(try_count + 1))
                except Exception:
                    if try_count < 3:
                        self.root.after(200 + try_count * 300,
                                        lambda: _do_set_taskbar(try_count + 1))

            # 延迟执行 WM_SETICON，确保窗口已完全映射到桌面
            self.root.after(200, _do_set_taskbar)

        except Exception:
            pass  # 图标设置失败不影响主功能

    @staticmethod
    def _resource_path(relative_path: str) -> str:
        """获取资源绝对路径（兼容 PyInstaller 打包后的 sys._MEIPASS）"""
        if hasattr(sys, "_MEIPASS"):
            base = sys._MEIPASS
        else:
            base = os.path.dirname(os.path.abspath(__file__))
        return os.path.join(base, relative_path)

    # ── 语言切换 ──
    def _switch_language(self):
        """切换中英文界面"""
        self._lang = "en" if self._lang == "zh" else "zh"
        self._refresh_ui_texts()

    def _refresh_ui_texts(self):
        """根据当前语言刷新所有 UI 文本"""
        t = self._t

        # 窗口标题
        self.title(t("title"))

        # 标题栏
        if hasattr(self, "_lbl_header_main"):
            self._lbl_header_main.configure(text=t("header_main"))
        if hasattr(self, "_lbl_header_sub"):
            self._lbl_header_sub.configure(text=t("header_sub"))

        # 拖拽提示文字（保留当前 DnD 模式的文字）
        self._update_drop_label_text()

        # 按钮
        if hasattr(self, "_btn_add_file"):
            self._btn_add_file.configure(text=t("btn_add_file"))
        if hasattr(self, "_btn_add_folder"):
            self._btn_add_folder.configure(text=t("btn_add_folder"))
        if hasattr(self, "_btn_clear"):
            self._btn_clear.configure(text=t("btn_clear"))
        if hasattr(self, "_btn_browse"):
            self._btn_browse.configure(text=t("btn_browse"))
        if hasattr(self, "_btn_reset"):
            self._btn_reset.configure(text=t("btn_reset"))
        if hasattr(self, "_btn_convert"):
            self._btn_convert.configure(text=t("btn_convert"))
        if hasattr(self, "_btn_lang"):
            self._btn_lang.configure(text=t("lang_btn"))

        # 输出目录标签
        if hasattr(self, "_lbl_output_dir"):
            self._lbl_output_dir.configure(text=t("lbl_output_dir"))

        # 仅当输出目录为默认值时更新显示
        if not self._custom_output:
            self._output_dir.set(t("output_default"))

        # 状态栏（仅非转换中的状态）
        current_status = self.status_var.get()
        for zh_key in ["status_ready", "status_list_cleared"]:
            if current_status == self.I18N["zh"][zh_key]:
                self.status_var.set(t(zh_key))
                break
            en_val = self.I18N["en"][zh_key]
            if current_status == en_val:
                self.status_var.set(t(zh_key))
                break

        # 已删除状态也更新
        if "已删除" in current_status or "Deleted" in current_status:
            pass  # 转换过程中的临时消息不强制刷新

    def _update_drop_label_text(self):
        """更新拖拽区域文字（保留 DnD 模式信息）"""
        t = self._t
        if hasattr(self, "_dnd_mode") and self._dnd_mode == "win32":
            text = t("drop_text_dnd_win32")
        elif hasattr(self, "_dnd_mode") and self._dnd_mode == "tkdnd":
            text = t("drop_text_dnd_tkdnd")
        elif hasattr(self, "_dnd_mode") and self._dnd_mode == "fallback":
            text = t("drop_fallback")
        else:
            text = t("drop_text")
        if hasattr(self, "drop_label"):
            self.drop_label.configure(text=text)
    def mainloop(self):          return self.root.mainloop()

    def destroy(self):
        """安全销毁，防止重复删除 Tcl 命令"""
        try:
            self.root.destroy()
        except Exception:
            pass

    # ── UI 构建 ──────────────────────────────
    def _build_ui(self):
        t = self._t

        # ── 标题栏
        header = tk.Frame(self.root, bg="#181825", pady=10)
        header.pack(fill=tk.X)
        self._lbl_header_main = tk.Label(
            header, text=t("header_main"),
            bg="#181825", fg=self.ACCENT,
            font=("Microsoft YaHei UI", 14, "bold")
        )
        self._lbl_header_main.pack()
        self._lbl_header_sub = tk.Label(
            header, text=t("header_sub"),
            bg="#181825", fg=self.BORDER,
            font=("Microsoft YaHei UI", 9)
        )
        self._lbl_header_sub.pack()

        # ── 拖拽区
        self.drop_frame = tk.Frame(
            self.root, bg="#181825", relief=tk.FLAT,
            highlightbackground=self.BORDER,
            highlightthickness=1
        )
        self.drop_frame.pack(fill=tk.BOTH, expand=True, padx=16, pady=(12, 6))

        self.drop_label = tk.Label(
            self.drop_frame,
            text=t("drop_text"),
            bg="#181825", fg=self.BORDER,
            font=("Microsoft YaHei UI", 11),
            justify=tk.CENTER
        )
        self.drop_label.pack(expand=True)

        # 文件列表框
        self.file_listbox_frame = tk.Frame(self.drop_frame, bg="#181825")

        list_scroll = tk.Scrollbar(self.file_listbox_frame, bg=self.BTN_BG)
        list_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        self.file_listbox = tk.Listbox(
            self.file_listbox_frame,
            bg="#181825", fg=self.FG,
            selectbackground=self.BTN_BG,
            selectforeground=self.ACCENT,
            font=("Microsoft YaHei UI", 9),
            borderwidth=0, highlightthickness=0,
            yscrollcommand=list_scroll.set
        )
        self.file_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        list_scroll.config(command=self.file_listbox.yview)

        # ── 右键菜单（删除选中项）──
        self.file_listbox.bind("<Button-3>", self._show_listbox_context_menu)

        # ── 拖拽区域点击：始终支持点击弹出文件选择（无论DND模式）──
        self.drop_frame.bind("<Button-1>", lambda e: self._add_files())
        self.drop_label.bind("<Button-1>", lambda e: self._add_files())

        # ── 按钮行
        btn_row = tk.Frame(self.root, bg=self.BG)
        btn_row.pack(fill=tk.X, padx=16, pady=4)

        self._btn_add_file = self._btn(btn_row, t("btn_add_file"), self._add_files)
        self._btn_add_file.pack(side=tk.LEFT, padx=(0, 8))
        self._btn_add_folder = self._btn(btn_row, t("btn_add_folder"), self._add_folder)
        self._btn_add_folder.pack(side=tk.LEFT, padx=(0, 8))
        self._btn_clear = self._btn(btn_row, t("btn_clear"), self._clear_list)
        self._btn_clear.pack(side=tk.LEFT)

        # ── 语言切换按钮（右侧）──
        self._btn_lang = self._btn(btn_row, t("lang_btn"), self._switch_language, width=4)
        self._btn_lang.pack(side=tk.RIGHT)

        # ── 输出目录行
        out_row = tk.Frame(self.root, bg=self.BG)
        out_row.pack(fill=tk.X, padx=16, pady=4)

        self._lbl_output_dir = tk.Label(out_row, text=t("lbl_output_dir"), bg=self.BG, fg=self.FG,
                 font=("Microsoft YaHei UI", 9))
        self._lbl_output_dir.pack(side=tk.LEFT)

        out_entry = tk.Entry(
            out_row, textvariable=self._output_dir,
            bg=self.BTN_BG, fg=self.FG, insertbackground=self.FG,
            relief=tk.FLAT, font=("Microsoft YaHei UI", 9),
            highlightthickness=1, highlightbackground=self.BORDER
        )
        out_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(4, 8))

        self._btn_browse = self._btn(out_row, t("btn_browse"), self._choose_output, width=6)
        self._btn_browse.pack(side=tk.LEFT, padx=(0, 4))
        self._btn_reset = self._btn(out_row, t("btn_reset"), self._reset_output, width=6)
        self._btn_reset.pack(side=tk.LEFT)

        # ── 进度条
        self.progress = ttk.Progressbar(
            self.root, mode="determinate", style="blue.Horizontal.TProgressbar"
        )
        self.progress.pack(fill=tk.X, padx=16, pady=(4, 0))

        style = ttk.Style()
        style.theme_use("default")
        style.configure(
            "blue.Horizontal.TProgressbar",
            troughcolor="#313244", background=self.ACCENT,
            thickness=6
        )

        # ── 状态栏
        self.status_var = tk.StringVar(value=t("status_ready"))
        status_bar = tk.Label(
            self.root, textvariable=self.status_var,
            bg="#181825", fg=self.BORDER,
            font=("Microsoft YaHei UI", 9),
            anchor=tk.W, padx=16, pady=4
        )
        status_bar.pack(fill=tk.X)

        # ── 转换按钮
        self._btn_convert = tk.Button(
            self.root,
            text=t("btn_convert"),
            bg=self.ACCENT, fg="#1e1e2e",
            activebackground="#74c7ec",
            font=("Microsoft YaHei UI", 12, "bold"),
            relief=tk.FLAT, cursor="hand2",
            padx=20, pady=10,
            command=self._start_convert
        )
        self._btn_convert.pack(pady=(6, 14))

    def _btn(self, parent, text, cmd, width=None):
        kw = dict(
            text=text, command=cmd,
            bg=self.BTN_BG, fg=self.FG,
            activebackground=self.BTN_HOVER,
            relief=tk.FLAT, cursor="hand2",
            font=("Microsoft YaHei UI", 9),
            padx=10, pady=5
        )
        if width:
            kw["width"] = width
        btn = tk.Button(parent, **kw)
        btn.bind("<Enter>", lambda e: btn.config(bg=self.BTN_HOVER))
        btn.bind("<Leave>", lambda e: btn.config(bg=self.BTN_BG))
        return btn

    # ── 拖拽支持 ─────────────────────────────
    def _setup_dnd(self):
        """
        启用文件拖拽功能。

        策略优先级：
          1. Windows 原生消息窗口（不依赖任何第三方扩展，最可靠）
          2. tkinterdnd2（跨平台备选）
          3. 点击降级（始终可用）
        """
        dnd_ok = False

        # 首先尝试 Windows 原生方案（独立消息窗口 + 后台线程消息泵）
        if sys.platform == 'win32':
            dnd_ok = self._setup_dnd_win32()

        # 其次尝试 tkinterdnd2
        if not dnd_ok:
            dnd_ok = self._setup_dnd_tkdnd()

        if not dnd_ok:
            self._dnd_mode = "fallback"
            self.drop_label.configure(
                text=self._t("drop_fallback")
            )

    def _setup_dnd_win32(self) -> bool:
        """
        Windows 原生拖拽：创建独立消息窗口 + 后台线程消息泵。
        
        原理：创建一个不可见的纯消息窗口，注册为 OLE 拖放目标，
        后台 daemon 线程运行 Windows 消息循环，收到 WM_DROPFILES 时
        通过 tkinter 的 after() 回调到主线程处理文件路径。
        """
        import ctypes
        from ctypes import wintypes

        try:
            self.update_idletasks()
            main_hwnd = self.root.winfo_id()
            if not main_hwnd:
                return False

            WM_DROPFILES = 0x0233

            # ── WNDPROC 窗口过程回调类型 ──
            WNDPROC = ctypes.WINFUNCTYPE(
                ctypes.c_long, wintypes.HWND, wintypes.UINT,
                wintypes.WPARAM, wintypes.LPARAM,
            )

            # ── WNDCLASSEX 结构 ──
            class WNDCLASSEX(ctypes.Structure):
                _fields_ = [
                    ("cbSize", ctypes.c_uint), ("style", ctypes.c_uint),
                    ("lpfnWndProc", WNDPROC), ("cbClsExtra", ctypes.c_int),
                    ("cbWndExtra", ctypes.c_int), ("hInstance", ctypes.c_void_p),
                    ("hIcon", ctypes.c_void_p), ("hCursor", ctypes.c_void_p),
                    ("hbrBackground", ctypes.c_void_p), ("lpszMenuName", ctypes.c_wchar_p),
                    ("lpszClassName", ctypes.c_wchar_p), ("hIconSm", ctypes.c_void_p),
                ]

            # ── MSG 结构（用于消息循环）──
            class MSG(ctypes.Structure):
                _fields_ = [
                    ("hwnd", ctypes.c_void_p), ("message", ctypes.c_uint),
                    ("wParam", ctypes.c_ssize_t), ("lParam", ctypes.c_ssize_t),
                    ("time", ctypes.c_uint32), ("pt", ctypes.c_long * 2),
                ]

            # 引用 self（供回调使用）
            app_self = self

            def _msg_wndproc(hWnd, msg, wParam, lParam):
                if msg == WM_DROPFILES:
                    try:
                        count = ctypes.windll.shell32.DragQueryFileW(wParam, -1, None, 0)
                        paths = []
                        for i in range(count):
                            buf = ctypes.create_unicode_buffer(260)
                            ctypes.windll.shell32.DragQueryFileW(wParam, i, buf, 260)
                            paths.append(buf.value)
                        ctypes.windll.shell32.DragFinish(wParam)

                        def _process():
                            app_self.drop_frame.config(highlightbackground=app_self.BORDER)
                            added = 0
                            for p in paths:
                                p = p.strip()
                                if not p: continue
                                ext = Path(p).suffix.lower()
                                if os.path.isfile(p) and ext in DocxToMarkdown.SUPPORTED_EXTENSIONS:
                                    app_self._add_file(p); added += 1
                                elif os.path.isdir(p):
                                    for rd, _, fs in os.walk(p):
                                        for f in fs:
                                            if Path(f).suffix.lower() in DocxToMarkdown.SUPPORTED_EXTENSIONS:
                                                app_self._add_file(os.path.join(rd, f)); added += 1
                            if added > 0:
                                app_self.status_var.set(f"已添加 {added} 个文件，请点击「一键转换」")
                        try: app_self.root.after(0, _process)
                        except Exception: pass
                    except Exception: pass
                    return 0
                # 消息窗口的其他系统消息：直接返回 0（无需默认处理）
                return 0

            wndproc_fn = WNDPROC(_msg_wndproc)

            # 注册窗口类
            hInst = ctypes.windll.kernel32.GetModuleHandleW(None)
            wc_obj = WNDCLASSEX()
            wc_obj.cbSize = ctypes.sizeof(WNDCLASSEX)
            wc_obj.lpfnWndProc = wndproc_fn
            wc_obj.hInstance = hInst
            wc_obj.lpszClassName = "Docx2MdDropTarget"
            ctypes.windll.user32.RegisterClassExW(ctypes.byref(wc_obj))

            # 创建不可见消息窗口
            msg_hwnd = ctypes.windll.user32.CreateWindowExW(
                0, "Docx2MdDropTarget", "", 0,
                0, 0, 0, 0, None, None, hInst, None,
            )
            if not msg_hwnd: return False

            # 关联到主窗口 + 注册拖放
            ctypes.windll.user32.SetParent(msg_hwnd, main_hwnd)
            ctypes.windll.shell32.DragAcceptFiles(msg_hwnd, True)

            # 保持引用防 GC
            self._dnd_msg_hwnd = msg_hwnd
            self._dnd_wndproc = wndproc_fn

            # 后台消息泵线程
            def _msg_loop():
                m = MSG()
                while True:
                    if ctypes.windll.user32.GetMessageW(ctypes.byref(m), None, 0, 0) <= 0: break
                    ctypes.windll.user32.TranslateMessage(ctypes.byref(m))
                    ctypes.windll.user32.DispatchMessageW(ctypes.byref(m))
            threading.Thread(target=_msg_loop, daemon=True).start()

            self.drop_label.configure(
                text=self._t("drop_text_dnd_win32")
            )
            self._dnd_mode = "win32"
            print(f"[DND] Win32 消息窗口模式已启用 (hwnd={msg_hwnd})")
            return True

        except Exception as e:
            print(f"[DND] Win32 DND 失败: {e}")
            return False

    def _setup_dnd_tkdnd(self) -> bool:
        """tkinterdnd2 跨平台备选方案"""
        try:
            import tkinterdnd2 as tkdnd
            if hasattr(self.root, 'drop_target_register'):
                try: self.root.tk.eval('package require tkdnd')
                except Exception: return False
                self.root.drop_target_register(tkdnd.DND_FILES)
                self.root.dnd_bind("<<Drop>>", lambda e: self._on_drop(e))
                self.root.dnd_bind("<<DragEnter>>", lambda e: self._on_drag_enter(e))
                self.drop_label.configure(
                    text=self._t("drop_text_dnd_tkdnd")
                )
                self._dnd_mode = "tkdnd"
                return True
        except Exception: pass
        return False

    def _on_drag_enter(self, event):
        """拖拽进入时高亮提示"""
        self.drop_frame.config(highlightbackground="#89b4fa")

    def _on_drop(self, event):
        """处理拖拽释放事件"""
        # 恢复边框颜色
        self.drop_frame.config(highlightbackground=self.BORDER)

        raw = event.data
        if not raw:
            return

        # 解析路径（tkinterdnd2 在不同平台上格式不同）
        paths = []
        # 格式1：{路径1} {路径2}（Windows 大多数情况）
        if raw.startswith("{"):
            paths = re.findall(r"\{([^}]+)\}", raw)
        else:
            # 格式2：路径1 路径2（空格分隔）
            paths = raw.split()

        for p in paths:
            p = p.strip()
            if not p:
                continue
            # 处理可能的引号包裹
            if (p.startswith('"') and p.endswith('"')) or \
               (p.startswith("'") and p.endswith("'")):
                p = p[1:-1]
            if os.path.isfile(p) and Path(p).suffix.lower() in DocxToMarkdown.SUPPORTED_EXTENSIONS:
                self._add_file(p)
            elif os.path.isdir(p):
                # 如果拖入的是文件夹，扫描内部 doc/docx
                for root_dir, _, files in os.walk(p):
                    for f in files:
                        if Path(f).suffix.lower() in DocxToMarkdown.SUPPORTED_EXTENSIONS:
                            self._add_file(os.path.join(root_dir, f))

    # ── 文件操作 ─────────────────────────────
    def _add_files(self):
        files = filedialog.askopenfilenames(
            title=self._t("dlg_select_files"),
            filetypes=[("Word 文档", "*.docx *.doc"), ("Word 2003+ (*.docx)", "*.docx"),
                       ("Word 97-2003 (*.doc)", "*.doc"), ("所有文件", "*.*")]
        )
        for f in files:
            self._add_file(f)

    def _add_folder(self):
        folder = filedialog.askdirectory(title=self._t("dlg_select_folder"))
        if folder:
            for root, _, files in os.walk(folder):
                for f in files:
                    if Path(f).suffix.lower() in DocxToMarkdown.SUPPORTED_EXTENSIONS:
                        self._add_file(os.path.join(root, f))

    def _add_file(self, path: str):
        path = os.path.normpath(path)
        if path not in self._files:
            self._files.append(path)
            self.file_listbox.insert(tk.END, "  " + Path(path).name)
            self._show_listbox()

    def _clear_list(self):
        self._files.clear()
        self.file_listbox.delete(0, tk.END)
        self._hide_listbox()
        self.progress["value"] = 0
        self.status_var.set(self._t("status_list_cleared"))

    def _show_listbox(self):
        self.drop_label.pack_forget()
        self.file_listbox_frame.pack(fill=tk.BOTH, expand=True, padx=4, pady=4)

    def _hide_listbox(self):
        self.file_listbox_frame.pack_forget()
        self.drop_label.pack(expand=True)

    def _show_listbox_context_menu(self, event):
        """文件列表右键弹出菜单"""
        # 先选中右键点击的项
        idx = self.file_listbox.nearest(event.y)
        self.file_listbox.selection_clear(0, tk.END)
        self.file_listbox.selection_set(idx)
        self.file_listbox.activate(idx)

        menu = tk.Menu(self.root, tearoff=0, bg=self.BTN_BG, fg=self.FG,
                       activebackground=self.BTN_HOVER, activeforeground=self.FG,
                       borderwidth=0, font=("Microsoft YaHei UI", 9))
        menu.add_command(label=self._t("ctx_delete"), command=self._delete_selected_files)
        menu.add_separator()
        menu.add_command(label=self._t("ctx_clear_all"), command=self._clear_list)
        menu.tk_popup(event.x_root, event.y_root)

    def _delete_selected_files(self):
        """删除列表中选中的文件"""
        selected = list(self.file_listbox.curselection())
        if not selected:
            return
        # 从后往前删，避免索引偏移
        for idx in reversed(selected):
            if idx < len(self._files):
                del self._files[idx]
            self.file_listbox.delete(idx)
        if not self._files:
            self._hide_listbox()
            self.progress["value"] = 0
            self.status_var.set(self._t("status_deleted_all").format(len(selected)))
        else:
            self.status_var.set(f"已删除 {len(selected)} 个文件，剩余 {len(self._files)} 个")

    def _choose_output(self):
        folder = filedialog.askdirectory(title=self._t("dlg_output_dir"))
        if folder:
            self._custom_output = os.path.normpath(folder)
            self._output_dir.set(self._custom_output)

    def _reset_output(self):
        self._custom_output = None
        self._output_dir.set(self._t("output_default"))

    # ── 转换逻辑 ─────────────────────────────
    def _start_convert(self):
        if not self._files:
            messagebox.showwarning(self._t("msg_title_warn"), self._t("msg_no_files"))
            return
        # 在子线程中运行，避免卡 UI
        t = threading.Thread(target=self._do_convert, daemon=True)
        t.start()

    def _do_convert(self):
        total = len(self._files)
        success = 0
        failed = []

        self.progress["maximum"] = total
        self.progress["value"] = 0

        for i, fpath in enumerate(self._files):
            self.status_var.set(self._t("status_converting").format(i + 1, total, Path(fpath).name))
            self.update_idletasks()
            try:
                out_dir = self._custom_output if self._custom_output else None
                converter = DocxToMarkdown(fpath, output_dir=out_dir)
                out_path = converter.convert()
                success += 1
            except Exception as e:
                failed.append((Path(fpath).name, str(e)))

            self.progress["value"] = i + 1
            self.update_idletasks()

        # 完成提示
        self.after(0, lambda: self._show_result(total, success, failed))

    def _show_result(self, total, success, failed):
        out_desc = self._custom_output if self._custom_output else "与源文件同目录"
        if not failed:
            self.status_var.set(self._t("status_all_done").format(total, out_desc))
            messagebox.showinfo(
                "转换完成 🎉",
                self._t("msg_success_body").format(success, total, out_desc)
            )
        else:
            fail_detail = "\n".join(f"• {n}：{e}" for n, e in failed[:5])
            if len(failed) > 5:
                fail_detail += f"\n...及其他 {len(failed) - 5} 个"
            self.status_var.set(self._t("status_partial").format(success, len(failed)))
            messagebox.showwarning(
                "部分失败",
                f"成功：{success} 个  失败：{len(failed)} 个\n\n失败文件：\n{fail_detail}"
            )


# ─────────────────────────────────────────────
# 启动入口
# ─────────────────────────────────────────────

def check_deps():
    """检查依赖，给出安装提示"""
    if MISSING_DEPS:
        import tkinter as tk
        from tkinter import messagebox
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror("缺少依赖",
            f"缺少必要依赖，请先执行以下命令安装：\n\n"
            f"  pip install {' '.join(MISSING_DEPS)}")
        root.destroy()
        sys.exit(1)


def main():
    check_deps()

    # 尝试以 tkinterdnd2 根窗口启动（支持拖拽）
    try:
        import tkinterdnd2 as tkdnd

        root = tkdnd.Tk()
        app = App(root=root)
    except Exception:
        app = App()

    app.mainloop()


if __name__ == "__main__":
    main()
