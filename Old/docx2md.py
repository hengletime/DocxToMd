#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
DOCX 无损转 Markdown 转换器
作者：AI 工程师
版本：1.0.0
功能：精准还原 docx 所有排版，支持批量转换，GUI 界面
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
MISSING_DEPS = []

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


# ─────────────────────────────────────────────
# 核心转换引擎
# ─────────────────────────────────────────────

class DocxToMarkdown:
    """DOCX → Markdown 核心转换引擎"""

    HEADING_MAP = {
        "Heading 1": 1, "Heading 2": 2, "Heading 3": 3,
        "Heading 4": 4, "Heading 5": 5, "Heading 6": 6,
        "标题 1": 1, "标题 2": 2, "标题 3": 3,
        "标题 4": 4, "标题 5": 5, "标题 6": 6,
        "heading 1": 1, "heading 2": 2, "heading 3": 3,
        "heading 4": 4, "heading 5": 5, "heading 6": 6,
    }

    def __init__(self, docx_path: str, output_dir: Optional[str] = None):
        self.docx_path = Path(docx_path)
        self.output_dir = Path(output_dir) if output_dir else self.docx_path.parent
        self.img_dir_name = "img"
        self.img_counter = 0
        self.img_map: dict = {}       # rid -> 保存路径
        self.doc = Document(str(self.docx_path))
        self.md_lines: list[str] = []

    # ── 入口 ─────────────────────────────────
    def convert(self) -> str:
        """执行转换，返回输出 md 文件路径"""
        self._extract_images()
        self._process_body()
        return self._write_output()

    # ── 图片提取 ──────────────────────────────
    def _extract_images(self):
        """从 docx zip 包中提取所有嵌入图片"""
        img_save_dir = self.output_dir / self.img_dir_name
        with zipfile.ZipFile(str(self.docx_path), "r") as zf:
            media_files = [f for f in zf.namelist() if f.startswith("word/media/")]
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

        return inline_content.strip()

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
        """将 docx 表格转换为 GFM markdown 表格"""
        if not table.rows:
            return []

        rows_data = []
        for row in table.rows:
            cells = []
            for cell in row.cells:
                cell_text = self._extract_cell_text(cell)
                cells.append(cell_text)
            rows_data.append(cells)

        if not rows_data:
            return []

        # 标准化列数
        max_cols = max(len(r) for r in rows_data)
        for row in rows_data:
            while len(row) < max_cols:
                row.append("")

        # 去除合并单元格重复内容（相邻相同内容单元格）
        rows_data = self._dedup_merged_cells(rows_data)

        lines = []
        header = rows_data[0]
        sep = [" --- " for _ in header]

        lines.append("| " + " | ".join(self._escape_cell(c) for c in header) + " |")
        lines.append("|" + "|".join(sep) + "|")

        for row in rows_data[1:]:
            lines.append("| " + " | ".join(self._escape_cell(c) for c in row) + " |")

        return lines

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

    def _dedup_merged_cells(self, rows_data: list) -> list:
        """对合并单元格（水平相邻重复）做去重标记"""
        result = []
        for row in rows_data:
            new_row = [row[0]]
            for i in range(1, len(row)):
                if row[i] == row[i - 1] and row[i] != "":
                    new_row.append("")
                else:
                    new_row.append(row[i])
            result.append(new_row)
        return result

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
        """写入 md 文件，返回输出路径"""
        out_name = self.docx_path.stem + ".md"
        out_path = self.output_dir / out_name

        content = "\n".join(self.md_lines)
        content = self._clean_markers(content)
        content = re.sub(r"\n{3,}", "\n\n", content).strip() + "\n"

        out_path.write_text(content, encoding="utf-8")
        return str(out_path)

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
            # 使用 [+*~] 允许内容中出现其他标记字符（中文场景常见）
            # 加上 ? 使中间内容可选，处理 **A**B** → **AB** 模式
            t = re.sub(r'\*\*(.+?)(?:\*\*)(.+?)\*\*', r'**\1\2**', t)
            t = re.sub(r'\*\*\*(.+?)(?:\*\*\*)(.+?)\*\*\*', r'***\1\2***', t)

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

            # ── 第四步：仅清理确认为无效的空标记对 ─────────────────────────
            t = re.sub(r'\*{2,3}(?:\s+)\*{2,3}', ' ', t)
            t = re.sub(r'~~(?:\s+)~~', ' ', t)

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

        self.title("DOCX → Markdown 转换器  v1.0")
        self.geometry("680x520")
        self.resizable(True, True)
        self.minsize(560, 420)
        self.configure(bg=self.BG)
        self._files: list[str] = []
        self._output_dir = tk.StringVar(value="与源文件同目录")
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
    def mainloop(self):          return self.root.mainloop()

    def destroy(self):
        """安全销毁，防止重复删除 Tcl 命令"""
        try:
            self.root.destroy()
        except Exception:
            pass

    # ── UI 构建 ──────────────────────────────
    def _build_ui(self):
        # ── 标题栏
        header = tk.Frame(self.root, bg="#181825", pady=10)
        header.pack(fill=tk.X)
        tk.Label(
            header, text="📄  DOCX → Markdown  无损转换器",
            bg="#181825", fg=self.ACCENT,
            font=("Microsoft YaHei UI", 14, "bold")
        ).pack()
        tk.Label(
            header, text="支持批量转换 · 精准还原排版 · 自动提取图片",
            bg="#181825", fg=self.BORDER,
            font=("Microsoft YaHei UI", 9)
        ).pack()

        # ── 拖拽区
        self.drop_frame = tk.Frame(
            self.root, bg="#181825", relief=tk.FLAT,
            highlightbackground=self.BORDER,
            highlightthickness=1
        )
        self.drop_frame.pack(fill=tk.BOTH, expand=True, padx=16, pady=(12, 6))

        self.drop_label = tk.Label(
            self.drop_frame,
            text="🗂  拖拽 .docx 文件到此区域\n\n或点击下方按钮选择文件",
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

        # ── 按钮行
        btn_row = tk.Frame(self.root, bg=self.BG)
        btn_row.pack(fill=tk.X, padx=16, pady=4)

        self._btn(btn_row, "➕ 添加文件", self._add_files).pack(side=tk.LEFT, padx=(0, 8))
        self._btn(btn_row, "📁 添加文件夹", self._add_folder).pack(side=tk.LEFT, padx=(0, 8))
        self._btn(btn_row, "🗑 清空列表", self._clear_list).pack(side=tk.LEFT)

        # ── 输出目录行
        out_row = tk.Frame(self.root, bg=self.BG)
        out_row.pack(fill=tk.X, padx=16, pady=4)

        tk.Label(out_row, text="输出目录：", bg=self.BG, fg=self.FG,
                 font=("Microsoft YaHei UI", 9)).pack(side=tk.LEFT)

        out_entry = tk.Entry(
            out_row, textvariable=self._output_dir,
            bg=self.BTN_BG, fg=self.FG, insertbackground=self.FG,
            relief=tk.FLAT, font=("Microsoft YaHei UI", 9),
            highlightthickness=1, highlightbackground=self.BORDER
        )
        out_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(4, 8))

        self._btn(out_row, "浏览", self._choose_output, width=6).pack(side=tk.LEFT, padx=(0, 4))
        self._btn(out_row, "重置", self._reset_output, width=6).pack(side=tk.LEFT)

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
        self.status_var = tk.StringVar(value="就绪 — 请添加 docx 文件后点击转换")
        status_bar = tk.Label(
            self.root, textvariable=self.status_var,
            bg="#181825", fg=self.BORDER,
            font=("Microsoft YaHei UI", 9),
            anchor=tk.W, padx=16, pady=4
        )
        status_bar.pack(fill=tk.X)

        # ── 转换按钮
        convert_btn = tk.Button(
            self.root,
            text="⚡  一键转换",
            bg=self.ACCENT, fg="#1e1e2e",
            activebackground="#74c7ec",
            font=("Microsoft YaHei UI", 12, "bold"),
            relief=tk.FLAT, cursor="hand2",
            padx=20, pady=10,
            command=self._start_convert
        )
        convert_btn.pack(pady=(6, 14))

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
            self.drop_frame.bind("<Button-1>", lambda e: self._add_files())
            self.drop_label.configure(
                text="📂  点击此区域选择 .docx 文件\n\n   或使用下方按钮添加文件"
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
                                if os.path.isfile(p) and p.lower().endswith(".docx"):
                                    app_self._add_file(p); added += 1
                                elif os.path.isdir(p):
                                    for rd, _, fs in os.walk(p):
                                        for f in fs:
                                            if f.lower().endswith(".docx"):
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
                text="🗂  拖拽 .docx 文件到此窗口\n\n   （Windows 原生拖放，支持多选）或点击下方按钮选择文件"
            )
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
                    text="🗂  拖拽 .docx 文件到此窗口\n\n   （支持多选）或点击下方按钮选择文件"
                )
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
            if os.path.isfile(p) and p.lower().endswith(".docx"):
                self._add_file(p)
            elif os.path.isdir(p):
                # 如果拖入的是文件夹，扫描内部 docx
                for root_dir, _, files in os.walk(p):
                    for f in files:
                        if f.lower().endswith(".docx"):
                            self._add_file(os.path.join(root_dir, f))

    # ── 文件操作 ─────────────────────────────
    def _add_files(self):
        files = filedialog.askopenfilenames(
            title="选择 DOCX 文件",
            filetypes=[("Word 文档", "*.docx"), ("所有文件", "*.*")]
        )
        for f in files:
            self._add_file(f)

    def _add_folder(self):
        folder = filedialog.askdirectory(title="选择包含 DOCX 文件的文件夹")
        if folder:
            for root, _, files in os.walk(folder):
                for f in files:
                    if f.lower().endswith(".docx"):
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
        self.status_var.set("就绪 — 列表已清空")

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
        menu.add_command(label="🗑 删除选中项", command=self._delete_selected_files)
        menu.add_separator()
        menu.add_command(label="🗑 清空列表", command=self._clear_list)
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
            self.status_var.set(f"已删除 {len(selected)} 个文件，列表已清空")
        else:
            self.status_var.set(f"已删除 {len(selected)} 个文件，剩余 {len(self._files)} 个")

    def _choose_output(self):
        folder = filedialog.askdirectory(title="选择输出目录")
        if folder:
            self._custom_output = os.path.normpath(folder)
            self._output_dir.set(self._custom_output)

    def _reset_output(self):
        self._custom_output = None
        self._output_dir.set("与源文件同目录")

    # ── 转换逻辑 ─────────────────────────────
    def _start_convert(self):
        if not self._files:
            messagebox.showwarning("提示", "请先添加 .docx 文件！")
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
            self.status_var.set(f"正在转换 ({i + 1}/{total})：{Path(fpath).name}")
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
            self.status_var.set(f"✅ 全部转换完成！共 {total} 个文件 → {out_desc}")
            messagebox.showinfo(
                "转换完成 🎉",
                f"成功转换 {success} / {total} 个文件\n\n"
                f"输出位置：{out_desc}\n\n"
                f"图片已自动保存至各文件的 img/ 子目录"
            )
        else:
            fail_detail = "\n".join(f"• {n}：{e}" for n, e in failed[:5])
            if len(failed) > 5:
                fail_detail += f"\n...及其他 {len(failed) - 5} 个"
            self.status_var.set(f"⚠️ 完成：{success} 成功，{len(failed)} 失败")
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
        print("=" * 50)
        print("缺少必要依赖，请先执行以下命令安装：")
        print(f"  pip install {' '.join(MISSING_DEPS)}")
        print("=" * 50)
        input("按 Enter 退出...")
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
