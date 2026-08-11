"""python-docx 公共 builder — 封装中文文档的通用操作.

Usage:
    # 新建文档
    from docgen_kit import DocxBuilder
    doc = DocxBuilder()
    doc.h1("标题")
    doc.body("正文内容")
    doc.table(["列1", "列2"], [["行1", "行2"]])
    doc.save("output.docx")

    # 修改已有文档
    doc = DocxBuilder.from_existing("existing.docx")
    doc.h1("追加新章节")
    doc.save("existing.docx")
"""

from __future__ import annotations

from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn


class DocxBuilder:
    """中文 Word 文档构建器 — 封装页边距、字体、标题、段落、表格等常用操作."""

    def __init__(
        self,
        font_name: str = "微软雅黑",
        font_size: int = 11,
        top: float = 2,
        bottom: float = 2,
        left: float = 2.5,
        right: float = 2.5,
    ):
        self.doc = Document()
        self.font_name = font_name
        self._setup_page(font_name, font_size, top, bottom, left, right)

    @classmethod
    def from_existing(cls, path: str) -> "DocxBuilder":
        """打开已有文档用于修改."""
        inst = cls.__new__(cls)
        inst.doc = Document(path)
        inst.font_name = "微软雅黑"
        return inst

    # ── page setup ────────────────────────────────────────────

    def _setup_page(self, font_name, font_size, top, bottom, left, right):
        for section in self.doc.sections:
            section.top_margin = Cm(top)
            section.bottom_margin = Cm(bottom)
            section.left_margin = Cm(left)
            section.right_margin = Cm(right)

        style = self.doc.styles["Normal"]
        style.font.name = font_name
        style.font.size = Pt(font_size)
        style.element.rPr.rFonts.set(qn("w:eastAsia"), font_name)

    def set_line_spacing(self, spacing: float = 1.4):
        """设置正文行距."""
        style = self.doc.styles["Normal"]
        style.paragraph_format.line_spacing = spacing

    # ── headings ──────────────────────────────────────────────

    def h1(self, text: str, color: RGBColor | None = None):
        """一级标题."""
        if color is None:
            color = RGBColor(0x1A, 0x56, 0xDB)
        p = self.doc.add_heading(text, level=1)
        for run in p.runs:
            run.font.color.rgb = color
        return p

    def h2(self, text: str):
        """二级标题."""
        return self.doc.add_heading(text, level=2)

    def h3(self, text: str):
        """三级标题."""
        return self.doc.add_heading(text, level=3)

    # ── paragraphs ────────────────────────────────────────────

    def body(self, text: str):
        """正文段落."""
        return self.doc.add_paragraph(text)

    def bold(self, text: str):
        """加粗段落."""
        p = self.doc.add_paragraph()
        run = p.add_run(text)
        run.bold = True
        return p

    def centered(self, text: str, size: int = 14, bold: bool = False):
        """居中段落."""
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(text)
        run.font.size = Pt(size)
        run.bold = bold
        return p

    def colored_text(
        self,
        text: str,
        size: int | None = None,
        bold: bool = False,
        color: RGBColor | None = None,
    ):
        """自定义样式的段落."""
        p = self.doc.add_paragraph()
        run = p.add_run(text)
        if size:
            run.font.size = Pt(size)
        run.bold = bold
        if color:
            run.font.color.rgb = color
        return p

    # ── tables ────────────────────────────────────────────────

    def table(
        self,
        headers: list[str],
        rows: list[list[str]],
        style: str = "Light Grid Accent 1",
    ):
        """通用表格 — 自动加粗表头、居中对齐."""
        t = self.doc.add_table(rows=1 + len(rows), cols=len(headers))
        t.style = style
        t.alignment = WD_TABLE_ALIGNMENT.CENTER

        for i, h in enumerate(headers):
            t.rows[0].cells[i].text = h
            for p in t.rows[0].cells[i].paragraphs:
                for run in p.runs:
                    run.bold = True

        for ri, row in enumerate(rows):
            for ci, val in enumerate(row):
                t.rows[ri + 1].cells[ci].text = str(val)

        self.doc.add_paragraph()  # spacing after table
        return t

    # ── convenience ───────────────────────────────────────────

    def page_break(self):
        """分页."""
        self.doc.add_page_break()

    def empty_line(self, n: int = 1):
        """空行."""
        for _ in range(n):
            self.doc.add_paragraph()

    def save(self, path: str) -> str:
        """保存文档并返回路径."""
        self.doc.save(path)
        return path

    # ── properties ────────────────────────────────────────────

    @property
    def paragraph_count(self) -> int:
        return len(self.doc.paragraphs)
