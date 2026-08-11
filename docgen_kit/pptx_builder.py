"""python-pptx 公共 builder — 封装中文演示文稿的通用操作.

Usage:
    from docgen_kit import PptxBuilder
    ppt = PptxBuilder(16, 9)
    slide = ppt.add_slide()
    ppt.title(slide, "标题")
    ppt.body(slide, "正文")
    ppt.save("output.pptx")
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR


# ── 预设配色方案 ──────────────────────────────────────────────

class Palette:
    """Apple-inspired light palette."""
    BLACK = (0x00, 0x00, 0x00)
    DGRAY = (0x1D, 0x1D, 0x1F)
    WHITE = (0xFF, 0xFF, 0xFF)
    LGRAY = (0xF5, 0xF5, 0xF7)
    GOLD = (0xAC, 0x8E, 0x5A)
    BODY = (0x6E, 0x6E, 0x73)
    MUTE = (0xAE, 0xAE, 0xB2)
    CARD_BG = (0xF9, 0xF9, 0xFA)
    CARD_BDR = (0xE8, 0xE8, 0xEC)

    # Blues
    BLUE = (0x00, 0x7A, 0xFF)
    DARK_BLUE = (0x1A, 0x56, 0xDB)


class PptxBuilder:
    """中文 PPT 构建器 — 封装幻灯片、文本框、形状等常用操作."""

    def __init__(self, width_inches: float = 13.333, height_inches: float = 7.5):
        self.prs = Presentation()
        self.prs.slide_width = Inches(width_inches)
        self.prs.slide_height = Inches(height_inches)
        self.W = self.prs.slide_width
        self.H = self.prs.slide_height

    # ── slides ────────────────────────────────────────────────

    def add_blank_slide(self) -> object:
        """添加空白幻灯片."""
        layout = self.prs.slide_layouts[6]  # blank layout
        return self.prs.slides.add_slide(layout)

    def bg(self, slide, color: tuple[int, int, int]):
        """设置幻灯片背景色."""
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = RGBColor(*color)

    # ── text ─────────────────────────────────────────────────

    def textbox(
        self,
        slide,
        left: float,
        top: float,
        width: float,
        height: float,
        text: str,
        size: int = 16,
        bold: bool = False,
        color: tuple[int, int, int] | None = None,
        align: int = PP_ALIGN.LEFT,
        font: str = "Microsoft YaHei",
    ):
        """通用文本框."""
        if color is None:
            color = Palette.DGRAY
        bx = slide.shapes.add_textbox(
            Inches(left), Inches(top), Inches(width), Inches(height)
        )
        tf = bx.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = text
        p.font.size = Pt(size)
        p.font.bold = bold
        p.font.color.rgb = RGBColor(*color)
        p.font.name = font
        p.alignment = align
        return tf

    def title(self, slide, left: float, top: float, text: str, size: int = 56):
        """大标题."""
        return self.textbox(slide, left, top, 10, 1.5, text, size, bold=True)

    def subtitle(self, slide, left: float, top: float, text: str, size: int = 22):
        """副标题."""
        return self.textbox(slide, left, top, 8, 0.5, text, size, color=Palette.GOLD)

    def body(
        self,
        slide,
        left: float,
        top: float,
        text: str,
        size: int = 16,
        color: tuple[int, int, int] | None = None,
    ):
        """正文."""
        if color is None:
            color = Palette.BODY
        return self.textbox(slide, left, top, 10, 1, text, size, color=color)

    # ── shapes ────────────────────────────────────────────────

    def line(
        self,
        slide,
        left: float,
        top: float,
        width: float = 0.6,
        color: tuple[int, int, int] | None = None,
    ):
        """横线."""
        if color is None:
            color = Palette.GOLD
        s = slide.shapes.add_shape(1, Inches(left), Inches(top), Inches(width), Pt(2))
        s.fill.solid()
        s.fill.fore_color.rgb = RGBColor(*color)
        s.line.fill.background()
        return s

    def card(
        self,
        slide,
        left: float,
        top: float,
        width: float,
        height: float,
        bg_color: tuple[int, int, int] | None = None,
        border_color: tuple[int, int, int] | None = None,
    ):
        """圆角矩形卡片."""
        if bg_color is None:
            bg_color = Palette.CARD_BG
        if border_color is None:
            border_color = Palette.CARD_BDR
        s = slide.shapes.add_shape(
            5,  # rounded rectangle
            Inches(left),
            Inches(top),
            Inches(width),
            Inches(height),
        )
        s.fill.solid()
        s.fill.fore_color.rgb = RGBColor(*bg_color)
        s.line.color.rgb = RGBColor(*border_color)
        s.line.width = Pt(0.5)
        return s

    # ── save ──────────────────────────────────────────────────

    def save(self, path: str) -> str:
        """保存演示文稿并返回路径."""
        self.prs.save(path)
        return path

    @property
    def slide_count(self) -> int:
        return len(self.prs.slides)
