"""DocGen Kit — Python 商业文档生成工具集.

python-docx/pptx 公共 helper，消除跨脚本的代码重复。
"""

from docgen_kit.docx_builder import DocxBuilder
from docgen_kit.pptx_builder import PptxBuilder

__all__ = ["DocxBuilder", "PptxBuilder"]
