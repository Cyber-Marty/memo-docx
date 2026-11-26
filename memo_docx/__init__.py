"""Academic-grade Word (.docx) compiler, lossless OOXML remediator, and visual QA engine."""

from memo_docx.models import (
    BooktabsSpec,
    CompileOptions,
    FontStack,
    HeadingSpec,
    PageGeometry,
    QaFinding,
    QaReport,
    QaSeverity,
    RemediateOptions,
    RenderReport,
    StyleContract,
    VisualDiffReport,
)

__version__ = "0.1.0"

__all__ = [
    "__version__",
    "BooktabsSpec",
    "CompileOptions",
    "FontStack",
    "HeadingSpec",
    "PageGeometry",
    "QaFinding",
    "QaReport",
    "QaSeverity",
    "RemediateOptions",
    "RenderReport",
    "StyleContract",
    "VisualDiffReport",
]
