"""Source —— 骨架的输入源契约。

每种入口（cf/af、md、jd）对应一种 ``SourceKind``；``Source`` 负责把外部参数
规范化并产出统一的 ``FormatContext``，入口函数不再各自拼字段。
"""

from __future__ import annotations

from dataclasses import dataclass
from enum import Enum
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from wordformat.pipeline.context import FormatContext


class SourceKind(str, Enum):
    """骨架支持的输入源类型。"""

    DOCX_JSON = "docx_json"  # 已有 docx + 结构 JSON（cf / af）
    MARKDOWN = "markdown"  # Markdown 从零生成 docx（md）
    JSON = "json"  # 结构 JSON 从零生成 docx（jd）


def _missing_json_path(json_path: str | list) -> bool:
    return json_path == "" or json_path == []


@dataclass(frozen=True)
class Source:
    """一次文档处理任务的输入源描述。"""

    kind: SourceKind
    docx_path: str = ""
    json_path: str | list = ""
    md_path: str = ""
    config_path: str | None = ""
    save_dir: str = "output/"
    check: bool = False
    sync: bool = False
    presets: tuple[str, ...] = ()

    def __post_init__(self) -> None:
        # 允许传入与枚举值相同的字符串
        kind = SourceKind(self.kind)
        object.__setattr__(self, "kind", kind)
        if isinstance(self.presets, list):
            object.__setattr__(self, "presets", tuple(self.presets))

        if kind is SourceKind.DOCX_JSON:
            if not self.docx_path:
                raise ValueError("docx_json 输入源需要 docx_path")
            if _missing_json_path(self.json_path):
                raise ValueError("docx_json 输入源需要 json_path")
        elif kind is SourceKind.MARKDOWN:
            if not self.md_path:
                raise ValueError("markdown 输入源需要 md_path")
        elif kind is SourceKind.JSON:
            if _missing_json_path(self.json_path):
                raise ValueError("json 输入源需要 json_path")

    def to_context(self) -> FormatContext:
        """把输入源转换为流水线上下文。"""
        from wordformat.pipeline.context import FormatContext

        if self.kind is SourceKind.DOCX_JSON:
            return FormatContext(
                docx_path=self.docx_path,
                json_path=self.json_path,
                config_path=self.config_path,
                save_dir=self.save_dir,
                check=self.check,
                # check 模式不做结构同步
                sync=self.sync and not self.check,
            )
        if self.kind is SourceKind.MARKDOWN:
            return FormatContext(
                md_path=self.md_path,
                config_path=self.config_path or "",
                save_dir=self.save_dir,
                check=False,
            )
        return FormatContext(
            json_path=self.json_path,
            config_path=self.config_path or "",
            save_dir=self.save_dir,
            check=False,
        )
