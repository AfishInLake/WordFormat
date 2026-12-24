"""FormatNode 的文本级操作：内容替换、手动换行清理、段落首尾空格清理。"""

from __future__ import annotations

from docx.document import Document
from docx.oxml.ns import qn
from docx.text.run import Run
from loguru import logger

# 承载图片/对象的 run：改写文字时不能碰，否则 run.text 赋值会清掉 w:drawing 等子元素
_MEDIA_RUN_XPATH = ".//w:drawing | .//w:pict | .//w:object"


def run_has_media(run: Run) -> bool:
    """run 是否承载图片/对象（改写 text 会连带清掉这些子元素）。"""
    return bool(run._r.xpath(_MEDIA_RUN_XPATH))


class TextOpsMixin:
    """段落文本的读取/改写操作。"""

    def apply_replace(self, doc: Document | None = None) -> bool:
        """替换段落文本内容（由 JSON 的 replace 字段驱动）。

        仅当 self.value 为 dict 且包含 "replace" 字段时执行替换；
        ``replace: ""`` 表示清空段落（不能当作未提供）。
        基类默认策略：多 run 时按原字符数分配，保持 run 边界语义。
        子类可覆写此方法实现特定类型的替换逻辑（如保留关键词标签 run、引用标记 run 等）。

        Returns:
            True 表示执行了替换，False 表示无需替换
        """
        value = self.value
        if not isinstance(value, dict) or "replace" not in value:
            return False
        replace_text = value.get("replace")
        if not isinstance(replace_text, str):
            return False
        replace_text = replace_text.strip().replace(" ", "")
        if self.paragraph is None:
            return False

        # 图片/对象 run 不参与文字分配：run.text 赋值会清掉其子元素
        runs = [run for run in self.paragraph.runs if not run_has_media(run)]
        if not replace_text:
            for run in runs:
                run.text = ""
            logger.debug("已清空段落文本（replace 为空）")
            return True
        if not runs:
            self.paragraph.add_run(replace_text)
            logger.debug(f"已替换段落文本 → {replace_text[:50]}...")
            return True

        if len(runs) == 1:
            runs[0].text = replace_text
        else:
            pos = 0
            for i, run in enumerate(runs):
                if i == len(runs) - 1:
                    run.text = replace_text[pos:]
                else:
                    n = min(len(run.text), len(replace_text) - pos)
                    run.text = replace_text[pos : pos + n] if n > 0 else ""
                    pos += n

        logger.debug(f"已替换段落文本 → {replace_text[:50]}...")
        return True

    def _remove_manual_line_breaks(self) -> None:
        """移除段落内所有手动换行符 <w:br/>（Shift+Enter）。"""
        if self.paragraph is None:
            return
        for r_elem in self.paragraph._element.findall(qn("w:r")):
            for br in r_elem.findall(qn("w:br")):
                r_elem.remove(br)

    def _clean_paragraph_edge_spaces(self) -> None:
        """清理段落首尾 run 中的多余空格。

        AI 生成的文档常在段落开头或结尾残留空格，此方法在格式化时自动清理：
        - 第一个非空 run 的开头空格
        - 最后一个非空 run 的结尾空格
        """
        if self.paragraph is None:
            return
        runs = self.paragraph.runs
        if not runs:
            return

        # 移除段落内的手动换行符（Shift+Enter → <w:br/>）
        self._remove_manual_line_breaks()

        self._strip_leading_spaces(runs)
        self._strip_trailing_spaces(runs)

    @staticmethod
    def _strip_leading_spaces(runs) -> None:
        """清理第一个有内容 run 的开头空格；纯空白 run 清空后继续往后找。"""
        for run in runs:
            if not run.text:
                continue
            stripped = run.text.lstrip(" \u00a0")  # 普通空格 + 不间断空格
            if stripped:
                run.text = stripped
                return
            run.text = ""

    @staticmethod
    def _strip_trailing_spaces(runs) -> None:
        """清理最后一个有内容 run 的结尾空格；纯空白 run 清空后继续往前找。"""
        for run in reversed(runs):
            if not run.text:
                continue
            stripped = run.text.rstrip(" \u00a0")
            if stripped:
                run.text = stripped
                return
            run.text = ""
