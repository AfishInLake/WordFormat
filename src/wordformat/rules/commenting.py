"""FormatNode 的批注缓冲与写入。

批注先按锚点 run 缓冲（``_comment_texts``），避免同一段落重复生成多条批注；
flush 时把同一锚点的文本合并写入并累加全局错误统计。
"""

from __future__ import annotations

from collections.abc import Sequence

from docx.document import Document
from docx.text.run import Run

from wordformat.hooks import hooks
from wordformat.style.comments import (
    SEVERITY_ORDER,
    add_styled_comment,
    get_severity,
    split_comment_line,
)


class CommentMixin:
    """批注收集、分组、写入与统计。"""

    def _collect_comment(self, runs, text: str) -> None:
        """将批注文本加入缓冲区，(runs, text) 成对存储。"""
        if text.strip():
            self._comment_texts.append((runs, text.strip()))

    def _flush_comments(self, doc: Document) -> None:
        """将缓冲的批注按锚点分组写入。段落级合并为一条，run 级按 run 分开。"""
        if not self._comment_texts or self.paragraph is None or not self.paragraph.runs:
            self._comment_texts.clear()
            return
        groups = self._group_comments()
        self._write_comment_groups(doc, groups)
        self._comment_texts.clear()

    def _group_comments(self) -> dict[tuple, tuple[tuple, list[str]]]:
        """按 runs 分组批注文本。段落级用 ('__para__',)，run 级用索引 i。"""
        if self.paragraph is None:
            return {}
        para_runs = list(self.paragraph.runs)
        groups: dict[tuple, tuple[tuple, list[str]]] = {}

        def _key(runs):
            if isinstance(runs, Sequence) and len(runs) == len(para_runs):
                return ("__para__",)
            run = runs[0] if isinstance(runs, Sequence) else runs
            for i, para_run in enumerate(para_runs):
                if run is para_run or run._element is para_run._element:
                    return (i,)
            return (id(runs),)

        for runs, text in self._comment_texts:
            key = _key(runs)
            if key not in groups:
                groups[key] = (runs, [])
            groups[key][1].append(text)
        return groups

    def _write_comment_groups(self, doc, groups) -> None:
        """将分组后的批注写入文档并更新统计。

        每条批注按行拆分，`位置-问题类型：` 按严重度上色，正文保持黑色。
        """
        for runs, texts in groups.values():
            paragraphs = [split_comment_line(t) for t in texts]
            add_styled_comment(doc, runs, paragraphs)
            max_sev = "提醒"
            for text in texts:
                severity = get_severity(text)
                if SEVERITY_ORDER.get(severity, 3) < SEVERITY_ORDER.get(max_sev, 3):
                    max_sev = severity
            stats = type(self)._error_stats
            stats["total"] += 1
            stats[max_sev] = stats.get(max_sev, 0) + 1

    def add_comment(self, doc: Document, runs: Run | Sequence[Run], text: str):
        """追加批注到缓冲区，按锚点 run 分组，flush 时同组合并为一条。"""
        # 批注 hook：预设可修改批注文案/级别（返回 {"text": ...} 覆盖）
        if hooks.is_registered("on_comment"):
            result = hooks.emit(
                "on_comment", paragraph=self.paragraph, text=text, doc=doc
            )
            text = result.get("text", text)
        self._collect_comment(runs, text)
