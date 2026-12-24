"""FormatNode 的默认样式规则：段落样式与字符样式的检查/应用。

通过 ``FormatNode.DEFAULT_RULES`` 调度，方法名与历史实现保持一致，
子类仍可覆写 ``_handle_character_style`` / ``_para_checks_to_skip`` 等扩展点。
"""

from __future__ import annotations

from wordformat.style import diff as style_diff
from wordformat.style.reader import run_get_font_size_pt
from wordformat.utils import para_contains_math

# 字符格式化中可被内容级强调保护的属性
_EMPHASIS_DIFF_TYPES = ("bold", "italic", "underline")


class StyleRulesMixin:
    """段落/字符样式检查与应用。"""

    # ------------------------------------------------------------------
    # 默认规则 handler：段落样式 + 字符样式
    # ------------------------------------------------------------------

    def _handle_paragraph_style(self, doc, rule_cfg, p: bool):
        """默认段落样式检查/应用。配置需包含 alignment 等格式字段。"""
        paragraph = self.paragraph
        if paragraph is None:
            return
        # 批注只能挂在 run 上；纯 OMML 公式段没有 w:r，check 模式无处锚定。
        # 空格（含只有格式标记、没有可见文字的段落）跳过：它们没有可供阅读的
        # 格式问题，报错只会淹没真正的段落问题。
        if not paragraph.text.strip() and not para_contains_math(paragraph):
            return
        cfg = self.pydantic_config
        if cfg.alignment is None:
            return

        style = style_diff.ParagraphStyle.from_config(cfg)
        skip = self._para_checks_to_skip()
        has_runs = bool(paragraph.runs)

        if p:
            issues = self._paragraph_issues(style, skip)
            if issues and has_runs:
                self.add_comment(
                    doc=doc,
                    runs=paragraph.runs,
                    text=style_diff.ParagraphStyle.to_string(
                        issues, target=self.NODE_LABEL
                    ),
                )
            return

        style.apply_to_paragraph(paragraph, skip=skip)
        # apply 后再次 diff，只报告修正失败的残留差异
        remaining = self._paragraph_issues(style, skip)
        if remaining and has_runs:
            self.add_comment(
                doc=doc,
                runs=paragraph.runs,
                text=style_diff.ParagraphStyle.to_string(
                    remaining, target=self.NODE_LABEL
                ),
            )

    def _paragraph_issues(self, style, skip: set[str]) -> list:
        """当前段落相对目标样式的差异，过滤掉本节点不适用的检查项。"""
        return [
            diff
            for diff in style.diff_from_paragraph(self.paragraph)
            if diff.diff_type not in skip
        ]

    def _para_checks_to_skip(self) -> set[str]:
        """子类可声明对当前段落不适用的段落检查项（如短行标题的首行缩进）。"""
        return set()

    def _handle_character_style(self, doc, rule_cfg, p: bool):  # noqa C901
        """默认字符样式检查/应用。配置需包含 chinese_font_name 等格式字段。"""
        paragraph = self.paragraph
        if paragraph is None or not paragraph.runs:
            return
        cfg = self.pydantic_config
        if cfg.chinese_font_name is None:
            return

        style = self._character_style(cfg)
        # 段内字号以占据最多字符的 run 为准：夹在正文中的短 run（参考文献
        # 角标、少量手工粘贴的字符）字号不同是常见现象，不应逐 run 报错。
        dominant_size = self._dominant_font_size(paragraph)
        for run in paragraph.runs:
            if not run.text.strip():
                continue
            minor_font = (
                dominant_size is not None and run_get_font_size_pt(run) != dominant_size
            )
            if p:
                diff = self._diff_run_style(style, run)
                if minor_font:
                    diff = [d for d in diff if d.diff_type != "font_size"]
                if diff:
                    self.add_comment(
                        doc=doc,
                        runs=run,
                        text=style_diff.CharacterStyle.to_string(
                            diff, target=self.NODE_LABEL
                        ),
                    )
                continue

            # 与 check 分支同源豁免：次要 run（上标角标等）的字号
            # 不强制拉平到正文字号，只补齐字体/颜色等其他样式
            apply_style = self._character_style(cfg, include_font_size=not minor_font)
            self._apply_run_style(apply_style, run)
            # apply 后再次 diff，只报告修正失败的残留差异
            remaining = self._diff_run_style(apply_style, run)
            if remaining:
                self.add_comment(
                    doc=doc,
                    runs=run,
                    text=style_diff.CharacterStyle.to_string(
                        remaining, target=self.NODE_LABEL
                    ),
                )

    @staticmethod
    def _character_style(cfg, *, include_font_size: bool = True):
        """由节点配置构造字符样式；``include_font_size=False`` 时豁免字号。"""
        return style_diff.CharacterStyle(
            font_name_cn=cfg.chinese_font_name,
            font_name_en=cfg.english_font_name,
            font_size=cfg.font_size if include_font_size else None,
            font_color=cfg.font_color,
            bold=cfg.bold,
            italic=cfg.italic,
            underline=cfg.underline,
        )

    @staticmethod
    def _dominant_font_size(paragraph) -> float | None:
        """段内占最多字符的字号；只有一种字号时返回 None（无需豁免）。"""
        lengths: dict[float, int] = {}
        for run in paragraph.runs:
            if run.text.strip():
                size = run_get_font_size_pt(run)
                lengths[size] = lengths.get(size, 0) + len(run.text.strip())
        if len(lengths) <= 1:
            return None
        return max(lengths, key=lengths.get)

    def _diff_run_style(self, cstyle, run) -> list:
        """字符样式差异；内容级强调受保护时过滤 bold/italic/underline。"""
        return self._filter_emphasis(
            cstyle.diff_from_run(run), self._keep_inline_emphasis()
        )

    def _apply_run_style(self, cstyle, run) -> list:
        """应用字符样式；受保护的强调在 apply 后恢复原值。

        自定义 ``_base`` 也应通过本方法应用字符样式，否则 protected_inline
        不生效（例如摘要正文的加粗会被样式拉平）。
        """
        keep = self._keep_inline_emphasis()
        saved = {k: getattr(run, k) for k in _EMPHASIS_DIFF_TYPES} if keep else None
        # 应用模式：字号等列表值统一落首项，文档收敛到唯一规范
        diffs = cstyle.apply_to_run(run, canonical=True)
        if saved is not None:
            for key, value in saved.items():
                setattr(run, key, value)
            diffs = self._filter_emphasis(diffs, keep)
        return diffs

    def _keep_inline_emphasis(self) -> bool:
        """内容级强调是否受保护（YAML 显式声明 bold/italic/underline 时不保护）。"""
        if not self.protected_inline:
            return False
        yaml_config = self._yaml_config or {}
        return not any(key in yaml_config for key in _EMPHASIS_DIFF_TYPES)

    @staticmethod
    def _filter_emphasis(diffs: list, keep: bool) -> list:
        if not keep:
            return diffs
        return [d for d in diffs if d.diff_type not in _EMPHASIS_DIFF_TYPES]
