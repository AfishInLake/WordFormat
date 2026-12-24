"""流水线阶段：在格式化开始前统一修正文档样式定义（仅 apply 模式）。

同名样式可能被多个节点复用，只写入取值一致的字段；冲突字段由各节点的
直接格式保证，避免某一节点的缩进/字体泄漏给其他段落。Normal 是表格单元格、
页眉页脚、题注等的公共基样式，不修改其定义本身。
"""

from __future__ import annotations

from typing import TYPE_CHECKING

from docx.document import Document as DocumentObject
from docx.shared import Pt, RGBColor

from wordformat.config.dotdict import first_option
from wordformat.config.models import NodeConfigRoot
from wordformat.log_config import logger
from wordformat.style.defaults import IndentSide
from wordformat.style.defs import (
    Alignment,
    FirstLineIndent,
    FontColor,
    FontSize,
    LeftIndent,
    LineSpacing,
    LineSpacingRule,
    RightIndent,
    SpaceAfter,
    SpaceBefore,
    ensure_style_exists,
)
from wordformat.style.writer import SetFirstLineIndent, SetIndent, SetSpacing
from wordformat.style.xml_ops import ensure_pPr, ensure_rPr, rPr_set_font

if TYPE_CHECKING:
    from .context import FormatContext


class StyleDefinitionFixStage:
    """修正样式定义（仅 apply 模式）"""

    def _fix_style_run_properties(self, style, cfg, style_name: str):
        """修正样式定义中的字符格式属性。

        python-docx 的 Style.font API 覆盖 size/color/bold/italic/underline，
        但 eastAsia 字体名需通过 XML 设置（Font 类不支持该属性）。
        """
        self._set_style_font_name(style, cfg)
        self._set_style_font_size(style, cfg, style_name)
        self._set_style_font_color(style, cfg, style_name)

        for attr_name in ("bold", "italic", "underline"):
            value = getattr(cfg, attr_name, None)
            if value is not None:
                setattr(style.font, attr_name, value)

    @staticmethod
    def _set_style_font_name(style, cfg) -> None:
        """字体名：西文用 style.font.name，东亚用 XML（python-docx 不支持 eastAsia）。"""
        cn_name = getattr(cfg, "chinese_font_name", None)
        en_name = getattr(cfg, "english_font_name", None)
        if not (cn_name or en_name):
            return
        rpr = ensure_rPr(style.element)
        rPr_set_font(rpr, cn_name=cn_name, en_name=en_name)

    @staticmethod
    def _set_style_font_size(style, cfg, style_name: str) -> None:
        # 列表值表示“任一满足即可”，样式定义只能落一个值 → 取首项
        font_size = first_option(getattr(cfg, "font_size", None))
        if font_size is None:
            return
        try:
            style.font.size = Pt(FontSize(font_size).rel_value)
        except Exception as e:
            logger.warning(
                f"设置样式 '{style_name}' 字号失败: {e}（配置值: {font_size!r}）"
            )

    @staticmethod
    def _set_style_font_color(style, cfg, style_name: str) -> None:
        font_color = first_option(getattr(cfg, "font_color", None))
        if font_color is None:
            return
        try:
            rgb = FontColor(font_color).rel_value
            style.font.color.rgb = RGBColor(*rgb)
        except Exception as e:
            logger.warning(
                f"设置样式 '{style_name}' 颜色失败: {e}（配置值: {font_color!r}）"
            )

    def _fix_style_paragraph_properties(self, style, cfg, style_name: str):
        """修正样式定义中的段落格式属性。

        优先使用 python-docx 的 style.paragraph_format API（对齐、行距）。
        行单位（段前/段后间距）和字符单位（缩进）因 python-docx 不支持，
        回退到 XML 操作。
        """
        self._set_style_alignment(style, cfg, style_name)
        self._set_style_line_spacing(style, cfg, style_name)

        p_pr = ensure_pPr(style.element)
        self._set_style_spacing(p_pr, cfg, style_name)
        self._set_style_indents(p_pr, cfg, style_name)

    @staticmethod
    def _set_style_alignment(style, cfg, style_name: str) -> None:
        alignment = first_option(getattr(cfg, "alignment", None))
        if alignment is None:
            return
        try:
            style.paragraph_format.alignment = Alignment(alignment).rel_value
        except Exception as e:
            logger.warning(
                f"设置样式 '{style_name}' 对齐方式失败: {e}（配置值: {alignment!r}）"
            )

    @staticmethod
    def _set_style_line_spacing(style, cfg, style_name: str) -> None:
        line_spacing_rule = first_option(getattr(cfg, "line_spacingrule", None))
        if line_spacing_rule is None:
            return
        try:
            rule = LineSpacingRule(line_spacing_rule)
            style.paragraph_format.line_spacing_rule = rule.rel_value
            line_spacing = first_option(getattr(cfg, "line_spacing", None))
            if line_spacing is None:
                logger.warning(
                    f"样式 '{style_name}' 设置了 line_spacingrule 但未设置 line_spacing，已跳过行距"
                )
                return
            spacing = LineSpacing(line_spacing)
            if spacing.rel_unit == "pt":
                style.paragraph_format.line_spacing = Pt(spacing.rel_value)
            else:
                style.paragraph_format.line_spacing = spacing.rel_value
        except Exception as e:
            logger.warning(f"设置样式 '{style_name}' 行距失败: {e}")

    @staticmethod
    def _set_style_spacing(p_pr, cfg, style_name: str) -> None:
        """段前/段后间距（仅支持行单位，需 XML）。"""
        for attr_name, value_cls, spacing_type in (
            ("space_before", SpaceBefore, "before"),
            ("space_after", SpaceAfter, "after"),
        ):
            val = first_option(getattr(cfg, attr_name, None))
            if val is None:
                continue
            try:
                spacing = value_cls(val)
                if spacing.rel_unit == "hang":
                    SetSpacing._set_hang_on_pPr(p_pr, spacing_type, spacing.rel_value)
                else:
                    logger.warning(
                        f"样式 '{style_name}' {attr_name} 使用了 '{spacing.rel_unit}' 单位，"
                        f"样式定义仅支持'行'单位，已跳过"
                    )
            except Exception as e:
                logger.warning(
                    f"设置样式 '{style_name}' {attr_name} 失败: {e}（配置值: {val!r}）"
                )

    @staticmethod
    def _set_style_indents(p_pr, cfg, style_name: str) -> None:
        """首行缩进与左右缩进（仅支持字符单位，需 XML）。"""
        first_line_indent = first_option(getattr(cfg, "first_line_indent", None))
        if first_line_indent is not None:
            try:
                indent = FirstLineIndent(first_line_indent)
                if indent.rel_unit == "char":
                    SetFirstLineIndent._clear_ind_on_pPr(p_pr)
                    SetFirstLineIndent._set_char_on_pPr(p_pr, indent.rel_value)
                else:
                    logger.warning(
                        f"样式 '{style_name}' first_line_indent 使用了 '{indent.rel_unit}' 单位，"
                        f"样式定义仅支持'字符'单位，已跳过"
                    )
            except Exception as e:
                logger.warning(
                    f"设置样式 '{style_name}' first_line_indent 失败: {e}"
                    f"（配置值: {first_line_indent!r}）"
                )

        for attr_name, value_cls, indent_type in (
            ("left_indent", LeftIndent, IndentSide.LEFT),
            ("right_indent", RightIndent, IndentSide.RIGHT),
        ):
            val = first_option(getattr(cfg, attr_name, None))
            if val is None:
                continue
            try:
                indent = value_cls(val)
                if indent.rel_unit == "char":
                    SetIndent._set_char_on_pPr(p_pr, indent_type, indent.rel_value)
                else:
                    logger.warning(
                        f"样式 '{style_name}' {attr_name} 使用了 '{indent.rel_unit}' 单位，"
                        f"样式定义仅支持'字符'单位，已跳过"
                    )
            except Exception as e:
                logger.warning(
                    f"设置样式 '{style_name}' {attr_name} 失败: {e}（配置值: {val!r}）"
                )

    def _fix_all_style_definitions(self, document: DocumentObject, config_model):
        """在格式化开始前，统一修正文档中所有使用的样式定义。

        遍历配置中所有段（body_text、headings、abstract、figures、tables、
        references、acknowledgements 等），收集唯一的 builtin_style_name
        及其在所有节点间一致的格式字段，然后修正样式定义。

        修正内容：
        1. 字符格式：中英文字体、字号、颜色（清除主题色）、加粗、斜体、下划线
        2. 段落格式：对齐方式
        3. 确保样式定义存在（不存在则创建）

        注意：
        - 同名样式被多个节点复用时，只应用取值一致的字段，冲突字段由
          各节点的直接格式保证，避免把某一节点的缩进/字体泄漏给其他段落。
        - Normal 是表格单元格、页眉页脚、题注等的公共基样式，正文/参考
          文献/致谢对它的配置通常互相冲突；写入任一份都会污染这些未显式
          覆盖的段落，因此不修改 Normal 定义本身。
        """
        for style_name, cfg in config_model.collect_style_configs().items():
            if style_name == "Normal":
                logger.debug("跳过共享基样式定义修正: Normal")
                continue

            ensure_style_exists(document, style_name)
            try:
                style = document.styles[style_name]
            except KeyError:
                logger.warning(f"样式 '{style_name}' 创建失败，跳过修正")
                continue

            # collect_style_configs 返回普通 dict；转成支持点号访问的容器，
            # 否则 getattr(cfg, ...) 全部取到 None，修正会静默失效。
            cfg_view = NodeConfigRoot()
            cfg_view.update(cfg)
            self._fix_style_run_properties(style, cfg_view, style_name)
            self._fix_style_paragraph_properties(style, cfg_view, style_name)
            logger.debug(f"已修正样式定义: {style_name}")

    def process(self, ctx: FormatContext) -> FormatContext:
        assert ctx.document is not None, "文档尚未加载"
        if not ctx.check:
            self._fix_all_style_definitions(ctx.document, ctx.config_model)
        return ctx
