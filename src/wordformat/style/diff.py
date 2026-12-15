#! /usr/bin/env python
# @Time    : 2026/1/12 10:46
# @Author  : afish
# @File    : style.py
import dataclasses
from dataclasses import dataclass
from typing import Any

from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.text.paragraph import Paragraph
from docx.text.run import Run
from loguru import logger

from wordformat.config.loader import get_config
from wordformat.style.reader import (
    paragraph_get_line_spacing,
    paragraph_get_page_break_before,
    run_get_font_bold,
    run_get_font_color,
    run_get_font_italic,
    run_get_font_name,
    run_get_font_name_en,
    run_get_font_size_pt,
    run_get_font_underline,
)
from wordformat.utils import has_chinese

from .comments import CHAR_DIFF_LABELS, PARA_DIFF_LABELS
from .defs import (
    Alignment,
    BuiltInStyle,
    FirstLineIndent,
    FontColor,
    FontName,
    FontSize,
    LeftIndent,
    LineSpacing,
    LineSpacingRule,
    RightIndent,
    SpaceAfter,
    SpaceBefore,
)


@dataclass
class WarningConfig:
    """Warning toggle; field name = diff_type.  Overridable via YAML style_checks_warning."""

    bold: bool = True
    italic: bool = True
    underline: bool = True
    font_size: bool = True
    font_name_cn: bool = False
    font_name_en: bool = False
    font_color: bool = False

    alignment: bool = True
    space_before: bool = True
    space_after: bool = True
    line_spacing: bool = True
    line_spacing_rule: bool = True
    left_indent: bool = True
    right_indent: bool = True
    first_line_indent: bool = True
    page_break_before: bool = True
    # Word 样式名只反映模板用法：大量中文论文用“正文/普通”样式 + 直接格式，
    # 命中 Heading 1 之类的样式名并不等于排版错误，默认不作为判定项。
    builtin_style_name: bool = False


_warnings: WarningConfig | None = None


# 旧 key → 新 key 映射，兼容历史 YAML 配置
_WARNING_KEY_MAP = {
    "font_name": "font_name_cn",
    "line_spacingrule": "line_spacing_rule",
}


def _load_warnings() -> WarningConfig:
    global _warnings
    if _warnings is not None:
        return _warnings
    try:
        cfg = get_config().get("style_checks_warning", {})
    except RuntimeError:
        cfg = {}
    # 兼容旧 key 名
    for old, new in _WARNING_KEY_MAP.items():
        if old in cfg and new not in cfg:
            cfg[new] = cfg.pop(old)
    _warnings = WarningConfig(**{**dataclasses.asdict(WarningConfig()), **cfg})
    return _warnings


def reset_warnings_cache() -> None:
    """失效告警配置缓存：长驻服务每次运行开头调用，
    避免首个请求的配置永久决定后续所有请求的告警阈值。"""
    global _warnings
    _warnings = None


def _pt_to_label(pt: float) -> str:
    """磅值 → 中文标签。精确匹配显示字号，否则直接显示 Xpt。"""
    return FontSize._LABEL_MAP_REVERSE.get(pt, f"{pt}pt")


def _format_char_value(diff_type: str, value) -> str:
    """将字符 diff 的值格式化为可读文本。"""
    if diff_type == "bold":
        return "加粗" if value else "不加粗"
    if diff_type == "italic":
        return "斜体" if value else "非斜体"
    if diff_type == "underline":
        return "有下划线" if value else "无下划线"
    if diff_type == "font_size" and isinstance(value, (int, float)):
        return _pt_to_label(float(value))
    return str(value)


def _line_spacing_label(val) -> str:
    return LineSpacingRule._LABEL_MAP_REVERSE.get(val, str(val))


def _alignment_label(val) -> str:
    return Alignment._LABEL_MAP_REVERSE.get(val, str(val))


def _format_para_value(diff_type: str, value) -> str:
    """将段落 diff 的值格式化为可读文本。"""
    if value is None:
        return "未设置"
    if diff_type == "page_break_before":
        return "分页" if value else "不分页"
    if diff_type == "line_spacing_rule":
        try:
            return _line_spacing_label(int(value))
        except (ValueError, TypeError):
            return str(value)
    if diff_type == "alignment":
        try:
            return _alignment_label(int(value))
        except (ValueError, TypeError):
            return str(value)
    if diff_type == "line_spacing":
        if isinstance(value, (int, float)):
            return f"{value}倍"
        return str(value)
    return str(value)


def _as_option_values(value) -> list:
    """配置值 → 候选值列表；列表表示“任一满足即可”的等价规范。"""
    if isinstance(value, (list, tuple)):
        return list(value)
    return [value]


# diff_type → CharacterStyle 属性名（force 模式下直接写入时使用）
_FORCE_FIELD_MAP = {
    "font_name_cn": "font_name_cn",
    "font_name_en": "font_name_en",
    "font_size": "font_size",
    "font_color": "font_color",
    "bold": "bold",
    "italic": "italic",
    "underline": "underline",
}


# Word 字号以半磅为单位，11.5pt 与 12pt(小四) 属同一档，不逐 run 报错
_FONT_SIZE_TOL_PT = 0.5


@dataclass
class DIFFResult:
    """
    用来保存段落差异

    Attributes:
        diff_type: 不同类别
        expected_value: 期待值
        current_value: 当前值
        comment: 评论
    """

    diff_type: str | None = None
    expected_value: Any = None
    current_value: Any = None
    comment: str | None = None
    level: int = 0

    def __str__(self):
        return self.comment or ""


class CharacterStyle:
    """字符样式类，用于定义 Word 文档中 Run 级别的文本格式。

    该类封装了常见的字符级格式属性，如字体名称、字号、颜色、加粗、斜体、下划线等，
    通常用于格式校验、自动修复或样式比对。所有字段均有默认值，符合中文文档常见排版规范。

    Attributes:
        font_name_cn (FontName): 字体名称（如黑体、宋体）。注意：中文字体需通过 `w:eastAsia` 属性设置。
        font_name_en (FontName): 字体名称（如Times New Roman）
        font_size (FontSize): 字号（如小四、四号等），内部以磅（pt）为单位存储。
        font_color (FontColor): 字体颜色，默认为黑色（RGB(0, 0, 0)）。
        bold (bool): 是否加粗。True 表示加粗，False 表示不加粗。
        italic (bool): 是否斜体。True 表示斜体，False 表示非斜体。
        underline (bool): 是否带下划线。True 表示有下划线，False 表示无下划线。
    """

    def __init__(
        self,
        font_name_cn: str | None = "宋体",
        font_name_en: str | None = "Times New Roman",
        font_size: str | float | None = "小四",
        font_color: str | tuple | None = "BLACK",
        bold: bool = False,
        italic: bool = False,
        underline: bool = False,
    ):
        # None 表示该属性不做校验（部分字段缺省的配置不应在构造时报错）
        self.font_name_cn: FontName | None = (
            FontName(font_name_cn) if font_name_cn is not None else None
        )
        self.font_name_en: FontName | None = (
            FontName(font_name_en) if font_name_en is not None else None
        )
        # YAML 可用列表声明等价字号（如 references.entry 的 [五号, 小四]），
        # 校验时任一命中即通过，修正时统一落到第一个值。
        self.font_size_options: list[FontSize] = (
            [FontSize(v) for v in _as_option_values(font_size)]
            if font_size is not None
            else []
        )
        self.font_size: FontSize | None = (
            self.font_size_options[0] if self.font_size_options else None
        )
        self.font_color: FontColor | None = (
            FontColor(font_color) if font_color is not None else None
        )
        # None 表示该属性不做校验（如英文摘要标题兼作论文题名，加粗与否因校而异）
        self.bold: bool | None = bold
        self.italic: bool = italic
        self.underline: bool = underline

    def diff_from_run(self, run: Run, canonical: bool = False) -> list[DIFFResult]:
        """检查 run 与目标字符样式的差异。

        canonical=False（检查）：字号列表表示等价规范，任一命中即通过。
        canonical=True（应用）：只认首项，run 必须收敛到列表第一个字号。
        """

        diffs = []

        # 1. 加粗（沿继承链：直接→字符样式→段落样式→docDefaults）
        bold = run_get_font_bold(run)
        if self.bold is not None and bold != self.bold:
            diffs.append(
                DIFFResult(
                    "bold",
                    self.bold,
                    bold,
                    f"期待{'加粗' if self.bold else '不加粗'};",
                    1,
                )
            )
        # 2. 斜体（沿继承链解析）
        italic = run_get_font_italic(run)
        if italic != self.italic:
            diffs.append(
                DIFFResult(
                    "italic",
                    self.italic,
                    italic,
                    f"期待{'斜体' if self.italic else '非斜体'};",
                    1,
                )
            )

        # 3. 下划线（沿继承链解析）
        underline = run_get_font_underline(run)
        if underline != self.underline:
            diffs.append(
                DIFFResult(
                    "underline",
                    self.underline,
                    underline,
                    f"期待{'有下划线' if self.underline else '无下划线'};",
                    1,
                )
            )

        # 4. 字号（列表表示等价规范，任一命中即可；半磅级偏差视为排版取整）
        current_size = run_get_font_size_pt(run)
        size_options = (
            self.font_size_options[:1] if canonical else self.font_size_options
        )
        if size_options and not any(
            abs(current_size - float(opt.rel_value)) <= _FONT_SIZE_TOL_PT
            for opt in size_options
        ):
            diffs.append(
                DIFFResult(
                    "font_size",
                    self.font_size,
                    current_size,
                    f"期待字号{str(self.font_size)};",
                    1,
                )
            )

        # 5. 字体颜色
        current_color = run_get_font_color(run)
        if self.font_color is not None and self.font_color != current_color:
            # current_color 为 None 表示使用了主题色（themeColor），rgb 只是猜测值
            color_display = (
                "主题色(不确定)" if current_color is None else str(current_color)
            )
            diffs.append(
                DIFFResult(
                    "font_color",
                    self.font_color,
                    current_color,
                    f"期待字体颜色{str(self.font_color)}，当前:{color_display};",
                    1,
                )
            )

        # 6. 东亚字体（仅当 run 含中文字符时才检查）
        font_name = run_get_font_name(run) or ""
        has_cjk = has_chinese(run.text)
        if (
            has_cjk
            and self.font_name_cn is not None
            and str(font_name).lower() != str(self.font_name_cn).lower()
        ):
            diffs.append(
                DIFFResult(
                    "font_name_cn",
                    self.font_name_cn,
                    font_name,
                    f"期待的中文字体:{str(self.font_name_cn)}",
                    1,
                )
            )
        # 7. 非东亚字体（沿继承链，含主题字体；未设置视为空）
        ascii_font = run_get_font_name_en(run) or ""
        if (
            self.font_name_en is not None
            and str(ascii_font).lower() != str(self.font_name_en).lower()
        ):
            diffs.append(
                DIFFResult(
                    "font_name_en",
                    self.font_name_en,
                    ascii_font,
                    f"期待的英文字体:{str(self.font_name_en)};",
                    1,
                )
            )

        return sorted(diffs, key=lambda x: x.level)

    def apply_to_run(  # noqa C901
        self,
        run: Run,
        only: set[str] | None = None,
        force: bool = False,
        canonical: bool = False,
    ):
        """将字符样式应用到 docx.Run 对象。

        Args:
            only: 仅处理这些 diff_type（如只应用显式配置的字段）；
                None 表示应用全部差异。
            force: 跳过差异判定，直接写入 only 指定的字段。用于“显式配置必须
                落到 run 上”的场景（如表格 cell_run），此时当前值恰好落在容差
                内也不应省略写入。
            canonical: 字号列表只认首项（应用模式），默认按等价规范判定。
        """
        if force:
            wanted = only if only is not None else set(_FORCE_FIELD_MAP)
            diffs = [
                DIFFResult(field, getattr(self, _FORCE_FIELD_MAP[field]), None, "")
                for field in wanted
                if field in _FORCE_FIELD_MAP
                and getattr(self, _FORCE_FIELD_MAP[field]) is not None
            ]
        else:
            diffs = self.diff_from_run(run, canonical=canonical)
            if only is not None:
                diffs = [d for d in diffs if d.diff_type in only]
        result = []
        for diff in diffs:
            tmp_str = ""
            match diff.diff_type:
                case "bold":
                    run.bold = diff.expected_value
                    tmp_str = (
                        f"加粗修正，原：{'加粗' if diff.current_value else '非加粗'};"
                    )
                case "italic":
                    run.italic = diff.expected_value
                    tmp_str = (
                        f"斜体修正，原：{'斜体' if diff.current_value else '非斜体'};"
                    )
                case "underline":
                    run.underline = diff.expected_value
                    tmp_str = f"下划线修正，原：{'有下划线' if diff.current_value else '无下划线'};"
                case "font_size":
                    if self.font_size is not None:
                        self.font_size.format(docx_obj=run)
                    tmp_str = f"字号修正:{str(self.font_size)};"
                case "font_color":
                    if self.font_color is not None:
                        self.font_color.format(docx_obj=run)
                    tmp_str = f"字体颜色修正:{str(self.font_color)};"
                case "font_name_cn":
                    if self.font_name_cn is not None:
                        self.font_name_cn.format(docx_obj=run)
                    tmp_str = f"中文字体修正：{str(self.font_name_cn)};"
                case "font_name_en":
                    if self.font_name_en is not None:
                        self.font_name_en.format(docx_obj=run)
                    tmp_str = f"英文字体修正：{str(self.font_name_en)};"
                case _:
                    logger.warning(f"未知的 diff_type: {diff.diff_type}")
            diff.comment = tmp_str
            result.append(diff)

        return result

    @staticmethod
    def to_string(
        value: list[DIFFResult], target: str = "", warnings: WarningConfig | None = None
    ) -> str:
        if warnings is None:
            warnings = _load_warnings()
        """将 DIFFResult 列表转为标准格式批注文本。"""
        from .comments import format_comment

        t = []
        for diff in value:
            diff_type = diff.diff_type or ""
            if not getattr(warnings, diff_type, True):
                continue
            prop = CHAR_DIFF_LABELS.get(diff_type, diff_type)
            actual = _format_char_value(diff_type, diff.current_value)
            standard = _format_char_value(diff_type, diff.expected_value)
            t.append(format_comment(target, prop, actual, standard))
        return "\n".join(t)


class ParagraphStyle:
    """段落样式类，用于定义 Word 文档中 Paragraph 级别的排版格式。

    该类封装了常见的段落级格式属性，包括对齐方式、段前/段后间距、行距规则与值、首行缩进、左右缩进及内置样式名称等，
    常用于文档格式校验、自动修复或与标准模板进行比对。所有字段均提供合理的默认值，
    符合中文公文、学术论文等正式文档的常见排版规范。

    Attributes:
        alignment (Alignment): 段落对齐方式，如左对齐、居中、两端对齐等。
        space_before (SpaceBefore): 段前间距，表示当前段落与上一段之间的垂直距离
                                        （支持“行”或物理单位如 pt/mm/cm）。
        space_after (SpaceAfter): 段后间距，表示当前段落与下一段之间的垂直距离（单位同上）。
        line_spacing (LineSpacing): 行距的具体数值，可为倍数（如 "1.5倍"）或物理单位（如 "20pt"）。
        line_spacingrule (LineSpacingRule): 行距规则类型，如单倍行距、1.5倍行距、固定值、最小值等。
        first_line_indent (FirstLineIndent): 首行缩进量（>0）或悬挂缩进（<0），
                                            常用于中文正文（如 "2字符"）。
        left_indent (LeftIndent): 左侧整体缩进，控制段落左侧边界位置。
        right_indent (RightIndent): 右侧整体缩进，控制段落右侧边界位置。
        builtin_style_name (BuiltInStyle): Word 内置段落样式名称（如 "Normal"、"Heading 1"），
                                            用于样式继承与识别。
    """

    def __init__(
        self,
        alignment: str | list[str] = "左对齐",
        space_before: str | list[str] = "0.5行",
        space_after: str | list[str] = "0.5行",
        line_spacing: str = "1.5倍",
        line_spacingrule: str | list[str] = "单倍行距",
        first_line_indent: str | list[str] = "0字符",
        right_indent: str = "0字符",
        left_indent: str = "0字符",
        builtin_style_name: str = "正文",
        page_break_before: bool | None = None,
    ):
        if page_break_before is not None and not isinstance(page_break_before, bool):
            raise TypeError("page_break_before 必须为布尔值或 null")
        alignment_values = _as_option_values(alignment)
        self.alignment: Alignment = Alignment(alignment_values[0])
        self.alignment_options: list[Alignment] = [
            Alignment(v) for v in alignment_values
        ]
        before_values = _as_option_values(space_before)
        self.space_before: SpaceBefore = SpaceBefore(before_values[0])
        self.space_before_options: list[SpaceBefore] = [
            SpaceBefore(v) for v in before_values
        ]
        after_values = _as_option_values(space_after)
        self.space_after: SpaceAfter = SpaceAfter(after_values[0])
        self.space_after_options: list[SpaceAfter] = [
            SpaceAfter(v) for v in after_values
        ]
        self.line_spacing: LineSpacing = LineSpacing(line_spacing)
        rule_values = _as_option_values(line_spacingrule)
        self.line_spacingrule: LineSpacingRule = LineSpacingRule(rule_values[0])
        self.line_spacingrule_options: list[LineSpacingRule] = [
            LineSpacingRule(v) for v in rule_values
        ]
        indent_values = _as_option_values(first_line_indent)
        self.first_line_indent: FirstLineIndent = FirstLineIndent(indent_values[0])
        # 列表 = 等价规范（如参考文献条目允许悬挂/无缩进两种排版）
        self.first_line_indent_options: list[FirstLineIndent] = [
            FirstLineIndent(v) for v in indent_values
        ]
        self.left_indent: LeftIndent = LeftIndent(left_indent)
        self.right_indent: RightIndent = RightIndent(right_indent)
        self.builtin_style_name: BuiltInStyle = BuiltInStyle(builtin_style_name)
        self.page_break_before: bool | None = page_break_before

    def apply_to_paragraph(  # noqa C901
        self, paragraph: Paragraph, skip: set[str] | None = None
    ) -> list[DIFFResult]:
        """将段落样式应用到 docx.Paragraph 对象，返回样式修正结果。

        skip: 本次不适用的 diff_type 集合（如短行标题的 first_line_indent）。

        配置里的列表是「任一满足即可」的等价规范：检查时全部合法，应用时
        文档只能落一个值，统一取首项（canonical 模式）。
        """
        skip = skip or set()
        # 先检测当前段落与目标样式的差异
        diffs = self.diff_from_paragraph(paragraph, canonical=True)
        result = []

        # 第一步：先应用 builtin_style_name（样式赋值会重置对齐、缩进等，
        # 必须在设置其他格式之前执行，否则后续显式设置会被样式覆盖）
        for diff in diffs:
            if diff.diff_type == "builtin_style_name":
                self.builtin_style_name.format(docx_obj=paragraph)
                result.append(
                    DIFFResult(
                        diff_type="builtin_style_name",
                        expected_value=str(self.builtin_style_name),
                        current_value="已应用",
                    )
                )

        # 第二步：应用其他段落格式（对齐、缩进、间距等）
        # 段前分页在样式应用后单独重新判定，避免样式切换覆盖已写入的值
        for diff in diffs:
            if (
                diff.diff_type == "builtin_style_name"
                or diff.diff_type == "page_break_before"
                or diff.diff_type in skip
            ):
                continue
            tmp_str = ""
            match diff.diff_type:
                case "alignment":
                    self.alignment.format(docx_obj=paragraph)
                    tmp_str = f"对齐方式修正：{str(self.alignment)};"
                case "space_before":
                    self.space_before.format(docx_obj=paragraph, spacing_type="before")
                    tmp_str = f"段前间距修正：{str(self.space_before)};"
                case "space_after":
                    self.space_after.format(docx_obj=paragraph, spacing_type="after")
                    tmp_str = f"段后间距修正：{str(self.space_after)};"
                case "line_spacing_rule":
                    self.line_spacingrule.format(docx_obj=paragraph)
                    tmp_str = f"间距修正：{str(self.line_spacingrule)};"
                case "line_spacing":
                    self.line_spacing.format(docx_obj=paragraph)
                    tmp_str = f"行距修正：{str(self.line_spacing)};"
                case "left_indent":
                    self.left_indent.format(docx_obj=paragraph, indent_type="R")
                    tmp_str = f"左缩进修正：{str(self.left_indent)};"
                case "right_indent":
                    self.right_indent.format(docx_obj=paragraph, indent_type="X")
                    tmp_str = f"右缩进修正：{str(self.right_indent)};"
                case "first_line_indent":
                    self.first_line_indent.format(docx_obj=paragraph)
                    tmp_str = f"首行缩进修正;{str(self.first_line_indent)};"  # noqa E501
                case _:
                    # 替换原异常抛出，改用日志记录未知类型，避免程序中断
                    logger.warning(
                        f"未知的段落样式diff_type: {diff.diff_type}，跳过该样式修正"
                    )
                    continue
            # 更新差异项的评论为修正日志，加入结果列表
            diff.comment = tmp_str
            result.append(diff)
        # 更换内置样式后，继承来的段前分页状态可能已改变，重新判定后写入
        if self.page_break_before is not None and "page_break_before" not in skip:
            page_break_diff = self._diff_page_break_before(paragraph)
            if page_break_diff is not None:
                paragraph.paragraph_format.page_break_before = self.page_break_before
                page_break_diff.comment = "已修正段前分页"
                result.append(page_break_diff)
        # 返回所有修正结果，便于外部查看/记录
        return result

    def _option_values(self, canonical: bool) -> tuple[list, list, list, list, list]:
        """各段落属性的候选值。

        检查模式返回全部等价规范（任一命中即通过）；应用模式只返回首项，
        保证文档收敛到配置里的第一个值。
        """
        if canonical:
            return (
                [self.alignment],
                [self.space_before],
                [self.space_after],
                [self.line_spacingrule],
                [self.first_line_indent],
            )
        return (
            self.alignment_options,
            self.space_before_options,
            self.space_after_options,
            self.line_spacingrule_options,
            self.first_line_indent_options,
        )

    def diff_from_paragraph(  # noqa: C901
        self, paragraph: Paragraph, canonical: bool = False
    ) -> list[DIFFResult]:
        """检查当前段落样式与给定段落样式的差异。

        canonical=False（检查）：列表值表示「任一满足即可」，命中任一项即通过。
        canonical=True（应用）：只认首项，文档必须收敛到列表的第一个值。
        """
        if not paragraph:
            return []
        (
            alignment_options,
            before_options,
            after_options,
            rule_options,
            indent_options,
        ) = self._option_values(canonical)
        diffs = []
        # 对齐方式（未设置 → 继承自样式/文档默认，不报告）
        alignment = self.alignment.get_from_paragraph(paragraph)
        if alignment is not None and not any(
            opt == alignment for opt in alignment_options
        ):
            diffs.append(
                DIFFResult(
                    "alignment",
                    self.alignment,
                    alignment,
                    f"对齐方式期待{str(self.alignment)};",
                    0,
                )
            )
        # 段前间距（未显式设置/继承链无值 → 视为未规定，不报告）
        space_before = self.space_before.get_from_paragraph(paragraph)
        if space_before is not None and not any(
            opt == space_before for opt in before_options
        ):
            diffs.append(
                DIFFResult(
                    "space_before",
                    self.space_before,
                    space_before,
                    f"段前间距期待{str(self.space_before)};",
                    1,
                )
            )
        # 段后间距（未设置 → 不报告）
        space_after = self.space_after.get_from_paragraph(paragraph)
        if space_after is not None and not any(
            opt == space_after for opt in after_options
        ):
            diffs.append(
                DIFFResult(
                    "space_after",
                    self.space_after,
                    space_after,
                    f"段后间距期待{str(self.space_after)};",
                    1,
                )
            )
        # 行距选项（未设置 → 不报告；显式多倍行距才参与比较）
        linespacingrule = self.line_spacingrule.get_from_paragraph(paragraph)
        line_spacing_value = paragraph_get_line_spacing(paragraph)
        line_spacing_unset = (
            linespacingrule == WD_LINE_SPACING.MULTIPLE and line_spacing_value is None
        )
        if not line_spacing_unset and not any(
            opt == linespacingrule for opt in rule_options
        ):
            diffs.append(
                DIFFResult(
                    "line_spacing_rule",
                    self.line_spacingrule,
                    linespacingrule,
                    f"行距选项期待{str(self.line_spacingrule)};",
                    2,
                )
            )
        # 行距（未设置 → 不报告）
        line_spacing = self.line_spacing.get_from_paragraph(paragraph)
        if line_spacing is not None and self.line_spacing != line_spacing:
            diffs.append(
                DIFFResult(
                    "line_spacing",
                    self.line_spacing,
                    line_spacing,
                    f"行距期待{str(self.line_spacing)};",
                    3,
                )
            )
        # 首行缩进（居中对齐时缩进无视觉意义，且常从正文样式继承，不检查）
        centered = (
            alignment == WD_ALIGN_PARAGRAPH.CENTER
            or self.alignment.rel_value == WD_ALIGN_PARAGRAPH.CENTER
        )
        first_line_indent = self.first_line_indent.get_from_paragraph(paragraph)
        if not centered and not any(opt == first_line_indent for opt in indent_options):
            diffs.append(
                DIFFResult(
                    "first_line_indent",
                    self.first_line_indent,
                    first_line_indent,
                    f"首行缩进期待{str(self.first_line_indent)};",
                    1,
                )
            )
        # 缩进：文本之前（None = 未设置，视为0）
        left_indent = self.left_indent.get_from_paragraph(paragraph) or 0
        if self.left_indent != left_indent:
            diffs.append(
                DIFFResult(
                    "left_indent",
                    self.left_indent,
                    left_indent,
                    f"文本之前缩进期待{str(self.left_indent)};",
                    1,
                )
            )
        # 文本之后缩进（None = 未设置，视为0）
        right_indent = self.right_indent.get_from_paragraph(paragraph) or 0
        if self.right_indent != right_indent:
            diffs.append(
                DIFFResult(
                    "right_indent",
                    self.right_indent,
                    right_indent,
                    f"文本之后缩进期待{str(self.right_indent)};",
                    1,
                )
            )
        # 样式
        builtin_style_name = self.builtin_style_name.get_from_paragraph(paragraph)
        if self.builtin_style_name != builtin_style_name:
            diffs.append(
                DIFFResult(
                    "builtin_style_name",
                    self.builtin_style_name,
                    builtin_style_name,
                    f"样式期待{str(self.builtin_style_name)};",
                    0,
                )
            )
        # 段前分页（None = 不检查/不修改）
        page_break_diff = self._diff_page_break_before(paragraph)
        if page_break_diff is not None:
            diffs.append(page_break_diff)
        return sorted(diffs, key=lambda x: x.level)

    def _diff_page_break_before(self, paragraph: Paragraph) -> DIFFResult | None:
        """段前分页差异；配置为 None 表示不检查也不修改。"""
        if self.page_break_before is None:
            return None
        current = paragraph_get_page_break_before(paragraph)
        if current == self.page_break_before:
            return None
        return DIFFResult("page_break_before", self.page_break_before, current)

    @staticmethod
    def to_string(
        value: list[DIFFResult], target: str = "", warnings: WarningConfig | None = None
    ) -> str:
        """将 DIFFResult 列表转为标准格式批注文本。"""
        if warnings is None:
            warnings = _load_warnings()
        from .comments import format_comment

        t = []
        for diff in value:
            diff_type = diff.diff_type or ""
            if not getattr(warnings, diff_type, True):
                continue
            prop = PARA_DIFF_LABELS.get(diff_type, diff_type)
            actual = _format_para_value(diff_type, diff.current_value)
            standard = _format_para_value(diff_type, diff.expected_value)
            t.append(format_comment(target, prop, actual, standard))
        return "\n".join(t)

    @classmethod
    def from_config(cls, config: Any) -> "ParagraphStyle":
        """
        从任意具有兼容字段的对象（如 Pydantic 模型）自动构建 ParagraphStyle。
        只需对象包含以下属性（可选，缺失则用默认值）：
          alignment, space_before, space_after, line_spacing,
          line_spacingrule, first_line_indent, left_indent,
          right_indent, builtin_style_name, page_break_before
        """
        # 定义需要的字段名（与 __init__ 参数一致）
        fields = [
            "alignment",
            "space_before",
            "space_after",
            "line_spacing",
            "line_spacingrule",
            "first_line_indent",
            "left_indent",
            "right_indent",
            "builtin_style_name",
            "page_break_before",
        ]

        kwargs = {}
        for field in fields:
            value = (
                config.get(field)
                if isinstance(config, dict)
                else getattr(config, field, None)
            )
            if value is not None:
                kwargs[field] = value

        return cls(**kwargs)
