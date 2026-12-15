#! /usr/bin/env python
# @Time    : 2026/1/26 10:34
# @Author  : afish
# @File    : style_enmu.py
import re
from abc import abstractmethod
from enum import Enum
from typing import Any, Callable, Optional, Tuple, cast

import webcolors
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.shared import Pt, RGBColor
from docx.text.paragraph import Paragraph
from docx.text.run import Run
from loguru import logger

from wordformat.style.defaults import (
    FIRST_LINE_INDENT_TOLERANCE_CHARS,
    INDENT_TOLERANCE_CHARS,
)
from wordformat.style.reader import (
    GetIndent,
    paragraph_get_alignment,
    paragraph_get_builtin_style_name,
    paragraph_get_first_line_indent,
    paragraph_get_line_spacing,
    paragraph_get_line_spacing_rule,
    paragraph_get_space_after,
    paragraph_get_space_before,
)
from wordformat.style.units import extract_unit_from_string
from wordformat.style.writer import (
    SetFirstLineIndent,
    SetIndent,
    SetLineSpacing,
    SetSpacing,
    run_set_font_name,
)


class UnitEnumMeta(type):
    """
    枚举元类：解析Meta类中的单位函数，绑定到枚举类
    """

    _meta_funcs: dict[str, Any] = {}

    def __new__(cls, name: str, bases: tuple, attrs: dict):
        # 1. 收集父类已有的 _meta_funcs
        inherited_meta_funcs = {}
        for base in bases:
            if hasattr(base, "_meta_funcs"):
                inherited_meta_funcs.update(base._meta_funcs)

        # 2. 提取当前类 Meta 中的新函数
        current_meta_funcs = {}
        if "Meta" in attrs:
            meta_cls = attrs.pop("Meta")
            for attr_name, attr_value in meta_cls.__dict__.items():
                if not attr_name.startswith("_") and callable(attr_value):
                    current_meta_funcs[attr_name] = attr_value

        # 3. 合并：子类可以覆盖父类
        final_meta_funcs = {**inherited_meta_funcs, **current_meta_funcs}

        # 4. 创建类
        enum_cls = super().__new__(cls, name, bases, attrs)
        enum_cls._meta_funcs = final_meta_funcs

        return enum_cls


class UnitLabelEnum(metaclass=UnitEnumMeta):
    """
    带有单位的枚举类
    可以实现自动处理单位问题
    """

    _LABEL_MAP = {}
    _meta_funcs: dict[str, Any] = {}
    value: Any
    original_unit: str | None
    unit_ch: str | None
    _rel_value: Any
    _rel_unit: str | None
    extract_unit_result: Any

    @classmethod
    def _missing_(cls, value):
        """处理非预定义枚举值（如自定义样式名、任意字体名）。"""
        member = object.__new__(cls)
        member_any = cast("Any", member)
        member_any._name_ = str(value)
        member_any._value_ = value
        member.__init__(value)
        return member

    def __init__(self, value):
        self.value = value
        self.original_unit = None
        self.unit_ch = None
        self._rel_value = None
        self._rel_unit = None
        self.extract_unit_result = None
        if self.__class__._meta_funcs:
            self.split_unit()

    def split_unit(self):
        """
        将带单位的值拆分为数值和单位
        """
        result = self.extract_unit_result = extract_unit_from_string(str(self.value))
        self.original_unit = result.original_unit
        self.unit_ch = result.unit_ch
        self._rel_unit = result.standard_unit
        self._rel_value = result.value

    @property
    def rel_value(self):
        """
        真实值
        优先级：
            UnitResult
            _LABEL_MAP
            原始值
        Returns:
            返回枚举类型真实值
        """
        if self._rel_value is not None:
            return self._rel_value
        # 直接访问类的_LABEL_MAP属性
        if hasattr(self.__class__, "_LABEL_MAP"):
            label_map = self.__class__._LABEL_MAP
            if self.value in label_map:
                self._rel_value = label_map[self.value]
                return self._rel_value
        # 如果没有找到映射，返回原始值
        self._rel_value = self.value
        return self._rel_value

    @rel_value.setter
    def rel_value(self, value):
        self._rel_value = value

    @property
    def rel_unit(self):
        return self._rel_unit

    def base_set(self, docx_obj, **kwargs):
        """
        对于直接设置的属性，应该是直接设置
        示例：
            docx_obj.attr = self.value
            这里赋值原始值
        """
        logger.debug(f"{self.__class__.__name__} 没有实现 base_set 方法")

    def function_map(self) -> Optional[Callable]:
        """
        需要子类根据unit返回指定函数
        Returns:
            function 返回一个可迭代对象，由 format 调用
        """
        if self._rel_unit is None:
            return None
        return self._meta_funcs.get(self._rel_unit, None)

    def format(self, docx_obj: Paragraph | Run, **kwargs):
        """格式化"""
        # 先从meta_funcs中获取对应的函数
        fun = self.function_map()
        # 如果为空就调用子类继承的方法
        if fun is None:
            return self.base_set(docx_obj, **kwargs)
        if isinstance(docx_obj, Paragraph):
            return fun(paragraph=docx_obj, value=self.rel_value, **kwargs)
        else:
            return fun(run=docx_obj, value=self.rel_value, **kwargs)

    @abstractmethod
    def get_from_paragraph(self, paragraph: Paragraph):
        """
        从段落对象中提取当前实际值（与 self.rel_unit 单位一致）
        子类必须实现
        """
        raise NotImplementedError

    def __str__(self):
        return self.value

    def __eq__(self, other):
        if isinstance(other, self.__class__):
            return self.rel_value == other.rel_value
        if isinstance(self.rel_value, str):
            return str(self.rel_value).lower() == str(other).lower()
        if other is None:
            return self.rel_value == 0
        return self.rel_value == other


class ChineseFontType(str, Enum):
    """中文字体枚举，可在 Pydantic 模型和运行时代码中统一使用。"""

    SONG_TI = "宋体"
    HEI_TI = "黑体"
    KAI_TI = "楷体"
    FANG_SONG = "仿宋"
    WEI_RUAN_YA_HEI = "微软雅黑"
    HAN_YI_XIAO_BIAO_SONG = "汉仪小标宋"

    def __str__(self) -> str:
        return self.value


class FontName(UnitLabelEnum):
    """
    常用中英文字体枚举。
    使用示例：
        font = FontName.SIM_SUN  # '宋体'
        style = ParagraphStyle(font_name=font)
    """

    def is_chinese(self, value: str):
        return value in [member.value for member in ChineseFontType]

    def base_set(self, docx_obj: Run, **kwargs):
        """设置无单位属性"""
        if self.is_chinese(self.value):
            run_set_font_name(run=docx_obj, font_name=self.value)
        else:
            docx_obj.font.name = self.value


class FontSize(UnitLabelEnum):
    """
    常用中文字档字号（单位：磅 / pt）。

    示例：
        size = FontSize.XIAO_SI  # 12
        run.font.size = Pt(size)
    """

    CHU_HAO = "初号"
    XIAO_CHU = "小初"
    YI_HAO = "一号"
    XIAO_YI = "小一"
    ER_HAO = "二号"
    XIAO_ER = "小二"
    SAN_HAO = "三号"
    XIAO_SAN = "小三"
    SI_HAO = "四号"
    XIAO_SI = "小四"
    WU_HAO = "五号"
    XIAO_WU = "小五"
    LIU_HAO = "六号"
    XIAO_LIU = "小六"
    QI_HAO = "七号"
    BA_HAO = "八号"

    _LABEL_MAP = {
        "初号": 42,
        "小初": 36,
        "一号": 26,
        "小一": 24,
        "二号": 22,
        "小二": 18,
        "三号": 16,
        "小三": 15,
        "四号": 14,
        "小四": 12,
        "五号": 10.5,
        "小五": 9,
        "六号": 7.5,
        "小六": 6.5,
        "七号": 5.5,
        "八号": 5,
    }
    _LABEL_MAP_REVERSE = {v: k for k, v in _LABEL_MAP.items()}

    @property
    def rel_value(self):
        """字号值：标签（"小四"）→ _LABEL_MAP，"12pt" → 解析，裸数字 → float。"""
        if self._rel_value is not None:
            return self._rel_value
        if self.value in self._LABEL_MAP:
            return self._LABEL_MAP[self.value]
        result = extract_unit_from_string(str(self.value))
        if result.is_valid and result.value is not None:
            return result.value
        try:
            return float(self.value)
        except (ValueError, TypeError):
            raise ValueError(f"无效的字号: '{self.value}'") from None

    @rel_value.setter
    def rel_value(self, value):
        self._rel_value = value

    def base_set(self, docx_obj: Run, **kwargs):
        docx_obj.font.size = Pt(self.rel_value)


class FontColor(UnitLabelEnum):
    """
    字体颜色处理类（基于webcolors标准色）
    用法：FontColor().base_set(run, color_spec="red")
    支持color_spec类型：
    1. webcolors标准英文色名（red/black/lightblue）
    2. 中文色名（红色/黑色/浅蓝色）
    3. 十六进制色值（#FF0000/#f00/FF0000）
    """

    # 仅保留中文→英文映射（基于webcolors标准）
    _ZH_TO_EN = {
        "黑色": "black",
        "白色": "white",
        "红色": "red",
        "绿色": "green",
        "蓝色": "blue",
        "灰色": "gray",
        "浅灰色": "lightgray",
        "深灰色": "darkgray",
        "橙色": "orange",
        "紫色": "purple",
        "粉色": "pink",
        "棕色": "brown",
        "青色": "cyan",
        "黄色": "yellow",
        "品红": "magenta",
        "浅蓝色": "lightblue",
    }

    @property
    def rel_value(self):
        return self._parse_color(self.value)

    @rel_value.setter
    def rel_value(self, value):
        self._rel_value = value

    @staticmethod
    def _is_hex(color_spec: str) -> bool:
        """静态方法：校验是否为合法十六进制色值"""
        return bool(
            re.match(r"^#?([0-9A-Fa-f]{3}|[0-9A-Fa-f]{6})$", color_spec.strip())
        )

    @staticmethod
    def _normalize_hex(hex_str: str) -> str:
        """静态方法：标准化十六进制为6位小写格式"""
        hex_clean = hex_str.strip().lstrip("#").lower()
        if len(hex_clean) == 3:
            hex_clean = "".join([c * 2 for c in hex_clean])
        return "#" + hex_clean.zfill(6).lower()

    @staticmethod
    def _parse_color(color_spec: str) -> Tuple[int, int, int]:
        """静态方法：核心解析逻辑，仅支持webcolors标准色，失败直接抛异常"""
        if not isinstance(color_spec, str):
            raise TypeError(f"颜色标识必须是字符串，当前类型：{type(color_spec)}")

        color_str = color_spec.strip()

        # 步骤1：处理中文名称
        if color_str in FontColor._ZH_TO_EN:
            color_str = FontColor._ZH_TO_EN[color_str]

        # 步骤2：处理十六进制
        if FontColor._is_hex(color_str):
            try:
                normalized_hex = FontColor._normalize_hex(color_str)
                rgb = webcolors.hex_to_rgb(normalized_hex)
                return (rgb.red, rgb.green, rgb.blue)
            except ValueError as e:
                raise ValueError(
                    f"非法十六进制色值：{color_spec}\n"
                    f"错误原因：{str(e)}\n"
                    "支持格式：#RRGGBB / #RGB / RRGGBB（如#FF0000 / #f00 / FF0000）"
                ) from e

        # 步骤3：处理webcolors标准英文名称
        try:
            rgb = webcolors.name_to_rgb(color_str.lower())
            return (rgb.red, rgb.green, rgb.blue)
        except ValueError as e:
            raise ValueError(
                f"不支持的颜色名称：{color_spec}（仅支持webcolors标准色）\n"
                f"常用示例：{list(FontColor._ZH_TO_EN.keys())}"
            ) from e

    def base_set(self, docx_obj: Run, **kwargs):
        """
        唯一入口方法：设置字体颜色（符合UnitLabelEnum统一接口）
        :param docx_obj: Run对象（字体颜色载体）
        :raises ValueError/TypeError: 颜色解析失败直接抛出异常
        """

        # 核心逻辑：解析字符串类型的颜色标识（webcolors标准）
        if not isinstance(self.value, str):
            raise TypeError(f"颜色标识仅支持字符串，当前类型：{type(self.value)}")

        # 解析颜色并设置
        rgb_tuple = self._parse_color(self.value)
        docx_obj.font.color.rgb = RGBColor(*rgb_tuple)

    def __eq__(self, other):
        if isinstance(other, str):
            try:
                other = self._parse_color(other)
            except (TypeError, ValueError):
                return False
        if isinstance(other, tuple) and len(other) == 3:
            try:
                return self.rel_value == other
            except (TypeError, ValueError):
                return False
        return False


class Alignment(UnitLabelEnum):
    """
    段落对齐方式枚举，兼容 python-docx。

    使用示例：
        style = ParagraphStyle(alignment=Alignment.CENTER)
        # 或直接传给 paragraph.alignment
        paragraph.alignment = Alignment.LEFT.to_docx()
    """

    _LABEL_MAP = {
        "左对齐": WD_ALIGN_PARAGRAPH.LEFT,
        "居中对齐": WD_ALIGN_PARAGRAPH.CENTER,
        "右对齐": WD_ALIGN_PARAGRAPH.RIGHT,
        "两端对齐": WD_ALIGN_PARAGRAPH.JUSTIFY,
        "分散对齐": WD_ALIGN_PARAGRAPH.DISTRIBUTE,
    }
    _LABEL_MAP_REVERSE = {int(v): k for k, v in _LABEL_MAP.items()}

    # WD_ALIGN_PARAGRAPH → OOXML w:jc/@val
    XML_VAL_MAP = {
        WD_ALIGN_PARAGRAPH.LEFT: "left",
        WD_ALIGN_PARAGRAPH.CENTER: "center",
        WD_ALIGN_PARAGRAPH.RIGHT: "right",
        WD_ALIGN_PARAGRAPH.JUSTIFY: "both",
        WD_ALIGN_PARAGRAPH.DISTRIBUTE: "distribute",
    }

    def base_set(self, docx_obj: Paragraph, **kwargs):
        """仅把字符串转化为枚举类型操作"""
        alignment = self._LABEL_MAP.get(self.value, None)
        if alignment is not None:  # 必须为None 有可能是枚举类型
            docx_obj.alignment = alignment
        else:
            raise ValueError(f"无效的对齐方式: '{self.value}'")

    def get_from_paragraph(self, paragraph: Paragraph):
        alignment = paragraph_get_alignment(paragraph)
        return alignment if alignment else WD_ALIGN_PARAGRAPH.LEFT

    def __eq__(self, other):
        # 左对齐与两端对齐在中文正文里常被混用（两端对齐是 Word 默认），
        # 不把二者差异当作格式错误，避免整篇正文逐段误报。
        expected = self.rel_value
        actual = other.rel_value if isinstance(other, Alignment) else other
        left_justify = {WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.JUSTIFY}
        if expected in left_justify and actual in left_justify:
            return True
        return super().__eq__(other)

    def __hash__(self):
        return hash(self.rel_value)


class Spacing(UnitLabelEnum):
    """
    常用段落间距枚举（单位：磅 / pt）。

    适用于段前（space_before）或段后（space_after）。

    示例：
        style = ParagraphStyle(
            space_before=ParagraphSpacing.NONE,
            space_after=ParagraphSpacing.NORMAL
        )
    """

    class Meta:
        hang = SetSpacing.set_hang
        pt = SetSpacing.set_pt
        mm = SetSpacing.set_mm
        cm = SetSpacing.set_cm
        inch = SetSpacing.set_inch

    def get_from_paragraph(self, paragraph: Paragraph) -> float | None:
        # 注意：需要区分 space_before / space_after！
        # 所以这个方法需要知道是 before 还是 after
        raise NotImplementedError("Spacing 需要知道是 before 还是 after")


class SpaceBefore(Spacing):
    def get_from_paragraph(self, paragraph: Paragraph) -> float | None:
        unit = self.rel_unit
        if unit == "hang":
            return paragraph_get_space_before(paragraph)
        elif unit in ("pt", "mm", "cm", "inch"):
            indent = paragraph.paragraph_format.space_before
            if indent is not None:
                return getattr(indent, unit if unit != "inch" else "inches")
        return None


class SpaceAfter(Spacing):
    def get_from_paragraph(self, paragraph: Paragraph) -> float | None:
        unit = self.rel_unit
        if unit == "hang":
            return paragraph_get_space_after(paragraph)
        elif unit in ("pt", "mm", "cm", "inch"):
            indent = paragraph.paragraph_format.space_after
            if indent is not None:
                return getattr(indent, unit if unit != "inch" else "inches")
        return None


class LineSpacingRule(UnitLabelEnum):
    """
    设置行距选项
    """

    _LABEL_MAP = {
        "单倍行距": WD_LINE_SPACING.SINGLE,
        "1.5倍行距": WD_LINE_SPACING.ONE_POINT_FIVE,
        "2倍行距": WD_LINE_SPACING.DOUBLE,
        "最小值": WD_LINE_SPACING.AT_LEAST,
        "固定值": WD_LINE_SPACING.EXACTLY,
        "多倍行距": WD_LINE_SPACING.MULTIPLE,
    }
    _LABEL_MAP_REVERSE = {int(v): k for k, v in _LABEL_MAP.items()}

    # WD_LINE_SPACING → OOXML w:spacing/@w:lineRule
    XML_RULE_MAP = {
        WD_LINE_SPACING.SINGLE: "auto",
        WD_LINE_SPACING.ONE_POINT_FIVE: "auto",
        WD_LINE_SPACING.DOUBLE: "auto",
        WD_LINE_SPACING.AT_LEAST: "atLeast",
        WD_LINE_SPACING.EXACTLY: "exact",
        WD_LINE_SPACING.MULTIPLE: "auto",
    }

    def base_set(self, docx_obj: Paragraph, **kwargs):
        """仅设置倍为单位的数据"""
        line_spacing = self._LABEL_MAP.get(self.value, None)
        if line_spacing is not None:
            docx_obj.paragraph_format.line_spacing_rule = line_spacing
        else:
            raise ValueError(f"无效的行距选项: '{self.value}'")

    def get_from_paragraph(self, paragraph: Paragraph):
        return paragraph_get_line_spacing_rule(paragraph)


class LineSpacing(UnitLabelEnum):
    """
    常用行距值，兼容 python-docx。

    支持 倍、磅、英寸、厘米、毫米

    使用示例：
        style = ParagraphStyle(line_spacing=LineSpacing.ONE_POINT_FIVE)
        paragraph.paragraph_format.line_spacing = style.line_spacing
    """

    class Meta:
        pt = SetLineSpacing.set_pt
        mm = SetLineSpacing.set_mm
        cm = SetLineSpacing.set_cm
        inch = SetLineSpacing.set_inch

    def base_set(self, docx_obj: Paragraph, **kwargs):
        """仅设置倍为单位的数据"""
        line_spacing = self.rel_value
        if line_spacing is not None and any(
            [
                isinstance(line_spacing, float),
                isinstance(line_spacing, int),
            ]
        ):  # 必须不为None 有可能是 0
            if line_spacing <= 0:
                raise ValueError(f"行距必须大于0，但得到: {line_spacing}")
            docx_obj.paragraph_format.line_spacing = line_spacing
        else:
            raise ValueError(f"无效的行距: '{self.value}'")

    def get_from_paragraph(self, paragraph: Paragraph):
        return paragraph_get_line_spacing(paragraph)


class Indent(UnitLabelEnum):
    """
    段落缩进枚举
    """

    class Meta:
        char = SetIndent.set_char
        pt = SetIndent.set_pt
        mm = SetIndent.set_mm
        cm = SetIndent.set_cm
        inch = SetIndent.set_inch

    def __eq__(self, other):
        # WPS 常用 0.25/0.26 字符的微调量补偿标点，视觉上等同 0
        if isinstance(other, Indent) and isinstance(self.rel_value, (int, float)):
            return abs(self.rel_value - other.rel_value) <= INDENT_TOLERANCE_CHARS
        if isinstance(other, (int, float)) and isinstance(self.rel_value, (int, float)):
            return abs(self.rel_value - other) <= INDENT_TOLERANCE_CHARS
        return super().__eq__(other)

    def __hash__(self):
        return hash(self.value)


class LeftIndent(Indent):
    def get_from_paragraph(self, paragraph: Paragraph) -> float | None:
        unit = self.rel_unit
        if unit == "char":
            return GetIndent.left_indent(paragraph)
        elif unit in ("pt", "mm", "cm", "inch"):
            indent = paragraph.paragraph_format.left_indent
            if indent is not None:
                return getattr(indent, unit if unit != "inch" else "inches")
        return None


class RightIndent(Indent):
    def get_from_paragraph(self, paragraph: Paragraph) -> float | None:
        unit = self.rel_unit
        if unit == "char":
            return GetIndent.right_indent(paragraph)
        elif unit in ("pt", "mm", "cm", "inch"):
            indent = paragraph.paragraph_format.right_indent
            if indent is not None:
                return getattr(indent, unit if unit != "inch" else "inches")
        return None


class FirstLineIndent(UnitLabelEnum):
    """
    首行缩进枚举(>0)/悬挂缩进(<0)，适用于中文排版。
    """

    class Meta:
        char = SetFirstLineIndent.set_char
        pt = SetFirstLineIndent.set_pt
        mm = SetFirstLineIndent.set_mm
        cm = SetFirstLineIndent.set_cm
        inch = SetFirstLineIndent.set_inch

    def get_from_paragraph(self, paragraph: Paragraph) -> float | None:
        unit = self.rel_unit
        if unit == "char":
            return paragraph_get_first_line_indent(paragraph)
        elif unit in ("pt", "mm", "cm", "inch"):
            indent = paragraph.paragraph_format.first_line_indent
            if indent is not None:
                return getattr(indent, unit if unit != "inch" else "inches")
        return None

    def __eq__(self, other):
        # 字符单位换算受字号影响（2字符在五号/小四下得到 1.8~2.2），带容差
        if isinstance(other, FirstLineIndent):
            return (
                abs(self.rel_value - other.rel_value)
                <= FIRST_LINE_INDENT_TOLERANCE_CHARS
            )
        if isinstance(other, (int, float)):
            return abs(self.rel_value - other) <= FIRST_LINE_INDENT_TOLERANCE_CHARS
        return super().__eq__(other)

    def __hash__(self):
        return hash(round(self.rel_value, 1))


_BODY_STYLE_ALIASES = {
    "normal",
    "body text",
    "body text indent",
    "normal (web)",
    "正文",
    "正文文本",
    "普通",
    "普通(网站)",
}
_HEADING_STYLE_RE = re.compile(r"^heading\s*\d+$", re.IGNORECASE)
_NAMED_STYLE_RE = re.compile(
    r"^(?:heading\s*\d+|title|subtitle|caption)$", re.IGNORECASE
)


def _canonical_style_name(name) -> str:
    """把中英文样式名归一为 Word 内置样式名（小写）。"""
    raw = re.sub(r"\s+", " ", str(name or "")).strip().lower()
    if raw in _BODY_STYLE_ALIASES:
        return "normal"
    mapping = {
        "题注": "caption",
        "标题": "title",
        "副标题": "subtitle",
        "列表项": "list paragraph",
    }
    if raw in mapping:
        return mapping[raw]
    m = re.match(r"^标题\s*(\d+)$", raw)
    if m:
        return f"heading {m.group(1)}"
    return raw


class BuiltInStyle(UnitLabelEnum):
    """
    Word 内置段落样式名称（使用英文标准名称，跨语言兼容）。

    注意：这些名称是 python-docx 和 Word API 的标准名称，
    即使文档界面显示为”标题 1”，实际样式名仍是 “Heading 1”。
    """

    HEADING_1 = "Heading 1"
    HEADING_2 = "Heading 2"
    HEADING_3 = "Heading 3"
    HEADING_4 = "Heading 4"
    NORMAL = "Normal"  # 正文
    TITLE = "Title"
    SUBTITLE = "Subtitle"
    LIST_PARAGRAPH = "List Paragraph"
    CAPTION = "Caption"  # 题注

    _LABEL_MAP = {
        "Heading 1": HEADING_1,
        "Heading 2": HEADING_2,
        "Heading 3": HEADING_3,
        "Heading 4": HEADING_4,
        "正文": NORMAL,
        "标题": TITLE,
        "副标题": SUBTITLE,
        "列表项": LIST_PARAGRAPH,
        "题注": CAPTION,
    }

    def base_set(self, docx_obj: Paragraph, **kwargs):
        style = self._LABEL_MAP.get(self.value, None)
        style_name = style if style else self.value

        try:
            docx_obj.style = style_name
        except KeyError:
            # 样式不存在，创建新样式
            doc = cast("Any", docx_obj.part).document
            ensure_style_exists(doc, style_name)
            docx_obj.style = style_name

    def get_from_paragraph(self, paragraph: Paragraph):
        return paragraph_get_builtin_style_name(paragraph)

    def __eq__(self, other):
        expected = _canonical_style_name(self.value)
        if isinstance(other, BuiltInStyle):
            actual = _canonical_style_name(other.value)
        elif other is None:
            actual = ""
        else:
            actual = _canonical_style_name(other)
        if expected == actual:
            return True
        # 正文/题注没有跨文档统一的内置样式名：模板常用 Body Text、自定义
        # “摘要正文”“图片标题”等。只要不是显式标题/题注样式，就视为同类。
        if expected == "normal":
            return not _NAMED_STYLE_RE.match(actual)
        if expected == "caption":
            return not _HEADING_STYLE_RE.match(actual)
        return False

    def __hash__(self):
        return hash(_canonical_style_name(self.value))


# 内置样式元数据：样式名 → (基础样式, outlineLvl)；单一数据源，
# 基础样式表与大纲级别表均由本表派生，避免两份映射漏改。
_BUILTIN_STYLE_META: dict[str, tuple[str | None, int | None]] = {
    "Heading 1": ("Normal", 0),
    "Heading 2": ("Normal", 1),
    "Heading 3": ("Normal", 2),
    "Heading 4": ("Normal", 3),
    "Normal": (None, None),
    "Title": ("Normal", None),
    "Subtitle": ("Normal", None),
    "Caption": ("Normal", None),
    "List Paragraph": ("Normal", None),
}
_BUILTIN_STYLE_BASE_MAP = {name: meta[0] for name, meta in _BUILTIN_STYLE_META.items()}
_BUILTIN_STYLE_OUTLINE_LVL = {
    name: meta[1] for name, meta in _BUILTIN_STYLE_META.items() if meta[1] is not None
}


def ensure_style_exists(doc, style_name: str):
    """
    确保文档中存在指定名称的样式，不存在则创建。

    创建的样式会继承自合适的基础样式（如 Normal），
    标题样式会额外设置大纲级别（outlineLvl）。
    """
    try:
        doc.styles[style_name]
        return  # 样式已存在
    except KeyError:
        pass

    base_style_name = _BUILTIN_STYLE_BASE_MAP.get(style_name, "Normal")
    try:
        if base_style_name:
            base_style = doc.styles[base_style_name]
        else:
            base_style = None
        new_style = doc.styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
        if base_style:
            new_style.base_style = base_style

        # 标题样式设置大纲级别
        outline_lvl = _BUILTIN_STYLE_OUTLINE_LVL.get(style_name)
        if outline_lvl is not None:
            from docx.oxml import OxmlElement
            from docx.oxml.ns import qn

            pPr = new_style.element.find(qn("w:pPr"))
            if pPr is None:
                pPr = OxmlElement("w:pPr")
                new_style.element.insert(0, pPr)
            outlineLvl = OxmlElement("w:outlineLvl")
            outlineLvl.set(qn("w:val"), str(outline_lvl))
            pPr.append(outlineLvl)

        logger.debug(f"已创建样式: {style_name} (基础样式: {base_style_name or '无'})")
    except Exception as e:
        logger.warning(f"创建样式 '{style_name}' 失败: {e}")
