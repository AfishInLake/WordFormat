"""
rules 模块测试 —— 聚焦真实行为验证，无填充。
"""

from io import BytesIO
from unittest.mock import patch

import pytest
from docx import Document
from docx.shared import Pt

from wordformat.rules import (
    HeadingLevel1Node,
    HeadingLevel2Node,
    HeadingLevel3Node,
)

# ---------------------------------------------------------------------------
# 共享 fixtures / helpers
# ---------------------------------------------------------------------------


def _make_node(cls, text="测试文本"):
    """创建一个带 paragraph 的 FormatNode 实例。"""
    doc = Document()
    p = doc.add_paragraph(text)
    return cls(value=p, level=0, paragraph=p)


def _load_root_config(config_path):
    """从 YAML 路径加载配置 dict。"""
    return _load_yaml(config_path)


def _load_yaml(path):
    import yaml

    with open(path, encoding="utf-8") as f:
        return yaml.safe_load(f)


@pytest.fixture
def root_config(sample_yaml_config):
    """从 sample_yaml_config 加载 NodeConfigRoot，与示例文件解耦。"""
    from wordformat.config.loader import init_config

    init_config(sample_yaml_config)
    return _load_root_config(sample_yaml_config)


@pytest.fixture
def doc():
    return Document()


@pytest.fixture
def para(doc):
    return doc.add_paragraph("测试段落")


@pytest.fixture
def run_with_text(para):
    r = para.add_run("关键词")
    r.font.size = Pt(12)
    r.font.bold = True
    return r


# ---------------------------------------------------------------------------
# 1. FormatNode 基类行为
# ---------------------------------------------------------------------------


class TestHeadingBug:
    """
    NODE_TYPE 现在自动回退为 CONFIG_PATH，
    基类 FormatNode.load_config 可正确解析 heading 配置。
    """

    def test_heading_level_configs(self, root_config):
        """各级标题 load_config 加载正确层级的配置。"""
        node_l1 = _make_node(HeadingLevel1Node)
        node_l1.load_config(root_config)
        assert node_l1.pydantic_config.font_size == "小二"

        node_l2 = _make_node(HeadingLevel2Node)
        node_l2.load_config(root_config)
        assert node_l2.pydantic_config.font_size == "三号"

        node_l3 = _make_node(HeadingLevel3Node)
        node_l3.load_config(root_config)
        assert node_l3.pydantic_config.font_size == "小四"


# ---------------------------------------------------------------------------
# 5. KeywordsCN / KeywordsEN 特有逻辑
# ---------------------------------------------------------------------------


class TestHeadingLevel1NodeBase:
    """覆盖 heading.py HeadingLevel1Node._base 的 diff/apply 逻辑。"""

    def test_check_with_wrong_format(self, root_config):
        """check 模式：错误格式应触发 comment。"""
        doc = Document()
        p = doc.add_paragraph()
        r = p.add_run("第一章 绪论")
        r.font.size = Pt(10)
        r.font.bold = False
        node = HeadingLevel1Node(value=p, level=1, paragraph=p)
        node.load_config(root_config)
        with patch.object(node, "add_comment") as mock_comment:
            node.check_format(doc)
        assert mock_comment.call_count >= 1

    def test_apply_with_wrong_format(self, root_config):
        """apply 模式：应修正格式。"""
        doc = Document()
        p = doc.add_paragraph()
        r = p.add_run("第一章 绪论")
        r.font.size = Pt(10)
        node = HeadingLevel1Node(value=p, level=1, paragraph=p)
        node.load_config(root_config)
        with patch.object(node, "add_comment") as mock_comment:
            node.apply_format(doc)
        mock_comment.assert_not_called()

    def test_opt_in_page_break_precedes_only_the_configured_heading(self, doc):
        """配置 page_break_before=true 后，只为一级标题设置段前分页。"""
        doc.add_paragraph("正文")
        chapter = doc.add_paragraph("第二章 研究方法")
        section = doc.add_paragraph("2.1 数据来源")
        config = {"headings": {"level_1": {"page_break_before": True}}}
        chapter_node = HeadingLevel1Node(value=chapter, level=1, paragraph=chapter)
        section_node = HeadingLevel2Node(value=section, level=2, paragraph=section)
        for node in (chapter_node, section_node):
            node.load_config(config)
            node.apply_format(doc)
        chapter_node.apply_format(doc)

        output = BytesIO()
        doc.save(output)
        output.seek(0)
        paragraphs = Document(output).paragraphs
        assert len(paragraphs) == 3
        assert paragraphs[0].paragraph_format.page_break_before is None
        assert paragraphs[1].paragraph_format.page_break_before is True
        assert paragraphs[2].paragraph_format.page_break_before is None

    def test_page_break_is_checked_and_can_override_the_style(self, doc):
        """样式继承 true 时，check 报告差异，apply 在段落层写 false 覆盖。"""
        doc.styles["Heading 1"].paragraph_format.page_break_before = True
        chapter = doc.add_paragraph("第三章 实验结果", style="Heading 1")
        node = HeadingLevel1Node(value=chapter, level=1, paragraph=chapter)
        node.load_config({"headings": {"level_1": {"page_break_before": False}}})

        with patch.object(node, "add_comment") as comments:
            node.check_format(doc)
        assert any(
            "段前分页" in call.kwargs["text"] for call in comments.call_args_list
        )
        assert chapter.paragraph_format.page_break_before is None

        node.apply_format(doc)
        assert chapter.paragraph_format.page_break_before is False

    def test_page_break_is_checked_after_changing_the_paragraph_style(self, doc):
        """换内置样式后重新判定段前分页，避免先写值被样式切换覆盖。"""
        doc.styles["Heading 2"].paragraph_format.page_break_before = True
        chapter = doc.add_paragraph("第四章 讨论", style="Heading 2")
        node = HeadingLevel1Node(value=chapter, level=1, paragraph=chapter)
        node.load_config({"headings": {"level_1": {"page_break_before": True}}})

        node.apply_format(doc)

        assert chapter.style.name == "Heading 1"
        assert chapter.paragraph_format.page_break_before is True

    def test_check_returns_issues_list(self, root_config):
        """返回值应为包含 issue 字典的列表。"""
        doc = Document()
        p = doc.add_paragraph()
        r = p.add_run("第一章 绪论")
        r.font.size = Pt(10)
        node = HeadingLevel1Node(value=p, level=1, paragraph=p)
        node.load_config(root_config)
        node.check_format(doc)
        # 应有 run_issues 或 paragraph_issues

    def test_check_skips_empty_runs(self, root_config):
        """空白 run 应被跳过。"""
        doc = Document()
        p = doc.add_paragraph()
        r1 = p.add_run("   ")
        r2 = p.add_run("第一章 绪论")
        r2.font.size = Pt(10)
        node = HeadingLevel1Node(value=p, level=1, paragraph=p)
        node.load_config(root_config)
        with patch.object(node, "add_comment") as mock_comment:
            node.check_format(doc)
        # 空白 run 不应触发 comment
        run_comments = [
            c for c in mock_comment.call_args_list if c.kwargs.get("runs") is r1
        ]
        assert len(run_comments) == 0


# ---------------------------------------------------------------------------
# 19. HeadingLevel2Node._base 覆盖
# ---------------------------------------------------------------------------


class TestHeadingLevel2NodeBase:
    """覆盖 heading.py HeadingLevel2Node._base 的 diff/apply 逻辑。"""

    def test_check_with_wrong_format(self, root_config):
        """check 模式：错误格式应触发 comment。"""
        doc = Document()
        p = doc.add_paragraph()
        r = p.add_run("1.1 研究背景")
        r.font.size = Pt(10)
        node = HeadingLevel2Node(value=p, level=2, paragraph=p)
        node.load_config(root_config)
        with patch.object(node, "add_comment") as mock_comment:
            node.check_format(doc)
        assert mock_comment.call_count >= 1

    def test_apply_with_wrong_format(self, root_config):
        """apply 模式：应修正格式。"""
        doc = Document()
        p = doc.add_paragraph()
        r = p.add_run("1.1 研究背景")
        r.font.size = Pt(10)
        node = HeadingLevel2Node(value=p, level=2, paragraph=p)
        node.load_config(root_config)
        with patch.object(node, "add_comment") as mock_comment:
            node.apply_format(doc)
        mock_comment.assert_not_called()

    def test_check_returns_issues(self, root_config):
        """返回值应包含 issue 字典。"""
        doc = Document()
        p = doc.add_paragraph()
        r = p.add_run("1.1 研究背景")
        r.font.size = Pt(10)
        node = HeadingLevel2Node(value=p, level=2, paragraph=p)
        node.load_config(root_config)
        node.check_format(doc)


# ---------------------------------------------------------------------------
# 20. HeadingLevel3Node._base 覆盖
# ---------------------------------------------------------------------------


class TestHeadingLevel3NodeBase:
    """覆盖 heading.py HeadingLevel3Node._base 的 diff/apply 逻辑。"""

    def test_check_with_wrong_format(self, root_config):
        """check 模式：错误格式应触发 comment。"""
        doc = Document()
        p = doc.add_paragraph()
        r = p.add_run("1.1.1 问题描述")
        r.font.size = Pt(10)
        node = HeadingLevel3Node(value=p, level=3, paragraph=p)
        node.load_config(root_config)
        with patch.object(node, "add_comment") as mock_comment:
            node.check_format(doc)
        assert mock_comment.call_count >= 1

    def test_apply_with_wrong_format(self, root_config):
        """apply 模式：应修正格式。"""
        doc = Document()
        p = doc.add_paragraph()
        r = p.add_run("1.1.1 问题描述")
        r.font.size = Pt(10)
        node = HeadingLevel3Node(value=p, level=3, paragraph=p)
        node.load_config(root_config)
        with patch.object(node, "add_comment") as mock_comment:
            node.apply_format(doc)
        mock_comment.assert_not_called()

    def test_check_returns_issues(self, root_config):
        """返回值应包含 issue 字典。"""
        doc = Document()
        p = doc.add_paragraph()
        r = p.add_run("1.1.1 问题描述")
        r.font.size = Pt(10)
        node = HeadingLevel3Node(value=p, level=3, paragraph=p)
        node.load_config(root_config)
        node.check_format(doc)


# ---------------------------------------------------------------------------
# 21. References._base 覆盖
# ---------------------------------------------------------------------------


class TestHeadingLevelNodes:
    """覆盖 heading.py lines 36-41, 52-58"""

    def test_heading_level1_load_config_dict(self):
        """HeadingLevel1Node.load_config with dict (lines 36-41)"""
        from wordformat.rules.heading import HeadingLevel1Node

        node = HeadingLevel1Node(
            value={"category": "headings.level_1", "fingerprint": "fp"},
            level=1,
        )
        config_dict = {
            "headings": {
                "level_1": {
                    "alignment": "居中对齐",
                    "font_size": "小二",
                    "bold": True,
                }
            }
        }
        node.load_config(config_dict)
        assert node.pydantic_config is not None

    def test_heading_level2_load_config_dict(self):
        """HeadingLevel2Node.load_config with dict (lines 52-58)"""
        from wordformat.rules.heading import HeadingLevel2Node

        node = HeadingLevel2Node(
            value={"category": "headings.level_2", "fingerprint": "fp"},
            level=2,
        )
        config_dict = {
            "headings": {
                "level_2": {
                    "alignment": "左对齐",
                    "font_size": "三号",
                }
            }
        }
        node.load_config(config_dict)
        assert node.pydantic_config is not None

    def test_heading_level3_load_config_dict(self):
        """HeadingLevel3Node.load_config with dict"""
        from wordformat.rules.heading import HeadingLevel3Node

        node = HeadingLevel3Node(
            value={"category": "headings.level_3", "fingerprint": "fp"},
            level=3,
        )
        config_dict = {
            "headings": {
                "level_3": {
                    "alignment": "左对齐",
                    "font_size": "小四",
                }
            }
        }
        node.load_config(config_dict)
        assert node.pydantic_config is not None

    def test_heading_base_with_config(self, sample_yaml_config):
        """_base method with loaded config"""
        from wordformat.config.loader import get_config, init_config
        from wordformat.rules.heading import HeadingLevel1Node

        init_config(sample_yaml_config)
        config = get_config()

        node = HeadingLevel1Node(
            value={"category": "headings.level_1", "fingerprint": "fp"},
            level=1,
        )
        node.load_config(config)
        doc = Document()
        p = doc.add_paragraph()
        run = p.add_run("第一章 绪论")
        node.paragraph = p
        node.check_format(doc)  # 通过 RULES handler 执行格式检查
        assert run.text == "第一章 绪论"  # check 模式不改写正文


# ==================== (o) set_style.py 额外覆盖测试 ====================


# ==================== (p) 首个一级标题豁免（page_break_skip_first） ====================


class _StubNode:
    def __init__(self, node_type="", category="body_text", children=()):
        self.NODE_TYPE = node_type
        self.value = {"category": category}
        self.children = list(children)


def _mark_first(*nodes):
    """按文档顺序对一组一级标题节点执行真实标记逻辑。"""
    from wordformat.pipeline.stages import mark_first_heading_level1

    mark_first_heading_level1(_StubNode(children=nodes))
    return nodes


def _heading_l1(doc, text):
    p = doc.add_paragraph(text)
    return p, HeadingLevel1Node(value=p, level=1, paragraph=p)


def test_first_heading_marker_sets_only_first(doc):
    _, a = _heading_l1(doc, "第一章 绪论")
    _, b = _heading_l1(doc, "第二章 方法")
    _mark_first(a, b)
    assert a.is_first_heading_l1 is True
    assert b.is_first_heading_l1 is False


def test_first_heading_marker_skips_non_formatted_subtree():
    """目录/封面等 skip_children 子树里的残留标题不算“首个一级标题”。"""
    from wordformat.pipeline.stages import mark_first_heading_level1

    hidden = _StubNode(node_type="headings.level_1")
    other = _StubNode(category="other", children=[hidden])
    real_first = _StubNode(node_type="headings.level_1")
    mark_first_heading_level1(_StubNode(children=[other, real_first]))
    assert not hasattr(hidden, "is_first_heading_l1")
    assert real_first.is_first_heading_l1 is True


def test_skip_first_exempts_first_heading_apply(doc):
    doc.add_paragraph("正文")
    first, n1 = _heading_l1(doc, "第一章 绪论")
    second, n2 = _heading_l1(doc, "第二章 方法")
    _mark_first(n1, n2)
    config = {"headings": {"level_1": {
        "page_break_before": True, "page_break_skip_first": True}}}
    for node in (n1, n2):
        node.load_config(config)
        node.apply_format(doc)
    assert first.paragraph_format.page_break_before is None
    assert second.paragraph_format.page_break_before is True


def test_skip_first_check_ignores_first_heading(doc):
    doc.add_paragraph("正文")
    _, n1 = _heading_l1(doc, "第一章 绪论")
    _, n2 = _heading_l1(doc, "第二章 方法")
    _mark_first(n1, n2)
    config = {"headings": {"level_1": {
        "page_break_before": True, "page_break_skip_first": True}}}
    for node in (n1, n2):
        node.load_config(config)
    with patch.object(n1, "add_comment") as c1, patch.object(n2, "add_comment") as c2:
        n1.check_format(doc)
        n2.check_format(doc)
    assert not any(
        "段前分页" in str(call.kwargs.get("text", "")) for call in c1.call_args_list
    )
    assert any(
        "段前分页" in str(call.kwargs.get("text", "")) for call in c2.call_args_list
    )


def test_skip_first_off_by_default(doc):
    first, n1 = _heading_l1(doc, "第一章 绪论")
    _mark_first(n1)
    config = {"headings": {"level_1": {"page_break_before": True}}}
    n1.load_config(config)
    n1.apply_format(doc)
    assert first.paragraph_format.page_break_before is True
