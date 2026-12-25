"""骨架（skeleton/）单元测试：Source / Structure / Rule / Adapter / Flow。"""

from types import SimpleNamespace

import pytest

from wordformat.categories import Category
from wordformat.config.dotdict import DotDict
from wordformat.hooks import HookRegistry
from wordformat.skeleton.adapter import (
    BuiltinAdapter,
    DomainAdapter,
    PresetAdapter,
    assemble,
    default_adapters,
)
from wordformat.skeleton.flow import Flow, StageSpec, run
from wordformat.skeleton.rule import Rule, run_rules
from wordformat.skeleton.source import Source, SourceKind
from wordformat.skeleton.structure import (
    StructureMismatchError,
    align_paragraphs,
    flatten_nodes,
    is_detached_table,
    iter_nodes,
)


def _node(category, children=None, **extra):
    value = {"category": category, **extra}
    return SimpleNamespace(value=value, children=list(children or []), paragraph=None)


class TestSource:
    def test_docx_json_to_context(self):
        source = Source(
            kind=SourceKind.DOCX_JSON,
            docx_path="a.docx",
            json_path="a.json",
            config_path="c.yaml",
            save_dir="out",
            check=False,
            sync=True,
            presets=("tsinghua",),
        )
        ctx = source.to_context()
        assert ctx.docx_path == "a.docx"
        assert ctx.json_path == "a.json"
        assert ctx.config_path == "c.yaml"
        assert ctx.save_dir == "out"
        assert ctx.check is False
        assert ctx.sync is True

    def test_check_mode_disables_sync(self):
        source = Source(
            kind=SourceKind.DOCX_JSON,
            docx_path="a.docx",
            json_path="a.json",
            check=True,
            sync=True,
        )
        assert source.to_context().sync is False

    def test_markdown_to_context(self):
        source = Source(
            kind=SourceKind.MARKDOWN, md_path="a.md", config_path=None, save_dir="out"
        )
        ctx = source.to_context()
        assert ctx.md_path == "a.md"
        assert ctx.config_path == ""
        assert ctx.check is False

    def test_json_to_context_accepts_list(self):
        items = [{"category": "body_text", "paragraph": "x"}]
        source = Source(kind=SourceKind.JSON, json_path=items)
        ctx = source.to_context()
        assert ctx.json_path == items
        assert ctx.check is False

    def test_kind_string_and_presets_list_coerced(self):
        source = Source(kind="markdown", md_path="a.md", presets=["p1", "p2"])
        assert source.kind is SourceKind.MARKDOWN
        assert source.presets == ("p1", "p2")

    @pytest.mark.parametrize(
        "kwargs, message",
        [
            ({"kind": SourceKind.DOCX_JSON, "json_path": "a.json"}, "docx_path"),
            ({"kind": SourceKind.DOCX_JSON, "docx_path": "a.docx"}, "json_path"),
            ({"kind": SourceKind.MARKDOWN}, "md_path"),
            ({"kind": SourceKind.JSON}, "json_path"),
        ],
    )
    def test_missing_required_fields_raise(self, kwargs, message):
        with pytest.raises(ValueError, match=message):
            Source(**kwargs)


class TestStructure:
    def test_flatten_nodes_dfs_preorder(self):
        leaf = _node(Category.BODY_TEXT)
        child = _node(Category.HEADING_LEVEL_2, [leaf])
        root = _node(Category.TOP, [_node(Category.HEADING_LEVEL_1, [child])])
        nodes = flatten_nodes(root)
        assert [n.value["category"] for n in nodes] == [
            Category.HEADING_LEVEL_1,
            Category.HEADING_LEVEL_2,
            Category.BODY_TEXT,
        ]

    def test_is_detached_table(self):
        assert is_detached_table(_node(Category.TABLE_OBJECT, exists=True))
        assert is_detached_table(_node(Category.TABLE_OBJECT, sync_skip=True))
        assert not is_detached_table(_node(Category.TABLE_OBJECT))
        assert not is_detached_table(_node(Category.BODY_TEXT))
        assert not is_detached_table(SimpleNamespace(value="raw"))

    def test_align_paragraphs_binds_and_skips_detached_table(self):
        table = _node(Category.TABLE_OBJECT, exists=True)
        body = _node(Category.BODY_TEXT)
        root = _node(Category.TOP, [table, body])
        paragraphs = [object()]
        bound = align_paragraphs(root, paragraphs)
        assert bound == [body]
        assert body.paragraph is paragraphs[0]
        assert table.paragraph is None

    def test_align_paragraphs_mismatch_raises(self):
        root = _node(Category.TOP, [_node(Category.BODY_TEXT)])
        with pytest.raises(StructureMismatchError, match="不一致"):
            align_paragraphs(root, [object(), object()])

    def test_iter_nodes_respects_skip_children(self):
        grandchild = _node(Category.BODY_TEXT)
        toc = _node(Category.HEADING_MULU, [grandchild])
        body = _node(Category.BODY_TEXT)
        root = _node(Category.TOP, [toc, body])

        seen = [
            (n.value["category"], cat, parent) for n, cat, parent in iter_nodes(root)
        ]
        # 默认 skip_children 包含 heading_mulu：只产出目录节点本身
        assert seen == [
            (Category.TOP, Category.TOP, ""),
            (Category.HEADING_MULU, Category.HEADING_MULU, Category.TOP),
            (Category.BODY_TEXT, Category.BODY_TEXT, Category.TOP),
        ]

        # 显式空列表表示全部遍历
        all_nodes = list(iter_nodes(root, skip_children_categories=[]))
        assert len(all_nodes) == 4
        assert grandchild in [n for n, _c, _p in all_nodes]


class TestRule:
    def test_formatnode_satisfies_rule_protocol(self):
        from wordformat.rules.body import BodyText

        node = BodyText(value={"category": "body_text"}, level=0)
        assert isinstance(node, Rule)

    def test_run_rules_none_declared_is_noop(self):
        node = SimpleNamespace(DEFAULT_RULES={}, RULES={})
        run_rules(node, None, True)  # 不访问 pydantic_config 也不报错

    def test_run_rules_dispatches_default_and_enabled_custom(self):
        calls = []

        class Node:
            NODE_TYPE = "demo"
            DEFAULT_RULES = {"base": "_base_rule"}
            RULES = {"custom": "_custom_rule"}
            pydantic_config = DotDict({"rules": {"custom": {"enabled": True}}})

            def _base_rule(self, doc, cfg, check):
                calls.append(("base", cfg, check))

            def _custom_rule(self, doc, cfg, check):
                calls.append(("custom", cfg.enabled, check))

        run_rules(Node(), "doc", True)
        assert calls == [("base", None, True), ("custom", True, True)]

    def test_run_rules_skips_disabled_custom(self):
        calls = []

        class Node:
            NODE_TYPE = "demo"
            DEFAULT_RULES = {}
            RULES = {"custom": "_custom_rule"}
            pydantic_config = DotDict({"rules": {"custom": {"enabled": False}}})

            def _custom_rule(self, doc, cfg, check):
                calls.append("custom")

        run_rules(Node(), None, False)
        assert calls == []

    def test_run_rules_orphans_do_not_raise(self):
        calls = []

        class Node:
            NODE_TYPE = "demo"
            DEFAULT_RULES = {}
            RULES = {"custom": "_custom_rule"}
            pydantic_config = DotDict({"rules": {"other": {"enabled": True}}})

            def _custom_rule(self, doc, cfg, check):
                calls.append("custom")

        run_rules(Node(), None, True)
        assert calls == []

        class NoRulesNode:
            NODE_TYPE = "demo"
            DEFAULT_RULES = {}
            RULES = {"custom": "_custom_rule"}
            pydantic_config = DotDict({})

            def _custom_rule(self, doc, cfg, check):
                calls.append("custom")

        run_rules(NoRulesNode(), None, True)
        assert calls == []


class TestAdapter:
    def test_default_adapters_order(self):
        adapters = default_adapters(["p1", "p2"])
        assert [type(a).__name__ for a in adapters] == [
            "BuiltinAdapter",
            "DomainAdapter",
            "PresetAdapter",
            "PresetAdapter",
        ]
        assert [a.name for a in adapters] == [
            "builtin",
            "domain:thesis",
            "preset:p1",
            "preset:p2",
        ]

    def test_builtin_adapter_installs(self):
        reg = HookRegistry()
        assert BuiltinAdapter().install(reg) is None
        assert reg.is_registered("before_document_save")

    def test_domain_adapter_installs(self):
        from wordformat.domains import reset_domains

        reg = HookRegistry()
        reset_domains()
        try:
            assert DomainAdapter("thesis").install(reg) is None
            assert reg.is_registered("on_tree_normalize")
        finally:
            reset_domains()

    def test_preset_adapter_returns_manifest(self, tmp_path, monkeypatch):
        import sys

        import wordformat.preset_loader as pl

        (tmp_path / "demo.py").write_text(
            "PRESET_MANIFEST = {'template_name': 'demo'}\n"
            "def register(hooks):\n"
            "    hooks.register('on_comment', lambda data: {'text': 'x'})\n",
            encoding="utf-8",
        )
        monkeypatch.setattr(pl, "PRESET_DIR", tmp_path)
        sys.modules.pop("wordformat_preset_demo", None)
        try:
            reg = HookRegistry()
            manifest = PresetAdapter("demo").install(reg)
            assert manifest == {"template_name": "demo"}
            assert reg.is_registered("on_comment")
        finally:
            sys.modules.pop("wordformat_preset_demo", None)

    def test_assemble_resets_and_collects_manifests(self):
        reg = HookRegistry()

        class FakeAdapter:
            def __init__(self, name, manifest):
                self.name = name
                self._manifest = manifest
                self.calls = []

            def install(self, registry):
                self.calls.append(registry)
                return self._manifest

        a1 = FakeAdapter("a1", {"k": 1})
        a2 = FakeAdapter("a2", None)
        manifests = assemble([a1, a2], registry=reg)
        assert manifests == [{"k": 1}]
        assert a1.calls == [reg]
        assert a2.calls == [reg]


class TestFlow:
    def test_stage_spec_when_condition(self):
        class Stage:
            def process(self, ctx):
                ctx.trace.append("stage")
                return ctx

        spec_off = StageSpec(Stage, when=lambda ctx: False)
        spec_on = StageSpec(Stage, when=lambda ctx: True)
        ctx = SimpleNamespace(trace=[])
        assert spec_off.enabled(ctx) is False
        assert spec_on.enabled(ctx) is True
        assert spec_off.when is not None

    def test_flow_run_executes_enabled_stages_in_order(self):
        class A:
            def process(self, ctx):
                ctx.trace.append("A")
                return ctx

        class B:
            def process(self, ctx):
                ctx.trace.append("B")
                return ctx

        flow = Flow(
            name="demo",
            source=SourceKind.JSON,
            stages=(
                StageSpec(A),
                StageSpec(B, when=lambda ctx: False),
            ),
        )
        ctx = SimpleNamespace(trace=[])
        result = run(flow, ctx)
        assert result is ctx
        assert ctx.trace == ["A"]

    def test_flow_for_all_sources(self):
        from wordformat.pipeline.flows import FLOWS, flow_for

        assert len(FLOWS) == 3
        for kind in SourceKind:
            flow = flow_for(kind)
            assert flow.source is kind
        assert flow_for(Source(kind=SourceKind.MARKDOWN, md_path="a.md")) is flow_for(
            SourceKind.MARKDOWN
        )
        with pytest.raises(ValueError, match="未声明"):
            flow_for("unknown")

    def test_flows_stage_composition(self):
        from wordformat.pipeline.context import FormatContext
        from wordformat.pipeline.flows import (
            DOCX_JSON_FLOW,
            JSON_FLOW,
            MARKDOWN_FLOW,
        )
        from wordformat.pipeline.stages import (
            DocumentSavingStage,
            GeneratedDocumentSavingStage,
        )
        from wordformat.pipeline.sync_apply import StructureSyncStage

        check_ctx = FormatContext(check=True, sync=False)
        sync_ctx = FormatContext(check=False, sync=True)
        check_stages = DOCX_JSON_FLOW.build_stages(check_ctx)
        sync_stages = DOCX_JSON_FLOW.build_stages(sync_ctx)
        assert not any(isinstance(s, StructureSyncStage) for s in check_stages)
        assert any(isinstance(s, StructureSyncStage) for s in sync_stages)
        assert isinstance(check_stages[-1], DocumentSavingStage)

        assert isinstance(
            MARKDOWN_FLOW.build_stages(FormatContext())[-1],
            GeneratedDocumentSavingStage,
        )
        assert isinstance(
            JSON_FLOW.build_stages(FormatContext())[-1],
            GeneratedDocumentSavingStage,
        )
