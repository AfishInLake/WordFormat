"""Flow 定义 —— 每个入口的流水线只在唯一一处声明。

入口函数（cf / af / md / jd）只负责构造 ``Source`` 并调用 ``run(flow, ctx)``；
stage 组合、条件插入、保存方式都在这里声明。
"""

from __future__ import annotations

from wordformat.pipeline.stages import (
    DocumentSavingStage,
    FormattingExecutionStage,
    GeneratedDocumentSavingStage,
    LoadConfigStage,
    LoadDocxStage,
    ParagraphAlignmentStage,
    StyleDefinitionFixStage,
    SummaryGenerationStage,
    TreeBuildingStage,
    TreeNormalizationStage,
)
from wordformat.pipeline.stages_md import (
    DocumentCreationStage,
    LoadMarkdownStage,
    MarkdownParseStage,
)
from wordformat.pipeline.sync_apply import StructureSyncStage
from wordformat.skeleton.flow import Flow, StageSpec
from wordformat.skeleton.source import Source, SourceKind

# cf / af：已有 docx + 结构 JSON。af --sync 在建树前插入结构同步。
DOCX_JSON_FLOW = Flow(
    name="docx-json",
    source=SourceKind.DOCX_JSON,
    stages=(
        StageSpec(LoadConfigStage),
        StageSpec(LoadDocxStage),
        StageSpec(StructureSyncStage, when=lambda ctx: ctx.sync),
        StageSpec(TreeBuildingStage),
        StageSpec(ParagraphAlignmentStage),
        StageSpec(TreeNormalizationStage),
        StageSpec(StyleDefinitionFixStage),
        StageSpec(FormattingExecutionStage),
        StageSpec(SummaryGenerationStage),
        StageSpec(DocumentSavingStage),
    ),
)

# md：Markdown 从零生成 docx。
MARKDOWN_FLOW = Flow(
    name="markdown",
    source=SourceKind.MARKDOWN,
    stages=(
        StageSpec(LoadConfigStage),
        StageSpec(LoadMarkdownStage),
        StageSpec(MarkdownParseStage),
        StageSpec(TreeBuildingStage),
        StageSpec(DocumentCreationStage),
        StageSpec(StyleDefinitionFixStage),
        StageSpec(FormattingExecutionStage),
        StageSpec(GeneratedDocumentSavingStage),
    ),
)

# jd：结构 JSON 从零重建 docx（与 md 同构，只是内容直接来自 JSON）。
JSON_FLOW = Flow(
    name="json",
    source=SourceKind.JSON,
    stages=(
        StageSpec(LoadConfigStage),
        StageSpec(TreeBuildingStage),
        StageSpec(TreeNormalizationStage),
        StageSpec(DocumentCreationStage),
        StageSpec(StyleDefinitionFixStage),
        StageSpec(FormattingExecutionStage),
        StageSpec(GeneratedDocumentSavingStage),
    ),
)

FLOWS = (DOCX_JSON_FLOW, MARKDOWN_FLOW, JSON_FLOW)
_FLOW_BY_SOURCE = {flow.source: flow for flow in FLOWS}


def flow_for(source: SourceKind | Source) -> Flow:
    """按输入源类型取对应的 Flow；未声明时抛 ValueError。"""
    raw = source.kind if isinstance(source, Source) else source
    try:
        kind = raw if isinstance(raw, SourceKind) else SourceKind(raw)
        return _FLOW_BY_SOURCE[kind]
    except (ValueError, KeyError):
        raise ValueError(f"未声明输入源 {raw!r} 对应的 Flow") from None
