"""Flow —— 声明式流水线。

流水线不再散落在各入口函数里手写 ``list[PipelineStage]``：一个 ``Flow``
是「输入源类型 + 有序 stage 声明」的数据，唯一的执行入口是 ``run(flow, ctx)``。
"""

from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from wordformat.pipeline.context import FormatContext, PipelineStage
    from wordformat.skeleton.source import SourceKind


@dataclass(frozen=True)
class StageSpec:
    """单个 stage 的声明。

    ``factory`` 是阶段类或无参工厂；``when`` 为可选启用条件（如 ``ctx.sync``）。
    """

    factory: Callable[[], PipelineStage]
    when: Callable[[FormatContext], bool] | None = None

    def enabled(self, ctx: FormatContext) -> bool:
        return self.when is None or bool(self.when(ctx))

    def build(self) -> PipelineStage:
        return self.factory()


@dataclass(frozen=True)
class Flow:
    """一条完整的处理流水线声明。"""

    name: str
    source: SourceKind
    stages: tuple[StageSpec, ...]

    def build_stages(self, ctx: FormatContext) -> list[PipelineStage]:
        return [spec.build() for spec in self.stages if spec.enabled(ctx)]


def run(flow: Flow, ctx: FormatContext) -> FormatContext:
    """按声明顺序执行 flow 中启用的 stage，返回最终上下文。"""
    for stage in flow.build_stages(ctx):
        ctx = stage.process(ctx)
    return ctx
