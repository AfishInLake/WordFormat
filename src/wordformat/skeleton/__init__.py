"""WordFormat 骨架 —— 四个名词 + 一个动词。

骨架只定义「什么是一个文档格式化任务」，不包含任何具体文档类型的业务规则：

- ``Source``（source.py）：输入源契约（docx+json / markdown / 纯 json）。
- ``Structure``（structure.py）：统一的结构树契约（展平、遍历、段落对齐）。
- ``Rule``（rule.py）：规则节点契约与规则调度（``FormatNode`` 是内置实现）。
- ``Adapter``（adapter.py）：扩展装配入口（内置机制 / 领域 / 预设统一为 adapter 列表）。
- ``run(flow, ctx)``（flow.py）：声明式流水线执行；具体 flow 见
  ``wordformat.pipeline.flows``。

扩展骨架时优先找这五个口子，而不是在入口函数里直接拼流程。
"""

from wordformat.skeleton.adapter import (
    Adapter,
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

__all__ = [
    "Adapter",
    "BuiltinAdapter",
    "DomainAdapter",
    "Flow",
    "PresetAdapter",
    "Rule",
    "Source",
    "SourceKind",
    "StageSpec",
    "StructureMismatchError",
    "align_paragraphs",
    "assemble",
    "default_adapters",
    "flatten_nodes",
    "is_detached_table",
    "iter_nodes",
    "run",
    "run_rules",
]
