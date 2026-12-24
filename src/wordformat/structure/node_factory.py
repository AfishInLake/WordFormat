"""根据段落类别创建对应的 FormatNode 子类实例。"""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

from loguru import logger

from wordformat.structure.settings import CATEGORY_TO_CLASS

if TYPE_CHECKING:
    from wordformat.rules.node import FormatNode
    from wordformat.structure.registry import Registry


def _available_categories(registry: Registry | None) -> set[str]:
    """当前可用类别集合（按注册表或默认表）。"""
    if registry is not None:
        return {k for k, _ in registry.items()}
    return set(CATEGORY_TO_CLASS)


def create_node(
    item: dict[str, Any],
    level: int,
    config: dict[str, Any],
    registry: Registry | None = None,
    strict: bool = False,
) -> FormatNode | None:
    """根据 ``item['category']`` 创建对应的 FormatNode 子类实例。

    :param registry: 领域注册表实例（get_registry(domain)）；None 时使用
        默认领域（论文）注册表，行为与历史一致。
    :param strict: 未知类别是否直接报错。用户显式输入路径（jd/sync）
        应传 True 以在入口 fail-fast；模型分类结果保留容错（默认）。
    """
    category = item.get("category")
    if not category:
        raise ValueError(f"Item {item} missing 'category' field")

    cls = (
        registry.get(category)
        if registry is not None
        else CATEGORY_TO_CLASS.get(category)
    )
    if cls is None:
        message = (
            f"未注册的节点类别 {category!r}；"
            f"可用类别: {sorted(_available_categories(registry))}"
        )
        if strict:
            raise ValueError(message)
        # 模型分类结果容错：跳过并留痕（准确类别由后处理修正）
        logger.warning(f"{message}，跳过该条目")
        return None

    instance = cls(value=item, expected_rule={}, level=level)
    instance.load_config(config)
    return instance
