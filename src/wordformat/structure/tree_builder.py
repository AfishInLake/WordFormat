"""将扁平段落列表构建为具有层级关系的 FormatNode 树。"""

from __future__ import annotations

from wordformat.categories import NON_HEADING_CATEGORIES
from wordformat.rules.node import FormatNode
from wordformat.structure import node_factory
from wordformat.structure.registry import NO_LEVEL, Registry
from wordformat.structure.settings import CATEGORY_TO_CLASS, LEVEL_MAP
from wordformat.tree import Stack


class DocumentTreeBuilder:
    """负责将扁平列表构建成层级树结构"""

    def __init__(self, registry: Registry | None = None, config: dict | None = None):
        self.stack = Stack()
        self._config = config or {}
        # 领域注册表实例；None = 默认领域（论文），与历史行为一致
        self._registry = registry

    def _heading_categories(self) -> dict:
        """标题类别表：领域注册表优先（多领域标签集不同时树构建仍正确）。"""
        items = (
            self._registry.items()
            if self._registry is not None
            else CATEGORY_TO_CLASS.items()
        )
        return {k: v for k, v in items if k not in NON_HEADING_CATEGORIES}

    def build_tree(self, items: list[dict]) -> FormatNode:
        """从扁平段落列表构建文档语义树，返回根节点。"""
        root = self._create_root_node()
        self.stack.push(root)
        heading_categories = self._heading_categories()

        for item in items:
            node = self._create_node_from_item(item)
            if node is None:
                continue

            if item["category"] in heading_categories:
                self._attach_heading_node(node)
            else:
                self._attach_body_node(node)

        return root

    def _create_root_node(self) -> FormatNode:
        return FormatNode(
            value={"category": "top", "paragraph": "[ROOT]"}, expected_rule={}, level=0
        )

    def _create_node_from_item(self, item: dict) -> FormatNode | None:
        level = self._determine_level(item["category"])
        return node_factory.create_node(
            item=item, level=level, config=self._config, registry=self._registry
        )

    def _determine_level(self, category: str) -> int:
        """根据 category 映射到逻辑层级"""
        if self._registry is not None:
            return self._registry.level_of(category)
        return LEVEL_MAP.get(category, NO_LEVEL)

    def _is_heading_category(self, category: str) -> bool:
        """目录/附录等已注册类别由注册表层级决定子树隔离。"""
        return category in self._heading_categories()

    def _attach_heading_node(self, node: FormatNode):
        """处理标题类节点：维护栈层级"""
        while not self.stack.is_empty():
            top = self.stack.peek()
            if hasattr(top, "level") and top.level >= node.level:
                self.stack.pop()
            else:
                break

        parent = self.stack.peek()
        parent.add_child_node(node)
        self.stack.push(node)

    def _attach_body_node(self, node: FormatNode):
        """处理正文类节点：挂到最近的标题下"""
        parent = (
            self.stack.peek() if not self.stack.is_empty() else self._create_root_node()
        )
        parent.add_child_node(node)
