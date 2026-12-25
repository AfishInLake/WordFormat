"""Structure —— 扁平条目、结构树、文档段落之间的唯一结构契约。"""

from __future__ import annotations

from collections.abc import Iterator
from typing import Any

from wordformat.categories import Category
from wordformat.settings import DEFAULT_SKIP_CHILDREN_CATEGORIES


class StructureMismatchError(ValueError):
    """文档段落数与树节点数不一致（继续 zip 会导致规则错位）。"""


def flatten_nodes(root_node: Any) -> list:
    """DFS 前序遍历展平树中所有节点（排除虚拟根节点），顺序与文档段落一致。"""
    result: list = []

    def dfs(node):
        for child in node.children:
            result.append(child)
            dfs(child)

    dfs(root_node)
    return result


def is_detached_table(node: Any) -> bool:
    """原文档已有表格（exists）或 sync 忽略的表格不占用段落槽位。"""
    value = getattr(node, "value", None)
    if not isinstance(value, dict) or value.get("category") != Category.TABLE_OBJECT:
        return False
    return bool(value.get("exists") or value.get("sync_skip"))


def align_paragraphs(root_node: Any, paragraphs: list) -> list:
    """将树节点按位置与文档段落一一对齐，返回实际绑定的节点列表。

    节点数不等于段落数时显式报错：zip 会静默错位，后面的节点整体前移，
    导致规则被应用到错误段落。
    """
    nodes = flatten_nodes(root_node)
    paragraph_nodes = [n for n in nodes if not is_detached_table(n)]
    if len(paragraph_nodes) != len(paragraphs):
        raise StructureMismatchError(
            f"当前文档({len(paragraphs)} 段)与节点 JSON({len(paragraph_nodes)} 节点)不一致，"
            "两者必须一一对应。可能是生成节点后又换过文档，"
            "或页面版本过旧（旧版会过滤占位节点）。"
            "请刷新页面后重新上传文档并点击「生成节点JSON」，再执行格式化。"
        )
    for node, para in zip(paragraph_nodes, paragraphs, strict=True):
        node.paragraph = para
    return paragraph_nodes


def iter_nodes(
    root_node: Any, skip_children_categories: list | set | None = None
) -> Iterator[tuple[Any, str, str]]:
    """DFS 遍历节点，产出 ``(node, category, parent_category)``。

    ``skip_children_categories`` 中的节点只产出自身、不进入子树；
    None 表示使用内置默认名单，显式空列表表示全部遍历。
    """
    skip_set = set(
        DEFAULT_SKIP_CHILDREN_CATEGORIES
        if skip_children_categories is None
        else skip_children_categories
    )

    def walk(node, parent_category: str = ""):
        category = (
            node.value.get("category", "") if isinstance(node.value, dict) else ""
        )
        yield node, category, parent_category
        if category not in skip_set:
            for child in node.children:
                yield from walk(child, parent_category=category)

    yield from walk(root_node)
