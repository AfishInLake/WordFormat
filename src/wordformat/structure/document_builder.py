"""对外统一入口：从 JSON 数据/路径构建文档树。"""

from __future__ import annotations

import json
from typing import TYPE_CHECKING, Any

from loguru import logger

from wordformat.structure.tree_builder import DocumentTreeBuilder

if TYPE_CHECKING:
    from wordformat.rules.node import FormatNode


class DocumentBuilder:
    """加载 JSON 并构建文档树"""

    @staticmethod
    def load_paragraphs(json_path: str | list) -> list[dict[str, Any]]:
        """加载段落列表：支持 list、JSON 字符串或 JSON 文件路径。"""
        if isinstance(json_path, list):
            return json_path
        if not isinstance(json_path, str):
            raise TypeError(f"json_path 必须是 list 或 str，收到 {type(json_path)}")
        try:
            return json.loads(json_path)
        except json.JSONDecodeError:
            # 非 JSON 文本（典型是文件路径）：转为读文件
            logger.debug(f"按路径加载 json 文件: {json_path}")
            with open(json_path, encoding="utf-8") as f:
                return json.load(f)

    @classmethod
    def build_from_json(
        cls, json_path: str | list, config, registry=None
    ) -> FormatNode:
        """加载 JSON 构建文档树；registry 为领域注册表实例（可空，默认论文域）。"""
        paragraphs = cls.load_paragraphs(json_path)
        logger.debug(f"共有 {len(paragraphs)} 条语料")
        builder = DocumentTreeBuilder(registry=registry, config=config)
        return builder.build_tree(paragraphs)
