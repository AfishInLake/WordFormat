"""文档树节点与格式检查基类。

- ``TreeNode``：通用节点，负责按 ``NODE_TYPE`` 合并 YAML 配置与 ``DEFAULTS``；
- ``FormatNode``：节点生命周期与规则调度（check/apply/replace）；
  样式检查、批注缓冲、文本改写分别拆到 ``style_mixin`` / ``commenting`` / ``text_ops``。
"""

from __future__ import annotations

from typing import Any

from docx.document import Document
from docx.text.paragraph import Paragraph
from loguru import logger

from wordformat.config.dotdict import DotDict, deep_merge, flatten_style_config
from wordformat.rules.commenting import CommentMixin
from wordformat.rules.style_mixin import StyleRulesMixin
from wordformat.rules.text_ops import TextOpsMixin, run_has_media

__all__ = ["FormatNode", "TreeNode", "run_has_media"]


def _resolve_yaml_node(full_config: Any, node_type: str) -> dict:
    """沿点分 NODE_TYPE 路径从完整配置中取出节点对应的 YAML 子配置。"""
    current = full_config
    for part in node_type.split("."):
        if not isinstance(current, dict):
            return {}
        current = current.get(part)
    return current if isinstance(current, dict) else {}


class TreeNode:
    """树的节点类"""

    NODE_TYPE = "node"

    def __init__(self, value: Any):
        self.value = value
        self._config = DotDict()
        # 完整 YAML 配置与当前节点命中的 YAML 子配置（用于查全局段/区分默认值）
        self._full_config: dict = {}
        self._yaml_config: dict = {}
        self.children: list[TreeNode] = []
        self.fingerprint = None

    @property
    def config(self):
        return self._config

    def load_config(self, full_config: dict) -> None:
        """根据 NODE_TYPE 从 full_config 中提取子配置，与 DEFAULTS 合并。"""
        self._full_config = full_config if isinstance(full_config, dict) else {}
        self._yaml_config = _resolve_yaml_node(full_config, self.NODE_TYPE)

        # 合并：DEFAULTS 为底，YAML 覆盖；DEFAULTS 的 paragraph/font 分组摊平
        defaults = flatten_style_config(getattr(type(self), "DEFAULTS", {}))
        merged = (
            deep_merge(defaults, self._yaml_config) if defaults else self._yaml_config
        )
        self._config = DotDict(merged)

    def add_child(self, child_value: Any) -> TreeNode:
        """添加一个子节点，并返回该子节点（便于链式调用）"""
        child_node = TreeNode(child_value)
        self.children.append(child_node)
        return child_node

    def add_child_node(self, child_node: TreeNode) -> None:
        """直接添加一个 TreeNode 作为子节点"""
        self.children.append(child_node)

    def __repr__(self) -> str:
        return f"TreeNode({self.value})"


class FormatNode(StyleRulesMixin, CommentMixin, TextOpsMixin, TreeNode):
    """所有格式检查节点的基类"""

    # 子类定义的默认值，load_config 时与 YAML 合并
    DEFAULTS: dict = {}

    # 全局错误统计（类变量，一次 check 周期内累加）
    _error_stats: dict[str, int] = {"total": 0, "错误": 0, "提醒": 0}

    # 中文标签，用作批注的 [位置] 部分
    NODE_LABEL: str = ""

    # 子类声明：规则名 → handler 方法名，框架自动按 config 启用/禁用调度
    RULES: dict[str, str] = {}

    # 框架自动注入的默认规则，不依赖配置，所有节点默认启用
    DEFAULT_RULES: dict[str, str] = {
        "paragraph_style": "_handle_paragraph_style",
        "character_style": "_handle_character_style",
    }

    def __init__(
        self,
        value,
        level: int | float,
        paragraph: Paragraph | None = None,
        expected_rule: dict[str, Any] | None = None,
    ):
        super().__init__(value=value)
        self.level: int | float = level
        self.paragraph: Paragraph | None = paragraph
        self.expected_rule = expected_rule
        self._comment_texts: list[tuple] = []
        # 行内强调（粗体/斜体/代码/链接）保护：由 DocumentCreationStage 标记，
        # 字符格式化时保留内容级强调，不被样式统一拉平（除非 YAML 显式声明）
        self.protected_inline: bool = False

    @property
    def pydantic_config(self) -> DotDict:
        """返回当前节点的合并配置（DotDict）。"""
        return self._config

    def update_paragraph(self, paragraph: Paragraph):
        self.paragraph = paragraph

    def _base(self, doc, p: bool, r: bool):
        """子类可覆写以添加自定义逻辑（如拆分混合 run）。标准节点无需覆写。"""

    def _run_rules(self, doc: Document, p: bool) -> None:
        """自动调度所有规则：DEFAULT_RULES（无需配置）+ RULES（需 YAML 配置）。

        p=True 表示检查模式，p=False 表示应用模式。handler 签名为
        (doc, rule_cfg, p)，p 默认 False 以兼容不需要区分模式的 handler。

        DEFAULT_RULES 总是执行，RULES 仅当配置 enabled=true 时执行。提供双向验证：
        - 配置有规则但无 handler → warning
        - RULES 声明了但配置无对应项 → warning
        """
        all_rules = {**self.DEFAULT_RULES, **self.RULES}
        if not all_rules:
            return

        rules_config = getattr(self.pydantic_config, "rules", None)
        if self.RULES:
            self._log_rule_config_mismatches(rules_config)

        for rule_name, handler_name in all_rules.items():
            if rule_name in self.DEFAULT_RULES:
                getattr(self, handler_name)(doc, None, p)
                continue

            # 自定义规则：读配置，检查 enabled
            if rules_config is None:
                continue
            rule_cfg = getattr(rules_config, rule_name, None)
            if rule_cfg is None or not rule_cfg.enabled:
                continue
            getattr(self, handler_name)(doc, rule_cfg, p)

    def _log_rule_config_mismatches(self, rules_config) -> None:
        """双向校验 RULES 声明与 YAML rules 配置，不一致时记录 debug 日志。"""
        if rules_config is None:
            logger.debug(f"[{self.NODE_TYPE}] RULES 已声明但配置无 rules 节点")
            return
        declared_rules = set(self.RULES)
        config_rules = (
            set(rules_config.keys()) if isinstance(rules_config, dict) else set()
        )
        orphan_handlers = declared_rules - config_rules
        orphan_configs = config_rules - declared_rules
        if orphan_handlers:
            logger.debug(
                f"[{self.NODE_TYPE}] RULES 声明了 {orphan_handlers} 但配置无对应项"
            )
        if orphan_configs:
            logger.debug(f"[{self.NODE_TYPE}] 配置有 {orphan_configs} 但无对应 handler")

    @classmethod
    def reset_stats(cls) -> None:
        """重置全局错误统计。"""
        cls._error_stats = {"total": 0, "错误": 0, "提醒": 0}

    def check_format(self, doc: Document):
        """格式检查：先执行样式检查，再自动调度业务规则"""
        self._base(doc, p=True, r=True)
        self._run_rules(doc, p=True)
        self._flush_comments(doc)

    def apply_format(self, doc: Document):
        """格式应用：先清理、应用样式，再写入批注记录变更。"""
        self._clean_paragraph_edge_spaces()
        self._base(doc, p=False, r=False)
        self._run_rules(doc, p=False)
        self._flush_comments(doc)

    def apply_style(self, doc: Document):
        """格式应用（无批注）：仅应用样式，不生成批注。
        用于 md→docx 等从零生成文档的场景。"""
        self._clean_paragraph_edge_spaces()
        self._base(doc, p=False, r=False)
        self._run_rules(doc, p=False)
