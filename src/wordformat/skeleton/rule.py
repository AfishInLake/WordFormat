"""Rule —— 规则节点契约与规则调度。

骨架不关心规则的具体实现，只约定节点必须具备的能力；``FormatNode`` 是
内置实现。``run_rules`` 把节点声明的 ``DEFAULT_RULES`` / ``RULES`` 调度
逻辑从节点实现中抽出，规则插件只需按约定命名 handler。
"""

from __future__ import annotations

from typing import Any, Protocol, runtime_checkable

from loguru import logger


@runtime_checkable
class Rule(Protocol):
    """骨架对规则节点的最小契约。"""

    value: Any
    children: list
    paragraph: Any

    def load_config(self, full_config: dict) -> None: ...

    def apply_replace(self, doc: Any = None) -> bool: ...

    def check_format(self, doc: Any) -> None: ...

    def apply_format(self, doc: Any) -> None: ...

    def apply_style(self, doc: Any) -> None: ...


def run_rules(node: Any, doc: Any, check: bool) -> None:
    """按节点声明的规则表调度 handler。

    - ``DEFAULT_RULES`` 始终执行，handler 签名为 ``(doc, None, check)``；
    - ``RULES`` 仅在配置 ``rules.<name>.enabled`` 为真时执行；
    - ``check=True`` 检查模式，``False`` 应用模式。
    """
    default_rules = getattr(node, "DEFAULT_RULES", {})
    custom_rules = getattr(node, "RULES", {})
    all_rules = {**default_rules, **custom_rules}
    if not all_rules:
        return

    rules_config = getattr(node.pydantic_config, "rules", None)

    # 双向验证（仅检查自定义 RULES）
    if custom_rules:
        if rules_config is None:
            logger.debug(f"[{node.NODE_TYPE}] RULES 已声明但配置无 rules 节点")
        else:
            declared_rules = set(custom_rules.keys())
            config_rules = (
                set(rules_config.keys()) if isinstance(rules_config, dict) else set()
            )
            orphan_handlers = declared_rules - config_rules
            orphan_configs = config_rules - declared_rules
            if orphan_handlers:
                logger.debug(
                    f"[{node.NODE_TYPE}] RULES 声明了 {orphan_handlers} 但配置无对应项"
                )
            if orphan_configs:
                logger.debug(
                    f"[{node.NODE_TYPE}] 配置有 {orphan_configs} 但无对应 handler"
                )

    for rule_name, handler_name in all_rules.items():
        # 默认规则无配置，总是执行
        if rule_name in default_rules:
            getattr(node, handler_name)(doc, None, check)
            continue

        # 自定义规则：读配置，检查 enabled
        if rules_config is None:
            continue
        rule_cfg = getattr(rules_config, rule_name, None)
        if rule_cfg is None or not rule_cfg.enabled:
            continue
        getattr(node, handler_name)(doc, rule_cfg, check)
