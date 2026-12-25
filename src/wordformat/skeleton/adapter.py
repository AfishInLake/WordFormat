"""Adapter —— 骨架统一的扩展装配入口。

内置机制（handlers）、文档领域（domains）、预设（presets）统一描述为
adapter 列表，由 ``assemble`` 一次复位并按序安装。每个 adapter 的
``install`` 返回需要合并进配置的 manifest（无配置时返回 None）。
"""

from __future__ import annotations

from collections.abc import Iterable
from dataclasses import dataclass
from typing import Protocol

from wordformat.hooks import HookRegistry, hooks


class Adapter(Protocol):
    """扩展装配单元契约。"""

    @property
    def name(self) -> str: ...

    def install(self, registry: HookRegistry) -> dict | None: ...


class BuiltinAdapter:
    """框架内置机制（标题编号/超链接、页眉页脚等）。"""

    @property
    def name(self) -> str:
        return "builtin"

    def install(self, registry: HookRegistry = hooks) -> dict | None:
        from wordformat.handlers import register_builtin_handlers

        register_builtin_handlers(registry)
        return None


@dataclass(frozen=True)
class DomainAdapter:
    """文档领域（树提升、题注编号、摘要统计等）。"""

    domain: str

    @property
    def name(self) -> str:
        return f"domain:{self.domain}"

    def install(self, registry: HookRegistry = hooks) -> dict | None:
        from wordformat.domains import load_domain

        load_domain(self.domain, registry)
        return None


@dataclass(frozen=True)
class PresetAdapter:
    """预设插件（presets/<name>.py），返回其 PRESET_MANIFEST。"""

    preset: str

    @property
    def name(self) -> str:
        return f"preset:{self.preset}"

    def install(self, registry: HookRegistry = hooks) -> dict | None:
        from wordformat.preset_loader import load_preset

        return load_preset(self.preset, registry=registry)


def default_adapters(
    presets: Iterable[str] | None = None, domain: str = "thesis"
) -> list[Adapter]:
    """默认装配顺序：内置机制 → 文档领域 → 预设（后者可覆盖前者）。"""
    adapters: list[Adapter] = [BuiltinAdapter(), DomainAdapter(domain)]
    adapters.extend(PresetAdapter(name) for name in (presets or ()))
    return adapters


def assemble(adapters: Iterable[Adapter], registry: HookRegistry = hooks) -> list[dict]:
    """复位全局扩展状态，再按顺序安装 adapters。

    长驻服务中全局 hooks 单例跨请求共享：每次运行必须复位，避免上一请求的
    预设/领域回调泄漏到后续请求。返回所有非空 manifest（按安装顺序）。
    """
    from wordformat.domains import reset_domains
    from wordformat.style.diff import reset_warnings_cache

    registry.clear()
    reset_domains()
    reset_warnings_cache()

    manifests: list[dict] = []
    for adapter in adapters:
        manifest = adapter.install(registry)
        if manifest:
            manifests.append(manifest)
    return manifests
