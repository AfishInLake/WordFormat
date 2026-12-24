"""流水线阶段：配置加载、文档加载、建树、段落对齐、格式化执行与保存。"""

from __future__ import annotations

from pathlib import Path
from typing import TYPE_CHECKING

from docx import Document

from wordformat.categories import Category
from wordformat.config.dotdict import deep_merge
from wordformat.config.loader import load_config
from wordformat.config.models import NodeConfigRoot
from wordformat.hooks import hooks
from wordformat.log_config import logger
from wordformat.rules.node import FormatNode
from wordformat.settings import (
    DEFAULT_SKIP_CHILDREN_CATEGORIES,
    VOIDNODELIST,
    resolve_structure_categories,
)
from wordformat.structure.document_builder import DocumentBuilder
from wordformat.tree import walk_tree
from wordformat.utils import ensure_directory_exists, get_file_name

from .style_definition import StyleDefinitionFixStage

if TYPE_CHECKING:
    from .context import FormatContext

__all__ = [
    "DocumentSavingStage",
    "FormattingExecutionStage",
    "LoadConfigStage",
    "LoadDocxStage",
    "ParagraphAlignmentStage",
    "StyleDefinitionFixStage",
    "SummaryGenerationStage",
    "TreeBuildingStage",
    "TreeNormalizationStage",
    "mark_first_heading_level1",
]


class LoadConfigStage:
    """加载配置 pipeline"""

    def process(self, ctx: FormatContext) -> FormatContext:
        if ctx.config_path:
            try:
                ctx.config_model = load_config(ctx.config_path)
                logger.info("配置文件验证通过")
            except Exception as e:
                logger.error(f"配置加载失败: {str(e)}")
                raise
        else:
            ctx.config_model = NodeConfigRoot()
            logger.info("未提供配置文件，使用默认配置")

        ctx.config_model = self._merge_preset_manifests(ctx)

        # 配置加载完成 hook：预设可修改/补充配置
        result = hooks.emit("on_config_loaded", config=ctx.config_model)
        ctx.config_model = result.get("config", ctx.config_model)

        # 结构类别策略：YAML `structure` 段覆盖默认值（哪些类别格式化/隔离子树）
        resolved = resolve_structure_categories(ctx.config_model)
        ctx.void_categories = resolved["void"]
        ctx.skip_children_categories = resolved["skip_children"]
        return ctx

    @staticmethod
    def _merge_preset_manifests(ctx: FormatContext) -> dict:
        """预设 manifest 深合并：用户配置最优先，后加载预设覆盖先加载预设。"""
        if not ctx.preset_manifests:
            return ctx.config_model
        merged = dict(ctx.config_model)
        for manifest in ctx.preset_manifests:
            merged = deep_merge(manifest, merged)
        return NodeConfigRoot(**merged)


class LoadDocxStage:
    """加载 docx 段落对象"""

    def process(self, ctx: FormatContext) -> FormatContext:
        ctx.document = Document(ctx.docx_path)
        return ctx


class TreeBuildingStage:
    """构建文档结构树。

    优先使用 ctx.paragraphs（内存中的段落列表，如 MD 解析结果），
    否则从 ctx.json_path 加载 JSON 文件。
    """

    def __init__(self, registry=None):
        """registry: 领域注册表实例（get_registry(domain)），None = 默认论文域。"""
        self._registry = registry

    def process(self, ctx: FormatContext) -> FormatContext:
        source = ctx.paragraphs if ctx.paragraphs else ctx.json_path
        ctx.root_node = DocumentBuilder.build_from_json(
            source, config=ctx.config_model, registry=self._registry
        )
        # 文档树构建完成 hook：预设可自定义节点分类
        result = hooks.emit(
            "on_tree_built", root_node=ctx.root_node, config=ctx.config_model
        )
        ctx.root_node = result.get("root_node", ctx.root_node)
        return ctx


class ParagraphAlignmentStage:
    """展平树并对齐段落 pipline（结构契约见 skeleton/structure.py）"""

    @staticmethod
    def _is_detached_table(node) -> bool:
        """原文档已有表格（exists）或 sync 忽略的表格不占用段落槽位。"""
        from wordformat.skeleton.structure import is_detached_table

        return is_detached_table(node)

    def process(self, ctx: FormatContext) -> FormatContext:
        assert ctx.document is not None, "文档尚未加载"
        from wordformat.skeleton.structure import align_paragraphs

        align_paragraphs(ctx.root_node, ctx.document.paragraphs)
        return ctx

    @staticmethod
    def _flatten_tree_nodes(root_node):
        """DFS 前序遍历展平树中所有节点（排除虚拟根节点），顺序与文档段落一致。"""
        from wordformat.skeleton.structure import flatten_nodes

        return flatten_nodes(root_node)


class TreeNormalizationStage:
    """提升子树（摘要、参考文献）—— 机制由论文领域 handler 承担。"""

    def process(self, ctx: FormatContext) -> FormatContext:
        hooks.emit(
            "on_tree_normalize",
            root_node=ctx.root_node,
            config=ctx.config_model,
            check=ctx.check,
        )
        return ctx


def mark_first_heading_level1(root_node, skip_children_categories=None) -> None:
    """标记文档内第一个一级标题节点（供 page_break_skip_first 豁免使用）。

    遍历口径与格式化遍历一致：skip_children 类别的子树不进入；每个一级标题
    节点都会写入 ``is_first_heading_l1``（首个 True，其余 False），重复运行不会残留旧值。
    """
    skip_set = (
        DEFAULT_SKIP_CHILDREN_CATEGORIES
        if skip_children_categories is None
        else skip_children_categories
    )
    found = False
    for node, _parent_category in walk_tree(root_node, skip_set):
        if getattr(node, "NODE_TYPE", "") == "headings.level_1":
            node.is_first_heading_l1 = not found
            found = True


class FormattingExecutionStage:
    """执行格式化/检查（核心遍历）"""

    def __init__(self, skip_comments: bool = False):
        self.skip_comments = skip_comments

    def apply_format_check_to_all_nodes(
        self,
        root_node: FormatNode,
        document,
        config,
        check=True,
        void_categories=None,
        skip_children_categories=None,
    ):
        """
        遍历文档树中的所有节点，对每个具有 check_format 方法的节点执行检查或应用。

        :param root_node: 树的根节点（FormatNode 或其子类实例）
        :param document: docx文档的实例
        :param config: 配置文件
        :param check: 用来控制是仅检查还是仅修改
        :param void_categories: 不参与格式化的类别集合（None = 内置 VOIDNODELIST；[] = 不排除任何类别）
        :param skip_children_categories: 子树不遍历的类别集合（None = 内置默认；[] = 全部遍历）
        """
        from wordformat.hooks import hooks
        from wordformat.skeleton.structure import iter_nodes

        void_set = set(VOIDNODELIST if void_categories is None else void_categories)
        skip_children_set = set(
            DEFAULT_SKIP_CHILDREN_CATEGORIES
            if skip_children_categories is None
            else skip_children_categories
        )
        mark_first_heading_level1(root_node, skip_children_set)

        for node, category, parent_category in iter_nodes(
            root_node, skip_children_categories=skip_children_categories
        ):
            if not hasattr(node, "check_format"):
                continue
            try:
                # top 节点直接关联的 body_text 不参与格式化（如封面页、原创性声明等）
                # 但间接关联的 body_text（作为 heading 子节点）正常格式化
                is_top_direct_body_text = (
                    parent_category == Category.TOP and category == Category.BODY_TEXT
                )
                if category not in void_set and not is_top_direct_body_text:
                    node.load_config(config)

                    if node.paragraph:
                        # 先执行内容替换（check/format 两种模式均执行）
                        node.apply_replace(document)
                        # 节点格式化 hook：领域（题注编号注入）与预设都在此处理
                        hooks.emit(
                            "before_node_format",
                            node=node,
                            paragraph=node.paragraph,
                            config=config,
                            check=check,
                        )
                        if check:
                            node.check_format(document)
                        elif self.skip_comments:
                            node.apply_style(document)
                        else:
                            node.apply_format(document)
                        hooks.emit(
                            "after_node_format",
                            node=node,
                            paragraph=node.paragraph,
                            config=config,
                            check=check,
                        )
            except Exception:
                # 裸 raise 保留原始 traceback；opt(exception=True) 让日志带栈
                logger.opt(exception=True).warning(f"节点格式化失败: {node!r}")
                raise

    def process(self, ctx: FormatContext) -> FormatContext:
        # 两种模式都重置：apply 路径的页眉页脚锚定批注也会累加全局统计，
        # 若仅 check 重置，长驻服务中计数会跨请求单调增长
        FormatNode.reset_stats()
        # 格式化开始 hook：领域 handler 在此重置自己的遍历状态（如论文题注编号）
        hooks.emit(
            "on_format_begin",
            root_node=ctx.root_node,
            document=ctx.document,
            config=ctx.config_model,
            check=ctx.check,
        )
        assert ctx.root_node is not None, "文档树尚未构建"
        self.apply_format_check_to_all_nodes(
            ctx.root_node,
            ctx.document,
            ctx.config_model,
            ctx.check,
            void_categories=ctx.void_categories,
            skip_children_categories=ctx.skip_children_categories,
        )
        return ctx


class SummaryGenerationStage:
    """生成检测报告摘要（仅 check 模式）—— 摘要文本由 on_summary_build 内置 handler 产出。"""

    def _add_summary_comment(self, document, summary: str) -> None:
        """将检测报告摘要作为批注添加到文档第一段。空段临时塞空 run 做锚点。"""
        para = document.paragraphs[0]
        if not para.runs:
            para.add_run("")
        document.add_comment(
            runs=para.runs, text=summary, author="Wordformat", initials="afish"
        )

    def process(self, ctx: FormatContext) -> FormatContext:
        if ctx.check:
            result = hooks.emit(
                "on_summary_build",
                root_node=ctx.root_node,
                document=ctx.document,
                config=ctx.config_model,
                check=ctx.check,
            )
            summary = result.get("summary")
            if summary:
                self._add_summary_comment(ctx.document, summary)
        return ctx


class DocumentSavingStage:
    """保存文档"""

    def process(self, ctx: FormatContext) -> FormatContext:
        # 保存前 hook：机制（标题编号/超链接、页眉页脚修正等）及预设都在此触发
        hooks.emit(
            "before_document_save",
            document=ctx.document,
            config=ctx.config_model,
            ctx=ctx,
            check=ctx.check,
        )

        ensure_directory_exists(ctx.save_dir)
        filename = get_file_name(ctx.docx_path)
        suffix = "--标注版.docx" if ctx.check else "--修改版.docx"
        out_path = Path(ctx.save_dir) / f"{filename}{suffix}"

        assert ctx.document is not None, "文档尚未加载"
        ctx.document.save(str(out_path))
        logger.info(f"保存文件到 {out_path}")
        ctx.output_path = str(out_path)
        return ctx


def _finalize_and_save(ctx: FormatContext, source_path: str, save_dir: str) -> str:
    """保存前 hook + 兜底输出到「<源文件名>--生成版.docx」，返回输出路径。

    md / jd 生成路径共用，保证对外文件命名约定只有一处定义。
    """
    from wordformat.hooks import hooks

    # 保存前 hook：编号/超链接/页眉页脚/页边距与预设统一在此执行
    hooks.emit(
        "before_document_save",
        document=ctx.document,
        config=ctx.config_model,
        ctx=ctx,
        check=False,
    )

    ensure_directory_exists(save_dir)
    filename = get_file_name(source_path)
    out_path = Path(save_dir) / f"{filename}--生成版.docx"
    if ctx.document is None:
        raise RuntimeError("文档尚未加载，无法保存")
    ctx.document.save(str(out_path))
    logger.info(f"保存文件到 {out_path}")
    return str(out_path)


class GeneratedDocumentSavingStage:
    """保存从零生成的文档（md / jd 共用），输出「<源文件名>--生成版.docx」。"""

    def process(self, ctx: FormatContext) -> FormatContext:
        source_path = ctx.md_path or ctx.json_path
        if not isinstance(source_path, str):
            raise RuntimeError("生成文档缺少源路径")
        ctx.output_path = _finalize_and_save(ctx, source_path, ctx.save_dir)
        return ctx
