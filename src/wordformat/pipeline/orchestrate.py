#! /usr/bin/env python
# @Time    : 2026/1/11 19:51
# @Author  : afish
# @File    : set_style.py
"""编排入口 —— 连接骨架与业务。

本模块只做三件事：
1. 把入口参数包装成骨架的 ``Source``；
2. 用骨架的 ``Adapter`` 装配扩展（内置机制 → 领域 → 预设）；
3. 取对应 ``Flow`` 交给骨架唯一的执行入口 ``run(flow, ctx)``。

流程本身在 ``pipeline/flows.py`` 声明，这里不再手写 stage 列表。
"""

from __future__ import annotations

from typing import TYPE_CHECKING, Optional

from wordformat.log_config import logger
from wordformat.pipeline.flows import flow_for
from wordformat.skeleton.flow import run
from wordformat.skeleton.source import Source, SourceKind

if TYPE_CHECKING:
    from wordformat.pipeline.context import FormatContext


def _prepare_hooks(ctx: FormatContext, presets=None) -> None:
    """通过骨架 Adapter 装配扩展，并把预设 manifest 记入 ctx。

    顺序：内置机制 → 文档领域（可覆盖/补充内置逻辑） → 预设（最后注册，
    可 unregister 禁用前述任何回调）。每次运行先复位全局状态，避免长驻
    服务中预设回调泄漏到后续请求。
    """
    from wordformat.skeleton.adapter import assemble, default_adapters

    preset_list = tuple(presets or ())
    ctx.preset_manifests = assemble(default_adapters(preset_list))
    if preset_list:
        logger.info(f"已加载预设: {', '.join(preset_list)}")


def _presets_tuple(presets: Optional[list]) -> tuple[str, ...]:
    return tuple(presets) if presets else ()


def auto_format_thesis_document(
    jsonpath: str | list,
    docxpath: str,
    configpath: Optional[str] = None,
    savepath: str = "output/",
    check=True,
    presets: Optional[list] = None,
    sync: bool = False,
):
    """自动对学位论文文档进行格式校验与批注。

    该函数根据结构化 JSON 描述和 YAML 格式配置，对指定的 Word 文档进行格式合规性检查，
    并在不符合规范的位置插入批注（comments）。主要用于学术论文（如本科/硕士/博士论文）
    的自动化格式审查。

    Args:
        check (bool): 用来控制是仅检查还是仅修改
        jsonpath (str): 文档逻辑结构的 JSON 文件路径 或 json 数据，描述各章节/段落的语义类型。
        docxpath (str): 待处理的原始 Word (.docx) 文档路径。
        savepath (str): 处理完成后带批注的文档保存路径。
        configpath (Optional[str]): 格式规范配置文件（YAML）路径，支持继承与合并。
                                 为 None 时使用内置默认配置。
        presets (Optional[list]): 预设名列表（presets/ 目录下的 .py 插件），按顺序加载，
                                 后加载的预设覆盖先加载的。
        sync (bool): 仅 apply 模式生效。编辑后的 JSON 与原 docx 段落数可不一致
                                 （增/删/改/重排），建树前先结构对齐同步进原文档（见 sync_apply）。

    Side Effects:
        - 读取 jsonpath、docxpath 和 configpath 指定的文件；
        - 在 docx 文档中插入批注（不修改原文内容，仅添加审阅意见）；
        - 将结果文档写入 savepath。

    Example:
        >>> auto_format_thesis_document(
        ...     docxpath="draft.docx",
        ...     jsonpath="thesis_structure.json",
        ...     configpath="format_rules.yaml",
        ...     savepath="output/",
        ...     check=True,
        ...     presets=["tsinghua"]
        ... )
    """
    source = Source(
        kind=SourceKind.DOCX_JSON,
        docx_path=docxpath,
        json_path=jsonpath,
        config_path=configpath,
        save_dir=savepath,
        check=check,
        sync=sync,
        presets=_presets_tuple(presets),
    )
    ctx = source.to_context()
    _prepare_hooks(ctx, source.presets)
    return run(flow_for(source.kind), ctx).output_path


def md_to_docx(
    md_path: str,
    config_path: str | None = None,
    save_dir: str = "output/",
    presets: Optional[list] = None,
):
    """将 Markdown 文件转换为格式化后的 .docx 文档。

    Args:
        md_path: Markdown 源文件路径。
        config_path: YAML 格式规范配置文件路径，为 None 时使用内置默认配置。
        save_dir: 输出目录。
        presets: 预设名列表，按顺序加载（后加载覆盖先加载）。

    Returns:
        生成的 .docx 文件路径。
    """
    source = Source(
        kind=SourceKind.MARKDOWN,
        md_path=md_path,
        config_path=config_path,
        save_dir=save_dir,
        presets=_presets_tuple(presets),
    )
    ctx = source.to_context()
    _prepare_hooks(ctx, source.presets)
    return run(flow_for(source.kind), ctx).output_path


def _validate_jd_categories(json_path) -> None:
    """jd 入口预检：未知 category 直接报错，避免静默丢段。

    TreeBuilding/create_node 对未知类别只记 warning 并返回 None，jd 是从 JSON
    重建文档，静默丢条会造成内容缺失且难以发现。
    """
    from wordformat.structure.document_builder import DocumentBuilder
    from wordformat.structure.settings import CATEGORY_TO_CLASS

    items = DocumentBuilder.load_paragraphs(json_path)
    if not isinstance(items, list):
        raise ValueError("jd JSON 顶层必须是条目列表")
    invalid: list[tuple[int, str]] = []
    for idx, item in enumerate(items, start=1):
        if not isinstance(item, dict):
            invalid.append((idx, "<非对象条目>"))
            continue
        category = item.get("category")
        if not category:
            invalid.append((idx, "<缺少 category>"))
        elif category not in CATEGORY_TO_CLASS:
            invalid.append((idx, str(category)))
    if invalid:
        detail = "，".join(f"第 {i} 条 {c!r}" for i, c in invalid[:10])
        suffix = " 等" if len(invalid) > 10 else ""
        raise ValueError(
            f"jd JSON 含未知 category：{detail}{suffix}。"
            f"可用类别：{', '.join(sorted(CATEGORY_TO_CLASS))}"
        )
    multi = [
        idx
        for idx, item in enumerate(items, start=1)
        if isinstance(item, dict) and item.get("paragraphs")
    ]
    if multi:
        raise ValueError(
            f"jd 不支持 paragraphs 多段落条目（第 {', '.join(map(str, multi[:5]))} 条），"
            "一个节点只建一段会静默丢段；请拆成多条条目，或改用 af --sync"
        )


def json_to_docx(
    json_path: str,
    config_path: str | None = None,
    save_dir: str = "output/",
    presets: Optional[list] = None,
):
    """将编辑后的识别 JSON 转换为格式化后的 .docx 文档（jd 命令，重建模式）。

    与 md_to_docx 同构，仅把「读 md + 解析 md」换成 TreeBuildingStage 原生
    的 json_path 加载：以 JSON 列表为内容源从空白文档逐节点建段，天然支持
    段落的增/删/改/重排，标题/题注编号按新树序重算。

    边界：内容以 JSON 为准——原 docx 的图片二进制/表格内容不在 gj JSON 里，
    往返会丢（需保留原文档对象时用 af --sync）；新增图片/表格用
    figure_image（paragraph=图片路径）/ table_object（table_rows）条目。

    Args:
        json_path: gj 产出（或 agent 编辑后）的扁平 JSON 文件路径。
        config_path: YAML 格式规范配置文件路径，为 None 时使用内置默认配置。
        save_dir: 输出目录。
        presets: 预设名列表，按顺序加载（后加载覆盖先加载）。

    Returns:
        生成的 .docx 文件路径。
    """
    source = Source(
        kind=SourceKind.JSON,
        json_path=json_path,
        config_path=config_path,
        save_dir=save_dir,
        presets=_presets_tuple(presets),
    )
    ctx = source.to_context()
    # 先加载领域/预设：它们可能注册自定义 category，再据此做 jd 类别预检
    _prepare_hooks(ctx, source.presets)
    _validate_jd_categories(json_path)
    return run(flow_for(source.kind), ctx).output_path
