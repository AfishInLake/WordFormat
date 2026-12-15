#! /usr/bin/env python
# @Time    : 2026/4/8
# @Author  : afish
# @File    : cli.py
import argparse
import json
import os
import sys
import time
from pathlib import Path

from loguru import logger
from rich.console import Console

from wordformat.classify.tag import set_tag_main
from wordformat.pipeline.orchestrate import (
    auto_format_thesis_document,
    json_to_docx,
    md_to_docx,
)
from wordformat.settings import VERSION
from wordformat.tree import print_tree

console = Console()

# 配置模板头部说明：列表字段是「任一满足即可」的等价规范，校验时全部合法，
# 应用格式到文档时只能落一个值，统一取首项。
_CONFIG_TEMPLATE_HEADER = (
    "# 列表值表示「任一满足即可」（校验时命中任一项即通过，应用时取首项落盘）。\n"
    "# 单值表示唯一规范。\n"
)


def validate_file(
    path: str, name: str, allowed_extensions: list[str] | None = None
) -> str:
    """文件合法性校验"""
    abs_path = os.path.abspath(path)
    if not os.path.exists(abs_path):
        raise argparse.ArgumentTypeError(f"{name}不存在: {abs_path}")
    if not os.path.isfile(abs_path):
        raise argparse.ArgumentTypeError(f"{name}必须是文件: {abs_path}")
    if allowed_extensions:
        ext = os.path.splitext(abs_path)[1].lower()
        if ext not in allowed_extensions:
            raise argparse.ArgumentTypeError(
                f"{name}必须是以下格式之一: {', '.join(allowed_extensions)}，但得到: {ext or '(无扩展名)'}"
            )
    return abs_path


def _show_config():
    """遍历所有注册的 FormatNode，打印完整配置树及默认值。"""
    import yaml

    from wordformat.domains.thesis.rules import (  # noqa: F401 触发 @register（论文域）
        AbstractContentCN,
        AbstractContentEN,
        AbstractTitleCN,
        AbstractTitleContentCN,
        AbstractTitleContentEN,
        AbstractTitleEN,
        Acknowledgements,
        AcknowledgementsCN,
        KeywordsCN,
        KeywordsEN,
        ReferenceEntry,
        References,
    )
    from wordformat.rules import (  # noqa: F401 触发 @register（通用结构）
        BodyText,
        CaptionFigure,
        CaptionTable,
        FigureImage,
        HeadingLevel1Node,
        HeadingLevel2Node,
        HeadingLevel3Node,
        TableObject,
    )
    from wordformat.structure.registry import export_defaults

    data = export_defaults()
    yaml_str = _CONFIG_TEMPLATE_HEADER + yaml.dump(
        data, default_flow_style=False, allow_unicode=True, sort_keys=False
    )
    console.print(yaml_str, markup=False)


def main():
    from wordformat.log_config import setup_logger

    setup_logger()

    console.print(f"WordFormat v{VERSION}")

    # 无参数直接展示完整帮助
    if len(sys.argv) == 1:
        console.print("""📝 论文格式自动工具（极简命令）
==================================================
【极简命令】
wordf gj    生成文档JSON结构
wordf cf    检查格式错误
wordf af    自动格式化论文
wordf tree  查看文档结构树
wordf config  查看所有可配置字段
wordf md    Markdown 转 Docx
wordf startapi    启动API服务
wordf list-presets  列出可用预设（--preset 名称加载）

【一键示例】
wordf gj -d 论文.docx -c config.yaml -o output/
wordf cf -d 论文.docx -c config.yaml -f output/xxx.json -o output/
wordf af -d 论文.docx -c config.yaml -f output/xxx.json -o output/
wordf tree -f output/xxx.json
wordf md -d thesis.md -c config.yaml -o output/
wordf config
wordf startapi -H 127.0.0.1 -p 8000
==================================================
""")
        return

    parser = argparse.ArgumentParser(prog="wordf", description="论文格式自动工具")
    parser.add_argument(
        "--version",
        "-V",
        action="version",
        version=f"%(prog)s {VERSION}",
        help="显示版本号",
    )
    subparsers = parser.add_subparsers(dest="mode", required=True)

    # ------------------------------
    # 1. gj = 生成 JSON（自动命名）
    # ------------------------------
    p_gj = subparsers.add_parser("gj", help="生成JSON结构（自动输出到-o目录）")
    p_gj.add_argument(
        "-d",
        required=True,
        type=lambda x: validate_file(x, "文档", [".docx"]),
        help="Word文档路径",
    )
    p_gj.add_argument(
        "-c",
        default=None,
        type=lambda x: validate_file(x, "配置", [".yaml", ".yml"]),
        help="YAML配置路径（可选）",
    )
    p_gj.add_argument("-o", default="output/", help="输出目录（默认output/）")

    # ------------------------------
    # 2. cf = 检查格式
    # ------------------------------
    p_cf = subparsers.add_parser("cf", help="检查格式错误")
    p_cf.add_argument(
        "-d",
        required=True,
        type=lambda x: validate_file(x, "文档", [".docx"]),
        help="Word文档路径",
    )
    p_cf.add_argument(
        "-c",
        required=True,
        type=lambda x: validate_file(x, "配置", [".yaml", ".yml"]),
        help="YAML配置路径",
    )
    p_cf.add_argument(
        "-f",
        required=True,
        type=lambda x: validate_file(x, "JSON文件", [".json"]),
        help="JSON文件路径",
    )
    p_cf.add_argument("-o", default="output/", help="输出目录")
    p_cf.add_argument(
        "--preset",
        action="append",
        default=None,
        help="预设名（presets/ 目录下的 .py，可多次指定，后者覆盖前者）",
    )

    # ------------------------------
    # 3. af = 格式化
    # ------------------------------
    p_af = subparsers.add_parser("af", help="自动格式化论文")
    p_af.add_argument(
        "-d",
        required=True,
        type=lambda x: validate_file(x, "文档", [".docx"]),
        help="Word文档路径",
    )
    p_af.add_argument(
        "-c",
        required=True,
        type=lambda x: validate_file(x, "配置", [".yaml", ".yml"]),
        help="YAML配置路径",
    )
    p_af.add_argument(
        "-f",
        required=True,
        type=lambda x: validate_file(x, "JSON文件", [".json"]),
        help="JSON文件路径",
    )
    p_af.add_argument("-o", default="output/", help="输出目录")
    p_af.add_argument(
        "--sync",
        action="store_true",
        help="按编辑后的 JSON 在原 docx 上同步增/删/改/重排段落（JSON 与原段落数可不等）",
    )
    p_af.add_argument(
        "--preset",
        action="append",
        default=None,
        help="预设名（presets/ 目录下的 .py，可多次指定，后者覆盖前者）",
    )

    # ------------------------------
    # 4. tree = 查看文档结构
    # ------------------------------
    p_tree = subparsers.add_parser("tree", help="查看文档结构树")
    p_tree.add_argument(
        "-f",
        required=True,
        type=lambda x: validate_file(x, "JSON文件", [".json"]),
        help="JSON文件路径",
    )
    p_tree.add_argument("--confidence", action="store_true", help="显示置信度")
    p_tree.add_argument("--index", action="store_true", help="显示节点序号")
    p_tree.add_argument(
        "--filter",
        default=None,
        help="仅显示指定类别（逗号分隔，如 heading_level_1,body_text）",
    )

    # ------------------------------
    # 5. config = 查看可配置字段 / 输出配置模板
    # ------------------------------
    p_config = subparsers.add_parser("config", help="查看可配置字段 / 输出配置模板")
    p_config.add_argument(
        "-o", default=None, help="输出配置模板到文件（如 config.yaml）"
    )

    # ------------------------------
    # 6. md = Markdown 转 Docx
    # ------------------------------
    p_md = subparsers.add_parser("md", help="Markdown 转 Docx")
    p_md.add_argument(
        "-d",
        required=True,
        type=lambda x: validate_file(x, "Markdown文件", [".md"]),
        help="Markdown 文件路径",
    )
    p_md.add_argument(
        "-c",
        default=None,
        type=lambda x: validate_file(x, "配置", [".yaml", ".yml"]),
        help="YAML 配置路径（可选）",
    )
    p_md.add_argument("-o", default="output/", help="输出目录（默认output/）")
    p_md.add_argument(
        "--preset",
        action="append",
        default=None,
        help="预设名（presets/ 目录下的 .py，可多次指定，后者覆盖前者）",
    )

    # ------------------------------
    # 6b. jd = JSON 转 Docx（重建模式）
    # ------------------------------
    p_jd = subparsers.add_parser(
        "jd", help="JSON 转 Docx（从识别/编辑后的 JSON 生成全新文档）"
    )
    p_jd.add_argument(
        "-f",
        required=True,
        type=lambda x: validate_file(x, "JSON文件", [".json"]),
        help="JSON文件路径（gj 产出或 agent 编辑后）",
    )
    p_jd.add_argument(
        "-c",
        default=None,
        type=lambda x: validate_file(x, "配置", [".yaml", ".yml"]),
        help="YAML 配置路径（可选）",
    )
    p_jd.add_argument("-o", default="output/", help="输出目录（默认output/）")
    p_jd.add_argument(
        "--preset",
        action="append",
        default=None,
        help="预设名（presets/ 目录下的 .py，可多次指定，后者覆盖前者）",
    )

    # ------------------------------
    # 7. startapi = 启动API服务
    # ------------------------------
    p_startapi = subparsers.add_parser("startapi", help="启动API服务")
    p_startapi.add_argument(
        "-H", "--host", default="127.0.0.1", help="API服务地址（默认127.0.0.1）"
    )

    def _validate_port(x):
        v = int(x)
        if v < 1 or v > 65535:
            raise argparse.ArgumentTypeError(f"端口号必须在1-65535之间，但得到: {v}")
        return v

    p_startapi.add_argument(
        "-p",
        "--port",
        type=_validate_port,
        default=8000,
        help="API服务端口（默认8000）",
    )

    # ------------------------------
    # 8. list-presets = 列出可用预设
    # ------------------------------
    p_list_presets = subparsers.add_parser(
        "list-presets", help="列出 presets/ 目录下可用的预设"
    )
    p_list_presets.add_argument(
        "-v", "--verbose", action="store_true", help="显示预设文件路径"
    )

    # 解析参数
    args = parser.parse_args()

    # 只在需要输出目录的命令中创建目录（startapi 等子命令没有 -o 参数）
    _output_arg = getattr(args, "o", None)
    output_dir = Path(_output_arg) if _output_arg else Path.cwd()
    if args.mode in ["gj", "cf", "af", "md"]:
        output_dir.mkdir(parents=True, exist_ok=True)

    # ==============================
    # 执行逻辑
    # ==============================
    if args.mode == "gj":
        docx = Path(args.d)
        config = args.c
        # 自动生成 JSON 文件名：原文档名 + 10位时间戳
        doc_name = docx.stem  # 不带后缀的文件名
        timestamp = str(int(time.time()))  # 10位时间戳
        json_path = output_dir / f"{doc_name}_{timestamp}.json"

        logger.info("📌 开始生成文档结构JSON...")
        logger.info(f"📄 源文档：{docx.resolve()}")
        logger.info(f"📁 输出目录：{output_dir.resolve()}")

        # 生成并保存
        data = set_tag_main(docx_path=str(docx), configpath=config)
        with open(json_path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=4)

        logger.success(f"✅ JSON 已生成：{json_path.resolve()}")
        logger.info("💡 可复制此路径用于 cf/af 命令")

    elif args.mode == "cf":
        logger.info("🔍 开始格式检查...")
        call_args = {
            "jsonpath": args.f,
            "docxpath": args.d,
            "configpath": args.c,
            "savepath": args.o,
            "check": True,
        }
        if args.preset:
            call_args["presets"] = args.preset
        auto_format_thesis_document(**call_args)
        logger.success(f"✅ 检查完成！报告保存在：{args.o}")

    elif args.mode == "af":
        logger.info("✏️ 开始自动格式化...")
        call_args = {
            "jsonpath": args.f,
            "docxpath": args.d,
            "configpath": args.c,
            "savepath": args.o,
            "check": False,
        }
        if args.preset:
            call_args["presets"] = args.preset
        if args.sync:
            call_args["sync"] = True
        auto_format_thesis_document(**call_args)
        logger.success(f"✅ 格式化完成！新文件保存在：{args.o}")

    elif args.mode == "tree":
        logger.info("🌳 开始展示文档结构树...")
        filter_categories = None
        if args.filter:
            filter_categories = [c.strip() for c in args.filter.split(",")]
        print_tree(
            node_or_jsonpath=args.f,
            show_confidence=args.confidence,
            show_index=args.index,
            filter_categories=filter_categories,
        )

    elif args.mode == "config":
        if args.o:
            import yaml

            from wordformat.domains.thesis.rules import (  # noqa: F401 触发 @register（论文域）
                AbstractContentCN,
                AbstractContentEN,
                AbstractTitleCN,
                AbstractTitleContentCN,
                AbstractTitleContentEN,
                AbstractTitleEN,
                Acknowledgements,
                AcknowledgementsCN,
                KeywordsCN,
                KeywordsEN,
                ReferenceEntry,
                References,
            )
            from wordformat.rules import (  # noqa: F401 触发 @register（通用结构）
                BodyText,
                CaptionFigure,
                CaptionTable,
                FigureImage,
                HeadingLevel1Node,
                HeadingLevel2Node,
                HeadingLevel3Node,
                TableObject,
            )
            from wordformat.structure.registry import export_defaults

            data = export_defaults()
            yaml_str = _CONFIG_TEMPLATE_HEADER + yaml.dump(
                data, default_flow_style=False, allow_unicode=True, sort_keys=False
            )
            with open(args.o, "w", encoding="utf-8") as f:
                f.write(yaml_str)
            logger.success(f"配置模板已输出 → {args.o}")
        else:
            _show_config()

    elif args.mode == "md":
        logger.info("📝 开始 Markdown → Docx 转换...")
        call_args = {
            "md_path": args.d,
            "config_path": args.c,
            "save_dir": args.o,
        }
        if args.preset:
            call_args["presets"] = args.preset
        md_to_docx(**call_args)
        logger.success(f"✅ 转换完成！文件保存在：{args.o}")

    elif args.mode == "jd":
        logger.info("📝 开始 JSON → Docx 重建...")
        call_args = {
            "json_path": args.f,
            "config_path": args.c,
            "save_dir": args.o,
        }
        if args.preset:
            call_args["presets"] = args.preset
        out_path = json_to_docx(**call_args)
        logger.success(f"✅ 重建完成！文件保存在：{out_path}")

    elif args.mode == "list-presets":
        from wordformat.preset_loader import list_presets, preset_dir

        available = list_presets()
        if not available:
            logger.info(f"presets/ 目录下暂无可用预设：{preset_dir()}")
        else:
            logger.info(f"可用预设（{len(available)} 个）：")
            for name in available:
                mark = (
                    f"{name} <- {preset_dir() / f'{name}.py'}" if args.verbose else name
                )
                console.print(mark)
            if not args.verbose:
                logger.info("提示：加 -v 查看预设文件路径")

    elif args.mode == "startapi":
        logger.info("🚀 启动API服务...")
        logger.info(f"🌐 服务地址：http://{args.host}:{args.port}")
        logger.info(f"📖 API文档：http://{args.host}:{args.port}/docs")
        logger.info("💡 按 Ctrl+C 停止服务")

        # 动态导入并启动API服务
        import uvicorn

        from wordformat.api import app

        uvicorn.run(
            app,
            host=args.host,
            port=args.port,
            log_config=None,
            access_log=True,
            reload=False,
            use_colors=False,
        )


if __name__ == "__main__":
    main()
