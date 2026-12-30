# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project overview

WordFormat is a Python CLI tool that checks and auto-corrects formatting in academic Word documents (.docx). It uses an ONNX BERT model to classify paragraphs (heading, abstract, body text, keywords, references, etc.), then validates and applies formatting rules defined in a YAML config file.

**Entry points**: `wordf` and `wordformat` commands both map to `wordformat.cli:main`.

## Git conventions

- **双分支模型（`dev` 开发、`master` 发布）**：日常功能/修复/重构/文档分支一律从最新 `dev` 切出（`feature/*`、`fix/*`、`refactor/*`、`chore/*`），PR 目标分支为 `dev`；`master` 只接受 `dev` 或 `hotfix/*` 的 PR。禁止直接在 `master`/`dev` 上做非合并 commit（本地 `commit-msg` 钩子已拦截）。
- **合并方式**：`master` 和 `dev` 的 PR 只允许 **Create a merge commit**（GitHub Ruleset 禁 Squash / Rebase），严禁 `git merge -s ours` 同步分支；同步 `master` 回 `dev` 用普通 `git merge origin/master`。合并后删除源分支。
- **不要添加 `Co-Authored-By` 到 commit message 中。** Commit 首行格式为 `<type>(<scope>): <简述>`（type 限 `feat/fix/refactor/docs/style/test/chore/perf/build/ci/revert`，冒号后空格可选，首行 ≤100 字符），由本地钩子强制检查。
- **从 `master` 误切分支**：尚未 commit 时直接 `git switch -c feature/xxx origin/dev`；已 commit 时用 `git rebase --onto origin/dev origin/master` 移植到 `dev`（或向 `dev` merge），PR 目标改为 `dev`。完整细则见 `docs/contributing.md`。

## Build & test commands

```bash
# Install dev environment (creates venv, installs deps, downloads ONNX model)
make install

# Run all tests (with coverage, must reach 87%)
make tests

# Run a single test file
pytest tests/rules/test_abstract.py -v

# Run a specific test
pytest tests/rules/test_abstract.py::TestAbstractTitleContentENBase -v

# Run tests matching a keyword
pytest tests/ -k "Abstract" -v

# Lint & format
ruff check src/
ruff format src/

# Run API server locally
make server
# or: wordf startapi

# Lint only (no tests)
make lint

# Build distributable package
make build

# Build Vue UI and copy into api/static
make build-ui

# Clean build artifacts
make clean

# Run pre-commit checks on all files
pre-commit run --all-files
```

## Install variants

```bash
pip install -e "."              # core (includes FastAPI server)
pip install -e ".[test]"        # core + pytest plugins
pip install -e ".[dev]"         # everything (test, pre-commit, ruff, pyinstaller)
```

## Pre-commit hooks

Pre-commit runs on `pre-commit`, `commit-msg` and `pre-push` stages, configured in `.pre-commit-config.yaml` (install `commit-msg` via `pre-commit install --hook-type commit-msg` or `make install`):

- **sync-version** — mirrors `pyproject.toml` version into `_version.py`
- **check-git-commit-rules** — `commit-msg` stage: blocks non-merge commits directly on `master`/`dev`, enforces Conventional Commits header, rejects `Co-Authored-By` (`scripts/check_git_commit_rules.py`)
- **end-of-file-fixer** / **trailing-whitespace** / **debug-statements** / **check-yaml** / **pretty-format-json** — standard fixers
- **pyupgrade** — auto-modernizes Python syntax (`--py3-plus`)
- **ruff** — lint + format (auto-fix)

## Ruff config (pyproject.toml)

- **Line length**: 108 (pycodestyle), 200 (docstrings)
- **Complexity**: max 10 (mccabe)
- **Quote style**: double, space indent
- **Per-file ignores**: `__init__.py` (F401/F403/E501), `tree.py`/`cli.py` (T201 print), `body.py`/`heading.py`/`numbering.py`/`_text.py` (C901 complexity)

## Environment variables

| Variable | Purpose | Default |
|----------|---------|---------|
| `WORDFORMAT_BASE_DIR` | Override working directory | auto-detected from project root |
| `WORDFORMAT_API_KEY` | API key for model service | `""` |
| `WORDFORMAT_MODEL` | Model identifier | `""` |
| `WORDFORMAT_MODEL_URL` | Model service URL | `""` |
| `BATCH_SIZE` | ONNX inference batch size | `64` |
| `HOST` / `PORT` | API server bind | `127.0.0.1` / `8000` |

## Architecture: core data flow

**Skeleton** (`skeleton/`, 四个名词 + 一个动词): all pipelines are expressed against one explicit framework:
- `Source` (`skeleton/source.py`) — input-source contract (`SourceKind.DOCX_JSON` / `MARKDOWN` / `JSON`) → `FormatContext`.
- `Structure` (`skeleton/structure.py`) — tree contract: `flatten_nodes`, `iter_nodes`, `align_paragraphs` (position-based 1:1 binding, raises `StructureMismatchError`).
- `Rule` (`skeleton/rule.py`) — rule-node protocol + `run_rules` dispatch (`FormatNode` is the built-in implementation).
- `Adapter` (`skeleton/adapter.py`) — unified extension assembly: `BuiltinAdapter`, `DomainAdapter`, `PresetAdapter`, installed in order by `assemble()`.
- `run(flow, ctx)` (`skeleton/flow.py`) — declarative pipeline execution; every entry's stage list lives only in `pipeline/flows.py`.

Entry functions in `pipeline/orchestrate.py` only build a `Source`, assemble adapters, and call `run(flow_for(source.kind), ctx)`. New features should plug into one of the five skeleton points instead of hand-assembling stage lists or adding a sixth extension mechanism.

The tool operates in two phases that are intentionally separated so users can inspect and manually adjust the intermediate JSON before applying formatting:

```
wordf gj (generate JSON)          wordf cf / wordf af (check/apply format)
─────────────────────          ───────────────────────────────────
.docx → ONNX classify →        JSON tree → match paragraphs by
        flat JSON per para               position order (zip) →
                                          per-node style check/apply
```

**Phase 1 — Classification** (`classify/tag.py` → `base.py`):
- `DocxBase.parse()` loads a .docx, iterates paragraphs, batches them through ONNX BERT inference (`agent/onnx_infer.py`), and returns a flat list of `{category, text, score, comment}` dicts saved as JSON.

**Phase 2 — Tree building** (`structure/`):
- `DocumentBuilder.build_from_json()` feeds the flat JSON list into `DocumentTreeBuilder.build_tree()`, which creates a hierarchical `FormatNode` tree. `LEVEL_MAP` in `structure/settings.py` maps category strings to numeric levels; `CATEGORY_TO_CLASS` is auto-built from `@register` decorators on `FormatNode` subclasses.
- `node_factory.create_node()` instantiates the right `FormatNode` subclass and calls `load_config()`, which walks the YAML dict along `NODE_TYPE` path, merges with class `DEFAULTS`, and stores a `DotDict`.

**Phase 3 — Matching & formatting** (`pipeline/stages.py`):
- Each paragraph in the document is matched to a tree node by position order: `_flatten_tree_nodes()` converts the tree to a flat DFS list, then `zip()` pairs nodes with `document.paragraphs` by index.
- Before formatting, `node.apply_replace(doc)` checks for a `replace` field in the JSON value dict; if present, it substitutes the paragraph's run text with the replacement string.
- The tree is also mutated by hook callbacks: the thesis domain registers `thesis.tree_normalize` on `on_tree_normalize`, which calls `promote_bodytext_in_subtrees_of_type()` to replace generic `body_text` nodes under specific parents (e.g. `AbstractTitleCN`) with typed content nodes (e.g. `AbstractContentCN`).
- `apply_format_check_to_all_nodes()` recursively traverses the tree. Around each node it emits `before_node_format` / `after_node_format` hooks; the thesis domain's `thesis.caption_numbering` consumes `before_node_format` to maintain chapter/figure/table counters and inject `chapter_number` into caption node values.
- For each node it calls `node.check_format(doc)` or `node.apply_format(doc)`, which delegate to `node._base(doc, p, r)` — the boolean flags control whether paragraph styles (`p`) and run styles (`r`) are checked (diffed) or applied (written).

**Phase 4 — Numbering** (apply mode only, `numbering.py`):
- `process_heading_numbering()` strips manual heading numbers from run text and applies Word auto-numbering definitions.

## Key directories & files

| Path | Purpose |
|------|---------|
| `src/wordformat/cli.py` | CLI entry point (`gj`/`cf`/`af`/`tree`/`config`/`startapi` subcommands) |
| `src/wordformat/classify/tag.py` | Classification entry point: loads doc, calls `DocxBase`, returns JSON |
| `src/wordformat/base.py` | `DocxBase`: docx loading + ONNX batch inference + domain postprocess dispatch (`get_postprocess(domain)`, unregistered domain skips) |
| `src/wordformat/skeleton/` | Explicit framework: `Source` / `Structure` / `Rule` / `Adapter` / `Flow` + `run(flow, ctx)` |
| `src/wordformat/pipeline/flows.py` | The single declaration site for every entry's stage list (`DOCX_JSON_FLOW`, `MARKDOWN_FLOW`, `JSON_FLOW`) |
| `src/wordformat/pipeline/stages.py` | Pipeline stages: delegates tree flatten/alignment/traversal to `skeleton.structure`, emits hook events, calls check/apply on each node, saves documents |
| `src/wordformat/pipeline/orchestrate.py` | Thin entry points (`auto_format_thesis_document`, `md_to_docx`, `json_to_docx`): build `Source`, assemble `default_adapters`, call `run(flow_for(kind), ctx)` |
| `src/wordformat/hooks.py` | `HookRegistry`: event registration / emitting / unregister; events `on_tree_normalize`, `on_format_begin`, `before_node_format`, `after_node_format`, `on_summary_build`, `before_document_save`, `on_comment` |
| `src/wordformat/handlers.py` | Builtin (domain-agnostic) mechanisms registered as `builtin.post_process` / `builtin.header_footer` |
| `src/wordformat/domains/` | Document-domain registry (`@register_domain` / `load_domain` / auto-discovery via pkgutil) and domain assemblies. A domain is a self-contained package: `domains/thesis/` = entry (`__init__.py`: `register_handlers` hook callbacks) + `rules/` (domain nodes) + `postprocess.py` (classification chain, registers via `register_postprocess`). Frame-side dispatch: `domains/postprocess.py` (classification) + `structure/registry.py` (nodes) |
| `src/wordformat/preset_loader.py` | Preset loading: `PRESET_MANIFEST` + `register(hooks)`, loaded after builtin handlers and domain so presets can override anything |
| `src/wordformat/rules/node.py` | `FormatNode` base class and `TreeNode` |
| `src/wordformat/rules/heading.py` | Heading level 1/2/3 nodes (no longer overrides `load_config`) |
| `src/wordformat/rules/body.py` | Body text node with punctuation checking |
| `src/wordformat/rules/caption.py` | Caption formatting and numbering check/apply |
| `src/wordformat/rules/object.py` | FigureImage and TableObject nodes |
| `src/wordformat/domains/thesis/rules/` | Thesis-specific nodes: abstract / keywords / references / acknowledgement (CN + EN) — registered via `@register` into the domain registry |
| `src/wordformat/style/diff.py` | `CharacterStyle` and `ParagraphStyle` with diff/apply logic |
| `src/wordformat/style/defs.py` | Enums: `FontSize`, `FontColor`, `FontName`, `Alignment`, `LineSpacingRule`, etc. |
| `src/wordformat/config/models.py` | `NodeConfigRoot` (dict subclass with dot access + `collect_style_configs()`) |
| `src/wordformat/config/loader.py` | `LazyConfig` (normal class, not singleton) for YAML loading |
| `src/wordformat/config/dotdict.py` | `DotDict` (dict with dot access), `BASE_FORMAT` defaults, `deep_merge` |
| `src/wordformat/structure/registry.py` | `Registry` class (per-domain instance, `get_registry(domain)`) + `@register` decorator + `export_defaults()`; `default_registry` is the thesis instance, module-level `_registry`/`_level_registry` are compat shims into it |
| `src/wordformat/structure/settings.py` | `CATEGORY_TO_CLASS` and `LEVEL_MAP` (auto-built from registry) |
| `src/wordformat/numbering.py` | Heading auto-numbering (clear manual + apply Word numbering) |
| `src/wordformat/tree.py` | `Tree`, `TreeNode`, `Stack` data structures |
| `src/wordformat/api/__init__.py` | FastAPI app. Serves Vue SPA from `api/static/`. |
| `src/wordformat/agent/` | `onnx_infer.py` (ONNX model inference), `message.py` (messaging) |
| `src/wordformat/settings.py` | Global config: `BASE_DIR`, `SERVER_HOST`, model/env settings |
| `tests/` | 21 test files mirroring src/ structure, 955 tests, 87% coverage |
| `presets/` | Per-university preset YAML configs |
| `wordformat-skill/` | AI assistant skill definition for Claude Code integration |

## FormatNode subclass pattern

Each `FormatNode` subclass declares class-level attributes and optionally implements `_base(doc, p, r)`:

- `NODE_TYPE` — dot-separated YAML path (e.g. `"abstract.chinese.title"`, `"references.entry"`, `"body.text"`)
- `NODE_LABEL` — Chinese label for comment annotations
- `DEFAULTS` — dict of default formatting values, merged with YAML overrides at load time
- `RULES` — optional dict of `rule_name → handler_method` for config-gated business rules
- `DEFAULT_RULES` — always-on rules (paragraph_style + character_style)

Use `@register("category_name", level=N)` decorator to auto-register in `CATEGORY_TO_CLASS` and `LEVEL_MAP`. Import the class in `rules/__init__.py`.

## Test conventions

- Tests are organized in `tests/` directory mirroring `src/wordformat/` structure (e.g. `tests/rules/` ↔ `src/wordformat/rules/`).
- Tests use `python-docx` `Document()` to create in-memory test docs. Patches via `unittest.mock.patch`.
- `conftest.py` provides shared fixtures: `doc`, `config_path`, `root_config`, `temp_docx`, `temp_json`, and `reset_config`/`reset_style_warning` autouse fixtures.

## Config model structure

Config is defined by `DEFAULTS` dict on each `FormatNode` subclass. YAML overrides are merged at load time. `NodeConfigRoot` (dict subclass in `config/models.py`) provides dot-notation access and `collect_style_configs()`. Use `wordf config -o config.yaml` to export a complete config template with all defaults. `BASE_FORMAT` in `config/dotdict.py` provides shared global format defaults.
