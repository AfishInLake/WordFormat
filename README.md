# WordFormat

> 论文格式自动化处理工具

![License](https://img.shields.io/github/license/AfishInLake/WordFormat?color=blue)
![Python](https://img.shields.io/badge/python-3.10%2B-blue)
![PyPI](https://img.shields.io/pypi/v/wordformat?color=blue)
![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux-lightgrey)
![Downloads](https://static.pepy.tech/personalized-badge/wordformat?period=total&units=ABBREVIATION&left_color=BLACK&right_color=GREEN&left_text=downloads)

## 项目简介

**WordFormat** 是一个基于 Python 开发的 Word 文档自动化格式检查与修正工具，专为学术论文（本科/硕士/博士毕业论文、期刊论文等）的格式合规性审查设计。该工具能够智能解析 Word 文档结构，识别标题、摘要、正文、参考文献等不同段落类型，并依据自定义的格式规范自动校验文档格式，支持在违规位置添加批注或直接修正格式问题，大幅提升论文格式审核效率。

## 功能特性

### 核心能力
- **智能文档结构解析**：基于 ONNX 模型自动识别文档中的标题、摘要、正文、关键词、参考文献等段落类型，生成结构化 JSON 配置文件
- **结构短路识别**：图片段、公式段（OMML，含独立公式编号如「（2-1）」）与表格按 XML 结构直接判定，不依赖模型置信度，公式段还能按配置居中排版
- **精细化格式校验**：支持段落格式（对齐、行距、缩进、段间距）和字符格式（字体、字号、颜色、加粗/斜体/下划线）的全维度检查
- **多级别标题管理**：精准识别一级/二级/三级标题，支持自定义标题格式规范校验
- **多语言适配**：区分中英文字体/格式规则，完美支持中英文混合文档的格式检查
- **灵活的交互方式**：支持「生成结构文件→手动调整→执行校验」的分步流程，兼顾自动化与灵活性

### 实用功能
- **Markdown 转 Word**：支持将 Markdown 文件直接转换为格式化后的 .docx 文档，保留标题层级结构并自动应用配置中的格式规范
- **自动批注生成**：在格式违规位置自动添加 Word 批注，标注问题类型和修正建议
- **文档结构可视化**：通过 `wordf tree` 命令以树形结构展示文档段落分类和层级关系，支持按类别过滤、显示置信度
- **格式一键修正**：支持根据规范自动修正部分常见格式问题（如标题字号、正文行距）
- **标题自动编号**：支持自动清除手动编号并应用 Word 自动编号，可自定义编号模板（如"第X章"、"1.1.1"）、编号后缀（制表符/空格/无）和缩进设置
- **页眉页脚与页面设置**：逐节校验字号/字体/对齐/内容缺失，修正时可插入 PAGE 页码域，并写入页边距、纸张尺寸与方向、起始页码与页码格式、首页不同、奇偶页不同、打开时更新域
- **Web 可视化界面**：内置 Vue 前端界面，通过 `wordf startapi` 一键启动图形化操作面板，告别命令行
- **自定义配置**：通过 YAML 配置文件灵活定义格式规范，适配不同学校/期刊的格式要求
- **跨平台兼容**：支持 Windows/macOS/Linux 系统，基于 python-docx 实现跨平台 Word 文档处理

## 视频教程
[点击直达B站视频](https://www.bilibili.com/video/BV1aiDjB8Edg/?spm_id_from=333.1007.top_right_bar_window_history.content.click&vd_source=490c514f59611dc0b600c1da58948e14)

## 快速开始

### 环境要求
- Python 3.10+（推荐 3.11 及以上版本）
- 依赖管理工具：uv（推荐）或 pip

### 安装步骤

**方式一：pipx 安装（强烈推荐）**

`pipx` 会自动隔离环境并注册命令，安装完就能用，不会有 PATH 问题。

```bash
# 安装 pipx（如果还没有）
brew install pipx        # macOS
pip install pipx         # 其他平台

# 安装 WordFormat
pipx install wordformat

pipx install wordformat
```

安装完成后直接使用 `wordf` 或 `wordformat` 命令。

**方式二：pip 安装**

```bash
pip install wordformat
```

> 安装后如果提示"找不到 wordf 命令"，说明 Python 脚本目录不在系统 PATH 中。
> 请改用 `python3 -m wordformat` 替代，或改用 pipx 安装。

**方式三：从源码安装（开发者）**

1. **克隆项目**
   ```bash
   git clone https://github.com/AfishInLake/WordFormat.git
   cd WordFormat
   ```

2. **安装依赖**
   ```bash
   make install
   # 或使用 pip
   pip install -e .
   ```

3. **（可选）确认模型就绪**
   int8 分类模型已随包分发（`wordformat/data/model/thesis_paragraph_classifier_int8.onnx`），无需额外下载。
   ```bash
   python scripts/download_model.py  # 仅校验模型存在并提示，无下载动作
   ```

## 核心使用方法

### 命令行使用（推荐）

WordFormat 提供三种核心执行模式：

```bash
# 0. 生成配置模板
wordf config -o 配置.yaml

# 1. 生成文档结构 JSON
wordf gj -d 论文.docx -c 配置.yaml

# 2. 查看文档结构树（检查分类是否正确）
wordf tree -f 结构文件.json

# 3. 执行格式校验（添加批注，不修改原文）
wordf cf -d 论文.docx -c 配置.yaml -f 结构文件.json

# 4. 执行自动格式化（一键修正格式）
wordf af -d 论文.docx -c 配置.yaml -f 结构文件.json

# 5. 启动 Web 可视化界面
wordf startapi
# 然后在浏览器打开 http://127.0.0.1:8000

# 6. Markdown 转 Word（从 Markdown 直接生成格式化后的 .docx）
wordf md -d 论文.md -c 配置.yaml
```
### startapi命令行预览（推荐使用）

```bash
# 安装
pip install wordformat
# 启动 Web 可视化界面
wordf startapi
# 访问 http://127.0.0.1:8000

# 若提示无法找到 wordf 命令，请改用 pipx 安装
# 或直接使用：
python3 -m wordformat startapi
```

- 推荐使用.bat实现快速启动
在桌面创建`start.txt`文件，写入下列命令（点击复制即可），修改后缀为`.bat`(完整文件名称`start.bat`)，双击即可启动
```bash
python -m wordformat startapi
```
#### 配置界面
![配置界面预览](./docs/image/config.png)

#### 格式化操作界面
![格式化操作界面预览](./docs/image/format.png)

更多详细用法请查看 [使用指南](https://github.com/AfishInLake/WordFormat/blob/master/docs/usage.md)

## 预设配置

预设机制位于 `presets/` 目录：仓库内提供 `presets/_template.py` 作为编写范例，各校预设需自行添加后使用。
复制 `_template.py` 为 `presets/<你的预设名>.py` 并实现 `register(hooks)`，约定与可用事件见该文件顶部说明。

```bash
# 查看当前已安装的预设（未添加时提示暂无可用预设）
wordf list-presets
```

## 详细文档

更多详细文档请查看 `docs/` 目录：

- [安装指南](https://github.com/AfishInLake/WordFormat/blob/master/docs/installation.md) - 环境要求和安装步骤
- [使用指南](https://github.com/AfishInLake/WordFormat/blob/master/docs/usage.md) - 命令行、Python编程和API调用的详细使用方法
- [配置文件说明](https://github.com/AfishInLake/WordFormat/blob/master/docs/configuration.md) - 格式规范配置项和自定义配置方法
- [Markdown 转 Word](https://github.com/AfishInLake/WordFormat/blob/master/docs/md-to-docx.md) - Markdown → Docx 转换功能介绍与使用说明
- [常见问题](https://github.com/AfishInLake/WordFormat/blob/master/docs/faq.md) - 常见问题及解决方案
- [贡献指南](https://github.com/AfishInLake/WordFormat/blob/master/docs/contributing.md) - 如何为项目贡献代码和文档，以及分支模型、Commit 规范与自动限制
- [规则处理器指南](https://github.com/AfishInLake/WordFormat/blob/master/docs/rule-handler-guide.md) - 如何新增/自定义格式规则节点

## Star History

<a href="https://www.star-history.com/?repos=AfishInLake%2FWordFormat&type=date&legend=top-left">
 <picture>
   <source media="(prefers-color-scheme: dark)" srcset="https://api.star-history.com/chart?repos=AfishInLake/WordFormat&type=date&theme=dark&legend=top-left" />
   <source media="(prefers-color-scheme: light)" srcset="https://api.star-history.com/chart?repos=AfishInLake/WordFormat&type=date&legend=top-left" />
   <img alt="Star History Chart" src="https://api.star-history.com/chart?repos=AfishInLake/WordFormat&type=date&legend=top-left" />
 </picture>
</a>

## 许可证

[Apache License 2.0](LICENSE) - 允许自由使用、修改和分发，需保留原作者声明。

## 联系方式

- 反馈渠道：GitHub Issues（优先推荐，方便问题跟踪和交流）
- 联系邮箱：1593699665@qq.com

## 项目贡献者

待补充，欢迎各位开发者提交PR贡献代码，一起完善这个工具！
