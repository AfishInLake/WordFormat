# 贡献指南

感谢您对 WordFormat 项目的关注和支持！本文档将指导您如何为项目贡献代码、文档和其他资源，共同完善这个论文格式自动化处理工具。

## 贡献方式

### 1. 提交 Issue

您可以通过提交 Issue 来：
- 反馈 bug
- 提出新功能建议
- 补充格式配置模板需求
- 讨论项目发展方向

### 2. 提交 Pull Request

您可以通过提交 Pull Request 来：
- 修复 bug
- 新增格式检查规则
- 完善核心功能
- 优化文档
- 改进代码质量

### 3. 完善配置模板

您可以通过以下方式完善配置模板：
- 补充不同学校/期刊/学位的论文格式配置YAML文件，提交到 `example/` 目录
- 改进现有模板，使其更加准确和全面
- 补充标题自动编号配置（numbering 节点），适配不同学校的编号格式要求
- 为模板添加详细注释，提高可读性

## 开发规范

### 1. 代码规范

- 代码遵循 PEP 8 编码规范
- 使用清晰的变量/函数命名，避免使用缩写和模糊命名
- 保持代码风格一致性，包括缩进、空格和换行
- 避免使用魔法数字，使用命名常量代替

### 2. 注释规范

- 新增功能/规则需添加对应的注释
- 关键逻辑添加使用示例
- 复杂算法添加详细说明
- 保持注释与代码同步，避免过时注释

### 3. 提交规范

提交信息遵循 Conventional Commits，且**禁止携带 `Co-Authored-By` 署名行**。完整格式、分支与合并红线见下方 [分支、提交与合并规范](#分支提交与合并规范含自动限制)。

### 4. 测试规范

- 新增功能需添加对应的测试用例
- 确保所有测试通过后再提交 Pull Request
- 测试用例应覆盖正常情况和边界情况
- 测试代码应简洁明了，易于理解

## 分支、提交与合并规范（含自动限制）

本项目采用 **双分支模型**：`master` 存放稳定发布版本，`dev` 作为日常集成分支。所有代码变更原则上通过 Pull Request 进入 `dev`，再定期从 `dev` 发布到 `master`。

### 1. 分支角色与命名

| 分支类型 | 命名格式 | 从哪里切出 | PR 目标分支 | 生命周期 |
|---|---|---|---|---|
| 稳定主分支 | `master`（固定） | — | 只接受 `dev` 或 `hotfix/*` | 长期存在，禁止直接提交功能代码 |
| 集成分支 | `dev`（固定） | — | 只接受同源 `feature/*`、`fix/*`、`refactor/*` 等分支 | 长期存在，禁止直接提交功能代码 |
| 新功能 | `feature/简短英文描述` | 最新 `dev` | `dev` | 合并后立即删除 |
| 缺陷修复 | `fix/简短英文描述` | 最新 `dev` | `dev` | 合并后立即删除 |
| 重构/维护 | `refactor/...`、`chore/...`、`docs/...` | 最新 `dev` | `dev` | 合并后立即删除 |
| 紧急热修 | `hotfix/简短英文描述` | 最新 `master` | `master`（合并后同步回 `dev`） | 合并后立即删除 |

**分支操作纪律：**
1. **切分支前先拉最新代码**，且确认起点分支正确（日常开发一律从 `dev` 切，不要从 `master` 切）：
   ```bash
   git checkout dev
   git pull --ff-only origin dev
   git switch -c feature/your-feature-name
   ```
2. **分支名统一小写、用连字符分隔**，不要使用 `pr-107`、`v2.0` 这类临时编号或版本号当功能分支名（本地临时查看 PR 的分支用完即删）。
3. **合并后立即删除源分支**（GitHub 合并页点 Delete branch，本地执行 `git branch -d <分支名>`）。被 Squash 或 cherry-pick 过的旧分支**绝不要继续在上面开发再合一次**，否则会产生重复补丁和冲突。
4. 清理本地分支时优先用 `git branch -d`（未合并会拒绝删除）。删 `-D` 强删或长期未同步的分支前，先确认其提交是否已进主干；若含有未合并的独有提交（如旧重构实验分支），**先打归档标签备份再删**：
   ```bash
   git tag archive/<branch-name> <branch-name>
   git branch -D <branch-name>
   ```
5. 定期清理远程已删除分支对应的本地跟踪引用：`git fetch --prune origin`。

#### 从 `master` 误切分支了怎么办？（`dev` 开发、`master` 发布的补救方法）

本仓库的硬性要求是 **日常开发一律基于 `dev`，`master` 只用于接收 `dev` 发布或 `hotfix/*` 热修**。如果代码或分支是从 `master` 直接切出来的，按所处阶段补救即可，不需要重做代码：

- **情况一：还没 commit，改动只在工作区**
  把未提交改动直接带到基于 `dev` 的新分支上即可（当前 `master` 与 `dev` 文件内容一致，不会冲突）：
  ```bash
  git switch -c feature/xxx origin/dev
  # 然后正常 git add <具体文件> && git commit
  ```
  若提示文件有差异无法切换，先 `git stash push -u -m wip`，切换后再 `git stash pop`。

- **情况二：已经切了分支并 commit 了若干次，但还没提 PR**
  1. **首选：只把属于自己的提交移植到 `dev`（rebase --onto）**，它能精准跳过 `master` 上的发布/hotfix 提交，只摘取该分支独有的 commit：
     ```bash
     git fetch origin
     git switch feature/xxx
     git rebase --onto origin/dev origin/master feature/xxx
     # 若中途有冲突：解决后 git add <冲突文件> && git rebase --continue
     # 若该分支之前推过远程，更新远程自己的功能分支：
     git push --force-with-lease origin feature/xxx
     ```
     注意：`--force-with-lease` **只允许用在自己个人的 `feature/*` 等功能分支上**，绝不可用于 `master`/`dev`；若同事也在用这个分支，改用下一条非变基方式。
  2. **备选（不改写历史，适合多人共用分支）：把 `dev` 合并进当前分支**
     ```bash
     git switch feature/xxx
     git merge origin/dev        # 正常解决冲突并提交 merge commit
     git push origin feature/xxx
     ```
  3. 当前仓库 `origin/master` 是 `origin/dev` 的祖先，对刚从当前 `master` 切出、历史干净的简单分支，直接 `git rebase origin/dev`（或在 PR 上改 base）也是干净的。

- **情况三：已经向 `master` 提了 PR**
  1. 在 GitHub PR 页面右上角点击 **Edit**，把目标分支 `base` 从 `master` 改为 **`dev`**，GitHub 会自动重新计算改动范围。
  2. 若改完 base 后提示存在冲突，在本地按「情况二」执行 `git rebase --onto origin/dev origin/master` 或 `git merge origin/dev`，推送后 PR 即可正常合并。
  3. 如果 PR 里已经混入 `master` 独有的合并/发布提交（页面显示的 commits 比预期多），务必在本地用 `rebase --onto` 清理后再 push，不要把 `master` 再倒灌进 `dev`（除非这是发布后的正常 `master → dev` 同步）。
- **协作者/外部 fork 从 `master` 切的分支**：GitHub `Branch policy` 检查会对所有目标为 `master` 且来源分支名不是 `dev` 或 `hotfix/*` 的 PR **直接报错拦截**（包括外部 fork PR），作者需要把 PR 的 base 改为 `dev` 并按上面的步骤调整分支。

### 2. Commit Message 规范（本地钩子强制检查）

格式遵循 [Conventional Commits](https://www.conventionalcommits.org/zh-hans/)：

```
<type>(<scope>): <变更简述>

<可选正文：说明为什么改、怎么改>
```

- **`<type>` 必填**，仅限：`feat`（新功能）、`fix`（缺陷修复）、`refactor`（重构）、`docs`（文档）、`style`（不影响逻辑的格式调整）、`test`（测试）、`chore`（构建/工具/杂项）、`perf`（性能）、`build`（打包）、`ci`（CI 配置）、`revert`（回滚）。
- **`<scope>` 可选**，写模块或领域名（如 `caption`、`pipeline`、`domains`），冒号后**必须有一个英文空格**，简述中英文均可。
- **破坏性变更**在括号后加 `!`（如 `refactor(core)!: 移除旧版配置结构`），并在正文说明迁移方式。
- **首行长度不超过 100 字符**，一句话说清“做了什么”；`git log` 风格保持统一，方便生成 Changelog。
- **严禁添加 `Co-Authored-By` 署名行**（包括大小写变体，如 `Co-authored-by:`），也不要添加 AI 工具自动附加的署名尾注。
- 若对应 GitHub Issue，可在正文写 `Closes #123` 或 `Refs #123`。

正确示例：
```
feat: 支持标题段前分页
fix(caption): 修正题注章节号偏移与参考文献编号遗漏
refactor(pipeline): 拆分样式定义与文本操作模块

Closes #107
```

错误示例（都会被钩子拦截）：
- `feat:没有空格`（冒号后缺空格）
- `修改标题 bug`（缺少 type 前缀）
- 末尾带 `Co-Authored-By: xxx <xxx@qq.com>`

**提交内容纪律：**
- **原子提交**：一个 commit 只做一件逻辑完整的事，不要混入无关格式化或临时调试代码。
- **不要习惯性 `git add .` 盲加**：先 `git status` 检查，避免把临时 `.docx`、测试输出、日志、个人笔记目录提交进去。测试规则用 `io.BytesIO`，不把临时 `.docx` 写到磁盘。
- 提交前仓库会自动运行 pre-commit（pyupgrade、ruff 等）；若钩子自动修改了文件，先 `git add` 补进暂存区再重新 commit，**不要用 `--no-verify` 绕过检查**。

### 3. 合并与历史同步红线（最重要）

以下规则用于防止 `master` 与 `dev` 提交历史再次分叉：

1. **合入 `master` 或 `dev` 的 PR 一律使用 `Create a merge commit`（创建合并提交）**，不要使用 Squash merge 或 Rebase merge。
   - 原因：Squash / Rebase 会把分支上的原始 commit 改写成全新哈希，导致 `dev` 与 `master` 内容相同但提交历史不同源，后续反复产生冲突和“幽灵领先提交”。
   - GitHub 仓库 Ruleset 已把 `master` 和 `dev` 的 `allowed_merge_methods` 限制为 **`merge`**，界面上不会提供 squash/rebase 选项。
2. **`dev` → `master` 发布 PR 必须走 GitHub PR 页面合并**，目标分支为 `master` 的 PR 来源分支只允许 `dev` 或 `hotfix/*`（CI `Branch policy` 检查）。
3. **严禁使用 `git merge -s ours` 同步分支**：`-s ours` 只记录父节点而丢弃对方文件内容，属于掩盖分叉的假同步。正确的同步方式是把 `master` 普通合并回 `dev`：
   ```bash
   git checkout dev
   git pull --ff-only origin dev
   git merge origin/master          # 普通合并；如有冲突正常解决后提交
   git push origin dev
   ```
4. **禁止对 `master` 和 `dev` 使用 `git push --force`（强推）或删除远程分支**（Ruleset 已强制禁止非快进推送和分支删除）。

### 4. 自动限制与本地启用方式

仓库已配置三层限制，规范不靠自觉：

| 层级 | 机制 | 拦截内容 | 何时生效 |
|---|---|---|---|
| 本地提交时 | pre-commit `commit-msg` 钩子（`scripts/check_git_commit_rules.py`） | ① 直接在 `master`/`dev` 上做非合并 commit；② 首行不符合 `<type>(<scope>): <简述>` 或超过 100 字符；③ 含 `Co-Authored-By` | 执行 `git commit` 时立即拦截 |
| GitHub PR 检查时 | CI 工作流 `.github/workflows/branch-policy.yml`（`Branch policy`） | 所有 PR（含外部 fork）合入 `master` 的来源不是 `dev`/`hotfix/*`、向 `dev` 提 `master` PR、同源 PR 标题不符合格式 | 开 PR / 更新 PR 时标记红叉（合并进 `dev` 后可加入 Ruleset 必需检查） |
| GitHub 服务端合并时 | Repository Ruleset `save_branches`（作用于 `master` 和 `dev`） | 删除分支、非快进强推、Squash/Rebase 合并、绕过必需状态检查（三平台 Test）直接合并 | 在 GitHub 上合并或推送时拦截 |

**本地钩子启用（只需一次）：**

- 执行 `make install` 会自动安装 `pre-commit` 和 `commit-msg` 两类钩子；如果之前已经安装过环境，手动补装 `commit-msg` 钩子即可：
  ```bash
  .venv/bin/pre-commit install
  .venv/bin/pre-commit install --hook-type commit-msg
  ```
- 安装后可用 `git log -1 --format=%B` 查看刚才的提交信息验证钩子。

**紧急豁免（仅限特殊场景，事后必须补说明）：**
- 允许在 `master`/`dev` 上产生非合并提交（例如极少数手工整理提交）：`ALLOW_MAINLINE_COMMIT=1 git commit ...`
- 临时跳过全部 Git 提交规范检查：`SKIP_GIT_RULES=1 git commit ...`
- 注意：本地豁免**绕不过 GitHub 服务端 Ruleset 的禁止强推/删分支/仅 Merge 合并限制**；管理员账号在 GitHub 上虽拥有 Bypass 权限，日常也应遵守本规范，不要滥用 bypass 直接推主干。

## 开发流程

### 1. 环境准备

1. **克隆仓库**
   ```bash
   git clone https://github.com/AfishInLake/WordFormat.git
   cd WordFormat
   ```

2. **创建虚拟环境**
   ```bash
   uv venv
   # 或使用 venv
   python -m venv venv
   ```

3. **激活虚拟环境**
   ```bash
   # Windows
   venv\Scripts\activate
   # macOS/Linux
   source venv/bin/activate
   ```

4. **安装依赖**
   ```bash
   # 安装完整开发环境（包含测试、构建、API 等所有依赖）
   uv pip install -e ".[dev]"
   # 或仅安装核心依赖
   pip install -e .
   ```

### 2. 开发流程

1. **创建分支**（基于最新 `dev`；紧急线上热修才基于 `master` 并使用 `hotfix/...`）
   ```bash
   git checkout dev
   git pull --ff-only origin dev
   git switch -c feature/your-feature-name
   # 或
   git switch -c fix/your-bug-fix
   ```

2. **开发功能**
   - 实现功能或修复 bug
   - 添加测试用例
   - 完善文档

3. **运行测试**
   ```bash
   # 运行所有测试
   pytest
   # 运行特定模块的测试
   pytest tests/test_specific_module.py
   ```

4. **检查代码质量**
   ```bash
   # 检查代码风格
   ruff check src/
   # 检查类型注解
   mypy src/
   ```

5. **提交代码**
   ```bash
   git add .
   git commit -m "feat: add new feature"
   git push origin feature/your-feature-name
   ```

6. **创建 Pull Request**
   - 访问 GitHub 仓库，点击 "Pull requests" → "New pull request"
   - **日常变更目标分支（base）选择 `dev`**（只有 `hotfix/*` 或 `dev` 发布 PR 才选 `master`），来源分支（compare）选择您的功能分支
   - PR 标题遵循 `<type>: <简述>` 格式（如 `feat: 支持标题段前分页`），否则 `Branch policy` 检查会失败
   - 填写 Pull Request 描述，勾选自查清单
   - 点击 "Create pull request"

### 3. 代码审查流程

1. **维护者审查**：项目维护者会审查您的代码变更（当前仓库 Ruleset 要求至少 1 个 approving review、解决所有 review 对话并通过三平台 CI）
2. **反馈修改**：根据审查意见修改代码，推送到同一功能分支
3. **测试验证**：确保 `Test (macos-latest)`、`Test (ubuntu-latest)`、`Test (windows-latest)` 与 `Branch policy` 检查全部通过
4. **合并代码**：使用 **Create a merge commit** 合并到目标分支，并在 GitHub 上点击 **Delete branch** 删除源分支

## 文档贡献

### 1. 文档结构

- `docs/` 目录下的文档按功能和使用场景分类组织
- 文档使用 Markdown 格式编写
- 文档应清晰明了，结构合理

### 2. 文档类型

- **教程文档**：面向新用户的入门指南
- **参考文档**：详细的 API 和配置项说明
- **示例文档**：常见使用场景的示例代码
- **贡献文档**：如何为项目贡献代码和文档

### 3. 文档规范

- 使用清晰的标题层级
- 代码示例使用代码块格式
- 表格使用 Markdown 表格格式
- 图片使用相对路径引用
- 链接使用 Markdown 链接格式

## 配置模板贡献

### 1. 模板结构

- 配置模板存放在 `example/` 目录下
- 模板使用 YAML 格式编写
- 模板应包含详细注释

### 2. 模板类型

- **学位论文模板**：本科、硕士、博士毕业论文模板
- **期刊论文模板**：不同期刊的论文格式模板
- **会议论文模板**：不同会议的论文格式模板

### 3. 模板规范

- 模板名称应清晰明了，包含适用范围
- 模板应包含完整的格式配置项
- 模板应添加详细注释，说明各配置项的含义
- 模板应经过测试验证，确保能够正常工作

## 行为准则

- 尊重他人，保持友好和专业的态度
- 接受建设性批评，积极改进
- 专注于项目目标，避免无关讨论
- 帮助新成员，营造良好的社区氛围

## 联系方式

- **GitHub Issues**：优先推荐，方便问题跟踪和交流
- **邮箱**：1593699665@qq.com

## 致谢

感谢所有为 WordFormat 项目做出贡献的开发者和用户！您的支持和贡献是项目不断发展的动力。

---

**让我们一起努力，打造更好的论文格式自动化处理工具！**
