<!--
感谢提交 PR！请根据实际情况勾选下方清单，删除不适用部分。
提交前请删除本说明。
-->

## 📌 关联 Issue
- Closes #xxx
- Related to #yyy

---

## 🎯 变更概述

- [ ] **兼容现有功能**（默认选项）
- [ ] **包含破坏性更新**（如勾选，请完整填写以下内容）

### ⚠️ 破坏性更新说明（仅当上方勾选时填写）
- **受影响的用户场景**
  > （例如：使用 `v0.2` 格式配置文件的用户升级后将遇到解析错误）

- **具体变更点**
  > （例如：YAML 配置中 `style.font_size` 字段已移除，改为嵌套结构 `style.font.size`）

- **迁移建议**
  > （例如：请将 `font_size: 12` 更新为 `font: { size: 12 }`）

- **是否提供自动迁移工具？**
  - [ ] 是（路径：`scripts/migrate_v02_to_v03.py`）
  - [ ] 否

---

## ✅ 提交前自查清单


### 🔹 测试保障
- [ ] 已通过 `make test`（或等效命令）
- [ ] 新增/修改的功能有对应单元测试（位于 `tests/` 目录）
- [ ] **所有测试均使用 `io.BytesIO`，未保存任何临时 `.docx` 文件到磁盘**
- [ ] 测试覆盖了正常路径、边界情况和错误输入

### 🔹 配置与兼容性
- [ ] YAML 配置变更向后兼容（旧配置仍能运行，或提供迁移说明）
- [ ] 新增配置项已在 `example/` 中提供示例
- [ ] 不依赖未声明的第三方库（`requirements.txt` 或 `pyproject.toml` 已更新）

### 🔹 文档与示例
- [ ] `README.md` 已更新（如新增功能说明、命令参数）
- [ ] 示例文档（`example/`）能正常运行且反映最新能力
- [ ] 复杂逻辑已添加必要注释（尤其是涉及 `python-docx` 底层操作的部分）

### 🔹 安全与资源
- [ ] 无敏感信息泄露（如 API Key、本地路径）
- [ ] 无内存泄漏风险（如大文档处理时及时释放对象）
- [ ] 未使用不安全的反序列化（如 `pickle`、`yaml.load` 未指定 `Loader`）

### 🔹 分支与提交（详见 [贡献指南](https://github.com/AfishInLake/WordFormat/blob/master/docs/contributing.md)）
- [ ] 日常功能/修复/文档分支基于最新 `dev` 切出且 PR 目标为 `dev`；仅 `hotfix/*` 或 `dev` 发布 PR 以 `master` 为目标，无无关提交
- [ ] PR 标题与 Commit 信息符合 Conventional Commits（如 `feat: 支持表格自动编号`），且**未包含 `Co-Authored-By`**
- [ ] 合并方式选择 **Create a merge commit**（本仓库禁止对 `master`/`dev` 使用 Squash / Rebase 合并），合并后删除源分支

---
> 💡 温馨提示：勾选 `[x]` 表示你已确认该项。未勾选项可能成为 Review 阻塞点。
