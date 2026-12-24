"""本地 Git 提交守卫脚本的单元测试。"""

import importlib.util
from pathlib import Path

SCRIPT_PATH = Path(__file__).resolve().parents[1] / "scripts" / "check_git_commit_rules.py"
spec = importlib.util.spec_from_file_location("check_git_commit_rules", SCRIPT_PATH)
rules = importlib.util.module_from_spec(spec)
spec.loader.exec_module(rules)


class TestValidateBranch:
    def test_blocks_direct_commit_on_master_and_dev(self):
        for branch in ("master", "dev"):
            assert rules.validate_branch(branch), f"{branch} should be blocked"

    def test_allows_feature_branch(self):
        assert rules.validate_branch("feature/xxx") == []
        assert rules.validate_branch("refactor/node-style") == []

    def test_allows_merge_commit_and_emergency_override_on_mainline(self):
        assert rules.validate_branch("dev", is_merge=True) == []
        assert rules.validate_branch("dev", allow_mainline=True) == []


class TestValidateMessage:
    def test_accepts_conventional_commits_with_or_without_scope(self):
        assert rules.validate_message("feat: 支持标题段前分页") == []
        assert rules.validate_message("fix(caption): 修正题注编号遗漏") == []
        assert rules.validate_message("refactor(core)!: 重构样式写入接口") == []
        assert rules.validate_message("refactor!: 重构样式写入接口") == []

    def test_accepts_optional_space_after_colon(self):
        assert rules.validate_message("feat:缺少空格也允许") == []

    def test_rejects_missing_subject_or_unknown_type_or_long_header(self):
        assert rules.validate_message("feat:   ")
        assert rules.validate_message("unknown: 不支持的类型")
        assert rules.validate_message("feat: " + "x" * 101)

    def test_rejects_co_author_trailer(self):
        errors = rules.validate_message("feat: 新功能\n\nCo-Authored-By: Someone <a@b.com>\n")
        assert len(errors) == 1
        assert "Co-Authored-By" in errors[0]

    def test_allows_auto_merge_message_and_still_blocks_co_author(self):
        assert rules.validate_message("Merge branch 'master' into dev") == []
        assert rules.validate_message("Merge branch 'master'\nCo-authored-by: X <x@y.z>")
