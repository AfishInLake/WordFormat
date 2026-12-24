"""Git 提交本地守卫：限制在 master/dev 直接提交、校验 Commit Message 格式、禁止 Co-Authored-By。

由 pre-commit 的 commit-msg 阶段调用，也可独立运行：
    python scripts/check_git_commit_rules.py <commit-message-file>

紧急豁免（仅限必要场景，不要滥用）：
    ALLOW_MAINLINE_COMMIT=1  允许在 master/dev 上提交非合并提交
    SKIP_GIT_RULES=1         跳过全部检查
"""

from __future__ import annotations

import os
import re
import subprocess
import sys
from pathlib import Path

PROTECTED_BRANCHES = frozenset({"master", "dev"})

ALLOWED_TYPES = ("feat", "fix", "refactor", "docs", "style", "test", "chore", "perf", "build", "ci", "revert")
HEADER_RE = re.compile(
    r"^(?P<type>" + "|".join(ALLOWED_TYPES) + r")(\((?P<scope>[^()\s]+)\))?(?P<bang>!)?: (?P<subject>.+)$"
)
CO_AUTHOR_RE = re.compile(r"^\s*co-authored-by\s*:", re.IGNORECASE | re.MULTILINE)
MAX_HEADER_LENGTH = 100

# 这些前缀由 git merge / revert / rebase --fixup 自动生成，豁免格式与分支拦截
AUTO_PREFIXES = ("Merge ", "Revert ", "fixup! ", "squash!")


def is_auto_message(message: str, *, in_merge: bool = False) -> bool:
    """判断是否为合并/回滚/fixup 自动生成的提交。"""
    first_line = message.lstrip().splitlines()[0] if message.strip() else ""
    return in_merge or any(first_line.startswith(prefix) for prefix in AUTO_PREFIXES)


def validate_branch(branch: str, *, is_merge: bool = False, allow_mainline: bool = False) -> list[str]:
    """校验当前分支是否允许直接产生非合并提交。"""
    if branch in PROTECTED_BRANCHES and not is_merge and not allow_mainline:
        return [
            f"禁止直接在受保护分支 `{branch}` 上提交非合并 commit。\n"
            f"  请先从 dev 切功能分支：git switch -c feature/<name>（或 fix/<name>、refactor/<name>）。\n"
            "  若确属紧急操作，可临时使用：ALLOW_MAINLINE_COMMIT=1 git commit ...",
        ]
    return []


def validate_message(message: str, *, in_merge: bool = False) -> list[str]:
    """校验 commit message 的格式、长度与 Co-Authored-By 署名。"""
    errors: list[str] = []
    for match in CO_AUTHOR_RE.finditer(message):
        errors.append(f"禁止添加 Co-Authored-By 署名行（发现：`{match.group(0).strip()}`）。")

    if is_auto_message(message, in_merge=in_merge):
        return errors

    lines = message.splitlines()
    first_line = lines[0] if lines else ""
    match = HEADER_RE.match(first_line)
    if not match:
        allowed = "/".join(ALLOWED_TYPES)
        errors.append(
            f"Commit message 首行不符合 Conventional Commits 格式：\n"
            f"  当前首行：{first_line or '(空)'}\n"
            f"  正确格式：<type>(<scope>): <简述>，scope 可省略，例如 `fix(caption): 修正题注编号`\n"
            f"  允许的 type：{allowed}（注意冒号后必须有一个空格）"
        )
    else:
        if len(first_line) > MAX_HEADER_LENGTH:
            errors.append(f"Commit 首行过长（{len(first_line)} 字符），请控制在 {MAX_HEADER_LENGTH} 字符以内。")
        if not match.group("subject").strip():
            errors.append("Commit 首行缺少具体变更描述。")
    return errors


def _git_output(args: list[str]) -> str:
    result = subprocess.run(["git", *args], capture_output=True, text=True, check=False)
    return result.stdout.strip()


def _in_merge() -> bool:
    merge_head = _git_output(["rev-parse", "--git-path", "MERGE_HEAD"])
    return bool(merge_head) and Path(merge_head).exists()


def main(argv: list[str]) -> int:
    if os.environ.get("SKIP_GIT_RULES") == "1":
        print("提示：SKIP_GIT_RULES=1，已跳过 Git 提交规范检查。", file=sys.stderr)
        return 0

    # pre-commit 会在参数末尾追加 commit message 文件路径
    msg_files = [arg for arg in reversed(argv[1:]) if Path(arg).is_file()]
    if not msg_files:
        print("未找到 commit message 文件，跳过检查。", file=sys.stderr)
        return 0
    message = Path(msg_files[0]).read_text(encoding="utf-8")

    branch = _git_output(["symbolic-ref", "--short", "-q", "HEAD"]) or "HEAD (detached)"
    in_merge = _in_merge()
    allow_mainline = os.environ.get("ALLOW_MAINLINE_COMMIT") == "1"

    errors = validate_branch(branch, is_merge=in_merge or is_auto_message(message), allow_mainline=allow_mainline)
    errors += validate_message(message, in_merge=in_merge)

    if errors:
        print("Git 提交规范检查未通过：\n", file=sys.stderr)
        for idx, err in enumerate(errors, 1):
            print(f"  {idx}. {err}\n", file=sys.stderr)
        print("详细规范见 docs/contributing.md「分支与提交规范」。", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
