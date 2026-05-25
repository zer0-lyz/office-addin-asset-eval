#!/usr/bin/env bash
set -euo pipefail

expected_suffix="/office 插件开发/office-addin-asset-eval"
repo_root="$(git rev-parse --show-toplevel)"

if [[ "${repo_root}" != *"${expected_suffix}" ]]; then
  echo "ERROR: 当前仓库路径异常: ${repo_root}"
  echo "请在 ...${expected_suffix} 目录执行该命令。"
  exit 1
fi

branch="$(git branch --show-current)"
if [[ "${branch}" != "main" ]]; then
  echo "ERROR: 当前分支是 ${branch}，仅允许在 main 执行安全推送。"
  exit 1
fi

if [[ -n "$(git status --porcelain)" ]]; then
  echo "ERROR: 工作区存在未提交改动，请先 commit 再推送。"
  git status --short
  exit 1
fi

git fetch origin main
read -r behind ahead < <(git rev-list --left-right --count origin/main...main)

if (( behind > 0 )); then
  echo "ERROR: 本地 main 落后 origin/main (${behind} commits)，请先同步再推送。"
  exit 1
fi

if (( ahead == 0 )); then
  echo "OK: 本地与 origin/main 已同步，无需推送。"
  exit 0
fi

echo "准备推送: ahead ${ahead} commits"
git push origin main

local_sha="$(git rev-parse main)"
remote_sha="$(git ls-remote origin refs/heads/main | awk '{print $1}')"

if [[ "${local_sha}" != "${remote_sha}" ]]; then
  echo "ERROR: 推送后校验失败。local=${local_sha} remote=${remote_sha}"
  exit 1
fi

echo "OK: 推送完成并校验通过。main=${local_sha}"
