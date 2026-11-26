#!/usr/bin/env bash
# Git safety checks shared by Krishna and Akshit (enabled with: git config core.hooksPath .githooks).
#   guard.sh commit  - block data in a commit; block committing when GitHub has new work not pulled
#   guard.sh push    - block pushing when GitHub has new work not pulled
# Prints file names and counts only, never file contents.
mode="$1"
root=$(git rev-parse --show-toplevel) || exit 1
cd "$root" || exit 1
fail=0

if [ "$mode" = commit ]; then
  # 1. Files that must never be committed: data folders, data file types, secrets.
  bad=$(git diff --cached --name-only --diff-filter=ACMR | grep -iE \
    '^(real data|samples|reports|data|tests/data|cache|work|index|models)/|(^|/)\.env$|\.(jpe?g|png|webp|heic|heif|gif|bmp|tiff?|pdf|xlsx|xlsm|xls|ods|csv|tsv|zip|7z|rar|sqlite|db|onnx|safetensors|docx?)$' \
    | grep -vxF -e ground_truth.csv)
  if [ -n "$bad" ]; then
    echo "BLOCKED: these staged files look like data, models or secrets and must not be committed:"
    echo "$bad" | sed 's/^/  - /'
    echo "Unstage them with: git restore --staged <file>"
    fail=1
  fi
  # 2. Personal details inside added lines (phone numbers, GPS coordinates, API keys).
  hits=$(git diff --cached -U0 --diff-filter=ACMR -- . ':!ground_truth.csv' | grep -E '^\+[^+]' | grep -cE \
    '(^|[^0-9])[6-9][0-9]{9}([^0-9]|$)|Lat[^0-9]{0,3}[0-9]{1,2}\.[0-9]{4,}|Long[^0-9]{0,3}[0-9]{1,3}\.[0-9]{4,}|(api[_-]?key|secret|token)[^=:]{0,20}[=:] *[A-Za-z0-9_\-]{20,}')
  if [ "$hits" -gt 0 ]; then
    echo "BLOCKED: $hits added line(s) look like a phone number, GPS coordinates or a key."
    echo "Check with: git diff --cached   (keep real values in gitignored files only)"
    fail=1
  fi
fi

# 3. New work on GitHub that this copy doesn't have yet.
t=""; command -v timeout >/dev/null 2>&1 && t="timeout 20"
if $t git fetch --quiet origin 2>/dev/null; then
  # During a merge commit, the commit being merged in (MERGE_HEAD) counts as had.
  merging=$(git rev-parse -q --verify MERGE_HEAD 2>/dev/null)
  missing=$(git rev-list --count origin/master --not HEAD $merging 2>/dev/null || echo 0)
  if [ "$missing" -gt 0 ]; then
    echo "BLOCKED: origin/master has $missing new commit(s) this branch doesn't have:"
    git log --format='  - %h %an: %s' origin/master --not HEAD $merging | head -10
    echo "Pull them in first:  git pull --rebase origin master   (then re-run what you changed)"
    fail=1
  fi
  br=$(git branch --show-current)
  if [ -n "$br" ] && git rev-parse --verify --quiet "origin/$br" >/dev/null; then
    theirs=$(git rev-list --count HEAD.."origin/$br")
    if [ "$theirs" -gt 0 ]; then
      echo "BLOCKED: origin/$br has $theirs commit(s) you don't have. Run: git pull --rebase"
      fail=1
    fi
  fi
else
  echo "Warning: could not reach GitHub to check for new work (offline?). Pull before pushing."
fi
exit $fail
