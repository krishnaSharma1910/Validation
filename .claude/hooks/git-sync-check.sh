#!/usr/bin/env bash
# SessionStart hook: fetch from GitHub and report what's new, so every Claude session
# (Krishna's and Akshit's) starts knowing about the other's changes. Prints commit
# subjects and counts only. Never fails the session (offline = a one-line note).
cd "${CLAUDE_PROJECT_DIR:-.}" 2>/dev/null || exit 0
git rev-parse --git-dir >/dev/null 2>&1 || exit 0

# Turn on the shared commit/push checks (.githooks: no data in commits, pull before commit/push)
if [ -f .githooks/guard.sh ] && [ "$(git config --get core.hooksPath)" != ".githooks" ]; then
  git config core.hooksPath .githooks && echo "Enabled the shared git checks (.githooks) for this copy."
fi

t=""; command -v timeout >/dev/null 2>&1 && t="timeout 20"   # macOS has no timeout by default
if ! $t git fetch --prune --quiet origin 2>/dev/null; then
  echo "Git sync check: could not reach GitHub (offline?). Run 'git fetch' before committing."
  exit 0
fi

branch=$(git branch --show-current)
echo "Git sync check (fetched just now): on branch '${branch:-detached}'."

# What arrived on master that this copy doesn't have yet
if git rev-parse --verify --quiet master >/dev/null; then
  new=$(git rev-list --count master..origin/master 2>/dev/null || echo 0)
  if [ "$new" -gt 0 ]; then
    echo "origin/master has $new commit(s) not in local master. Pull before starting work:"
    git log --format='  - %h %an: %s' master..origin/master | head -15
  else
    echo "Local master is up to date with origin/master."
  fi
fi

# The current branch against its upstream
if up=$(git rev-parse --abbrev-ref --symbolic-full-name '@{u}' 2>/dev/null); then
  set -- $(git rev-list --left-right --count HEAD..."$up" 2>/dev/null)
  [ "${2:-0}" -gt 0 ] && echo "This branch is $2 commit(s) behind $up: run 'git pull'."
  [ "${1:-0}" -gt 0 ] && echo "This branch has $1 local commit(s) not pushed to $up."
fi
if [ -n "$branch" ] && [ "$branch" != master ] && git rev-parse --verify --quiet origin/master >/dev/null; then
  behind=$(git rev-list --count HEAD..origin/master)
  [ "$behind" -gt 0 ] && echo "This branch is missing $behind commit(s) from origin/master: run 'git rebase origin/master' (or merge) before pushing."
fi

# Branches others pushed recently (last 7 days)
git for-each-ref --sort=-committerdate --format='%(refname:short)|%(committerdate:relative)|%(authorname)' refs/remotes/origin \
  --contains origin/master 2>/dev/null >/dev/null
recent=$(git for-each-ref --sort=-committerdate --format='%(refname:short) (%(committerdate:relative), %(authorname))' \
  refs/remotes/origin | grep -v -e 'origin/HEAD' -e '^origin ' | head -5)
[ -n "$recent" ] && { echo "Most recently updated remote branches:"; echo "$recent" | sed 's/^/  - /'; }

dirty=$(git status --porcelain | wc -l | tr -d ' ')
[ "$dirty" -gt 0 ] && echo "Working copy has $dirty uncommitted change(s)."
exit 0
