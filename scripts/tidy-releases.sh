#!/usr/bin/env bash
# Purpose: Keep the newest 2 releases of an add-in and mark the newest "(latest)" in its title
# Usage:   tidy-releases.sh <name> [--dry-run]     needs gh, GH_TOKEN and GITHUB_REPOSITORY
# Note:    GitHub has one Latest badge per repository, so each add-in is marked in its title instead.
#          Tags of deleted releases stay: any old version can be rebuilt from its tag. Run by release.yml
set -euo pipefail
name="$1"; dry="${2:-}"; keep=2
repo="repos/$GITHUB_REPOSITORY/releases"
run() { if [ "$dry" = --dry-run ]; then echo "would: $*"; else gh api --silent "$@"; fi; }

list="$(gh api "$repo?per_page=100" --jq '.[] | select(.draft | not) | [.tag_name, .id, .name] | @tsv')"
n=0
while IFS=$'\t' read -r tag id title; do
  n=$((n + 1))
  if [ "$n" -gt "$keep" ]; then
    echo "$tag: deleted"
    run -X DELETE "$repo/$id"
    continue
  fi
  want="$name ${tag#"$name-"}"
  if [ "$n" -eq 1 ]; then want="$want (latest)"; fi
  echo "$tag: kept as \"$want\""
  if [ "$title" != "$want" ]; then run -X PATCH "$repo/$id" -f name="$want"; fi
done < <(grep -E "^$name-v[0-9.]+"$'\t' <<<"$list" | sort -t$'\t' -k1,1Vr)
