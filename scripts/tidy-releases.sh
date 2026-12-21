#!/usr/bin/env bash
# Purpose: Keep the newest 2 releases of an add-in, delete its older ones
# Usage:   tidy-releases.sh <name> [--dry-run]     needs gh, GH_TOKEN and GITHUB_REPOSITORY
# Note:    Tags of deleted releases stay: any old version can be rebuilt from its tag. Run by release.yml
set -euo pipefail
name="$1"; dry="${2:-}"; keep=2
repo="repos/$GITHUB_REPOSITORY/releases"

list="$(gh api "$repo?per_page=100" --jq '.[] | select(.draft | not) | [.tag_name, .id] | @tsv')"
n=0
while IFS=$'\t' read -r tag id; do
  n=$((n + 1))
  if [ "$n" -le "$keep" ]; then echo "$tag: kept"; continue; fi
  if [ "$dry" = --dry-run ]; then echo "$tag: would be deleted"; continue; fi
  gh api --silent -X DELETE "$repo/$id"
  echo "$tag: deleted"
done < <(grep -E "^$name-v[0-9.]+"$'\t' <<<"$list" | sort -t$'\t' -k1,1Vr)
