#!/usr/bin/env bash
# Posts the code review's findings on the pull request, then fails this check
# when they include an Important one (a bug the change adds), unless the pull
# request has the label review-override.
#
# With RECHECK=1 (a label was added or removed) nothing is reviewed or posted:
# the review already posted for the pull request's head commit is counted again.
#
# Env: EXECUTION_FILE (the review session's log), PR, GH_TOKEN, GITHUB_REPOSITORY.
set -euo pipefail

count_important() {  # each finding is a numbered line marked with its severity
  grep -cE '^[0-9]+\. +(🔴|\*\*Important|Important([^[:alpha:]]|$))' "$1" || true
}
count_numbered() { grep -cE '^[0-9]+\. ' "$1" || true; }
count_marked() { grep -cE '^[0-9]+\. +(🔴|🟡|\*\*(Important|Nit)|(Important|Nit)([^[:alpha:]]|$))' "$1" || true; }

sha=$(gh pr view "$PR" --repo "$GITHUB_REPOSITORY" --json headRefOid -q .headRefOid)
header="## Code review of ${sha:0:7}"

if [ "${RECHECK:-}" = 1 ]; then
  # The review of this commit may still be running (up to 30 minutes): wait for it.
  for _ in $(seq 1 80); do
    gh api "repos/$GITHUB_REPOSITORY/issues/$PR/comments" --paginate \
      | jq -rs --arg h "$header" \
          '[.[][] | select(.user.login == "github-actions[bot]" and (.body | startswith($h)))] | last | .body // empty' \
      > review.md
    [ -s review.md ] && break
    sleep 30
  done
  if [ ! -s review.md ]; then
    echo "::error::No review of ${sha:0:7} was posted. Re-run the review of the last push, or push again."
    exit 1
  fi
else
  if [ -z "${EXECUTION_FILE:-}" ] || [ ! -f "$EXECUTION_FILE" ]; then
    echo "::error::The review did not run, so there is nothing to post. The step above, Review, says why."
    exit 1
  fi
  jq -r '[.[] | select(.type == "result")][-1].result // empty' "$EXECUTION_FILE" > findings.md
  if [ ! -s findings.md ]; then
    echo "::error::The review ended without any text to post."
    exit 1
  fi
  { echo "$header"; echo; cat findings.md; } > review.md
  gh pr comment "$PR" --repo "$GITHUB_REPOSITORY" --body-file review.md
fi

if [ "$(count_marked review.md)" -lt "$(count_numbered review.md)" ]; then
  echo "::error::The review lists findings that are not marked Important or Nit in a way this script knows: its format may have changed. Read the review comment, and update the patterns in .github/scripts/post-review.sh."
  exit 1
fi
important=$(count_important review.md)
if [ "$important" -gt 0 ]; then
  if gh pr view "$PR" --repo "$GITHUB_REPOSITORY" --json labels -q '.labels[].name' | grep -qx review-override; then
    echo "::warning::$important Important finding(s), passed anyway: the pull request has the label review-override."
  else
    echo "::error::$important Important finding(s): see the review comment on the pull request. Fix them and push (each push is reviewed again), or, if a finding is wrong, add the label review-override."
    exit 1
  fi
else
  echo "No Important findings in the review of ${sha:0:7}."
fi
