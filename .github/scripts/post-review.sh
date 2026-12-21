#!/usr/bin/env bash
# Posts the code review's findings on the pull request, then fails this check
# when they include an Important one (a bug the change adds), unless the pull
# request has the label review-override.
#
# Env: EXECUTION_FILE (the review session's log), PR, GH_TOKEN, GITHUB_REPOSITORY.
set -euo pipefail

if [ -z "${EXECUTION_FILE:-}" ] || [ ! -f "$EXECUTION_FILE" ]; then
  echo "::error::The review did not run, so there is nothing to post. The step above, Review, says why."
  exit 1
fi
jq -r '[.[] | select(.type == "result")][-1].result // empty' "$EXECUTION_FILE" > review.md
if [ ! -s review.md ]; then
  echo "::error::The review ended without any text to post."
  exit 1
fi

# Each finding is a numbered line marked with its severity, such as
# "1. 🔴 Important `path:line`: ...".
important=$(grep -cE '^[0-9]+\. +(🔴|\*\*Important|Important)' review.md || true)
sha=$(gh pr view "$PR" --repo "$GITHUB_REPOSITORY" --json headRefOid -q .headRefOid)
{ echo "## Code review of ${sha:0:7}"; echo; cat review.md; } > body.md
gh pr comment "$PR" --repo "$GITHUB_REPOSITORY" --body-file body.md

if [ "$important" -gt 0 ]; then
  if gh pr view "$PR" --repo "$GITHUB_REPOSITORY" --json labels -q '.labels[].name' | grep -qx review-override; then
    echo "::warning::$important Important finding(s), passed anyway: the pull request has the label review-override."
  else
    echo "::error::$important Important finding(s): see the review comment on the pull request. Fix them and push (the next push is reviewed again), or, if a finding is wrong, add the label review-override."
    exit 1
  fi
fi
