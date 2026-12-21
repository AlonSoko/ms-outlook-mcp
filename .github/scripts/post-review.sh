#!/usr/bin/env bash
# Checks the code review of the pull request's head commit, and fails this
# check when it has an Important finding (a bug the change adds), unless the
# pull request has the label review-override.
#
# Claude posts the review itself, as claude[bot], headed "## Code review of
# <commit>". If it did not, this script posts the review's text from the
# session log, as github-actions[bot], so no review is lost.
#
# With RECHECK=1 (a label was added or removed) nothing is reviewed or posted:
# the review already posted for the head commit is counted again.
#
# Env: EXECUTION_FILE (the review session's log), REVIEW_OUTCOME (the review
# step's outcome), SHA (the commit reviewed), PR, GH_TOKEN, GITHUB_REPOSITORY.
set -euo pipefail

count_important() {  # each finding is a numbered line marked with its severity
  grep -cE '^[0-9]+\. +(🔴|\*\*Important|Important([^[:alpha:]]|$))' "$1" || true
}
count_numbered() { grep -cE '^[0-9]+\. ' "$1" || true; }
count_marked() { grep -cE '^[0-9]+\. +(🔴|🟡|\*\*(Important|Nit)|(Important|Nit)([^[:alpha:]]|$))' "$1" || true; }

# The commit the review was started for (SHA, from the event), so a push
# during the review does not change which review is looked for.
sha=${SHA:-$(gh pr view "$PR" --repo "$GITHUB_REPOSITORY" --json headRefOid -q .headRefOid)}
header="## Code review of ${sha:0:7}"

find_review() {  # the last review of the head commit, by Claude or by this script
  gh api "repos/$GITHUB_REPOSITORY/issues/$PR/comments" --paginate \
    | jq -rs --arg h "$header" \
        '[.[][] | select((.user.login == "claude[bot]" or .user.login == "github-actions[bot]")
                         and (.body | startswith($h)))] | last | .body // empty'
}

if [ "${RECHECK:-}" = 1 ]; then
  # The review of this commit may still be running (up to 30 minutes): wait for it.
  for _ in $(seq 1 80); do
    find_review > review.md
    [ -s review.md ] && break
    sleep 30
  done
  if [ ! -s review.md ]; then
    echo "::error::No review of ${sha:0:7} was posted. Re-run the review of the last push, or push again."
    exit 1
  fi
else
  if [ -z "${EXECUTION_FILE:-}" ] || [ ! -f "$EXECUTION_FILE" ]; then
    # The Claude action will not run a review workflow on the pull request
    # that changes it (it must match the default branch's copy). Only someone
    # who can push here opens one: a fork's pull request runs the default
    # branch's workflows.
    files=$(gh pr diff "$PR" --repo "$GITHUB_REPOSITORY" --name-only)
    if [ "${REVIEW_OUTCOME:-}" = success ] && grep -qE '^\.github/(workflows/claude-code-review|scripts/post-review)' <<< "$files"; then
      echo "::warning::This pull request changes the review itself, which the Claude action will not run on it. Ask for a review by commenting '@claude review this pull request', and read it before merging."
      exit 0
    fi
    echo "::error::The review did not run, so there is nothing to post. The step above, Review, says why."
    exit 1
  fi
  find_review > review.md
  if [ ! -s review.md ]; then
    jq -r '[.[] | select(.type == "result")][-1].result // empty' "$EXECUTION_FILE" > findings.md
    if [ ! -s findings.md ]; then
      echo "::error::The review ended without any text to post."
      exit 1
    fi
    echo "::warning::Claude did not post the review itself, so it is posted here."
    { echo "$header"; echo; cat findings.md; } > review.md
    gh pr comment "$PR" --repo "$GITHUB_REPOSITORY" --body-file review.md
  fi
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
