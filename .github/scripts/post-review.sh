#!/usr/bin/env bash
# Checks the code review of the pull request's head commit, and fails this
# check when it has an Important finding (a bug the change adds), unless the
# pull request has the label review-override. It also fails, with the label or
# without, when the review is not whole: no text, or a heading that counts more
# findings than are listed, as when the comment was cut off.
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

# Each finding is a numbered line marked with its severity. A line with a
# bullet counts when it has the severity's emoji.
count_important() {
  grep -cE '^([0-9]+\. +(\*\*)?(🔴|Important([^[:alpha:]]|$))|[-*] +(\*\*)?🔴)' "$1" || true
}
count_listed() { grep -cE '^([0-9]+\. |[-*] +(\*\*)?(🔴|🟡|🟣))' "$1" || true; }
count_marked() {  # Pre-existing: a bug the change did not add
  grep -cE '^([0-9]+\.|[-*]) +(\*\*)?(🔴|🟡|🟣)|^[0-9]+\. +(\*\*)?(Important|Nit|Pre-existing)([^[:alpha:]]|$)' "$1" || true
}

# The heading is the line before the findings that counts them, such as
# "7 findings (2 🔴 Important, 5 🟡 Nit):". Some reviews have none.
heading() {
  sed -E '/^[0-9]+\. /,$d' "$1" \
    | grep -iE '^[^[:alnum:]]*(found +)?[0-9]+ +(\*\*)?(findings?|issues?|problems?|bugs?|🔴|🟡|🟣|Important|Nit)' \
    | head -n 1 || true
}
number_of() {  # what the heading $1 counts of $2; 0 when it does not say
  local n
  n=$(grep -oiE "[0-9]+ +(\*\*)?($2)" <<< "$1" | grep -oE '^[0-9]+' | head -n 1 || true)
  echo "${n:-0}"
}
says_none() {
  grep -qiE '(^|[^[:alnum:]])(0|zero|no( +[[:alpha:]-]+){0,3}) +(findings?|issues?|problems?|bugs?|defects?|errors?|nits?)([^[:alpha:]]|$)|nothing +(wrong|to +(report|flag|fix))' "$1"
}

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
    if ! grep -q '[^[:space:]]' findings.md; then
      echo "::error::The review ended without any text to post."
      exit 1
    fi
    echo "::warning::Claude did not post the review itself, so it is posted here."
    { echo "$header"; echo; cat findings.md; } > review.md
    gh pr comment "$PR" --repo "$GITHUB_REPOSITORY" --body-file review.md
  fi
fi

# Is it whole? Everything after the header line.
again="Re-run the review of the last push, or push again."
tail -n +2 review.md > text.md
if ! grep -q '[^[:space:]]' text.md; then
  echo "::error::The review of ${sha:0:7} has no text. $again"
  exit 1
fi
listed=$(count_listed text.md)
important=$(count_important text.md)
said=$(heading text.md)
said_all=$(number_of "$said" 'findings?|issues?|problems?|bugs?')
said_important=$(number_of "$said" '🔴|Important')
if [ "$said_all" -gt "$listed" ] || [ "$said_important" -gt "$important" ]; then
  echo "::error::The review was cut off: its heading counts $said_all finding(s), $said_important of them Important, but it lists $listed, $important of them Important. $again (The label review-override does not help here: no one has seen the findings that are missing.)"
  exit 1
fi
if [ "$listed" = 0 ] && ! says_none text.md; then
  echo "::error::The review of ${sha:0:7} lists no findings and does not say that there are none, so it may have been cut off. Read the review comment. $again"
  exit 1
fi

if [ "$(count_marked text.md)" -lt "$listed" ]; then
  echo "::error::The review lists findings that are not marked Important, Nit or Pre-existing in a way this script knows: its format may have changed. Read the review comment, and update the patterns in .github/scripts/post-review.sh."
  exit 1
fi
if [ "$important" -gt 0 ]; then
  labels=$(gh pr view "$PR" --repo "$GITHUB_REPOSITORY" --json labels -q '.labels[].name' || true)
  if grep -qx review-override <<< "$labels"; then
    echo "::warning::$important Important finding(s), passed anyway: the pull request has the label review-override."
  else
    echo "::error::$important Important finding(s): see the review comment on the pull request. Fix them and push (each push is reviewed again), or, if a finding is wrong, add the label review-override."
    exit 1
  fi
else
  echo "No Important findings in the review of ${sha:0:7}."
fi
