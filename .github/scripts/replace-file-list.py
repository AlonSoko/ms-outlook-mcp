"""Print release notes with their file list replaced; exit 1 if there is none.

Usage: replace-file-list.py NOTES NEW_LIST. The list is the text between
<!-- files --> and <!-- /files -->, or, in notes written before those markers,
the lines from "**Offline bundles**" to the line about SHA256SUMS.txt.
"""
import re
import sys

notes = open(sys.argv[1], encoding="utf-8").read()
new = open(sys.argv[2], encoding="utf-8").read().strip("\n")
for pattern in (
    r"<!-- files -->.*?<!-- /files -->",
    r"^\*\*Offline bundles\*\*.*?^.*SHA256SUMS\.txt` has [^\n]*",
):
    found = re.search(pattern, notes, re.S | re.M)
    if found:
        sys.stdout.write(notes[: found.start()] + new + notes[found.end():])
        sys.exit(0)
sys.exit(1)
