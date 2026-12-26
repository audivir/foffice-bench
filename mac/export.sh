#!/bin/bash
# Exports every document of a corpus folder that has no PDF yet with Word for Mac.
#
# usage: mac/export.sh [corpus folder]
#
# Word may only write to its own container, so the files are copied there and back. Documents
# with tracked changes are exported with each of Word's three balloon settings, and the view gets
# its own setting back.
set -u
corpus=$(cd "${1:-$(dirname "$0")/../corpus}" && pwd) || exit 1
work=$HOME/Library/Containers/com.microsoft.Word/Data/tmp/foffice-bench
mkdir -p "$work" "$corpus/mac"

plain() {
  osascript <<A
with timeout of 60 seconds
tell application "Microsoft Word"
set d to open file name "$1.docx"
save as d file name "$1.pdf" file format format PDF
close d saving no
end tell
end timeout
A
}

balloons() {
  osascript <<A
with timeout of 90 seconds
tell application "Microsoft Word"
set d to open file name "$1.docx"
set v to view of active window
set m to revisions mode of v
set s to show revisions and comments of v
set show revisions and comments of v to true
repeat with p in {{balloon revisions, "0"}, {in line revisions, "1"}, {mixed revisions, "2"}}
set revisions mode of v to item 1 of p
save as d file name ("$1" & "_mode" & item 2 of p & ".pdf") file format format PDF
end repeat
set revisions mode of v to m
set show revisions and comments of v to s
close d saving no
end tell
end timeout
A
}

failed=0
for file in "$corpus"/in/*.docx; do
  name=$(basename "$file" .docx)
  case $name in
    *balloons*) kind=balloons last=_mode2 ;;
    *) kind=plain last= ;;
  esac
  [ -e "$corpus/mac/$name$last.pdf" ] && continue
  cp "$file" "$work/$name.docx"
  if $kind "$work/$name" >/dev/null && [ -e "$work/$name$last.pdf" ]; then
    mv "$work/$name"*.pdf "$corpus/mac/"
    echo "ok $name"
  else
    echo "FAILED $name"
    failed=$((failed + 1))
  fi
  rm -f "$work/$name.docx"
done
echo "failed: $failed"
[ "$failed" -eq 0 ]
