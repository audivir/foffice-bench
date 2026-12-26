#!/bin/bash
# Runs the tests of a foffice checkout with the open fonts that they expect in `/usr/share/fonts`.
#
# usage: test-foffice.sh [checkout] [arguments of cargo test]
#
# The font paths in two test files point at `fonts/truetype` for this run only. They are put back
# at the end, so the change never lands in a commit.
set -eu
here=$(cd "$(dirname "$0")" && pwd)
checkout=$(cd "${1:-$here/../foffice}" && pwd)
[ $# -gt 0 ] && shift
[ $# -gt 0 ] || set -- --workspace --all-features
cd "$checkout"
files=(crates/f-office-docx/src/editable_layout.rs crates/f-office-docx/src/text_map.rs)
if grep -q "$here/fonts" "${files[@]}"; then
  echo "the font paths are still those of an earlier run" >&2
  exit 1
fi

restore() {
  for file in "${files[@]}"; do
    perl -pi -e "s|\Q$here/fonts/truetype\E|/usr/share/fonts/truetype|g" "$file"
  done
}
trap restore EXIT
for file in "${files[@]}"; do
  perl -pi -e "s|/usr/share/fonts/truetype|$here/fonts/truetype|g" "$file"
done
cargo test --no-fail-fast "$@"
