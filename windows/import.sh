#!/bin/bash
# Takes the PDFs of a package that came back from Windows into the corpus.
#
# usage: windows/import.sh <file.zip>
#
# Only PDFs of documents that are in the corpus with the same bytes are taken.
set -eu
corpus=$(cd "$(dirname "$0")/../corpus" && pwd)
work=$(mktemp -d)
unzip -q "$1" -x '__MACOSX/*' -d "$work"
taken=0
while IFS= read -r file; do
  base=$(basename "$file" .docx)
  if ! cmp -s "$file" "$corpus/in/$base.docx"; then
    echo "not in the corpus: $base"
    continue
  fi
  out=$(dirname "$(dirname "$file")")/out
  if [ ! -s "$out/$base.pdf" ]; then
    echo "no PDF: $base"
    continue
  fi
  for pdf in "$out/$base.pdf" "$out/$base"_mode[012].pdf; do
    if [ -s "$pdf" ]; then cp "$pdf" "$corpus/win/"; fi
  done
  taken=$((taken + 1))
done < <(find "$work" -path '*/in/*.docx' -not -name '._*')
echo "$taken documents imported"
