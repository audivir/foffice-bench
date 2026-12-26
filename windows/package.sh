#!/bin/bash
# Packs the documents without a PDF of Word for Windows into a zip for a computer with Word.
#
# usage: windows/package.sh <file.zip>
set -eu
here=$(cd "$(dirname "$0")" && pwd)
corpus=$here/../corpus
case $1 in /*) zip=$1 ;; *) zip=$PWD/$1 ;; esac
name=$(basename "$zip" .zip)
work=$(mktemp -d)
mkdir -p "$work/$name/in" "$work/$name/out"
cp "$here/convert.ps1" "$work/$name/"
echo "PDFs land here." >"$work/$name/out/readme.txt"
count=0
for file in "$corpus"/in/*.docx; do
  base=$(basename "$file" .docx)
  if [ ! -e "$corpus/win/$base.pdf" ]; then
    cp "$file" "$work/$name/in/"
    count=$((count + 1))
  fi
done
if [ "$count" -eq 0 ]; then
  echo "every document has its PDF"
  exit 0
fi
(cd "$work" && zip -qr "$zip" "$name")
echo "$count documents in $zip"
echo "Unpack it there and run: powershell -ExecutionPolicy Bypass -File convert.ps1"
