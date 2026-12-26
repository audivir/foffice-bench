# foffice-bench

Compares the pages of [`foffice`](https://github.com/audivir/f-office) with the pages of Microsoft Word for Windows and Word for Mac, letter by letter.

- `corpus/in` holds the synthetic documents, `corpus/win` and `corpus/mac` the PDFs that both Words print from them. Documents with tracked changes have one PDF for each balloon setting (`_mode0`, `_mode1`, and `_mode2`).
- `known.toml` lists the known differences with their reasons: errors of Word that `foffice` does not copy, and open ones.

A document is right when every letter stands within 0.6 pt down the page and 0.8 pt sideways of its place in Word, or when the printed ink does.

## Prerequisites

- [`uv`](https://docs.astral.sh/uv/) and a build of `foffice` with `--features preview-targets`
- Microsoft Word for Mac, for its fonts and for new exports
- The fonts of Windows in `fonts/windows`, and Segoe UI with Segoe UI Emoji in `fonts/segoe`. They must not be distributed, so git ignores the folder.
- For `test-foffice.sh`: the Liberation, DejaVu, Carlito, and Caladea fonts in `fonts/truetype/liberation`, `fonts/truetype/dejavu`, and `fonts/truetype/crosextra`

## Installation

Clone the repository beside `foffice`. The scripts use the build in `../foffice/target/debug/foffice`, or the one that `FOFFICE` names.

## Usage

```sh
./compare.py                     # everything, only new differences are listed
./compare.py '^d5' --system win  # names by regular expression, only one Word
./compare.py --all               # also the known differences
./test-foffice.sh                # tests of foffice with the fonts that they expect
```

To ask Word something new:

1. Add a topic to `probes.py` and run `./probes.py <topic>`.
2. Run `mac/export.sh`, which opens the new documents in Word for Mac.
3. Run `windows/package.sh probes.zip`, run `convert.ps1` from it on a computer with Word for Windows, and take the PDFs in with `windows/import.sh`.
4. Run `./compare.py <topic>`.

## License

MIT
