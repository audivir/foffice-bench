#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.11"
# dependencies = ["numpy", "pymupdf"]
# ///
"""Compares the pages of `foffice` with the pages of Word for Windows and Word for Mac.

A document is right when every letter stands where Word puts it. Word for Mac gives some small
math letters wrong names in its PDFs, so letters that do not pair are compared by place alone,
and then by the printed ink.
"""

import argparse
import collections
import concurrent.futures as futures
import os
import re
import subprocess
import sys
import tomllib
from dataclasses import dataclass, field
from pathlib import Path

import numpy as np
import pymupdf

HERE = Path(__file__).resolve().parent
FOFFICE = HERE.parent / "foffice/target/debug/foffice"
MAC_FONTS = [
    Path("/System/Library/Fonts/Supplemental"),
    Path("/Applications/Microsoft Word.app/Contents/Resources/DFonts"),
    Path("/System/Library/Fonts"),
]

# largest distances from Word in points, down the page and sideways.
DOWN, SIDEWAYS = 0.6, 0.8
INK_DPI = 288

US = ["--set", "format_words=en-US"]
# the computer with Windows writes English words with German regional settings.
WINDOWS_PC = ["--set", "format_unit=cm", "--set", "number_separators=,."]
# balloon settings of Word: all revisions, none, and only comments and formatting in balloons.
MODES = {
    "_mode0": [*US, "--set", "deletion_balloons=true"],
    "_mode1": [*US, "--set", "format_balloons=false"],
    "_mode2": US,
}

# letters of a page with their places.
Page = dict[str, list[tuple[float, float]]]


@dataclass(frozen=True)
class Job:
    """One document compared with one export of Word."""

    name: str
    system: str
    source: Path
    word: Path
    options: tuple[str, ...]

    @property
    def rendering(self) -> Path:
        variant = re.sub(r"\W+", "", "".join(self.options)) or "plain"
        return HERE / "out" / self.system / variant / f"{self.source.stem}.pdf"


@dataclass
class Result:
    job: Job
    how: str = ""
    difference: str = ""
    distances: tuple[float, float] | None = field(default=None)


def jobs(pattern: str, systems: list[str]) -> list[Job]:
    """Returns the comparisons whose names match `pattern`."""
    out = []
    for source in sorted((HERE / "corpus/in").glob("*.docx")):
        for system in systems:
            folder = HERE / "corpus" / system
            variants = {"": []}
            if "balloons" in source.stem:
                pc = WINDOWS_PC if system == "win" else []
                variants = {mode: options + pc for mode, options in MODES.items()}
            for suffix, options in variants.items():
                name = source.stem + suffix
                word = folder / f"{name}.pdf"
                if word.exists() and re.search(pattern, name):
                    out.append(Job(name, system, source, word, tuple(options)))
    return out


def render(foffice: Path, batch: list[Job]) -> None:
    """Renders documents that share their system and options."""
    first = batch[0]
    first.rendering.parent.mkdir(parents=True, exist_ok=True)
    fonts = [HERE / "fonts/windows"] if first.system == "win" else []
    fonts += [*MAC_FONTS, HERE / "fonts/segoe"]
    command = [foffice, "convert", "--overwrite", "--to", "pdf", "--format", "quiet", "-j", "1"]
    command += ["--target", f"word-{first.system}", *first.options]
    # fonts that the user installs later were not there for Word.
    command += ["--no-system-fonts"]
    for folder in fonts:
        command += ["--fonts", folder]
    command += ["--outdir", first.rendering.parent, *(job.source for job in batch)]
    subprocess.run(command, capture_output=True, check=False)


def letters(path: Path) -> list[Page]:
    """Returns the visible letters of each page with their places."""
    pages = []
    for page in pymupdf.open(path):
        found = collections.defaultdict(list)
        for block in page.get_text("rawdict")["blocks"]:
            for line in block.get("lines", []):
                for span in line["spans"]:
                    for char in span["chars"]:
                        if char["c"].isprintable() and not char["c"].isspace():
                            found[char["c"]].append(char["origin"])
        pages.append(found)
    return pages


def distances(word: list[Page], own: list[Page]) -> tuple[float, float] | None:
    """Returns the largest distances of equal letters, or `None` for other pages."""
    if len(word) != len(own):
        return None
    down = sideways = 0.0
    for a, b in zip(word, own, strict=True):
        for char, places in a.items():
            left = list(b.get(char, []))
            for x, y in places:
                if not left:
                    break
                near = min(left, key=lambda p: abs(p[0] - x) + 2 * abs(p[1] - y))
                left.remove(near)
                down = max(down, abs(near[1] - y))
                sideways = max(sideways, abs(near[0] - x))
    return down, sideways


def counts(pages: list[Page]) -> list[collections.Counter]:
    return [collections.Counter({c: len(p) for c, p in page.items()}) for page in pages]


def pair_by_place(word: list[Page], own: list[Page]) -> bool:
    """Returns whether the letters pair one to one by place, whatever the PDFs call them."""
    if len(word) != len(own):
        return False
    for a, b in zip(word, own, strict=True):
        places = [p for found in a.values() for p in found]
        left = [p for found in b.values() for p in found]
        if len(places) != len(left):
            return False
        for x, y in places:
            near = min(left, key=lambda p: abs(p[0] - x) + 2 * abs(p[1] - y))
            left.remove(near)
            if abs(near[1] - y) > DOWN or abs(near[0] - x) > SIDEWAYS:
                return False
    return True


def ink(path: Path) -> list[list[tuple[float, float, list[tuple[float, float]]]]]:
    """Returns top, bottom, and parts from left to right of each line of ink."""

    def runs(filled: np.ndarray, gap: int) -> list[tuple[int, int]]:
        at = np.flatnonzero(filled)
        if not len(at):
            return []
        cuts = np.flatnonzero(np.diff(at) > gap)
        return list(zip(at[np.r_[0, cuts + 1]], at[np.r_[cuts, len(at) - 1]], strict=True))

    scale = INK_DPI / 72
    pages = []
    for page in pymupdf.open(path):
        image = page.get_pixmap(dpi=INK_DPI, colorspace=pymupdf.csGRAY)
        pixels = np.frombuffer(image.samples, np.uint8).reshape(image.h, image.stride)
        dark = pixels[:, : image.w] < 200
        pages.append(
            [
                (
                    top / scale,
                    end / scale,
                    [(a / scale, b / scale) for a, b in runs(dark[top : end + 1].any(0), 10)],
                )
                for top, end in runs(dark.any(1), 1)
            ]
        )
    return pages


def ink_difference(word: Path, own: Path) -> float | str:
    """Returns the largest distance of an edge of ink, or what does not pair."""
    a, b = ink(word), ink(own)
    if len(a) != len(b):
        return "pages"
    worst = 0.0
    for lines, others in zip(a, b, strict=True):
        if len(lines) != len(others):
            return f"{len(lines)} lines in Word, {len(others)} here"
        for (top, end, parts), (own_top, own_end, own_parts) in zip(lines, others, strict=True):
            if len(parts) != len(own_parts):
                return f"{len(parts)} parts of a line in Word, {len(own_parts)} here"
            edges = [abs(top - own_top), abs(end - own_end)]
            for part, other in zip(parts, own_parts, strict=True):
                edges += [abs(part[0] - other[0]), abs(part[1] - other[1])]
            worst = max(worst, *edges)
    return worst


def check(job: Job) -> Result:
    if not job.rendering.exists():
        return Result(job, difference="not rendered")
    word, own = letters(job.word), letters(job.rendering)
    found = distances(word, own)
    if found and counts(word) == counts(own) and found[0] <= DOWN and found[1] <= SIDEWAYS:
        return Result(job, how="letters", distances=found)
    if pair_by_place(word, own):
        return Result(job, how="places", distances=found)
    edges = ink_difference(job.word, job.rendering)
    if isinstance(edges, float) and edges <= SIDEWAYS:
        return Result(job, how="ink", distances=found)
    text = edges if isinstance(edges, str) else f"ink {edges:.1f} pt off"
    return Result(job, difference=text, distances=found)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pattern", nargs="?", default="", help="regular expression of names")
    parser.add_argument("--system", choices=["win", "mac"], help="only this Word")
    parser.add_argument("--all", action="store_true", help="also list the known differences")
    parser.add_argument(
        "--foffice", type=Path, default=Path(os.environ.get("FOFFICE", FOFFICE)), help="binary"
    )
    args = parser.parse_args()
    systems = [args.system] if args.system else ["win", "mac"]
    work = jobs(args.pattern, systems)
    known = tomllib.loads((HERE / "known.toml").read_text())
    batches = collections.defaultdict(list)
    for job in work:
        # a rendering of an earlier build must not count.
        job.rendering.unlink(missing_ok=True)
        batches[job.system, job.options].append(job)
    parts = [batch[i::4] for batch in batches.values() for i in range(4) if batch[i::4]]
    workers = max(1, (os.cpu_count() or 4) * 2 // 3)
    foffice = args.foffice.resolve()
    with futures.ThreadPoolExecutor(workers) as pool:
        list(pool.map(lambda batch: render(foffice, batch), parts))
    with futures.ProcessPoolExecutor(workers) as pool:
        results = list(pool.map(check, work, chunksize=4))
    unexpected = 0
    for system in systems:
        own = [r for r in results if r.job.system == system]
        right = collections.Counter(r.how for r in own if not r.difference)
        wrong = [r for r in own if r.difference]
        reasons = known.get(system, {})
        new = [r for r in wrong if r.job.name not in reasons]
        solved = [r.job.name for r in own if not r.difference and r.job.name in reasons]
        unexpected += len(new) + len(solved)
        print(
            f"{system}: {right.total()} of {len(own)} right "
            f"({right['letters']} by letters, {right['places']} by places, {right['ink']} by ink), "
            f"{len(wrong) - len(new)} known differences, {len(new)} new ones"
        )
        for result in wrong if args.all else new:
            far = result.distances
            where = f"{far[0]:.1f} down, {far[1]:.1f} sideways, " if far else ""
            reason = reasons.get(result.job.name)
            print(
                f"  {result.job.name}: {where}{result.difference}", f"({reason})" if reason else ""
            )
        for name in solved:
            print(f"  {name}: right now, but listed in known.toml")
    return 1 if unexpected else 0


if __name__ == "__main__":
    sys.exit(main())
