#!/usr/bin/env python3
"""Writes probe documents, each with one question to Word, into `corpus/in`.

Add a topic as a function that yields names and bodies, export the new documents with both Words,
and read the answer in the difference that `compare.py` shows.
"""

import sys
import zipfile
from collections.abc import Iterator
from pathlib import Path

CORPUS = Path(__file__).resolve().parent / "corpus/in"
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
SCHEMAS = "http://schemas.openxmlformats.org"
W = f'xmlns:w="{SCHEMAS}/wordprocessingml/2006/main"'
M = f'xmlns:m="{SCHEMAS}/officeDocument/2006/math"'
WORD_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml"
FIXED_DATE = (2026, 1, 1, 0, 0, 0)
MATH_FONT = '<w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/>'
SECTION = (
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" '
    'w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>'
)


def text(value: str, before: int = 0, after: int = 0, extra: str = "") -> str:
    """Returns a paragraph of text with its spacing in twips."""
    spacing = f'<w:spacing w:before="{before}" w:after="{after}"/>'
    run = f'<w:r><w:t xml:space="preserve">{value}</w:t></w:r>'
    return f"<w:p><w:pPr>{spacing}{extra}</w:pPr>{run}</w:p>"


def math(value: str, half_points: int | None = None) -> str:
    """Returns a run of an equation."""
    size = f'<w:sz w:val="{half_points}"/>' if half_points else ""
    letters = f'<m:t xml:space="preserve">{value}</m:t>'
    return f"<m:r><w:rPr>{MATH_FONT}{size}</w:rPr>{letters}</m:r>"


def display(body: str, extra: str = "") -> str:
    """Returns a paragraph with one display equation."""
    spacing = '<w:spacing w:before="0" w:after="0"/>'
    equation = f"<m:oMathPara><m:oMath>{body}</m:oMath></m:oMathPara>"
    return f"<w:p><w:pPr>{spacing}{extra}</w:pPr>{equation}</w:p>"


def matrix(*rows: str) -> str:
    return "<m:m>" + "".join(f"<m:mr><m:e>{row}</m:e></m:mr>" for row in rows) + "</m:m>"


def save(path: Path, body: str, mode: int = 15) -> None:
    """Writes a document whose bytes depend only on its body."""
    kinds = {"document": "document.main", "settings": "settings", "styles": "styles"}
    overrides = "".join(
        f'<Override PartName="/word/{name}.xml" ContentType="{WORD_TYPE}.{kind}+xml"/>'
        for name, kind in kinds.items()
    )
    relation = f"{SCHEMAS}/officeDocument/2006/relationships"
    package = f'xmlns="{SCHEMAS}/package/2006'
    parts = {
        "[Content_Types].xml": f'<Types {package}/content-types"><Default Extension="rels" '
        'ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        f'<Default Extension="xml" ContentType="application/xml"/>{overrides}</Types>',
        "_rels/.rels": f'<Relationships {package}/relationships"><Relationship Id="rId1" '
        f'Type="{relation}/officeDocument" Target="word/document.xml"/></Relationships>',
        "word/_rels/document.xml.rels": f'<Relationships {package}/relationships">'
        f'<Relationship Id="rId1" Type="{relation}/settings" Target="settings.xml"/>'
        f'<Relationship Id="rId2" Type="{relation}/styles" Target="styles.xml"/></Relationships>',
        "word/styles.xml": f"<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts "
        'w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'
        '<w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>',
        "word/settings.xml": f"<w:settings {W}><w:compat><w:compatSetting "
        'w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" '
        f'w:val="{mode}"/></w:compat></w:settings>',
        "word/document.xml": f"<w:document {W} {M}><w:body>{body}{SECTION}</w:body></w:document>",
    }
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, part in parts.items():
            archive.writestr(zipfile.ZipInfo(name, FIXED_DATE), HEAD + part, zipfile.ZIP_DEFLATED)


def pieces() -> Iterator[tuple[str, str]]:
    """Long equations: Word for Mac reads them in pieces of 256 units.

    An italic letter takes two units. When a piece ends inside a letter, Word measures the line
    wrong and breaks it too early.
    """
    alphabet = "abcdefghijklmnopqrstuvwxyz"

    def sums(start: str, letters: str, count: int, size: int = 24) -> str:
        terms = "".join("+" + letters[i % len(letters)] for i in range(count))
        return display(math(start + terms, size)) + text("Q")

    for letters, count, size in (
        ("i", 250, 24),
        ("m", 250, 24),
        ("a", 250, 24),
        ("ab", 250, 24),
        (alphabet, 250, 16),
        (alphabet, 150, 32),
    ):
        name = "alphabet" if letters == alphabet else letters
        yield f"{name}_{size}", text("N") + sums("y=a", letters, count, size)
    # the first units decide whether the end of a piece falls inside a letter.
    for letter in "iax":
        for name, start in (("inside", "y=a"), ("between", "y=1"), ("operator", "1=1")):
            yield f"{letter}_{name}", text("N") + sums(start, letter, 150)
    yield "digits", text("N") + sums("y=a", "1", 150)
    yield "short", text("N") + sums("y=a", "i", 83)


def leading() -> Iterator[tuple[str, str]]:
    """Equations with letters of another size than the equation."""
    for size in (16, 18, 20, 21, 22, 24, 26, 28, 32, 36, 48, 72):
        for name, letters in (("low", "(y)"), ("flat", "x")):
            row = math(letters, size)
            yield f"matrix_{name}_{size}", text("N") + display(matrix(row, row, row)) + text("N")
            yield f"line_{name}_{size}", text("N") + display(row) + text("N")
            yield f"mixed_{name}_{size}", text("N") + display(math("a=") + row) + text("N")


def bars() -> Iterator[tuple[str, str]]:
    """Bars and boxes around letters of several depths, which give their line its height."""

    def bar(place: str, body: str) -> str:
        return f'<m:bar><m:barPr><m:pos m:val="{place}"/></m:barPr><m:e>{body}</m:e></m:bar>'

    def box(body: str) -> str:
        return f"<m:borderBox><m:e>{body}</m:e></m:borderBox>"

    forms = {
        "over": lambda x: bar("top", x),
        "under": lambda x: bar("bot", x),
        "both": lambda x: bar("top", bar("bot", x)),
        "twice": lambda x: bar("bot", bar("bot", x)),
        "box": box,
    }
    for name, form in forms.items():
        # a wrong height moves the text below it.
        for size in (12, 16, 18, 20, 21, 22, 24, 26, 28, 32, 36):
            body = "".join(display(form(math(x, size))) + text("N") for x in ("x", "y", "f", "Q"))
            yield f"{name}_{size}", text("N") + body


def structures() -> Iterator[tuple[str, str]]:
    """Structures around letters of other sizes than their equation."""

    def of(name: str, *parts: str, props: str = "") -> str:
        settings = props and f"<m:{name}Pr>{props}</m:{name}Pr>"
        return f"<m:{name}>{settings}{''.join(parts)}</m:{name}>"

    def part(name: str, body: str) -> str:
        return f"<m:{name}>{body}</m:{name}>"

    hidden = '<m:degHide m:val="1"/>'
    forms = {
        "accent": lambda x: of("acc", part("e", x), props='<m:chr m:val="\u0307"/>'),
        "box": lambda x: of("box", part("e", x)),
        "brace": lambda x: of("groupChr", part("e", x)),
        "delimiter": lambda x: of("d", part("e", x)),
        "fraction": lambda x: of("f", part("num", x), part("den", x)),
        "function": lambda x: of("func", part("fName", x), part("e", x)),
        "limit": lambda x: of("limLow", part("e", x), part("lim", x)),
        "phantom": lambda x: of("phant", part("e", x)),
        "root": lambda x: of("rad", part("deg", ""), part("e", x), props=hidden),
        "script": lambda x: of("sSup", part("e", x), part("sup", x)),
    }
    for name, form in forms.items():
        for size in (12, 20, 24, 26):
            body = "".join(display(form(math(x, size))) + text("N") for x in ("x", "y", "f", "Q"))
            yield f"{name}_{size}", text("N") + body


TOPICS = {"pieces": pieces, "leading": leading, "bars": bars, "structures": structures}


def main() -> None:
    for topic in sys.argv[1:] or TOPICS:
        for name, body in TOPICS[topic]():
            save(CORPUS / f"{topic}__{name}.docx", body)


if __name__ == "__main__":
    main()
