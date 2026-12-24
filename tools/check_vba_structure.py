#!/usr/bin/env python3
"""Check that every VBA procedure closes the blocks it opens, in order.

A block ``If``/``End If``, ``Select Case``/``End Select``, ``For``/``Next``
(``For Each`` included), ``Do``/``Loop``, ``While``/``Wend`` and
``With``/``End With`` opened in a procedure must be closed before the
procedure ends, and inside out: a block opened inside another is closed
first. ``ElseIf`` and ``Else`` belong to a block ``If``, and ``Case`` to a
``Select Case``. A combined ``Next j, i`` closes one ``For`` per name.

A single-line ``If`` is not a block: an ``If ... Then`` followed on the
same logical line by a statement, after ``Then`` or after a colon as in
``If x Then: a``, holds the rest of that line, and nothing on the rest of
the line opens or closes a block. Continued lines are read as one line.
Each compilation environment of check_vba_conditionals.py is checked
separately, so that mutually exclusive ``#If`` branches are never combined.

A finding names the module and the line where the block opens, the
procedure, and where the procedure or an enclosing block ends without it.
Like the other VBA checks, this one reads the source; it compiles nothing.
Module-level ``Type`` and ``Enum`` blocks are not checked here.
"""

from __future__ import annotations

import argparse
import re
import sys
from collections.abc import Sequence
from dataclasses import dataclass
from pathlib import Path

from check_vba_conditionals import reachable_sources
from vba_lexer import (
    Finding,
    logical_units,
    read_component,
    report,
    split_statements,
    tracked_components,
)

ROOT = Path(__file__).resolve().parents[1]
PROC_OPEN = re.compile(
    r"^(?:(?:Public|Private|Friend|Global)\s+)?(?:Static\s+)?"
    r"(Sub|Function|Property\s+(?:Get|Let|Set))\s+([A-Za-z_]\w*)", re.IGNORECASE)
PROC_CLOSE = re.compile(r"^End\s+(Sub|Function|Property)\b", re.IGNORECASE)
# A numeric line label, as in "100 If x Then"; a named label is a statement
# of its own once split_statements has split it at its colon.
LINE_NUMBER = re.compile(r"^\d+\s+")
IF_THEN = re.compile(r"^If\b.*?\bThen\b(?P<tail>.*)$", re.IGNORECASE)
OPENERS: tuple[tuple[str, re.Pattern[str]], ...] = (
    ("select", re.compile(r"^Select\s+Case\b", re.IGNORECASE)),
    ("for", re.compile(r"^For\b", re.IGNORECASE)),
    ("do", re.compile(r"^Do\b", re.IGNORECASE)),
    ("while", re.compile(r"^While\b", re.IGNORECASE)),
    ("with", re.compile(r"^With\b", re.IGNORECASE)),
)
CLOSERS: tuple[tuple[str, re.Pattern[str]], ...] = (
    ("if", re.compile(r"^End\s+If$", re.IGNORECASE)),
    ("select", re.compile(r"^End\s+Select$", re.IGNORECASE)),
    ("for", re.compile(r"^Next\b", re.IGNORECASE)),
    ("do", re.compile(r"^Loop\b", re.IGNORECASE)),
    ("while", re.compile(r"^Wend$", re.IGNORECASE)),
    ("with", re.compile(r"^End\s+With$", re.IGNORECASE)),
)
BRANCHES: tuple[tuple[str, str, re.Pattern[str]], ...] = (
    ("if", "ElseIf", re.compile(r"^ElseIf\b", re.IGNORECASE)),
    ("if", "Else", re.compile(r"^Else$", re.IGNORECASE)),
    ("select", "Case", re.compile(r"^Case\b", re.IGNORECASE)),
)
OPENING = {"if": "If", "select": "Select Case", "for": "For", "do": "Do", "while": "While",
           "with": "With"}
CLOSING = {"if": "End If", "select": "End Select", "for": "Next", "do": "Loop",
           "while": "Wend", "with": "End With"}


@dataclass(frozen=True)
class Block:
    kind: str
    line: int


def statements(source: str) -> list[tuple[int, list[str]]]:
    """``(first line, statements)`` of each logical code line, strings blanked."""
    lines = []
    for line, _, kind, code in logical_units(source.split("\n"), blank_strings=True):
        if kind != "code":
            continue
        parts = [LINE_NUMBER.sub("", part.strip(), count=1).strip()
                 for part in split_statements(code)]
        parts = [part for part in parts if part]
        if parts:
            lines.append((line, parts))
    return lines


class Procedure:
    """The open blocks of one procedure, and the findings about them."""

    def __init__(self, path: str, name: str) -> None:
        self.path = path
        self.name = name
        self.stack: list[Block] = []
        self.findings: list[Finding] = []

    def unclosed(self, blocks: list[Block], where: str) -> None:
        for block in reversed(blocks):
            self.findings.append(Finding(
                self.path, block.line,
                f"{OPENING[block.kind]} block in {self.name} is not closed by "
                f"{CLOSING[block.kind]} before {where}"))

    def close(self, kind: str, line: int, closer: str) -> None:
        """Close the innermost block of ``kind``; the blocks inside it are unclosed."""
        index = next((i for i in range(len(self.stack) - 1, -1, -1)
                      if self.stack[i].kind == kind), None)
        if index is None:
            self.findings.append(Finding(self.path, line, f"{closer} in {self.name} has no "
                                                          f"open {OPENING[kind]} block"))
            return
        self.unclosed(self.stack[index + 1:], f"{closer} at line {line}")
        del self.stack[index:]

    def branch(self, kind: str, line: int, keyword: str) -> None:
        """A branch of the innermost block of ``kind``; blocks inside it are unclosed."""
        index = next((i for i in range(len(self.stack) - 1, -1, -1)
                      if self.stack[i].kind == kind), None)
        if index is None:
            self.findings.append(Finding(self.path, line, f"{keyword} in {self.name} is "
                                                          f"outside any {OPENING[kind]} block"))
            return
        self.unclosed(self.stack[index + 1:], f"{keyword} at line {line}")
        del self.stack[index + 1:]

    def statement(self, line: int, code: str) -> None:
        for kind, pattern in OPENERS:
            if pattern.match(code):
                self.stack.append(Block(kind, line))
                return
        for kind, pattern in CLOSERS:
            if pattern.match(code):
                names = code[4:] if kind == "for" else ""
                for _ in range(len(names.split(",")) if names.strip() else 1):
                    self.close(kind, line, CLOSING[kind])
                return
        for kind, keyword, pattern in BRANCHES:
            if pattern.match(code):
                self.branch(kind, line, keyword)
                return


def analyze_source(path: str, source: str) -> tuple[list[Finding], int]:
    """The findings of one environment's source, and its number of procedures."""
    findings: list[Finding] = []
    current: Procedure | None = None
    procedures = 0

    def finish(where: str) -> None:
        if current is not None:
            current.unclosed(current.stack, where)
            findings.extend(current.findings)

    for line, parts in statements(source):
        for index, code in enumerate(parts):
            opener = PROC_OPEN.match(code)
            if opener:
                finish(f"the next procedure at line {line}")
                current = Procedure(path, opener.group(2))
                procedures += 1
                break
            closer = PROC_CLOSE.match(code)
            if closer:
                finish(f"End {closer.group(1).capitalize()} at line {line}")
                current = None
                break
            if current is None:
                continue
            single = IF_THEN.match(code)
            if single:
                if single.group("tail").strip() or index < len(parts) - 1:
                    break  # A single-line If holds the rest of the line.
                current.stack.append(Block("if", line))
                continue
            current.statement(line, code)
    finish("the end of the module")
    return findings, procedures


def analyze(path: str, text: str) -> tuple[list[Finding], int]:
    """The findings of every environment, each tagged with the environments it holds in."""
    sources, findings = reachable_sources(path, text)
    environments: dict[Finding, list[str]] = {}
    procedures = 0
    for environment, source in sources.items():
        found, count = analyze_source(path, source)
        procedures = max(procedures, count)
        for finding in found:
            environments.setdefault(finding, []).append(environment)
    findings.extend(Finding(item.path, item.line, f"{item.message} [{', '.join(names)}]")
                    for item, names in environments.items())
    return findings, procedures


def check(root: Path) -> tuple[list[Finding], int, int]:
    components = tracked_components(root)
    findings: list[Finding] = []
    procedures = 0
    for path in components:
        found, count = analyze(path, read_component(root, path))
        findings.extend(found)
        procedures += count
    return findings, len(components), procedures


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=(__doc__ or "").splitlines()[0])
    parser.add_argument("--root", type=Path, default=ROOT)
    args = parser.parse_args(argv)
    findings, components, procedures = check(args.root.resolve())
    return report("vba-structure", findings,
                  f"{components} VBA component(s), {procedures} procedure(s)")


if __name__ == "__main__":
    sys.exit(main())
