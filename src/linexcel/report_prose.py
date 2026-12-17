"""The Markdown that a model writes, as HTML that can only be text.

A small subset: headings, nested lists, quotes, tables, code and emphasis.
Whatever else the text holds, HTML included, stays literal.
"""

from __future__ import annotations

import html
import re

_DISCLOSURE = re.compile(r"<details><summary>([^<>]*)</summary>")
_ITEM = re.compile(r"(\s*)([-*+]|\d+[.)])\s+(.+)")
_QUOTE = re.compile(r" {0,3}>[ \t]?")
_TABLE_ROW = re.compile(r"\|.*\|\s*")
_TABLE_RULE = re.compile(r"\|[\s:|-]+\|\s*")
#: A quotation that the program read in an image, not prose of the model.
_READ_IN_IMAGE = re.compile(
    r"“(.*)” — `(visible|ambiguous)` · (p\d+/r\d+-c\d+ · "
    r"pixels `\[\d+, \d+, \d+, \d+\]` · crop `[a-f0-9]{12}`)"
)


def ai_text(markdown: str, title: str) -> str:
    """Prose of a model, marked as such."""
    return f'<div class="ai"><p class="ai-title">{title}</p>{prose(markdown)}</div>'


def prose(markdown: str) -> str:
    lines = markdown.splitlines()
    openings, closings = _disclosures(lines)
    out: list[str] = []
    lists: list[tuple[int, str]] = []  # Indentation and kind of each open list.

    def close_lists() -> None:
        while lists:
            out.append(f"</li></{lists.pop()[1]}>")

    at = 0
    while at < len(lines):
        line = lines[at]
        at += 1
        if at - 1 in openings:
            close_lists()
            summary = html.escape(openings[at - 1])
            out.append(f"<details><summary>{summary}</summary>")
        elif at - 1 in closings:
            close_lists()
            out.append("</details>")
        elif _QUOTE.match(line):
            close_lists()
            quoted = [line]
            while at < len(lines) and _QUOTE.match(lines[at]):
                quoted.append(lines[at])
                at += 1
            said = (_QUOTE.sub("", text, count=1) for text in quoted)
            paragraphs = "".join(f"<p>{_inline(s)}</p>" for s in said if s.strip())
            out.append(f"<blockquote>{paragraphs}</blockquote>")
        elif found := _ITEM.fullmatch(line):
            indent = len(found[1].replace("\t", "    "))
            kind = "ol" if found[2][0].isdigit() else "ul"
            while lists and indent < lists[-1][0]:
                out.append(f"</li></{lists.pop()[1]}>")
            if lists and indent == lists[-1][0] and kind != lists[-1][1]:
                out.append(f"</li></{lists.pop()[1]}>")
            if not lists or indent > lists[-1][0]:
                out.append(f"<{kind}>")
                lists.append((indent, kind))
            else:
                out.append("</li>")
            out.append(f"<li>{_inline(found[3])}")
        elif not line.strip():
            continue
        elif lists and line[0].isspace():  # The rest of an item.
            out.append(f" {_inline(line.strip())}")
        elif line.startswith("```"):
            close_lists()
            code = []
            while at < len(lines) and not re.fullmatch(r"```\s*", lines[at]):
                code.append(lines[at])
                at += 1
            at += 1
            out.append(f"<pre>{html.escape(chr(10).join(code))}</pre>")
        elif (
            _TABLE_ROW.fullmatch(line)
            and at < len(lines)
            and _TABLE_RULE.fullmatch(lines[at])
        ):
            close_lists()
            rule = lines[at]
            at += 1
            rows = []
            while at < len(lines) and _TABLE_ROW.fullmatch(lines[at]):
                rows.append(_cells(lines[at]))
                at += 1
            out.append(_table(_cells(line), _cells(rule), rows))
        elif heading := re.fullmatch(r"(#{1,6})\s+(.+)", line):
            close_lists()
            level = min(len(heading[1]) + 3, 6)
            out.append(f"<h{level}>{_inline(heading[2].strip())}</h{level}>")
        else:
            close_lists()
            out.append(f"<p>{_inline(line)}</p>")
    close_lists()
    return "".join(out)


def _disclosures(lines: list[str]) -> tuple[dict[int, str], set[int]]:
    """Lines that open and close a disclosure: balanced and without attributes."""
    openings: dict[int, str] = {}
    closings: set[int] = set()
    pending: list[tuple[int, str]] = []
    fenced = False
    for at, line in enumerate(lines):
        if line.startswith("```"):
            fenced = not fenced
        elif fenced:
            continue
        elif found := _DISCLOSURE.fullmatch(line):
            pending.append((at, found[1]))
        elif line == "</details>" and pending:
            opened, summary = pending.pop()
            openings[opened] = summary
            closings.add(at)
    return openings, closings


def _cells(line: str) -> list[str]:
    """The cells of a table row; ``\\|`` is a bar inside a cell."""
    body = line.strip().removeprefix("|").removesuffix("|")
    found = re.split(r"(?<!\\)\|", body)
    return [cell.replace("\\|", "|").strip() for cell in found]


def _table(header: list[str], rule: list[str], rows: list[list[str]]) -> str:
    def row(cells: list[str], tag: str) -> str:
        said = []
        for cell, how in zip(cells, [*rule, *[""] * len(cells)], strict=False):
            side = "center" if re.fullmatch(":-+:", how) else "right"
            align = f' style="text-align:{side}"' if how.endswith(":") else ""
            said.append(f"<{tag}{align}>{_inline(cell)}</{tag}>")
        return f"<tr>{''.join(said)}</tr>"

    return (
        f'<div class="table-scroll"><table><thead>{row(header, "th")}</thead>'
        f"<tbody>{''.join(row(cells, 'td') for cells in rows)}</tbody></table></div>"
    )


def _inline(text: str) -> str:
    if found := _READ_IN_IMAGE.fullmatch(text):
        # The program escaped the glyphs it read, for Markdown and for HTML.
        glyphs = html.unescape(re.sub(r"\\([\\`*_{}\[\]()#+!|])", r"\1", found[1]))
        place = re.sub(r"`([^`]+)`", r"<code>\1</code>", found[3])
        return f"“{html.escape(glyphs)}” — <code>{found[2]}</code> · {place}"
    # Words and code by turns. Code first: its operators are no emphasis, even
    # inside emphasised words.
    parts = re.split(r"`([^`]+)`", text.replace("\0", ""))
    codes = (f"<code>{html.escape(code)}</code>" for code in parts[1::2])
    marked = html.escape("\0".join(parts[::2]))
    marked = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", marked)
    marked = re.sub(r"\*([^*]+)\*", r"<em>\1</em>", marked)
    return re.sub("\0", lambda _: next(codes), marked)
