"""Large generated workbooks whose answers are known without linexcel.

Every formula is written together with a Python function that gives its value, so
the expected results come from this file and never from the engine under test.
The sheets are written as XML: a saved result can then be chosen, stale or not,
which openpyxl cannot do.
"""

from __future__ import annotations

import calendar
import math
import random
import zipfile
from collections.abc import Callable, Iterable, Iterator
from dataclasses import dataclass, field
from pathlib import Path
from xml.sax.saxutils import escape, quoteattr

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE = "http://schemas.openxmlformats.org/package/2006"
SHEET_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml"


@dataclass(frozen=True)
class F:
    """A formula and the result Excel would have saved with it."""

    text: str
    saved: float | str


Cell = float | int | str | F
Row = tuple[int, dict[str, Cell]]


@dataclass
class Sheet:
    name: str
    rows: Iterable[Row]
    hidden: bool = False


def _cell_xml(address: str, cell: Cell) -> str:
    if isinstance(cell, F):
        kind = ' t="str"' if isinstance(cell.saved, str) else ""
        if isinstance(cell.saved, str) and cell.saved.startswith("#"):
            kind = ' t="e"'
        return (
            f'<c r="{address}"{kind}><f>{escape(cell.text)}</f>'
            f"<v>{escape(str(cell.saved))}</v></c>"
        )
    if isinstance(cell, str):
        return f'<c r="{address}" t="inlineStr"><is><t>{escape(cell)}</t></is></c>'
    return f'<c r="{address}"><v>{cell!r}</v></c>'


def write_workbook(path: Path, sheets: list[Sheet], names: dict[str, str]) -> None:
    """Write one workbook; the same arguments always give the same bytes."""

    def part(archive: zipfile.ZipFile, name: str, chunks: Iterable[str]) -> None:
        info = zipfile.ZipInfo(name, (2026, 1, 1, 0, 0, 0))
        info.compress_type = zipfile.ZIP_DEFLATED
        with archive.open(info, "w") as out:
            for chunk in chunks:
                out.write(chunk.encode("utf-8"))

    def sheet_xml(sheet: Sheet) -> Iterator[str]:
        yield f'<worksheet xmlns="{MAIN}"><sheetData>'
        for number, cells in sheet.rows:
            body = "".join(_cell_xml(f"{c}{number}", v) for c, v in cells.items())
            yield f'<row r="{number}">{body}</row>'
        yield "</sheetData></worksheet>"

    count = range(1, len(sheets) + 1)
    with zipfile.ZipFile(path, "w") as archive:
        part(
            archive,
            "[Content_Types].xml",
            [
                f'<Types xmlns="{PACKAGE}/content-types">'
                '<Default Extension="rels" ContentType='
                '"application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Override PartName="/xl/workbook.xml" '
                f'ContentType="{SHEET_TYPE}.sheet.main+xml"/>',
                *(
                    f'<Override PartName="/xl/worksheets/sheet{n}.xml" '
                    f'ContentType="{SHEET_TYPE}.worksheet+xml"/>'
                    for n in count
                ),
                "</Types>",
            ],
        )
        part(
            archive,
            "_rels/.rels",
            [
                f'<Relationships xmlns="{PACKAGE}/relationships"><Relationship '
                f'Id="rId1" Type="{OFFICE}/officeDocument" '
                'Target="xl/workbook.xml"/></Relationships>'
            ],
        )
        part(
            archive,
            "xl/_rels/workbook.xml.rels",
            [
                f'<Relationships xmlns="{PACKAGE}/relationships">',
                *(
                    f'<Relationship Id="rId{n}" Type="{OFFICE}/worksheet" '
                    f'Target="worksheets/sheet{n}.xml"/>'
                    for n in count
                ),
                "</Relationships>",
            ],
        )
        part(
            archive,
            "xl/workbook.xml",
            [
                f'<workbook xmlns="{MAIN}" xmlns:r="{OFFICE}"><sheets>',
                *(
                    f"<sheet name={quoteattr(sheet.name)} "
                    f'sheetId="{n}"{" state=" + quoteattr("hidden") if sheet.hidden else ""} '
                    f'r:id="rId{n}"/>'
                    for n, sheet in zip(count, sheets, strict=True)
                ),
                "</sheets><definedNames>",
                *(
                    f"<definedName name={quoteattr(name)}>{escape(target)}</definedName>"
                    for name, target in names.items()
                ),
                "</definedNames></workbook>",
            ],
        )
        for n, sheet in zip(count, sheets, strict=True):
            part(archive, f"xl/worksheets/sheet{n}.xml", sheet_xml(sheet))


# A model of formulas that all differ ---------------------------------------

Values = dict[str, float]
RATES = [0.4, 1.7, 2.9, 3.1, 4.6, 5.2, 6.8, 7.3, 8.5, 9.4, 10.6, 11.9]
BANDS = [(0, 3.0), (25, 5.5), (80, 8.25), (160, 11.0), (240, 14.5), (360, 19.0)]


@dataclass
class Model:
    """Formulas in the order they are calculated, with the cells each reads."""

    texts: dict[str, str] = field(default_factory=dict)
    value_of: dict[str, Callable[[Values], float]] = field(default_factory=dict)
    reads: dict[str, set[str]] = field(default_factory=dict)

    def add(
        self, cell: str, text: str, value: Callable[[Values], float], reads: set[str]
    ) -> None:
        self.texts[cell], self.value_of[cell], self.reads[cell] = text, value, reads

    def calculate(self, inputs: Values) -> Values:
        values = dict(inputs)
        for cell, value in self.value_of.items():
            values[cell] = value(values)
        return values

    def dependents(self, source: str) -> set[str]:
        """Every formula that reads ``source``, directly or through others."""
        reached = {source}
        for cell, reads in self.reads.items():
            if reads & reached:
                reached.add(cell)
        return reached - {source}


def _whole(value: float) -> int:
    """INT, refusing a value so close to a whole number that engines may differ."""
    if abs(value - round(value)) < 1e-7:
        raise ValueError(f"{value} is too close to a whole number")
    return math.floor(value)


def _payment(rate: float, periods: int, amount: float) -> float:
    return amount * rate / (1 - (1 + rate) ** -periods)


def _part(value: float, size: int) -> int:
    return _whole(math.fmod(value, size))


# One formula each: its text, its value, and what it reads. ``a`` is the line
# above, ``b`` and ``c`` two earlier lines, ``s`` the five lines above.
Above = list[float]
TEMPLATES: list[tuple[str, Callable[[float, float, float, Above], float], str]] = [
    (
        "MOD({a}*1.7+{b},400)+1",
        lambda a, b, c, s: math.fmod(a * 1.7 + b, 400) + 1,
        "ab",
    ),
    (
        "IF({a}>{b},{a}-{b}/2,{b}-{a}/3)",
        lambda a, b, c, s: a - b / 2 if a > b else b - a / 3,
        "ab",
    ),
    (
        "INDEX(Rates!$B$2:$B$13,MATCH(INT(MOD({a},12))+1,Rates!$A$2:$A$13,0))+{b}/10",
        lambda a, b, c, s: RATES[_part(a, 12)] + b / 10,
        "ab",
    ),
    (
        "VLOOKUP({a},Bands!$A$2:$B$7,2,TRUE)*{b}/20+5",
        lambda a, b, c, s: (
            next(x for low, x in reversed(BANDS) if a >= low) * b / 20 + 5
        ),
        "ab",
    ),
    (
        "SUMPRODUCT({s},{s})/SUM({s})",
        lambda a, b, c, s: sum(x**2 for x in s) / sum(s),
        "s",
    ),
    (
        "AVERAGE({s})+LN(1+{b})",
        lambda a, b, c, s: sum(s) / len(s) + math.log(1 + b),
        "sb",
    ),
    (
        "CHOOSE(INT(MOD({a},3))+1,{b}+2,{c}+4,({b}+{c})/2)",
        lambda a, b, c, s: (b + 2, c + 4, (b + c) / 2)[_part(a, 3)],
        "abc",
    ),
    (
        "-PMT(0.06/12,INT(MOD({a},48))+12,{b}*20)",
        lambda a, b, c, s: _payment(0.06 / 12, _part(a, 48) + 12, b * 20),
        "ab",
    ),
    (
        "NPV(0.03,{s})/4",
        lambda a, b, c, s: sum(x / 1.03 ** (i + 1) for i, x in enumerate(s)) / 4,
        "s",
    ),
    (
        "LARGE({s},2)+SMALL({s},2)/2",
        lambda a, b, c, s: sorted(s)[-2] + sorted(s)[1] / 2,
        "s",
    ),
    (
        "DAY(EOMONTH(DATE(2026,INT(MOD({a},12))+1,1),0))+{b}/7",
        lambda a, b, c, s: calendar.monthrange(2026, _part(a, 12) + 1)[1] + b / 7,
        "ab",
    ),
]


def add_block(
    model: Model,
    rng: random.Random,
    column: str,
    lines: int,
    first: int,
    seed_cells: list[str],
    sums: dict[int, float] | None = None,
    readings: str = "",
) -> list[str]:
    """Add ``lines`` formulas down a column of ``Model``; return their cells.

    Each reads lines above it, so its value follows from a chain that no copied
    pattern describes. ``seed_cells`` feed the first lines.
    """
    cells: list[str] = []

    def local(cell: str) -> str:
        return cell.removeprefix("Model!")

    for index in range(lines):
        cell = f"Model!{column}{first + index}"
        if index < 8:
            source = seed_cells[index % len(seed_cells)]
            plus = 3 + index * 11
            model.add(
                cell,
                f"{source}*{index + 1}+{plus}",
                lambda v, s=source, k=index + 1, p=plus: v[s] * k + p,
                {source},
            )
            cells.append(cell)
            continue
        # The line just above is always read: the last one depends on them all.
        a = cells[-1]
        b, c = (cells[rng.randrange(max(0, index - 30), index)] for _ in range(2))
        span = cells[-5:]
        kinds = TEMPLATES
        if sums is not None:
            site = (
                f"SUMIFS({readings.format('C')},{readings.format('A')},"
                "INT(MOD({a},12))+1)/5000+{b}/9"
            )
            kinds = [
                *TEMPLATES,
                (site, lambda a, b, c, s: sums[_part(a, 12) + 1] / 5000 + b / 9, "ab"),
            ]
        text, result, reads = kinds[rng.randrange(len(kinds))]
        names = {"a": a, "b": b, "c": c}
        area = f"{local(span[0])}:{local(span[-1])}"
        model.add(
            cell,
            text.format(s=area, **{k: local(v) for k, v in names.items()}),
            lambda v, f=result, at=(a, b, c), s=tuple(span): f(
                *(v[x] for x in at), [v[x] for x in s]
            ),
            {names[k] for k in reads if k != "s"}
            | (set(span) if "s" in reads else set()),
        )
        cells.append(cell)
    return cells


def _sheet_rows(model: Model, saved: Values, sheet: str, first: int) -> list[Row]:
    rows: dict[int, dict[str, Cell]] = {}
    for cell, text in model.texts.items():
        name, address = cell.split("!")
        if name != sheet:
            continue
        column = address.rstrip("0123456789")
        row = rows.setdefault(int(address[len(column) :]), {})
        row[column] = F(text, saved[cell])
    out: list[Row] = []
    for number in sorted(rows):
        cells = rows[number]
        label = {"A": f"Line {number - first + 1:03d}"} if sheet != "Board" else {}
        out.append((number, dict(sorted({**label, **cells}.items()))))
    return out


def _lookups() -> list[Sheet]:
    return [
        Sheet(
            "Rates",
            [(1, {"A": "Month", "B": "Rate"})]
            + [(i + 2, {"A": i + 1, "B": r}) for i, r in enumerate(RATES)],
        ),
        Sheet(
            "Bands",
            [(1, {"A": "From", "B": "Factor"})]
            + [(i + 2, {"A": a, "B": b}) for i, (a, b) in enumerate(BANDS)],
        ),
    ]


def build_plant_model(path: Path, rows: int = 60_000, lines: int = 110) -> dict:
    """The workbook of three tasks: recalculation, impact and risks.

    ``rows`` copied formulas beside ``4 * lines`` formulas that all differ.
    """
    rng = random.Random(20261216)
    assumptions: dict[str, tuple[str, float]] = {
        "B2": ("Opening volume", 12.537),
        "B3": ("FX rate", 1.12),
        "B4": ("Yield factor", 0.94),
        "B5": ("Former yield factor", 0.91),
        "B6": ("Unit cost", 7.351),
        "B7": ("Loss rate", 3.4),
        "B8": ("Ramp-up", 18.213),
        "B9": ("Service level", 9.617),
        "B10": ("Overhead key", 5.1523),
        "B11": ("Pallets per truck", 33),
        "B12": ("Reference line", 24),
    }
    inputs = {f"Assumptions!{c}": v for c, (_, v) in assumptions.items()}
    last = rows + 1
    quantity = [0.0, 0.0] + [float((r * 7919) % 983 + 17) for r in range(2, last + 1)]
    sums: dict[int, float] = dict.fromkeys(range(1, 13), 0.0)
    for r in range(2, last + 1):
        sums[r % 12 + 1] += quantity[r]
    typed_over, other_factor, other_shape = (
        rows * share // 60_000 for share in (17_342, 41_007, 52_618)
    )
    breaks = {
        typed_over: 913.5,
        other_factor: F(
            f"C{other_factor}*Assumptions!$B$5", quantity[other_factor] * 0.91
        ),
        other_shape: F(f"C{other_shape - 1}*Assumptions!$B$4",
                       quantity[other_shape - 1] * 0.94),
    }  # fmt: skip

    def readings() -> Iterator[Row]:
        yield 1, {"A": "Site", "B": "Day", "C": "Quantity", "D": "Net"}
        for r in range(2, last + 1):
            net = breaks.get(r, F(f"C{r}*Assumptions!$B$4", quantity[r] * 0.94))
            yield r, {"A": r % 12 + 1, "B": r % 365 + 1, "C": quantity[r], "D": net}

    model = Model()
    area = f"Readings!${{0}}$2:${{0}}${last}"
    blocks = {}
    # Blocks share no line. The one in E reads the loss rate by its name, from
    # line 41 on, and the one in G through the hidden sheet, from line 61 on.
    for column, seeds in {
        "C": ["Assumptions!B2", "Assumptions!B6"],
        "E": ["Assumptions!B8"],
        "G": ["Assumptions!B9", "Assumptions!B2"],
        "I": ["Assumptions!B10"],
    }.items():
        blocks[column] = add_block(
            model, rng, column, 40, 5, seeds, sums if column == "C" else None, area
        )
    model.add(
        "Engine!B3",
        "Assumptions!$B$7*2+Assumptions!$B$10",
        lambda v: v["Assumptions!B7"] * 2 + v["Assumptions!B10"],
        {"Assumptions!B7", "Assumptions!B10"},
    )
    for column, cells in blocks.items():
        above = cells[-1]
        joint = f"Model!{column}45"
        extra, source = {
            "C": ("3.5", None),
            "E": ("LossRate", "Assumptions!B7"),
            "G": ("2.25", None),
            "I": ("4.75", None),
        }[column]
        model.add(
            joint,
            f"{above.removeprefix('Model!')}/3+{extra}",
            lambda v, a=above, s=source, k=extra: v[a] / 3 + (v[s] if s else float(k)),
            {above} | ({source} if source else set()),
        )
        seeds = [joint] if column != "G" else [joint, "Engine!B3"]
        blocks[column] = [*cells, joint] + add_block(
            model, rng, column, lines - 41, 46, seeds,
            sums if column == "C" else None, area,
        )  # fmt: skip
    top, end = 5, lines + 4
    line = "Model!{0}{1}".format
    board: list[tuple[str, str, str, Callable[[Values], float], set[str]]] = []

    def kpi(label: str, text: str, value: Callable[[Values], float], *reads: str):
        board.append((f"Board!C{len(board) + 4}", label, text, value, set(reads)))

    c_end, e_end, g_end, i_end = (line(c, end) for c in "CEGI")
    kpi("Net margin", f"ROUND({c_end}*FxRate+{line('C', end - 9)},2)",
        lambda v: round(v[c_end] * v["Assumptions!B3"] + v[line("C", end - 9)], 2),
        c_end, line("C", end - 9), "Assumptions!B3")  # fmt: skip
    kpi("Early throughput", line("E", 38), lambda v: v[line("E", 38)], line("E", 38))
    kpi("Scrap cost", f"{e_end}*Assumptions!B6",
        lambda v: v[e_end] * v["Assumptions!B6"], e_end, "Assumptions!B6")  # fmt: skip
    kpi("Service cost", f"{line('G', 30)}+{i_end}",
        lambda v: v[line("G", 30)] + v[i_end], line("G", 30), i_end)  # fmt: skip
    kpi("Maintenance", f"AVERAGE({line('G', end - 6)}:G{end})",
        lambda v: sum(v[line("G", r)] for r in range(end - 6, end + 1)) / 7,
        *(line("G", r) for r in range(end - 6, end + 1)))  # fmt: skip
    kpi("Overheads", f"MAX({line('I', 40)},{line('I', 90)})",
        lambda v: max(v[line("I", 40)], v[line("I", 90)]),
        line("I", 40), line("I", 90))  # fmt: skip
    # Line 24 + 45 of the block in E, 24 of the block in I.
    kpi("Reference scrap", "OFFSET(Model!$E$5,Assumptions!$B$12+45,0)",
        lambda v: v[line("E", 74)], line("E", 74), "Assumptions!B12")  # fmt: skip
    kpi("Reference overhead", "OFFSET(Model!$I$5,Assumptions!$B$12,0)",
        lambda v: v[line("I", 29)], line("I", 29), "Assumptions!B12")  # fmt: skip
    kpi("Combined index", "C6/C7+C9",
        lambda v: v["Board!C6"] / v["Board!C7"] + v["Board!C9"],
        "Board!C6", "Board!C7", "Board!C9")  # fmt: skip
    kpi("Volume index", f"SUM({line('C', top)}:C{top + 9})/100",
        lambda v: sum(v[line("C", r)] for r in range(top, top + 10)) / 100,
        *(line("C", r) for r in range(top, top + 10)))  # fmt: skip
    for cell, _, text, value, reads in board:
        model.add(cell, text, value, reads)

    fresh = model.calculate(inputs)
    # The margin was last calculated with another opening volume.
    saved = model.calculate({**inputs, "Assumptions!B2": 14.041})
    lost = F("IFERROR(#REF!*Assumptions!B6,0)", 0)
    labels = {int(cell.removeprefix("Board!C")): label for cell, label, *_ in board}
    board_rows = [(1, {"A": "Board"}), (3, {"A": "KPI", "C": "Value"})]
    board_rows += [
        (number, {"A": labels[number], **cells})
        for number, cells in _sheet_rows(model, saved, "Board", 4)
    ]
    write_workbook(
        path,
        [
            Sheet("Board", board_rows),
            Sheet(
                "Assumptions",
                [(1, {"A": "Assumption", "B": "Value"})]
                + [(int(c[1:]), {"A": n, "B": v}) for c, (n, v) in assumptions.items()],
            ),
            Sheet("Readings", readings()),
            Sheet("Model", _sheet_rows(model, saved, "Model", 5)),
            *_lookups(),
            Sheet(
                "Engine",
                [
                    (1, {"A": "Intermediate"}),
                    (3, {"A": "Adjusted loss", "B": F(model.texts["Engine!B3"],
                                                     saved["Engine!B3"])}),
                    (7, {"A": "Legacy rebate", "B": lost}),
                ],
                hidden=True,
            ),
        ],
        {"FxRate": "Assumptions!$B$3", "LossRate": "Assumptions!$B$7"},
    )  # fmt: skip
    impacted = sorted(
        (c for c in model.dependents("Assumptions!B7") if c.startswith("Board!")),
        key=lambda c: int(c.removeprefix("Board!C")),
    )
    return {
        "recalculated": {
            "saved": saved["Board!C4"],
            "recalculated": fresh["Board!C4"],
        },
        "impact": {"dependent": impacted},
        "risks": {
            "pattern_breaks": [f"Readings!D{r}" for r in sorted(breaks)],
            "lost_references": ["Engine!B7"],
            "unread_assumptions": ["Assumptions!B11"],
        },
        "board": {cell: fresh[cell] for cell, *_ in board},
    }


def build_stale_model(path: Path, lines: int = 90) -> dict:
    """Some saved results are older than one input; which ones, is the question."""
    rng = random.Random(77)
    inputs = {
        "Inputs!B2": 14.213, "Inputs!B3": 6.719, "Inputs!B4": 21.5, "Inputs!B5": 40.0,
    }  # fmt: skip
    model = Model()
    blocks = [
        add_block(model, rng, column, lines, 5, [source])
        for column, source in {"C": "Inputs!B2", "E": "Inputs!B3"}.items()
    ]
    # The late input enters the first block ten lines before its end.
    tail: list[str] = []
    for index in range(9):
        cell = f"Model!C{5 + lines + index}"
        above = tail[-1] if tail else blocks[0][-1]
        late = index in (2, 5)
        reads = {above, "Inputs!B5"} if late else {above}
        model.add(
            cell,
            f"{above.removeprefix('Model!')}*0.8+" + ("Inputs!$B$5" if late else "6"),
            lambda v, a=above, late=late: v[a] * 0.8 + (v["Inputs!B5"] if late else 6),
            reads,
        )
        tail.append(cell)
    end = blocks[1][-1]
    model.add("Summary!B2", tail[1], lambda v: v[tail[1]], {tail[1]})
    model.add("Summary!B3", f"{tail[-1]}+{end}", lambda v: v[tail[-1]] + v[end],
              {tail[-1], end})  # fmt: skip
    model.add("Summary!B4", f"{end}*Inputs!B4", lambda v: v[end] * v["Inputs!B4"],
              {end, "Inputs!B4"})  # fmt: skip
    fresh = model.calculate({**inputs, "Inputs!B5": 55.0})
    saved = model.calculate(inputs)
    stale = [cell for cell in model.texts if abs(fresh[cell] - saved[cell]) > 1e-9]
    write_workbook(
        path,
        [
            Sheet("Summary", _sheet_rows(model, saved, "Summary", 2)),
            Sheet("Inputs", [(int(c[8:]), {"A": f"Input {c[8:]}", "B": v})
                             for c, v in {**inputs, "Inputs!B5": 55.0}.items()]),
            Sheet("Model", _sheet_rows(model, saved, "Model", 5)),
            *_lookups(),
        ],
        {},
    )  # fmt: skip
    return {"outdated": stale, "summary_b3": fresh["Summary!B3"]}


def build_versions(old: Path, new: Path, rows: int = 12_000) -> dict:
    """Two versions of a plan: rows inserted and deleted, four cells edited."""
    regions = ["North", "South", "East", "West"]
    added_at, gone_at, units_row, formula_row = (
        rows * share // 12_000 for share in (5_001, 9_200, 7_777, 3_210)
    )
    inserted, gone = range(added_at, added_at + 6), range(gone_at, gone_at + 2)
    items = [
        (f"SKU-{r:05d}", regions[r * 7 % 4], (r * 31) % 97 + 3, (r * 17) % 60 + 4.5)
        for r in range(2, rows + 2)
    ]

    def write(path: Path, plan: list[tuple], discount: float, v2: bool) -> None:
        last = len(plan) + 1
        totals = dict.fromkeys(regions, 0.0)

        def cells() -> Iterator[Row]:
            yield 1, dict(zip("ABCDEF", ["SKU", "Region", "Units", "Price", "Gross",
                                         "Net"], strict=True))  # fmt: skip
            for r, (sku, region, units, price) in enumerate(plan, start=2):
                gross = units * price
                net = F(
                    f"ROUND(E{r}*(1-Inputs!$B$3),2)", round(gross * (1 - discount), 2)
                )
                if v2 and sku == f"SKU-{formula_row:05d}":
                    net = F(f"E{r}*0.9", gross * 0.9)
                yield r, {"A": sku, "B": region, "C": units, "D": price,
                          "E": F(f"C{r}*D{r}", gross), "F": net}  # fmt: skip

        for _, region, units, price in plan:
            totals[region] += units * price
        summary: list[Row] = [(1, {"A": "Region", "B": "Gross"})]
        for n, region in enumerate(regions, start=2):
            extra = "+1500" if v2 and region == "East" else ""
            text = f"SUMIFS(Plan!$E$2:$E${last},Plan!$B$2:$B${last},A{n}){extra}"
            summary.append(
                (
                    n,
                    {
                        "A": region,
                        "B": F(text, totals[region] + (1500 if extra else 0)),
                    },
                )
            )
        write_workbook(
            path,
            [
                Sheet("Summary", summary),
                Sheet("Inputs", [(2, {"A": "Tax", "B": 0.2}),
                                 (3, {"A": "Discount", "B": discount})]),
                Sheet("Plan", cells()),
            ],
            {},
        )  # fmt: skip

    write(old, items, 0.07, v2=False)
    edited = list(items)
    sku, region, units, price = edited[units_row - 2]
    edited[units_row - 2] = (sku, region, units + 55, price)
    del edited[gone.start - 2 : gone.stop - 2]
    edited[inserted.start - 2 : inserted.start - 2] = [
        (f"NEW-{n:03d}", regions[n % 4], 11 + n * 5, 8.5 + n) for n in range(1, 7)
    ]
    write(new, edited, 0.085, v2=True)
    return {
        "inserted_rows": f"{inserted.start}:{inserted.stop - 1}",
        "deleted_rows": f"{gone.start}:{gone.stop - 1}",
        "changed_inputs": {
            "Inputs!B3": [0.07, 0.085],
            f"Plan!C{units_row + len(inserted)}": [units, units + 55],
        },
        "changed_formulas": [f"Plan!F{formula_row}", "Summary!B4"],
    }
