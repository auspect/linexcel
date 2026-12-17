"""Temporal caches retain their calendar meaning across both source readers."""

import datetime as dt
import io
import re
import zipfile
from functools import partial

import pytest
from openpyxl import Workbook

from linexcel import ExecutionPolicy
from linexcel.analyzer import analyze_workbook
from linexcel.values import readings_agree

# The graph is what is tested here, not the process that builds it.
here = ExecutionPolicy(isolated=False)
analyze_workbook = partial(analyze_workbook, execution=here)


@pytest.mark.parametrize(
    ("cached", "epoch_1904", "expected"),
    [
        (dt.datetime(1900, 3, 1), False, "same"),
        (dt.date(1900, 3, 1), False, "same"),
        (dt.datetime(1900, 3, 1, tzinfo=dt.UTC), False, "differ"),
        (dt.datetime(1900, 2, 28), False, "differ"),
        (dt.datetime(1900, 3, 2), False, "differ"),
        ("1900-03-01", False, "differ"),
        (dt.datetime(1900, 3, 1), None, "differ"),
        (dt.datetime(1900, 3, 1), True, "differ"),
    ],
)
def test_phantom_end_comparison_requires_typed_cache_and_calendar(
    cached, epoch_1904, expected
):
    assert (
        readings_agree(61 - 0.25 / 86_400_000, cached, None, epoch_1904=epoch_1904)
        == expected
    )


@pytest.mark.parametrize("number_format", ["General", "[h]:mm:ss.000"])
@pytest.mark.parametrize("epoch_1904", [False, True])
def test_phantom_end_does_not_give_numbers_or_durations_a_date(
    number_format, epoch_1904
):
    data = workbook_bytes(epoch_1904, 61 - 0.25 / 86_400_000, number_format)
    graph = analyze_workbook(data, execution=ExecutionPolicy(isolated=False))["graph"]
    node = next(n for n in graph["nodes"] if n.get("addr") == "B1")
    assert "valueDate" not in node


_MS = 1 / 86_400_000


@pytest.mark.parametrize(
    ("epoch_1904", "serial", "cached", "expected"),
    [
        # The last half millisecond of day zero rounds to the first midnight:
        # the viewer adds that rounded day to the date given here.
        (False, 1 - 0.25 * _MS, None, "1899-12-31"),
        (False, 1 - 0.25 * _MS, 1 - _MS, "1899-12-31"),
        (False, 1 - 0.51 * _MS, None, "23:59:59.999000"),
        (True, 1 - 0.51 * _MS, 1 - _MS, "23:59:59.999000"),
        # Excel counts a 29 February 1900 that no calendar has.
        (False, 61 - 0.25 * _MS, 61, "1900-02-28"),
        (False, 61 - 0.51 * _MS, 61, None),
        (True, 61 - 0.25 * _MS, 61, "1904-03-01"),
        # A time of day was saved: so is the result, unless it holds a day.
        (False, 0.5, 0.25, "12:00:00"),
        (True, 0.5, 0.25, "12:00:00"),
        (False, 1.5, 0.25, "1900-01-01"),
        (False, 0.5, 1.5, "12:00:00"),
    ],
)
def test_dates_at_the_edges_of_the_calendar(epoch_1904, serial, cached, expected):
    data = workbook_bytes(
        epoch_1904, serial, "yyyy-mm-dd hh:mm:ss.000", cache_serial=cached
    )
    graph = analyze_workbook(data)["graph"]
    node = next(n for n in graph["nodes"] if n.get("addr") == "B1")
    assert node.get("valueDate") == expected


@pytest.mark.parametrize(
    ("raw", "cached", "expected"),
    [
        (60.5 + 0.25 / 86_400_000, 60.5, "same"),
        (60.5 + 4 / 86_400_000, 60.5, "differ"),
        (True, True, "same"),
        (True, 1, "differ"),
        (1, True, "differ"),
        ("60.5", 60.5, "differ"),
        (60.5, "60.5", "differ"),
        (float("inf"), 60.5, "differ"),
        (float("nan"), 60.5, "differ"),
    ],
)
def test_numeric_date_comparison_preserves_types(raw, cached, expected):
    assert readings_agree(raw, cached, None, date_formatted=True) == expected


def workbook_bytes(epoch_1904, serial, number_format, *, cache_serial=None):
    workbook = Workbook()
    if epoch_1904:
        workbook.epoch = dt.datetime(1904, 1, 1)
    sheet = workbook.active
    sheet.title = "Dates"
    sheet["A1"] = serial
    sheet["B1"] = "=A1"
    sheet["C1"] = serial
    sheet["C1"].number_format = "[h]:mm:ss"
    sheet["D1"] = serial
    sheet["E1"] = 0.75
    sheet["E1"].number_format = "hh:mm:ss"
    sheet["F1"] = "18:00:00"
    sheet["G1"] = "=A1+1"
    for address in ("A1", "B1"):
        sheet[address].number_format = number_format
    source, output = io.BytesIO(), io.BytesIO()
    workbook.save(source)
    with zipfile.ZipFile(source) as original, zipfile.ZipFile(output, "w") as result:
        for entry in original.infolist():
            content = original.read(entry)
            if entry.filename == "xl/worksheets/sheet1.xml":
                stored = serial if cache_serial is None else cache_serial
                content, count = re.subn(
                    rb"<f>A1</f><v(?:\s*/>|></v>)",
                    f"<f>A1</f><v>{stored}</v>".encode(),
                    content,
                )
                assert count == 1
            result.writestr(entry, content)
    return output.getvalue()


@pytest.mark.parametrize("number_format", ["General", "[h]:mm:ss.000"])
@pytest.mark.parametrize("epoch_1904", [False, True])
def test_first_midnight_does_not_give_numbers_or_durations_a_date(
    number_format, epoch_1904
):
    serial = 1 - 0.25 / 86_400_000
    data = workbook_bytes(epoch_1904, serial, number_format)
    graph = analyze_workbook(data, execution=ExecutionPolicy(isolated=False))["graph"]
    node = next(n for n in graph["nodes"] if n.get("addr") == "B1")
    assert "valueDate" not in node


@pytest.mark.parametrize("epoch_1904", [False, True])
@pytest.mark.parametrize("serial", [0, 0.5])
@pytest.mark.parametrize("number_format", ["General", "[h]:mm:ss"])
def test_fractional_results_do_not_invent_time_format(
    epoch_1904, serial, number_format
):
    data = workbook_bytes(epoch_1904, serial, number_format, cache_serial=1.5)
    graph = analyze_workbook(data, execution=ExecutionPolicy(isolated=False))["graph"]
    node = next(n for n in graph["nodes"] if n.get("addr") == "B1")
    assert "valueDate" not in node
    assert node["cachedAgreement"] == "differ"
