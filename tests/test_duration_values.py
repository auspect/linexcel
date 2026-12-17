"""Elapsed Excel durations must not acquire calendar dates in reports."""

import datetime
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


def duration_workbook(
    number_format, serial, epoch_1904, cached_serial=None, formula="=A1"
):
    if cached_serial is None:
        cached_serial = serial
    workbook = Workbook()
    if epoch_1904:
        workbook.epoch = datetime.datetime(1904, 1, 1)
    sheet = workbook.active
    sheet.title = "Durations"
    sheet["A1"] = serial
    sheet["B1"] = formula
    sheet["C1"] = "=A1+1"
    for address in ("A1", "B1", "C1"):
        sheet[address].number_format = number_format
    # A genuine date in the same workbook must retain its date metadata.
    sheet["D1"] = "=DATE(2026,2,1)"
    sheet["D1"].number_format = "yyyy-mm-dd"
    original, output = io.BytesIO(), io.BytesIO()
    workbook.save(original)
    with zipfile.ZipFile(original) as source, zipfile.ZipFile(output, "w") as dest:
        for part in source.infolist():
            payload = source.read(part.filename)
            if part.filename == "xl/worksheets/sheet1.xml":
                payload, count = re.subn(
                    rb"(<f>.*?</f>)<v(?:\s*/>|></v>)",
                    lambda match: match[1] + f"<v>{cached_serial}</v>".encode(),
                    payload,
                    count=1,
                )
                assert count == 1
            dest.writestr(part, payload)
    return output.getvalue()


@pytest.mark.parametrize("serial", [-60.5, -1.5, -0.5, 0, 0.5, 1.5, 60.5, 1_000_000])
@pytest.mark.parametrize(
    ("offset_seconds", "expected"),
    [
        (0, "same"),
        (0.0004, "same"),
        (-0.0004, "same"),
        (0.002, "differ"),
        (1, "differ"),
        (86400, "differ"),
    ],
)
def test_duration_comparison_uses_elapsed_seconds(serial, offset_seconds, expected):
    stored = datetime.timedelta(days=serial)
    assert readings_agree(serial + offset_seconds / 86400, stored, None) == expected


@pytest.mark.parametrize("serial", [-100_000_000.123, 100_000_000.123])
@pytest.mark.parametrize("offset_ms", [-2, 0, 2])
def test_large_duration_comparison_preserves_cache_rounding(serial, offset_ms):
    from openpyxl.utils.datetime import from_excel

    stored = from_excel(serial, timedelta=True)
    stored += datetime.timedelta(milliseconds=offset_ms)
    assert readings_agree(serial, stored, None) == (
        "same" if offset_ms == 0 else "differ"
    )


@pytest.mark.parametrize(
    "raw",
    [
        True,
        False,
        None,
        float("nan"),
        float("inf"),
        float("-inf"),
        "1 day, 12:00:00",
        "36:00:00",
        "1.5",
    ],
)
def test_duration_comparison_does_not_coerce_non_numeric_results(raw):
    assert readings_agree(raw, datetime.timedelta(days=1.5), None) == "differ"


@pytest.mark.parametrize("text", ["1 day, 12:00:00", "36:00:00", "1.5"])
def test_duration_shaped_cache_text_is_not_a_duration(text):
    assert readings_agree(1.5, text, None) == "differ"


@pytest.mark.parametrize(
    ("formula", "source", "expected"),
    [
        ('="1 day, 12:00:00"', "engine", "differ"),
        ("=TRUE()", "engine", "differ"),
        ("=NOW()", "volatile", "same"),
        ("=B1", "file", "same"),
    ],
)
def test_duration_comparison_preserves_result_type_and_cache_only_provenance(
    formula, source, expected
):
    data = duration_workbook("[h]:mm:ss", 1.5, False, formula=formula)
    graph = analyze_workbook(data, execution=ExecutionPolicy(isolated=False))["graph"]
    node = next(node for node in graph["nodes"] if node["id"] == "c:Durations!B1")
    assert node["valueSource"] == source
    assert node["cachedAgreement"] == expected
    assert node["cachedValue"] == "1 day, 12:00:00"
    assert any(
        "Durations!B1:" in w and "differs from file" in w
        for w in graph["meta"]["warnings"]
    ) == (expected == "differ")


@pytest.mark.parametrize("days", [-999_999_998, -1, 0, 1, 999_999_998])
@pytest.mark.parametrize("offset", [-1000, -501, -500, -250, 0, 250, 500, 501, 1000])
def test_typed_durations_tolerate_only_cache_rounding(days, offset):
    stored = datetime.timedelta(days=days)
    raw = stored + datetime.timedelta(microseconds=offset)
    expected = "same" if abs(offset) <= 500 else "differ"
    assert readings_agree(raw, stored, None) == expected
    assert readings_agree(stored, raw, None) == expected


def test_opposite_duration_limits_differ_without_overflow():
    assert (
        readings_agree(datetime.timedelta.min, datetime.timedelta.max, None) == "differ"
    )
    assert (
        readings_agree(datetime.timedelta.max, datetime.timedelta.min, None) == "differ"
    )
