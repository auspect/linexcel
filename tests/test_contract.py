"""The envelope every agent-facing command returns, whatever the transport."""

import json
from dataclasses import replace

import pytest

from linexcel.contract import (
    ARGUMENTS,
    MAX_BYTES,
    Advice,
    Code,
    Coverage,
    Cursors,
    Draft,
    Exit,
    QueryError,
    Reply,
    Request,
    encode,
)

ROWS = [((n,), {"id": f"S!A{n}", "text": "é€😀"[n % 3] * (n % 40)}) for n in range(90)]


def page(request, rows=ROWS, revision="r1", warnings=()):
    """One page of ``rows`` for a request, as an operation builds it."""
    cursors = Cursors(request, ("q", request.fields), revision)
    after = cursors.position()
    draft = Draft(cursors, "sha256:0", Coverage(True, "rows"), warnings)
    return draft.page(iter([r for r in rows if after is None or r[0] > after]))


@pytest.mark.parametrize("max_bytes", [600, 1_000, 16_384])
@pytest.mark.parametrize("limit", [1, 7, 200])
def test_pages_respect_both_limits_and_drain_without_gap_or_duplicate(limit, max_bytes):
    request = Request("cell", "b.xlsx", limit=limit, max_bytes=max_bytes)
    seen = []
    while True:
        reply = page(request)
        assert len(encode(reply.to_dict())) <= max_bytes
        assert 1 <= len(reply.items) <= limit
        seen += reply.items
        assert reply.page.more == (reply.page.cursor is not None)
        if not reply.page.more:
            break
        request = replace(request, cursor=reply.page.cursor)
    assert seen == [item for _, item in ROWS]


def test_an_item_over_the_byte_limit_names_the_exact_size_that_works():
    rows = [((1,), {"id": "S!A1", "text": "é" * 900}), ((2,), {"id": "S!A2"})]
    request = Request("cell", "b.xlsx", max_bytes=600)
    with pytest.raises(QueryError) as caught:
        page(request, rows)
    error = caught.value.to_dict()["error"]
    assert error["code"] == "limit" and caught.value.exit == Exit.INCOMPLETE
    assert (error["limit"], error["value"], error["unit"]) == ("--bytes", 600, "bytes")
    required = error["required"]
    assert error["retry"][-2:] == ["--bytes", str(required)]
    assert page(replace(request, max_bytes=required), rows).items[0] == rows[0][1]
    with pytest.raises(QueryError):
        page(replace(request, max_bytes=required - 1), rows)


def test_an_item_over_the_hard_cap_offers_no_command_that_would_fail():
    rows = [((1,), {"text": "x" * MAX_BYTES})]
    with pytest.raises(QueryError) as caught:
        page(Request("cell", "b.xlsx", max_bytes=MAX_BYTES), rows)
    error = caught.value.to_dict()["error"]
    assert error["retry"] is None and "--fields" in error["message"]


def test_an_envelope_without_items_respects_the_byte_limit_too():
    with pytest.raises(QueryError) as caught:
        page(Request("cell", "b.xlsx", max_bytes=200), [], warnings=("w" * 300,))
    required = caught.value.required
    request = Request("cell", "b.xlsx", max_bytes=required)
    reply = page(request, [], warnings=("w" * 300,))
    assert len(encode(reply.to_dict())) == required


def test_a_cursor_survives_another_page_size_and_nothing_else():
    request = Request("cell", "b.xlsx", limit=3)
    following = replace(request, cursor=page(request).page.cursor)
    assert page(replace(following, limit=1)).items == (ROWS[3][1],)

    for changed, revision, code in (
        (replace(following, fields=("id",)), "r1", Code.INVALID_CURSOR),
        (replace(following, op="sheets"), "r1", Code.INVALID_CURSOR),
        (replace(following, cursor=following.cursor[:-3]), "r1", Code.INVALID_CURSOR),
        (replace(following, cursor="c1.é"), "r1", Code.INVALID_CURSOR),
        (replace(following, cursor=""), "r1", Code.INVALID_CURSOR),
        (following, "r2", Code.STALE_CURSOR),
    ):
        with pytest.raises(QueryError) as caught:
            page(changed, revision=revision)
        assert caught.value.code == code and caught.value.exit == Exit.USAGE
        retry = caught.value.to_dict()["error"]["retry"]
        assert retry == list(replace(changed, cursor=None).argv())


def test_text_that_utf8_cannot_write_stays_valid_json():
    item = {"id": "S!A1", "value": 'half \ud83d, quote ", newline \n'}
    line = encode(item)
    assert line.count(b"\n") == 1
    assert json.loads(line.decode("utf-8")) == item


def test_a_transport_spells_options_its_way_and_quotes_names_as_they_are():
    sheet = "'--depth {0}'!A1"
    reason = Advice("Beyond --depth {}, past {} (see --refs-dir).", 2, sheet)
    coverage = Coverage(False, "precedents", (reason, "Read --depth."))
    reply = Reply("trace", None, (), coverage, warnings=(Advice("--seconds was 5."),))
    plain, spelled = reply.to_dict(), reply.to_dict(ARGUMENTS.__getitem__)
    assert plain["coverage"]["reasons"] == [
        f"Beyond --depth 2, past {sheet} (see --refs-dir).",
        "Read --depth.",
    ]
    assert plain["warnings"] == ["--seconds was 5."]
    assert spelled["coverage"]["reasons"] == [
        f"Beyond depth 2, past {sheet} (see refs_dir).",
        "Read --depth.",
    ]
    assert spelled["warnings"] == ["seconds was 5."]
