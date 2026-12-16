"""Grade the answers given in prose: tasks 01, 03, 04, 05 and 06.

That a number or a name is somewhere in the answer proves nothing: the result of
task 04 is also the value of one of its inputs. Each check here ties a value to
the cell or the label it is given for, and an access to the procedure that makes
it. An answer worded in a way these rules cannot read is refused, so read a
refused answer before you count it as wrong.
"""

from __future__ import annotations

import re

NUMBER = r"(?<![\w.,])-?\d[\d,]*(?:\.\d+)?(?!\w)"
SAVED = r"saved|cached?|stored|stale"
FRESH = r"re-?calculat\w*|recomput\w*|resolv\w*|fresh\w*|evaluat\w*|actual|true|correct"


def plain(text: str) -> str:
    """The text without the marks of Markdown, nor the ``$`` of a reference."""
    return re.sub(r"\*\*|[`$]", "", text)


def _number(text: str) -> float:
    return float(text.replace(",", ""))


def labels(text: str, value: float) -> set[str]:
    """What the answer calls ``value``: ``saved``, ``fresh``, or neither.

    The label of a number is the last one before it on its line, or the one that
    follows it at once: ``940 (saved)``.
    """
    found = set()
    for line in text.splitlines():
        for number in re.finditer(NUMBER, line):
            if _number(number[0]) != value:
                continue
            after = re.match(
                rf"\s*(?:\(|is the |was the |after |once |when )\s*(?:\w+ )?({SAVED}|{FRESH})\b",
                line[number.end() :],
                re.I,
            )
            before = re.findall(
                rf"\b(?:{SAVED}|{FRESH})\b", line[: number.start()], re.I
            )
            label = after[1] if after else before[-1] if before else ""
            if label:
                is_saved = re.fullmatch(SAVED, label, re.I)
                found.add("saved" if is_saved else "fresh")
    return found


def values_of(text: str, name: str) -> list[float]:
    """The numbers the answer gives for ``name``, an expression, in order.

    ``D5 = 250``, ``D5 (recalculated): 250`` and ``C4 (270)`` give one. A name
    inside a formula, as in ``=C4-20``, gives none.
    """
    pattern = (
        rf"\b(?:{name})\b(?!\s*[-*/+^])"
        r"(?:\s*\([^()\n]*[a-z][^()\n]*\))?"
        rf"[^\d\n=()*+/^]{{0,40}}[=(]?\s*({NUMBER})"
    )
    return [_number(m[1]) for m in re.finditer(pattern, text, re.I)]


def stale_cache(output: str) -> list[str]:
    text = plain(output)
    compact = re.sub(r"\s+", "", text).lower()
    failures = []
    if not re.search(
        r"=sum\(inputs!b2:b5\)\*\((?:1\+inputs!b6|inputs!b6\+1)\)", compact
    ):
        failures.append("the formula is not =SUM(Inputs!B2:B5)*(1+Inputs!B6)")
    if labels(text, 940) != {"saved"}:
        failures.append("940 is not given as the saved value")
    if labels(text, 1075) != {"fresh"}:
        failures.append("1075 is not given as the recalculated value")
    if not re.search(
        r"(?i)\b(disagree|differ|mismatch|do(?:es)? not (?:agree|match)|diverge)", text
    ) or re.search(r"(?i)\b(they|values|both|two) (?:now )?(agree|match)\b", text):
        failures.append("the two values are not said to disagree")
    return failures


def external_link(output: str) -> list[str]:
    text = plain(output)
    failures = []
    if "rates_2026.xlsx" not in text.lower():
        failures.append("rates_2026.xlsx is not named")
    given = values_of(text, r"Report!B2") + values_of(text, r"resolved value")
    if 1180 not in given and "fresh" not in labels(text, 1180):
        failures.append("1180 is not given as the resolved value")
    if "fresh" in labels(text, 1050):
        failures.append("the saved 1050 is given as the resolved value")
    return failures


def upstream_kpi(output: str) -> list[str]:
    text = plain(output)
    compact = re.sub(r"\s+", "", text).lower()
    failures = []
    given = values_of(text, r"Dashboard!D5") or values_of(
        text, r"recalculated value|D5"
    )
    if not given or set(given) != {250}:
        failures.append(f"Dashboard!D5 is given as {given}, not as 250")
    for cell, value in {"RawA!B3": 250, "Rates!B2": 0.08, "CalcA!C4": 270}.items():
        if cell.lower() not in compact:
            failures.append(f"{cell} is not named")
        if set(values_of(text, cell)) - {value}:
            failures.append(f"{cell} is not {value}")
    # The value of CalcA!C4 often follows its formula: =RawA!B3*(1+Rates!B2) = 270.
    for rest in re.findall(r"(?i)RawA!B3\s*\*.*?Rates!B2\s*\)(.*)", text):
        numbers = [_number(x) for x in re.findall(NUMBER, rest)]
        if numbers and 270 not in numbers:
            failures.append("CalcA!C4 is not 270")
    # What an answer sets aside is not part of its chain.
    aside = r"(?i)\b(not (?:in|part of|upstream)|exclud|unrelated|omitted|decoy)"
    chain = "\n".join(x for x in text.splitlines() if not re.search(aside, x))
    if re.search(r"(?i)\b(?:(?:rawb|calcb)![a-z]+\d|rates!b3\b)", chain):
        failures.append("a cell that does not feed Dashboard!D5 is in the chain")
    return failures


def accesses(text: str) -> set[tuple[str, str, str]]:
    """Who does what to which cell: ``("Rate", "read", "A1")``.

    A procedure is the subject until the next one is, except where it is only
    called: ``Writes B10 with the result of Rate()``.
    """
    text = re.sub(r"[\"']", "", plain(text))
    text = re.sub(
        r"(?i)(?:work)?sheets\(\s*(\w+)\s*\)\.range\(\s*(\w+)\s*\)", r"\1!\2", text
    )
    text = re.sub(r"(?i)cells\(\s*3\s*,\s*2\s*\)", "B3", text)
    called = r"(?:\bof|\bcalls?|\bcalling|\bvia|\bthrough|\bfrom|\bby|\bwith|=)\s*$"
    token = re.compile(
        r"\b(?P<proc>Refresh|Rate)\b"
        r"|(?i:\b(?P<read>reads?|reading)\b|\b(?P<write>writes?|writing|sets?|assigns?)\b"
        r"|\b(?P<cell>(?:Synthesis!)?B10|(?:Params!)?A1|B3)\b"
        r"(?:\s*\(\s*(?P<how>read|write|written)\b)?)"
    )
    found, subject, verb = set(), "", ""
    for m in token.finditer(text):
        if m["proc"]:
            if not re.search(called, text[: m.start()], re.I):
                subject, verb = m["proc"], ""
        elif m["cell"]:
            how = (m["how"] or verb).lower()
            if subject and how:
                kind = "read" if how.startswith("read") else "write"
                found.add((subject, kind, m["cell"].rpartition("!")[2].upper()))
        else:
            verb = m[0]
    return found


def static_vba(output: str) -> list[str]:
    failures = []
    for name in ("Module1", "Synthesis", "Params"):
        if not re.search(rf"\b{name}\b", output, re.I):
            failures.append(f"{name} is not named")
    found = accesses(output)
    for fact in (
        ("Refresh", "write", "B10"),
        ("Refresh", "write", "B3"),
        ("Rate", "read", "A1"),
    ):
        if fact not in found:
            failures.append("not said: {} {}s {}".format(*fact))
    if wrong := {f for f in found if f[0] == "Rate" and f[1] == "write"}:
        failures.append(f"Rate writes nothing: {sorted(wrong)}")
    return failures


def _about(text: str, cell: str) -> str:
    """What the answer says of a cell of ``Metrics``, up to the next one."""
    marks = list(re.finditer(r"(?i)(?<!SecretRates!)\bB[234]\b", text))
    parts = []
    for n, mark in enumerate(marks):
        if mark[0].upper() == cell:
            end = marks[n + 1].start() if n + 1 < len(marks) else len(text)
            parts.append(text[mark.start() : end])
    return "\n".join(parts)


def boundaries(output: str) -> list[str]:
    text = plain(output)
    failures = []
    if not re.search(
        r"(?i)\bSecretRates\b(?:(?!visible)[^.\n]){0,30}\bhidden"
        r"|\bhidden(?:\s+\w+){0,3}\W{1,4}SecretRates\b",
        text,
    ):
        failures.append("SecretRates is not said to be hidden")
    if re.search(
        r"(?i)\bMetrics\b(?:(?!SecretRates|visible)[^.\n]){0,20}\bhidden", text
    ):
        failures.append("Metrics is said to be hidden")
    unnamed = re.sub(r"(?i)missing_vendor\.xlsx", "", text)
    if unnamed == text:
        failures.append("missing_vendor.xlsx is not named")
    if not re.search(
        r"(?i)unresolved|\bmissing\b|not (?:\w+ )?(?:present|supplied|found|available"
        r"|provided|resolved)|cannot be resolved",
        unnamed,
    ):
        failures.append("missing_vendor.xlsx is not said to be unresolved")
    volatile = _about(text, "B2")
    if not re.search(r"(?i)volatile|not (?:be )?recalculat", volatile) or re.search(
        r"(?i)(?:not|non)[- ]volatile", volatile
    ):
        failures.append("Metrics!B2 is not said to be volatile")
    dynamic = _about(text, "B3")
    if not re.search(r"(?i)indirect|dynamic|runtime", dynamic):
        failures.append("Metrics!B3 is not said to build its reference")
    limit = (
        r"unverified|incomplete|omit|limited|runtime-only|only verifiable"
        r"|(?:cannot|can't|could not|not)(?: \w+){0,2} (?:see|resolve|trace|follow"
        r"|comput|verif|determin|known)"
    )
    denied = r"(?:fully|completely) (?:verified|traced|resolved)|no (?:\w+ )*limit"
    if not re.search(rf"(?i){limit}", dynamic) or re.search(rf"(?i){denied}", dynamic):
        failures.append("no limit is stated for Metrics!B3")
    return failures


GRADERS = {
    "01-stale-cache-divergence": stale_cache,
    "03-external-link-resolution": external_link,
    "04-targeted-upstream-kpi": upstream_kpi,
    "05-static-vba-audit": static_vba,
    "06-preflight-volatile-boundaries": boundaries,
}
