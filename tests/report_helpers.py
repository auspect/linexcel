"""Read the report of ``linexcel analyze`` as its reader does, without a browser."""

import html
import json
import re

BLOCKS = r"</?(?:p|li|ul|ol|tr|td|th|h\d|pre|div|section|details|summary|table|br)\b"


def text_of(markup):
    """The words of some markup, one line for each block; hidden parts included."""
    markup = re.sub(r"<(script|style|template)\b.*?</\1>", "", markup, flags=re.S)
    # The name of a column, which only a narrow page repeats on each line.
    markup = re.sub(r'<span class="name">[^<]*</span>', "", markup)
    lines = re.sub(BLOCKS + "[^>]*>", "\n", markup)
    said = html.unescape(re.sub(r"<[^>]+>", "", lines))
    return "\n".join(
        " ".join(line.split()) for line in said.split("\n") if line.strip()
    )


def lineage(document):
    """What the script of the lineage reads, its nodes by their id."""
    found = re.search(
        r'<script type="application/json" id="lineage-data">(.*?)</script>',
        document,
        re.S,
    )
    data = json.loads(found[1])
    held = document[: found.start()].partition('<div id="records" hidden>')[2]
    records = re.findall("<template>(.*?)</template>", held, re.S)
    for node, markup in zip(data["nodes"], records, strict=True):
        node["record"] = markup
    data["nodes"] = {node["id"]: node for node in data["nodes"]}
    return data


def record(document, node_id):
    """The words of the record of one node."""
    return text_of(lineage(document)["nodes"][node_id]["record"])


def part(document, anchor):
    """The words of one part of the page, or nothing when it has no such part."""
    found = re.search(rf'<section id="{anchor}">(.*?)</section>', document, re.S)
    return text_of(found[1]) if found else ""
