"""The results of a workbook, as ``analyze`` and ``calc`` find them, cell by cell."""

import tempfile
from pathlib import Path

from linexcel.lazy_batch import Results
from linexcel.lazy_store import WorkbookIndex, build_index
from linexcel.refs import Rect


class Calculated:
    """Read results by position, whatever the order they are asked for in.

    ``get_value`` gives the engine's own value, so an error stays an error and
    not its text. A cell that is refused has none, and ``why`` says the reason.
    """

    def __init__(self, data, refs_dir=None):
        with tempfile.TemporaryDirectory(
            prefix="linexcel-test-", ignore_cleanup_errors=True
        ) as folder:
            path, index = Path(folder) / "book.xlsx", Path(folder) / "index.sqlite"
            path.write_bytes(data)
            build_index(path, index, refs_dir)
            with WorkbookIndex(index) as store:
                self.sheet_names = store.meta["sheets"]
                self.nodes = {
                    node["id"]: node
                    for node in store.values()
                    if node["kind"] in {"cell", "input", "array_result"}
                }
                results = Results(store, lambda: False)
                results.settle(n for n, v in self.nodes.items() if v["kind"] != "input")
                self.readings, self.refused = results.readings, results.refused

    def get_value(self, sheet, row, column):
        name = Rect(sheet, row, column, row, column).to_a1()
        if name in self.readings:
            return self.readings[name].raw
        node = self.nodes.get(name, {"kind": "input"})
        if node["kind"] == "input":
            return node.get("cached_comparison_value", node.get("value"))
        return None

    evaluate_cell = get_value

    def evaluate_all(self):
        """As an engine has it: every result is already there."""

    def get_formula(self, sheet, row, column):
        node = self.nodes.get(Rect(sheet, row, column, row, column).to_a1(), {})
        return node.get("formula")

    def why(self, sheet, row, column):
        return self.refused.get(Rect(sheet, row, column, row, column).to_a1())
