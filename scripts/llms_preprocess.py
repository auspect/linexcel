"""mkdocs-llmstxt preprocess hook: strip mkdocstrings collapsible source-code folds.

``mkdocs.yml`` keeps ``show_source: true`` for human readers, which embeds full
Python module implementations inside ``<details class="quote">`` blocks. Removing
those folds in generated LLM Markdown preserves every signature, docstring, and
example while avoiding sending module bodies into LLM context windows.
"""

from __future__ import annotations

from typing import Any


def preprocess(soup: Any, output: str) -> None:
    """Remove mkdocstrings collapsible ``Source code in ...`` details blocks."""
    del output
    for details in list(soup.find_all("details")):
        summary = details.find("summary")
        if summary and "Source code in" in summary.get_text():
            details.decompose()
