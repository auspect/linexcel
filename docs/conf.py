from __future__ import annotations

import importlib.util
import sys
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parent.parent
SRC_DIR = ROOT / "src"
SCRIPTS_DIR = ROOT / "scripts"

for _path in (SRC_DIR, SCRIPTS_DIR):
    _path_str = str(_path)
    if _path_str not in sys.path:
        sys.path.insert(0, _path_str)

project = "linexcel"
html_title = "linexcel"
html_baseurl = "https://auspect.github.io/linexcel/"

extensions = [
    "sphinx.ext.autodoc",
    "sphinx.ext.napoleon",
    "sphinx.ext.viewcode",
    "myst_parser",
    "sphinx_design",
]

autodoc_default_options = {
    "members": True,
    "undoc-members": False,
    "show-inheritance": True,
    "member-order": "bysource",
}
autodoc_typehints = "signature"
napoleon_google_docstring = True
napoleon_numpy_docstring = True

myst_enable_extensions = ["colon_fence", "deflist", "tasklist"]
myst_heading_anchors = 5

html_theme = "furo" if importlib.util.find_spec("furo") is not None else "alabaster"
html_static_path = ["_static"]
html_css_files = ["design-tokens.css"]
html_copy_source = False
html_show_sourcelink = False
html_use_index = False
html_extra_path = ["_extra"]
exclude_patterns = ["_extra", "_static"]

if html_theme == "furo":
    html_theme_options = {
        "source_repository": "https://github.com/auspect/linexcel/",
        "source_branch": "main",
        "source_directory": "docs/",
        "light_css_variables": {
            "font-stack": "var(--font-ui)",
            "font-stack--monospace": "var(--font-mono)",
            "color-brand-primary": "var(--accent)",
            "color-brand-content": "var(--accent)",
            "color-foreground-primary": "var(--ink)",
            "color-foreground-secondary": "var(--ink-2)",
            "color-foreground-muted": "var(--muted)",
            "color-foreground-border": "var(--line-strong)",
            "color-background-primary": "var(--surface)",
            "color-background-secondary": "var(--canvas)",
            "color-background-hover": "var(--surface-2)",
            "color-background-border": "var(--line)",
            "color-background-item": "var(--surface-2)",
            "color-sidebar-background": "var(--canvas)",
            "color-sidebar-background-border": "var(--line)",
            "color-sidebar-link-text": "var(--ink-2)",
            "color-sidebar-link-text--top-level": "var(--ink)",
            "color-sidebar-item-background--current": "var(--accent-tint)",
            "color-sidebar-item-background--hover": "var(--surface-2)",
            "color-sidebar-search-background": "var(--surface)",
            "color-sidebar-search-border": "var(--line-contrast)",
            "color-admonition-title--note": "var(--accent)",
            "color-admonition-title-background--note": "var(--accent-tint)",
            "color-admonition-title--tip": "var(--ok)",
            "color-admonition-title-background--tip": "var(--ok-tint)",
            "color-admonition-title--warning": "var(--warn)",
            "color-admonition-title-background--warning": "var(--warn-tint)",
            "color-admonition-title--danger": "var(--danger)",
            "color-admonition-title-background--danger": "var(--danger-tint)",
            "color-inline-code-background": "var(--surface-2)",
            "color-api-name": "var(--ink)",
            "color-api-pre-name": "var(--muted)",
            "color-api-overall": "var(--ink-2)",
            "color-api-background": "var(--surface-2)",
            "color-highlight-on-target": "var(--accent-tint)",
            "color-highlighted-background": "var(--accent-tint)",
        },
        "dark_css_variables": {
            "color-brand-primary": "var(--dk-accent)",
            "color-brand-content": "var(--dk-accent)",
            "color-foreground-primary": "var(--dk-ink)",
            "color-foreground-secondary": "var(--dk-ink-2)",
            "color-foreground-muted": "var(--dk-muted)",
            "color-foreground-border": "var(--dk-line-strong)",
            "color-background-primary": "var(--dk-surface)",
            "color-background-secondary": "var(--dk-canvas)",
            "color-background-hover": "var(--dk-surface-2)",
            "color-background-border": "var(--dk-line)",
            "color-background-item": "var(--dk-surface-2)",
            "color-sidebar-background": "var(--dk-canvas)",
            "color-sidebar-background-border": "var(--dk-line)",
            "color-sidebar-link-text": "var(--dk-ink-2)",
            "color-sidebar-link-text--top-level": "var(--dk-ink)",
            "color-sidebar-item-background--current": "var(--dk-accent-tint)",
            "color-sidebar-item-background--hover": "var(--dk-surface-2)",
            "color-sidebar-search-background": "var(--dk-surface)",
            "color-sidebar-search-border": "var(--dk-line-strong)",
            "color-admonition-title--note": "var(--dk-accent)",
            "color-admonition-title-background--note": "var(--dk-accent-tint)",
            "color-admonition-title--tip": "var(--dk-accent)",
            "color-admonition-title-background--tip": "var(--dk-accent-tint)",
            "color-admonition-title--warning": "var(--dk-warn)",
            "color-admonition-title-background--warning": "var(--dk-warn-tint)",
            "color-admonition-title--danger": "var(--dk-danger)",
            "color-admonition-title-background--danger": "var(--dk-danger-tint)",
            "color-inline-code-background": "var(--dk-surface-2)",
            "color-api-name": "var(--dk-ink)",
            "color-api-pre-name": "var(--dk-muted)",
            "color-api-overall": "var(--dk-ink-2)",
            "color-api-background": "var(--dk-surface-2)",
            "color-highlight-on-target": "var(--dk-accent-tint)",
            "color-highlighted-background": "var(--dk-accent-tint)",
        },
    }


def setup(app: Any) -> None:
    from build_llms import emit_llms

    def _on_finished(sphinx_app: Any, exception: Exception | None) -> None:
        if exception is None and sphinx_app.builder.name == "dirhtml":
            emit_llms(
                Path(sphinx_app.confdir) / "llms.toml",
                Path(sphinx_app.srcdir),
                SRC_DIR,
                Path(sphinx_app.outdir),
            )

    app.connect("build-finished", _on_finished)
