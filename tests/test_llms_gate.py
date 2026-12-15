"""Behaviour tests for build-time llms.txt generation and its verification gate."""

from __future__ import annotations

import importlib.util
import sys
import tomllib
from pathlib import Path

import pytest
import yaml

ROOT = Path(__file__).parents[1]
VERIFY_SCRIPT = ROOT / "scripts" / "verify_llms.py"
SITE_URL = "https://auspect.github.io/linexcel"
LLMS_URL = f"{SITE_URL}/llms.txt"


@pytest.fixture(scope="module")
def verify_llms():
    spec = importlib.util.spec_from_file_location("verify_llms", VERIFY_SCRIPT)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


def _write_synthetic_site(tmp_path: Path) -> Path:
    """Create a minimal valid built site matching llms.txt v2.1."""
    site = tmp_path / "site"
    (site / "guide" / "cli").mkdir(parents=True)
    (site / "api" / "result").mkdir(parents=True)
    (site / "index.html").write_text("<html></html>", encoding="utf-8")
    (site / "index.md").write_text(
        "# linexcel\n\nSee [CLI](https://auspect.github.io/linexcel/guide/cli/index.md).\n",
        encoding="utf-8",
    )
    (site / "guide" / "cli" / "index.md").write_text(
        "# Command line\n\n"
        "```bash\n"
        "linexcel analyze book.xlsx --json - --no-html\n"
        "linexcel macros addin.xlam -o out.json\n"
        "linexcel serve --port 0 --memory-mb 2048\n"
        "linexcel library --data-dir ~/.linexcel search revenue --limit 10\n"
        "linexcel library --data-dir ~/.linexcel lineage HANDLE "
        "--direction upstream --depth 5\n"
        'uvx --from "linexcel[ai]" linexcel analyze book.xlsx --ai-docs \\\n'
        "    --base-url http://localhost:11434/v1 --model qwen3.8\n"
        "```\n",
        encoding="utf-8",
    )
    (site / "api" / "result" / "index.md").write_text(
        "# linexcel.result\n\n`LineageResult` holds the lineage graph.\n",
        encoding="utf-8",
    )
    (site / "llms.txt").write_text(
        "# linexcel\n\n"
        "> Data lineage analysis for Excel workbooks\n\n"
        "## Core Guides\n\n"
        f"- [Home]({SITE_URL}/index.md): Overview.\n"
        f"- [Command line]({SITE_URL}/guide/cli/index.md): CLI reference.\n\n"
        "## API Reference\n\n"
        f"- [result]({SITE_URL}/api/result/index.md): Result object.\n",
        encoding="utf-8",
    )
    return site


def test_repo_declares_llms_txt_dependency_config_and_links(verify_llms):
    """Repo config, docs deps, README, and docs home publish and advertise llms.txt."""
    pyproject = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    docs_deps = pyproject["project"]["optional-dependencies"]["docs"]
    assert any(dep.startswith("mkdocs-llmstxt") for dep in docs_deps), (
        "mkdocs-llmstxt must be listed in [project.optional-dependencies].docs"
    )

    site_url, errors = verify_llms.verify_config(ROOT / "mkdocs.yml")
    assert site_url == SITE_URL
    assert not errors, f"mkdocs.yml llms configuration errors: {errors}"

    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    docs_home = (ROOT / "docs" / "index.md").read_text(encoding="utf-8")
    assert LLMS_URL in readme, f"README.md must mention {LLMS_URL}"
    assert LLMS_URL in docs_home, f"docs/index.md must mention {LLMS_URL}"


def test_real_docs_build_passes_llms_gate(verify_llms):
    """Real docs build with mkdocs-llmstxt produces a clean site passing every check."""
    pytest.importorskip("mkdocs")
    pytest.importorskip("mkdocs_llmstxt")
    rc = verify_llms.main(["--config", str(ROOT / "mkdocs.yml")])
    assert rc == 0


def test_gate_passes_on_valid_synthetic_site(verify_llms, tmp_path):
    site = _write_synthetic_site(tmp_path)
    rc = verify_llms.main(
        ["--site-dir", str(site), "--site-url", SITE_URL, "--skip-config-check"]
    )
    assert rc == 0


def test_gate_fails_on_broken_top_level_link(verify_llms, tmp_path):
    site = _write_synthetic_site(tmp_path)
    llms = site / "llms.txt"
    llms.write_text(
        llms.read_text(encoding="utf-8")
        + f"- [Missing]({SITE_URL}/guide/missing/index.md): Broken link.\n",
        encoding="utf-8",
    )
    report = verify_llms.verify_site(site, site_url=SITE_URL)
    assert not report.ok
    assert any("guide/missing/index.md" in err for err in report.broken_llms_links)
    assert (
        verify_llms.main(
            ["--site-dir", str(site), "--site-url", SITE_URL, "--skip-config-check"]
        )
        == 1
    )


@pytest.mark.parametrize(
    "bad_link",
    [
        f"[Broken absolute]({SITE_URL}/formualizer_upgrade_plan/index.md)",
        "[Broken relative](../missing_page/index.md)",
        f"<{SITE_URL}/missing_autolink.md>",
    ],
)
def test_gate_fails_on_broken_internal_md_link(verify_llms, tmp_path, bad_link):
    site = _write_synthetic_site(tmp_path)
    page = site / "guide" / "cli" / "index.md"
    page.write_text(
        page.read_text(encoding="utf-8") + f"\nSee {bad_link}.\n",
        encoding="utf-8",
    )
    report = verify_llms.verify_site(site, site_url=SITE_URL)
    assert not report.ok
    assert report.internal_broken_links
    assert (
        verify_llms.main(
            ["--site-dir", str(site), "--site-url", SITE_URL, "--skip-config-check"]
        )
        == 1
    )


def test_gate_fails_on_unrendered_mkdocstrings_stub(verify_llms, tmp_path):
    site = _write_synthetic_site(tmp_path)
    (site / "api" / "result" / "index.md").write_text(
        "# linexcel.result\n\n::: linexcel.result\n",
        encoding="utf-8",
    )
    report = verify_llms.verify_site(site, site_url=SITE_URL)
    assert not report.ok
    assert "api/result/index.md" in report.unrendered_stubs


def test_gate_fails_on_unstripped_source_fold(verify_llms, tmp_path):
    site = _write_synthetic_site(tmp_path)
    (site / "api" / "result" / "index.md").write_text(
        "# linexcel.result\n\nSource code in `src/linexcel/result.py`\n",
        encoding="utf-8",
    )
    report = verify_llms.verify_site(site, site_url=SITE_URL)
    assert not report.ok
    assert "api/result/index.md" in report.unstripped_source_folds


@pytest.mark.parametrize(
    "bad_command",
    [
        "linexcel bogus-command book.xlsx",
        "linexcel library bogus-action",
        "linexcel library --data-dir ~/.linexcel bogus-action",
    ],
)
def test_gate_fails_on_unknown_command(verify_llms, tmp_path, bad_command):
    site = _write_synthetic_site(tmp_path)
    page = site / "guide" / "cli" / "index.md"
    page.write_text(
        page.read_text(encoding="utf-8") + f"\n```bash\n{bad_command}\n```\n",
        encoding="utf-8",
    )
    report = verify_llms.verify_site(site, site_url=SITE_URL)
    assert not report.ok
    assert any("unknown subcommand" in f["reason"] for f in report.cli_failures)
    assert (
        verify_llms.main(
            ["--site-dir", str(site), "--site-url", SITE_URL, "--skip-config-check"]
        )
        == 1
    )


@pytest.mark.parametrize(
    "bad_command",
    [
        "linexcel analyze book.xlsx --nonexistent-flag",
        "linexcel serve --removed-flag 1",
        "linexcel library --data-dir ~/.linexcel search revenue --bogus-flag",
        "linexcel analyze book.xlsx --version",
        "linexcel library search revenue --data-dir ~/.linexcel",
        "linexcel analyze book.xlsx --no-html=yes",
    ],
)
def test_gate_fails_on_unknown_or_misplaced_flag(verify_llms, tmp_path, bad_command):
    site = _write_synthetic_site(tmp_path)
    page = site / "guide" / "cli" / "index.md"
    page.write_text(
        page.read_text(encoding="utf-8") + f"\n```bash\n{bad_command}\n```\n",
        encoding="utf-8",
    )
    report = verify_llms.verify_site(site, site_url=SITE_URL)
    assert not report.ok
    assert any("flag" in f["reason"] for f in report.cli_failures)
    assert (
        verify_llms.main(
            ["--site-dir", str(site), "--site-url", SITE_URL, "--skip-config-check"]
        )
        == 1
    )


def test_gate_fails_on_bad_llms_structure_and_full_output(verify_llms, tmp_path):
    site = _write_synthetic_site(tmp_path)
    (site / "llms.txt").write_text(
        f"## Core Guides\n\n- [Home]({SITE_URL}/index.md)\n",
        encoding="utf-8",
    )
    (site / "llms-full.txt").write_text("too big\n", encoding="utf-8")
    report = verify_llms.verify_site(site, site_url=SITE_URL)
    assert not report.ok
    assert any("H1" in err for err in report.spec_errors)
    assert any("blockquote" in err for err in report.spec_errors)
    assert any("llms-full.txt" in err for err in report.spec_errors)


def test_gate_fails_on_nav_section_drift(verify_llms, tmp_path):
    helper = tmp_path / "preprocess.py"
    helper.write_text("def preprocess(soup, output): pass\n", encoding="utf-8")
    cfg = tmp_path / "mkdocs.yml"
    cfg.write_text(
        yaml.safe_dump(
            {
                "site_name": "linexcel",
                "site_url": SITE_URL,
                "plugins": [
                    "search",
                    {
                        "llmstxt": {
                            "preprocess": "preprocess.py",
                            "sections": {"Core": [{"index.md": "Home"}]},
                        }
                    },
                ],
                "nav": [{"Home": "index.md"}, {"CLI": "guide/cli.md"}],
            },
            sort_keys=False,
        ),
        encoding="utf-8",
    )
    _, errors = verify_llms.verify_config(cfg)
    assert any("guide/cli.md" in err for err in errors)


def test_gate_fails_on_truncated_llms_txt(verify_llms, tmp_path):
    """Truncating llms.txt below the configured mkdocs.yml sections must fail."""
    site = _write_synthetic_site(tmp_path)
    (site / "history").mkdir()
    (site / "history" / "index.md").write_text("# History\n", encoding="utf-8")
    helper = tmp_path / "preprocess.py"
    helper.write_text("def preprocess(soup, output): pass\n", encoding="utf-8")
    cfg = tmp_path / "mkdocs.yml"
    cfg.write_text(
        yaml.safe_dump(
            {
                "site_name": "linexcel",
                "site_url": SITE_URL,
                "plugins": [
                    "search",
                    {
                        "llmstxt": {
                            "preprocess": "preprocess.py",
                            "sections": {
                                "Core Guides": [
                                    {"index.md": "Overview."},
                                    {"guide/cli.md": "CLI reference."},
                                ],
                                "API Reference": [{"api/result.md": "Result object."}],
                                "Optional": [{"history/index.md": "Archive index."}],
                            },
                        }
                    },
                ],
                "nav": [
                    {"Home": "index.md"},
                    {"CLI": "guide/cli.md"},
                    {"result": "api/result.md"},
                    {"History": "history/index.md"},
                ],
            },
            sort_keys=False,
        ),
        encoding="utf-8",
    )

    # Complete llms.txt (including nested history/index.md) passes against mkdocs.yml.
    full_llms = (
        "# linexcel\n\n"
        "> Data lineage analysis for Excel workbooks\n\n"
        "## Core Guides\n\n"
        f"- [Home]({SITE_URL}/index.md): Overview.\n"
        f"- [Command line]({SITE_URL}/guide/cli/index.md): CLI reference.\n\n"
        "## API Reference\n\n"
        f"- [result]({SITE_URL}/api/result/index.md): Result object.\n\n"
        "## Optional\n\n"
        f"- [History]({SITE_URL}/history/index.md): Archive index.\n"
    )
    (site / "llms.txt").write_text(full_llms, encoding="utf-8")
    assert verify_llms.main(["--site-dir", str(site), "--config", str(cfg)]) == 0

    # Truncating llms.txt (dropping API Reference and Optional) must fail.
    truncated = full_llms.split("## API Reference")[0]
    (site / "llms.txt").write_text(truncated, encoding="utf-8")
    report = verify_llms.verify_site(site, site_url=SITE_URL, config_path=cfg)
    assert not report.ok
    assert any("api/result/index.md" in err for err in report.spec_errors)
    assert any("history/index.md" in err for err in report.spec_errors)
    assert verify_llms.main(["--site-dir", str(site), "--config", str(cfg)]) == 1


def test_llms_preprocess_strips_only_mkdocstrings_source_folds():
    bs4 = pytest.importorskip("bs4")
    preprocess_path = ROOT / "scripts" / "llms_preprocess.py"
    assert preprocess_path.is_file(), "scripts/llms_preprocess.py must exist"
    spec = importlib.util.spec_from_file_location("llms_preprocess", preprocess_path)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)

    html = (
        "<div>"
        "<h2>analyze</h2>"
        "<p>Analyze a workbook.</p>"
        '<details class="quote">'
        "<summary>Source code in <code>src/linexcel/analyzer.py</code></summary>"
        "<pre>def analyze(): pass</pre>"
        "</details>"
        "<details>"
        "<summary>Notes for users</summary>"
        "<p>Keep this user-facing note.</p>"
        "</details>"
        "</div>"
    )
    soup = bs4.BeautifulSoup(html, "html.parser")
    module.preprocess(soup, "site/api/analyzer/index.md")
    rendered = str(soup)
    assert "Source code in" not in rendered
    assert "def analyze(): pass" not in rendered
    assert "Analyze a workbook." in rendered
    assert "Keep this user-facing note." in rendered
