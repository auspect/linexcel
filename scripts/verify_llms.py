#!/usr/bin/env python3

from __future__ import annotations

import argparse
import importlib.util
import json
import os
import re
import shlex
import shutil
import subprocess
import sys
import tempfile
import tomllib
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any
from urllib.parse import unquote, urlparse

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_CONFIG = ROOT / "docs" / "llms.toml"
SITE_DIR_ENV = "LINEXCEL_LLMS_SITE_DIR"

SHELL_FENCE_LANGS = frozenset(
    {
        "",
        "bash",
        "sh",
        "shell",
        "console",
        "powershell",
        "ps1",
        "zsh",
        "text",
        "plaintext",
    }
)

_LINEXCEL_CMD_PREFIX_RE = re.compile(
    r"^(?:"
    r"uvx\s+(?:--from\s+\S+\s+)?"
    r"|uv\s+run\s+(?:--(?:extra|with)\s+\S+\s+|--(?:locked|frozen)\s+)*(?:python3?\s+-m\s+)?"
    r"|python3?\s+-m\s+"
    r")?linexcel\b"
)
_LINEXCEL_INLINE_PREFIX_RE = re.compile(
    r"^(?:"
    r"uvx\s+(?:--from\s+\S+\s+)?"
    r"|uv\s+run\s+(?:--(?:extra|with)\s+\S+\s+|--(?:locked|frozen)\s+)*(?:python3?\s+-m\s+)?"
    r"|python3?\s+-m\s+"
    r")?linexcel\s+\S+"
)
_LLMS_BULLET_LINK_RE = re.compile(r"^- \[([^\]]+)\]\(([^)]+)\)(?::\s*(.*))?$")
_MD_LINK_RE = re.compile(
    r"\[(?:[^\[\]]|\[[^\[\]]*\])*\]\(\s*<?([^\s)>]+)>?(?:\s+(?:\"[^\"]*\"|'[^']*'))?\s*\)"
)
_AUTOLINK_RE = re.compile(r"<(https?://[^>\s]+)>")
_FENCE_OPEN_RE = re.compile(r"^(`{3,}|~{3,})([^\n]*)$")
_INLINE_CODE_RE = re.compile(r"`[^`\n]+`")
_UNRENDERED_STUB_RE = re.compile(
    r"(?m)^(?::::\s+\S+|\.\.\s+automodule::|`{3,}\{eval-rst\})"
)
_SOURCE_FOLD_RE = re.compile(r"(?m)^(?:<summary>)?Source code in\s+`?src[/\\]linexcel")
_SPHINX_ROLE_RE = re.compile(
    r":(?:py:)?(?:class|func|meth|attr|mod|data|exc|const|obj):"
)
_TOCTREE_BLOCK_RE = re.compile(r"(?ms)^(`{3,})\{toctree\}\s*\r?\n(.*?)^\1[ \t]*$")
_TOCTREE_TARGET_RE = re.compile(r"<([^>]+)>")


@dataclass
class VerificationReport:
    config_errors: list[str] = field(default_factory=list)
    spec_errors: list[str] = field(default_factory=list)
    duplicate_urls: list[str] = field(default_factory=list)
    broken_llms_links: list[str] = field(default_factory=list)
    internal_broken_links: list[str] = field(default_factory=list)
    unrendered_stubs: list[str] = field(default_factory=list)
    unstripped_source_folds: list[str] = field(default_factory=list)
    unstripped_sphinx_roles: list[str] = field(default_factory=list)
    cli_failures: list[dict[str, Any]] = field(default_factory=list)
    llms_txt_bytes: int = 0
    llms_txt_links: int = 0
    cli_commands_checked: int = 0

    @property
    def ok(self) -> bool:
        return not (
            self.config_errors
            or self.spec_errors
            or self.duplicate_urls
            or self.broken_llms_links
            or self.internal_broken_links
            or self.unrendered_stubs
            or self.unstripped_source_folds
            or self.unstripped_sphinx_roles
            or self.cli_failures
        )


def _strip_code_fences(text: str, *, keep_eval_rst: bool = False) -> str:
    out: list[str] = []
    in_fence = False
    fence_char = ""
    fence_len = 0

    for line in text.splitlines(keepends=True):
        stripped = line.strip()
        if not in_fence:
            match = _FENCE_OPEN_RE.match(stripped)
            if match:
                info = match.group(2).strip()
                if keep_eval_rst and info.startswith("{eval-rst}"):
                    out.append(line)
                    continue
                in_fence = True
                fence_char = match.group(1)[0]
                fence_len = len(match.group(1))
                continue
            out.append(line)
            continue

        if (
            stripped.startswith(fence_char * fence_len)
            and set(stripped) == {fence_char}
            and len(stripped) >= fence_len
        ):
            in_fence = False

    return "".join(out)


def _extract_toctree_pages(index_path: Path) -> list[str]:
    text = index_path.read_text(encoding="utf-8")
    pages: list[str] = []
    for match in _TOCTREE_BLOCK_RE.finditer(text):
        for raw_line in match.group(2).splitlines():
            line = raw_line.strip()
            if not line or line.startswith(":"):
                continue
            target_match = _TOCTREE_TARGET_RE.search(line)
            target = target_match.group(1).strip() if target_match else line
            target = target.lstrip("/")
            if not target.endswith(".md"):
                target = f"{target}.md"
            pages.append(target)
    return pages


def _collect_section_pages(sections: Any) -> tuple[list[str], list[str], list[str]]:
    pages: list[str] = []
    duplicates: list[str] = []
    errors: list[str] = []
    seen: set[str] = set()
    if not isinstance(sections, dict):
        return pages, duplicates, errors
    for sec_name, entries in sections.items():
        if not isinstance(entries, dict) or not entries:
            errors.append(f"llms.toml section {sec_name!r} must be a non-empty table")
            continue
        for uri, meta in entries.items():
            if (
                not isinstance(meta, list)
                or len(meta) != 2
                or not all(isinstance(part, str) and part.strip() for part in meta)
            ):
                errors.append(
                    f"llms.toml section {sec_name!r} entry {uri!r} must be [title, description]"
                )
            if uri in seen:
                duplicates.append(uri)
            seen.add(uri)
            pages.append(uri)
    return pages, duplicates, errors


def _expected_page_md_url(page_uri: str, base_url: str) -> str:
    posix = Path(page_uri).as_posix().lstrip("/")
    if posix == "index.md" or posix.endswith("/index.md"):
        return f"{base_url}{posix}"
    stem = posix[:-3] if posix.endswith(".md") else posix
    return f"{base_url}{stem}/index.md"


def _expected_section_urls(config_path: Path, base_url: str) -> set[str] | None:
    if not config_path.is_file() or not base_url:
        return None
    raw = tomllib.loads(config_path.read_text(encoding="utf-8"))
    sections = raw.get("sections")
    if not isinstance(sections, dict) or not sections:
        return None
    section_pages, _, _ = _collect_section_pages(sections)
    return {_expected_page_md_url(uri, base_url) for uri in section_pages}


def verify_config(config_path: Path) -> tuple[str, list[str]]:
    errors: list[str] = []
    if not config_path.is_file():
        return "", [f"Missing llms config: {config_path}"]

    try:
        raw = tomllib.loads(config_path.read_text(encoding="utf-8"))
    except tomllib.TOMLDecodeError as exc:
        return "", [f"Invalid TOML in {config_path}: {exc}"]

    site_url = str(raw.get("site_url") or "").strip()
    if not site_url:
        errors.append("llms.toml is missing 'site_url'")
    for key in ("site_name", "site_description", "llms_description"):
        if not str(raw.get(key) or "").strip():
            errors.append(f"llms.toml is missing {key!r}")

    if raw.get("full_output"):
        errors.append("llms.toml must not set 'full_output' (llms-full.txt is omitted)")

    sections = raw.get("sections")
    if not isinstance(sections, dict) or not sections:
        errors.append("llms.toml 'sections' must be a non-empty table")
        return site_url, errors

    section_pages, section_dupes, section_errors = _collect_section_pages(sections)
    errors.extend(section_errors)
    if section_dupes:
        errors.append(
            f"Duplicate pages in llms.toml sections: {sorted(set(section_dupes))}"
        )

    index_path = config_path.parent / "index.md"
    if index_path.is_file():
        toctree_pages = _extract_toctree_pages(index_path)
        nav_set = {"index.md"} | set(toctree_pages)
        sec_set = set(section_pages)
        missing_from_sections = sorted(nav_set - sec_set)
        extra_in_sections = sorted(sec_set - nav_set)
        if missing_from_sections:
            errors.append(
                f"Pages in docs/index.md toctree missing from llms.toml sections: {missing_from_sections}"
            )
        if extra_in_sections:
            errors.append(
                f"Pages in llms.toml sections missing from docs/index.md toctree: {extra_in_sections}"
            )

    return site_url, errors


def _introspect_cli_parser() -> dict[str, Any]:
    """Build command and flag inventory directly from linexcel.cli._build_parser()."""
    src_dir = str(ROOT / "src")
    if src_dir not in sys.path:
        sys.path.insert(0, src_dir)
    from linexcel.cli import _build_parser

    parser = _build_parser()

    def extract(p: argparse.ArgumentParser) -> dict[str, Any]:
        flags: dict[str, bool] = {}
        subcommands: dict[str, Any] = {}
        for act in p._actions:
            takes_value = act.nargs != 0
            for opt in act.option_strings:
                flags[opt] = takes_value
            if isinstance(act, argparse._SubParsersAction):
                for name, subp in act.choices.items():
                    subcommands[name] = extract(subp)
        return {"flags": flags, "subcommands": subcommands}

    return extract(parser)


def _strip_shell_comment(line: str) -> str:
    """Strip a `# ...` shell comment outside quotes when preceded by whitespace or SOL."""
    in_single = False
    in_double = False
    escaped = False
    for idx, ch in enumerate(line):
        if escaped:
            escaped = False
            continue
        if ch == "\\" and not in_single:
            escaped = True
            continue
        if ch == "'" and not in_double:
            in_single = not in_single
        elif ch == '"' and not in_single:
            in_double = not in_double
        elif ch == "#" and not in_single and not in_double:
            if idx == 0 or line[idx - 1].isspace():
                return line[:idx]
    return line


def _split_shell_chain(cmd: str) -> list[str]:
    """Split shell command pipelines/chains on `|`, `||`, `;`, `&&` outside quotes."""
    segments: list[str] = []
    buf: list[str] = []
    in_single = False
    in_double = False
    escaped = False
    i = 0
    n = len(cmd)
    while i < n:
        ch = cmd[i]
        if escaped:
            buf.append(ch)
            escaped = False
            i += 1
            continue
        if ch == "\\" and not in_single:
            buf.append(ch)
            escaped = True
            i += 1
            continue
        if ch == "'" and not in_double:
            in_single = not in_single
            buf.append(ch)
            i += 1
            continue
        if ch == '"' and not in_single:
            in_double = not in_double
            buf.append(ch)
            i += 1
            continue
        if not in_single and not in_double:
            two = cmd[i : i + 2]
            if two in ("||", "&&"):
                segments.append("".join(buf))
                buf = []
                i += 2
                continue
            if ch in ("|", ";"):
                segments.append("".join(buf))
                buf = []
                i += 1
                continue
        buf.append(ch)
        i += 1
    segments.append("".join(buf))
    return segments


def _extract_cli_commands(md_text: str) -> list[tuple[int, str]]:
    """Extract shell-style linexcel command lines from fenced blocks and inline code."""
    commands: list[tuple[int, str]] = []
    lines = md_text.splitlines()
    in_fence = False
    fence_marker = ""
    fence_lang = ""
    buf = ""
    buf_start = 0

    def flush_buf() -> None:
        nonlocal buf
        if buf.strip():
            cleaned = re.sub(r"^\s*(?:\$|PS[^>]*>)\s+", "", buf.strip())
            for seg in _split_shell_chain(cleaned):
                seg = seg.strip()
                if _LINEXCEL_CMD_PREFIX_RE.match(seg):
                    commands.append((buf_start, seg))
        buf = ""

    for lineno, line in enumerate(lines, 1):
        stripped = line.strip()
        if not in_fence:
            m_open = re.match(r"^(`{3,}|~{3,})(.*)$", stripped)
            if m_open:
                in_fence = True
                fence_marker = m_open.group(1)[0] * len(m_open.group(1))
                rest_lang = m_open.group(2).strip()
                fence_lang = rest_lang.lower().split()[0] if rest_lang else ""
                continue
            for m in _INLINE_CODE_RE.finditer(line):
                snippet = m.group(0)[1:-1].strip()
                if _LINEXCEL_INLINE_PREFIX_RE.match(snippet):
                    commands.append((lineno, snippet))
        else:
            if (
                stripped.startswith(fence_marker)
                and not stripped[len(fence_marker) :].strip()
            ):
                flush_buf()
                in_fence = False
                fence_marker = ""
                fence_lang = ""
                continue
            if fence_lang in SHELL_FENCE_LANGS:
                no_comment = _strip_shell_comment(line)
                if not buf:
                    buf_start = lineno
                rstripped = no_comment.rstrip()
                if rstripped.endswith("\\") or rstripped.endswith("`"):
                    buf += " " + rstripped[:-1]
                else:
                    buf += " " + no_comment
                    flush_buf()
    flush_buf()
    return commands


def _validate_command(cmd_str: str, cli_tree: dict[str, Any]) -> tuple[bool, str]:
    """Validate subcommands and flags of a linexcel command against argparse."""
    cleaned = re.sub(r"(?<!\S)[12]?>>?\s*\S+", "", cmd_str).strip()
    try:
        tokens = shlex.split(cleaned, posix=True)
    except ValueError:
        tokens = cleaned.split()

    idx = 0
    while idx < len(tokens) and tokens[idx] != "linexcel":
        idx += 1
    if idx >= len(tokens) or tokens[idx] != "linexcel":
        return True, "not a linexcel command"
    rest = tokens[idx + 1 :]
    if not rest:
        return True, "bare linexcel"

    node = cli_tree
    valid_flags: dict[str, bool] = dict(node["flags"])
    sub_path: list[str] = []

    i = 0
    while i < len(rest):
        tok = rest[i]
        if tok == "--":
            break
        if (
            tok in ("...", "…")
            or (tok.startswith("<") and tok.endswith(">"))
            or (tok.startswith("[") and tok.endswith("]"))
            or tok == "-"
        ):
            i += 1
            continue
        if tok.startswith("-"):
            cmd_label = " ".join(["linexcel", *sub_path])
            if "=" in tok:
                flag = tok.split("=", 1)[0]
                if flag not in valid_flags:
                    return False, f"unknown flag {flag!r} for '{cmd_label}'"
                if not valid_flags[flag]:
                    return (
                        False,
                        f"flag {flag!r} does not take a value for '{cmd_label}'",
                    )
                i += 1
                continue
            if not tok.startswith("--") and len(tok) > 2:
                # Clustered short flags like -vo out.html
                for pos, ch in enumerate(tok[1:]):
                    short_flag = f"-{ch}"
                    if short_flag not in valid_flags:
                        return False, f"unknown flag {short_flag!r} for '{cmd_label}'"
                    if valid_flags[short_flag]:
                        if pos == len(tok) - 2 and i + 1 < len(rest):
                            nxt = rest[i + 1]
                            if nxt == "-" or not nxt.startswith("-"):
                                i += 1
                        break
                i += 1
                continue
            if tok not in valid_flags:
                return False, f"unknown flag {tok!r} for '{cmd_label}'"
            takes_val = valid_flags[tok]
            if takes_val and i + 1 < len(rest):
                nxt = rest[i + 1]
                if nxt == "-" or not nxt.startswith("-"):
                    i += 2
                    continue
            i += 1
            continue

        if node["subcommands"]:
            if tok in node["subcommands"]:
                sub_path.append(tok)
                node = node["subcommands"][tok]
                # Replace (not update) valid flags to match real argparse subparser scoping.
                valid_flags = dict(node["flags"])
                i += 1
                continue
            cmd_label = " ".join(["linexcel", *sub_path])
            return False, (
                f"unknown subcommand {tok!r} for '{cmd_label}' "
                f"(valid: {sorted(node['subcommands'])})"
            )
        i += 1

    return True, f"ok ({' '.join(sub_path) or 'root'})"


def _is_within(path: Path, root: Path) -> bool:
    try:
        path.resolve().relative_to(root.resolve())
        return True
    except ValueError:
        return False


def _resolve_internal_link(
    href: str,
    *,
    source_file: Path,
    site_dir: Path,
    base_url: str,
) -> tuple[bool, str]:
    """Return (resolves, reason) for an internal link, or (True, 'external') to skip."""
    parsed = urlparse(href)
    if parsed.scheme:
        if not href.startswith(base_url):
            return True, "external"
        rel_raw = href[len(base_url) :]
        rel_path = unquote(urlparse(rel_raw).path).lstrip("/")
        if not rel_path:
            ok = (site_dir / "index.html").is_file() or (
                site_dir / "index.md"
            ).is_file()
            return ok, "missing site root index"
        target = (site_dir / rel_path).resolve()
        if not _is_within(target, site_dir):
            return False, "escapes site directory"
        if rel_path.endswith("/"):
            ok = (target / "index.md").is_file() or (target / "index.html").is_file()
            return ok, f"missing directory target {rel_path}"
        if target.suffix == ".md":
            return target.is_file(), f"missing markdown target {rel_path}"
        ok = (
            target.is_file()
            or (target / "index.html").is_file()
            or (target / "index.md").is_file()
        )
        return ok, f"missing target {rel_path}"

    rel_path = unquote(parsed.path)
    if not rel_path:
        return True, "same-page anchor"

    if rel_path.startswith("/"):
        site_prefix = urlparse(base_url).path.rstrip("/")
        if site_prefix and rel_path.startswith(site_prefix + "/"):
            stripped = rel_path[len(site_prefix) + 1 :]
        elif site_prefix and rel_path == site_prefix:
            stripped = ""
        else:
            stripped = rel_path.lstrip("/")
        target = (site_dir / stripped).resolve()
    else:
        target = (source_file.parent / rel_path).resolve()

    if not _is_within(target, site_dir):
        return False, "escapes site directory"
    if rel_path.endswith("/"):
        ok = (target / "index.md").is_file() or (target / "index.html").is_file()
        return ok, f"missing directory target {href}"
    if target.suffix == ".md":
        return target.is_file(), f"missing markdown target {href}"
    ok = (
        target.is_file()
        or (target / "index.html").is_file()
        or (target / "index.md").is_file()
    )
    return ok, f"missing target {href}"


def verify_site(
    site_dir: Path,
    *,
    site_url: str,
    config_path: Path | None = None,
) -> VerificationReport:
    report = VerificationReport()
    if config_path is not None:
        cfg_site_url, cfg_errors = verify_config(config_path)
        report.config_errors.extend(cfg_errors)
        if not site_url:
            site_url = cfg_site_url

    base_url = site_url.rstrip("/") + "/" if site_url else ""
    llms_path = site_dir / "llms.txt"
    if not llms_path.is_file():
        report.spec_errors.append(f"Missing built {llms_path}")
        return report

    if (site_dir / "llms-full.txt").exists():
        report.spec_errors.append(
            "Unexpected llms-full.txt in built site (full_output must stay disabled)"
        )

    llms_text = llms_path.read_text(encoding="utf-8")
    report.llms_txt_bytes = len(llms_text.encode("utf-8"))
    lines = llms_text.splitlines()

    # 1. llms.txt v2.1 structure
    non_empty = [line for line in lines if line.strip()]
    h1_indices = [idx for idx, line in enumerate(lines) if line.startswith("# ")]
    h2_indices = [idx for idx, line in enumerate(lines) if line.startswith("## ")]

    if not non_empty or not non_empty[0].startswith("# "):
        report.spec_errors.append(
            "First non-empty line of llms.txt must be an H1 ('# ...')"
        )
    if len(h1_indices) != 1:
        report.spec_errors.append(
            f"Expected exactly 1 H1 header, found {len(h1_indices)}"
        )
    if not h2_indices:
        report.spec_errors.append("Missing H2 sections ('## ...') in llms.txt")

    first_h2 = h2_indices[0] if h2_indices else len(lines)
    header_slice = (
        lines[h1_indices[0] + 1 : first_h2] if h1_indices else lines[:first_h2]
    )
    if not any(line.startswith("> ") for line in header_slice):
        report.spec_errors.append(
            "Missing blockquote project summary ('> ...') after H1 and before first H2"
        )

    current_section: str | None = None
    section_links: dict[str, list[tuple[str, str]]] = {}
    for lineno, line in enumerate(lines, 1):
        if line.startswith("## "):
            current_section = line[3:].strip()
            section_links.setdefault(current_section, [])
            continue
        stripped = line.strip()
        if current_section is not None and stripped.startswith("- "):
            m = _LLMS_BULLET_LINK_RE.match(stripped)
            if not m:
                report.spec_errors.append(
                    f"llms.txt:{lineno}: malformed link entry in section '{current_section}': {stripped}"
                )
            else:
                section_links[current_section].append((m.group(1), m.group(2)))

    for sec, entries in section_links.items():
        if not entries:
            report.spec_errors.append(f"Empty H2 section in llms.txt: '{sec}'")

    all_links = [entry for entries in section_links.values() for entry in entries]
    report.llms_txt_links = len(all_links)
    if not all_links:
        report.spec_errors.append("No Markdown file-list links found in llms.txt")

    if config_path is not None and base_url and not report.config_errors:
        expected_urls = _expected_section_urls(config_path, base_url)
        if expected_urls is not None:
            actual_urls = {url for _, url in all_links}
            missing_urls = sorted(expected_urls - actual_urls)
            extra_urls = sorted(actual_urls - expected_urls)
            if missing_urls:
                report.spec_errors.append(
                    f"llms.txt is missing {len(missing_urls)} configured section link(s): {missing_urls}"
                )
            if extra_urls:
                report.spec_errors.append(
                    f"llms.txt contains {len(extra_urls)} link(s) not in llms.toml sections: {extra_urls}"
                )

    # 2. Resolve every link in llms.txt and check rendered .md content
    resolved_files: list[Path] = []
    seen_urls: set[str] = set()
    for _title, url in all_links:
        if url in seen_urls:
            report.duplicate_urls.append(url)
            continue
        seen_urls.add(url)
        if not base_url or not url.startswith(base_url):
            report.broken_llms_links.append(f"Unexpected URL outside site_url: {url}")
            continue
        rel = unquote(urlparse(url[len(base_url) :]).path).lstrip("/")
        target = (site_dir / rel).resolve()
        if not rel or not _is_within(target, site_dir) or not target.is_file():
            report.broken_llms_links.append(f"Missing target file for {url} -> {rel}")
            continue
        content = target.read_text(encoding="utf-8")
        if not content.strip():
            report.broken_llms_links.append(f"Empty target file: {rel}")
            continue
        no_fences_keep_eval = _strip_code_fences(content, keep_eval_rst=True)
        if _UNRENDERED_STUB_RE.search(no_fences_keep_eval):
            report.unrendered_stubs.append(rel)
        no_fences = _strip_code_fences(content)
        if _SOURCE_FOLD_RE.search(no_fences):
            report.unstripped_source_folds.append(rel)
        resolved_files.append(target)

    scan_files = [llms_path, *resolved_files]
    for md_file in scan_files:
        text = md_file.read_text(encoding="utf-8")
        no_fences = _strip_code_fences(text)
        rel_src = md_file.relative_to(site_dir).as_posix()
        if _SPHINX_ROLE_RE.search(no_fences):
            report.unstripped_sphinx_roles.append(rel_src)
        cleaned = _INLINE_CODE_RE.sub("", no_fences)
        hrefs = [m.group(1) for m in _MD_LINK_RE.finditer(cleaned)]
        hrefs.extend(m.group(1) for m in _AUTOLINK_RE.finditer(cleaned))
        for href in hrefs:
            ok, reason = _resolve_internal_link(
                href,
                source_file=md_file,
                site_dir=site_dir,
                base_url=base_url,
            )
            if not ok:
                report.internal_broken_links.append(f"{rel_src} -> {href} ({reason})")

    # 4. Validate all linexcel CLI commands and flags against linexcel.cli._build_parser()
    cli_tree = _introspect_cli_parser()
    for md_file in scan_files:
        rel_src = md_file.relative_to(site_dir).as_posix()
        text = md_file.read_text(encoding="utf-8")
        for lineno, cmd_str in _extract_cli_commands(text):
            report.cli_commands_checked += 1
            ok, reason = _validate_command(cmd_str, cli_tree)
            if not ok:
                report.cli_failures.append(
                    {
                        "file": rel_src,
                        "line": lineno,
                        "command": cmd_str,
                        "reason": reason,
                    }
                )

    return report


def build_docs(config_path: Path, site_dir: Path) -> None:
    docs_dir = config_path.parent
    has_docs_deps = (
        importlib.util.find_spec("sphinx") is not None
        and importlib.util.find_spec("griffe2md") is not None
    )
    with tempfile.TemporaryDirectory(prefix="linexcel-doctrees-") as doctrees:
        if has_docs_deps:
            cmd = [
                sys.executable,
                "-m",
                "sphinx",
                "-b",
                "dirhtml",
                "-W",
                "--keep-going",
                "-q",
                "-d",
                doctrees,
                str(docs_dir),
                str(site_dir),
            ]
        elif shutil.which("uv"):
            cmd = [
                "uv",
                "run",
                "--isolated",
                "--locked",
                "--extra",
                "docs",
                "sphinx-build",
                "-b",
                "dirhtml",
                "-W",
                "--keep-going",
                "-q",
                "-d",
                doctrees,
                str(docs_dir),
                str(site_dir),
            ]
        else:
            raise RuntimeError(
                "sphinx and griffe2md are not installed; run `uv sync --extra docs`"
            )

        proc = subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True)
        if proc.returncode != 0:
            details = "\n".join(
                part for part in (proc.stdout.strip(), proc.stderr.strip()) if part
            )
            raise RuntimeError(
                f"sphinx-build -b dirhtml -W failed (rc={proc.returncode}):\n{details}"
            )


def _print_summary(report: VerificationReport) -> None:
    if report.ok:
        print(
            f"llms.txt verified: {report.llms_txt_bytes} B, "
            f"{report.llms_txt_links} links, "
            f"{report.cli_commands_checked} CLI commands checked, 0 errors."
        )
        return

    sections: list[tuple[str, list[Any]]] = [
        ("Config errors", report.config_errors),
        ("llms.txt structure errors", report.spec_errors),
        ("Duplicate URLs in llms.txt", report.duplicate_urls),
        ("Broken top-level llms.txt links", report.broken_llms_links),
        ("Broken internal links", report.internal_broken_links),
        ("Unrendered API stubs", report.unrendered_stubs),
        ("Unstripped source folds", report.unstripped_source_folds),
        ("Unstripped Sphinx roles", report.unstripped_sphinx_roles),
        ("Invalid CLI commands or flags", report.cli_failures),
    ]
    for title, items in sections:
        if not items:
            continue
        print(f"{title} ({len(items)}):", file=sys.stderr)
        for item in items:
            if isinstance(item, dict):
                print(
                    f"  - {item['file']}:{item['line']}: `{item['command']}` -> {item['reason']}",
                    file=sys.stderr,
                )
            else:
                print(f"  - {item}", file=sys.stderr)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Verify build-time llms.txt, internal links, stubs, and CLI references."
    )
    parser.add_argument(
        "--config",
        type=Path,
        default=DEFAULT_CONFIG,
        help="Path to docs/llms.toml (default: repository docs/llms.toml).",
    )
    parser.add_argument(
        "--site-dir",
        type=Path,
        default=Path(os.environ[SITE_DIR_ENV])
        if os.environ.get(SITE_DIR_ENV)
        else None,
        help=(
            "Verify an already-built Sphinx site directory instead of building into a "
            f"temporary directory (also read from {SITE_DIR_ENV})."
        ),
    )
    parser.add_argument(
        "--site-url",
        default="",
        help="Override site_url (defaults to site_url from --config).",
    )
    parser.add_argument(
        "--skip-config-check",
        action="store_true",
        help="Skip llms.toml validation (for testing a standalone site directory).",
    )
    parser.add_argument(
        "--json",
        action="store_true",
        dest="emit_json",
        help="Print the full verification report as JSON on stdout.",
    )
    args = parser.parse_args(argv)

    config_path: Path | None = None if args.skip_config_check else args.config.resolve()
    site_url = args.site_url

    if args.site_dir is not None:
        report = verify_site(
            args.site_dir.resolve(),
            site_url=site_url,
            config_path=config_path,
        )
    else:
        if config_path is None:
            print(
                "--site-dir is required when --skip-config-check is set",
                file=sys.stderr,
            )
            return 2
        cfg_site_url, cfg_errors = verify_config(config_path)
        if cfg_errors:
            report = VerificationReport(config_errors=cfg_errors)
        else:
            with tempfile.TemporaryDirectory(prefix="linexcel-llms-") as tmp:
                site_dir = Path(tmp) / "site"
                try:
                    build_docs(config_path, site_dir)
                except RuntimeError as exc:
                    print(str(exc), file=sys.stderr)
                    return 1
                report = verify_site(
                    site_dir,
                    site_url=site_url or cfg_site_url,
                    config_path=config_path,
                )

    if args.emit_json:
        print(json.dumps(asdict(report), indent=2, ensure_ascii=False))
    else:
        _print_summary(report)
    return 0 if report.ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
