"""Emit llms.txt v2.1 and clean per-page .../index.md files via griffe2md."""

from __future__ import annotations

import argparse
import posixpath
import re
import tomllib
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

import griffe
import griffe2md

_FM_RE = re.compile(r"\A---\r?\n.*?\r?\n---\r?\n?", re.DOTALL)
_ROLE_RE = re.compile(
    r":(?:py:)?(?:class|func|meth|attr|mod|data|exc|const|obj):`(~?)([^`]+)`"
)
_LINK_RE = re.compile(r"(\[(?:[^\[\]]|\[[^\[\]]*\])*\]\()([^)\s]+)(\))")
_API_DIRECTIVE_RE = re.compile(
    r"(?ms)^(`{3,}|:{3,})\{eval-rst\}\r?\n\.\.\s+automodule::\s+linexcel\.(\w+).*?^\1[ \t]*$"
)
_TOCTREE_RE = re.compile(r"(?ms)^(`{3,})\{toctree\}.*?^\1[ \t]*\r?\n?")
_SOURCE_FOLD_RE = re.compile(
    r"(?ms)<details\b[^>]*>\s*<summary>Source code in.*?</details>\r?\n?"
)
_FENCE_OPEN_RE = re.compile(r"^(`{3,}|~{3,})([^\n]*)$")
_ADMONITION_OPEN_RE = re.compile(
    r"(?m)^:{3,}\{(note|tip|warning|caution|admonition)\}(?:[ \t]+([^\r\n]+))?\r?\n?"
)
_TAB_ITEM_RE = re.compile(r"(?m)^:{3,}\{tab-item\}[ \t]+([^\r\n]+)\r?\n?")
_DIRECTIVE_NOISE_RE = re.compile(
    r"(?m)^(?::{3,}\{tab-set\}|:{3,}[ \t]*|:(?:class|sync):[^\r\n]*)\r?\n?"
)

_GRIFFE_CFG = {
    **griffe2md.default_config,
    "docstring_style": "google",
    "show_signature_annotations": True,
    "separate_signature": True,
    "show_root_heading": True,
    "show_root_full_path": True,
    "show_object_full_path": False,
    "show_root_members_full_path": False,
    "heading_level": 2,
    "members_order": "source",
    "filters": ["!^_"],
    "summary": False,
    "show_submodules": False,
    "inherited_members": False,
    "show_if_no_docstring": False,
}


def route_dir(src_posix: str) -> str:
    path = src_posix.lstrip("/")
    if path == "index.md":
        return ""
    if path.endswith("/index.md"):
        return path[:-9]
    if path.endswith(".md"):
        return path[:-3]
    return path


def md_relpath(src_posix: str) -> str:
    route = route_dir(src_posix)
    return "index.md" if not route else f"{route}/index.md"


def strip_sphinx_roles(text: str) -> str:
    def _replace(match: re.Match[str]) -> str:
        tilde, target = match.group(1), match.group(2)
        name = target.rsplit(".", 1)[-1] if tilde else target
        return f"`{name}`"

    return _ROLE_RE.sub(_replace, text)


def strip_source_folds(text: str) -> str:
    return _SOURCE_FOLD_RE.sub("", text)


def _split_fenced_blocks(text: str) -> list[tuple[bool, str]]:
    segments: list[tuple[bool, str]] = []
    buf: list[str] = []
    in_fence = False
    fence_char = ""
    fence_len = 0

    for line in text.splitlines(keepends=True):
        stripped = line.strip()
        if not in_fence:
            match = _FENCE_OPEN_RE.match(stripped)
            if match:
                if buf:
                    segments.append((False, "".join(buf)))
                    buf = []
                in_fence = True
                fence_char = match.group(1)[0]
                fence_len = len(match.group(1))
                buf.append(line)
                continue
            buf.append(line)
            continue

        buf.append(line)
        if (
            stripped.startswith(fence_char * fence_len)
            and set(stripped) == {fence_char}
            and len(stripped) >= fence_len
        ):
            segments.append((True, "".join(buf)))
            buf = []
            in_fence = False

    if buf:
        segments.append((in_fence, "".join(buf)))
    return segments


def render_module_md(
    mod_name: str,
    src_dir: Path,
    pkg: griffe.Module,
    tpl: Any,
) -> str:
    mod_file = src_dir / "linexcel" / f"{mod_name}.py"
    mod = griffe.visit(
        mod_name,
        filepath=mod_file,
        code=mod_file.read_text(encoding="utf-8"),
        parent=pkg,
        docstring_parser=griffe.Parser("google"),
    )
    for member_name in [k for k, v in mod.members.items() if v.is_alias]:
        del mod.members[member_name]
    pkg[mod_name] = mod
    rendered = tpl.render(**griffe2md.prepare_context(mod, _GRIFFE_CFG))
    return rendered.strip()


def clean_markdown(
    text: str,
    src_posix: str,
    base_url: str,
    llms_by_route: dict[str, str],
) -> str:
    site_prefix = urlparse(base_url).path.rstrip("/")
    text = strip_source_folds(_TOCTREE_RE.sub("", _FM_RE.sub("", text)))
    out: list[str] = []

    def _rewrite_link(match: re.Match[str]) -> str:
        pre, href, suf = match.groups()
        if href.startswith(("http://", "https://", "mailto:", "#")):
            return match.group(0)
        path_part, _, frag = href.partition("#")
        frag_s = f"#{frag}" if frag else ""
        if path_part.startswith("/"):
            if site_prefix and path_part.startswith(site_prefix + "/"):
                res = path_part[len(site_prefix) :].lstrip("/")
            else:
                res = path_part.lstrip("/")
        else:
            joined = posixpath.join(posixpath.dirname(src_posix), path_part)
            res = posixpath.normpath(joined)
            if res == ".":
                res = ""
            elif res.startswith("./"):
                res = res[2:]
        if res.endswith(".md"):
            route = route_dir(res)
            if route in llms_by_route:
                return (
                    f"{pre}{base_url}/{md_relpath(llms_by_route[route])}{frag_s}{suf}"
                )
            return f"{pre}{base_url}/{route + '/' if route else ''}{frag_s}{suf}"
        route_clean = res.rstrip("/")
        if route_clean in llms_by_route and (res == "" or res.endswith("/")):
            return (
                f"{pre}{base_url}/{md_relpath(llms_by_route[route_clean])}{frag_s}{suf}"
            )
        return f"{pre}{base_url}/{res}{frag_s}{suf}"

    for is_fence, chunk in _split_fenced_blocks(text):
        if is_fence:
            out.append(chunk)
            continue
        chunk = _ADMONITION_OPEN_RE.sub(
            lambda m: f"**{m.group(2) or m.group(1).capitalize()}**\n\n",
            chunk,
        )
        chunk = _TAB_ITEM_RE.sub(r"\n### \1\n\n", chunk)
        chunk = _DIRECTIVE_NOISE_RE.sub("", chunk)
        chunk = re.sub(r"``([^`\n]+)``", r"`\1`", chunk)
        chunk = strip_sphinx_roles(chunk)
        out.append(_LINK_RE.sub(_rewrite_link, chunk))

    return re.sub(r"\n{3,}", "\n\n", "".join(out)).strip() + "\n"


def emit_llms(
    config_path: Path,
    docs_dir: Path,
    src_dir: Path,
    site_dir: Path,
) -> dict[str, int]:
    cfg = tomllib.loads(config_path.read_text(encoding="utf-8"))
    base_url = cfg["site_url"].rstrip("/")
    sections: dict[str, dict[str, list[str]]] = cfg["sections"]
    llms_by_route = {
        route_dir(src): src for items in sections.values() for src in items
    }

    pkg = griffe.Module("linexcel", filepath=src_dir / "linexcel" / "__init__.py")
    tpl = griffe2md.prepare_env().get_template("module.md.jinja")

    llms_lines = [
        f"# {cfg['site_name']}",
        "",
        f"> {cfg['site_description']}",
        "",
        cfg["llms_description"].strip(),
    ]
    pages_written = 0
    for sec_name, items in sections.items():
        llms_lines.extend(["", f"## {sec_name}", ""])
        for src_posix, (title, desc) in items.items():
            raw = (docs_dir / src_posix).read_text(encoding="utf-8")
            expanded = _API_DIRECTIVE_RE.sub(
                lambda m: render_module_md(m.group(2), src_dir, pkg, tpl),
                raw,
            )
            cleaned = clean_markdown(expanded, src_posix, base_url, llms_by_route)
            if not cleaned.startswith("# "):
                heading = cfg["site_name"] if src_posix == "index.md" else title
                cleaned = f"# {heading}\n\n{cleaned}"
            out_path = site_dir / md_relpath(src_posix)
            out_path.parent.mkdir(parents=True, exist_ok=True)
            out_path.write_text(cleaned, encoding="utf-8")
            pages_written += 1
            llms_lines.append(
                f"- [{title}]({base_url}/{md_relpath(src_posix)}): {desc}"
            )

    llms_text = "\n".join(llms_lines) + "\n"
    (site_dir / "llms.txt").write_text(llms_text, encoding="utf-8")
    return {
        "llms_bytes": len(llms_text.encode("utf-8")),
        "pages_written": pages_written,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    for flag in ("--config", "--docs-dir", "--src-dir", "--site-dir"):
        parser.add_argument(flag, type=Path, required=True)
    args = parser.parse_args(argv)
    emit_llms(args.config, args.docs_dir, args.src_dir, args.site_dir)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
