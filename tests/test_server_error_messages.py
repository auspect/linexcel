"""Server error messages default to English and translate to French in the UI."""

from __future__ import annotations

import ast
import io
import json
import re
from pathlib import Path

from test_web import request

from linexcel.web import WebConfig, create_app
from linexcel.web_limits import (
    STORAGE_BACKUP,
    STORAGE_DATA_VIEW,
    STORAGE_REFUSED,
    STORAGE_STOPPED,
    STORAGE_TRANSFER,
    import_timeout_remedy,
    limit_message,
    storage_quota_message,
    upload_limit_message,
)

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "src" / "linexcel"
APP_HTML = SRC / "assets" / "app.html"

# French-only letters/punctuation or words that must not appear in default
# English server error messages.
FRENCH_LEAK = re.compile(
    r"[éèêëàâäîïôöùûüçœÉÈÊËÀÂÄÎÏÔÖÙÛÜÇŒ«»]"
    r"|\b(introuvable|invalide|requis|requise|requises|indisponible|"
    r"classeur|sauvegarde|transfert|fragment|portée|durée|mémoire|"
    r"stockage|feuille|nœud|données|opération|serveur|annulée|annulé)\b",
    re.IGNORECASE,
)


def _server_errors_fr() -> dict[str, str]:
    html = APP_HTML.read_text("utf-8")
    match = re.search(r"const SERVER_ERRORS_FR=(\{.*?\n\});", html, flags=re.DOTALL)
    assert match, "SERVER_ERRORS_FR dictionary not found in app.html"
    return json.loads(match.group(1))


def _collect_plain_errors() -> dict[str, list[str]]:
    found: dict[str, list[str]] = {}

    def scan(path: Path, spec: dict[str, int]) -> None:
        tree = ast.parse(path.read_text("utf-8"))
        for node in ast.walk(tree):
            if not isinstance(node, ast.Call):
                continue
            fn = getattr(node.func, "id", getattr(node.func, "attr", ""))
            if fn not in spec:
                continue
            idx = spec[fn]
            if len(node.args) <= idx:
                continue
            arg = node.args[idx]
            if isinstance(arg, ast.Constant) and isinstance(arg.value, str):
                found.setdefault(arg.value, []).append(f"{path.name}:{node.lineno}")

    for path in sorted(SRC.glob("web*.py")):
        scan(
            path,
            {
                "APIError": 1,
                "_error": 0,
                "WebAIError": 1,
                "missing_index_error": 2,
            },
        )
    scan(
        SRC / "lazy_store.py",
        {"InvalidCursorError": 0, "StaleCursorError": 0},
    )
    scan(SRC / "question_sources.py", {"SourceSelectionError": 0})
    scan(
        SRC / "excel_presentation.py",
        {
            "PresentationLimitError": 0,
            "SheetSourceUnavailableError": 0,
            "ValueError": 0,
        },
    )
    return found


def test_every_server_error_message_is_english_and_mapped_for_french_ui():
    messages = _collect_plain_errors()
    assert len(messages) >= 150
    translations = _server_errors_fr()

    leaks = {
        text: places for text, places in messages.items() if FRENCH_LEAK.search(text)
    }
    assert leaks == {}, f"French leaked into server error messages: {leaks}"

    missing = {
        text: places for text, places in messages.items() if text not in translations
    }
    assert missing == {}, f"Server errors missing from SERVER_ERRORS_FR: {missing}"


def test_limit_error_messages_default_to_english():
    config = WebConfig(Path("unused"), total_memory_mb=16384, max_storage_mb=4096)
    samples = [
        limit_message("timeout", config, operation="import", seconds=90),
        limit_message("timeout", config, operation="capture", seconds=3600),
        limit_message("timeout", config, operation="evaluate", seconds=45),
        limit_message("timeout", config, operation="document", seconds=600),
        limit_message("memory_limit", config, memory_mb=4608),
        limit_message("memory_limit", config, memory_mb=16384),
        limit_message("storage_limit", config),
        upload_limit_message(256),
        import_timeout_remedy(600, previous_index=True)["message"],
        import_timeout_remedy(3600, previous_index=False)["message"],
        *(
            storage_quota_message(4096, consequence)
            for consequence in (
                STORAGE_STOPPED,
                STORAGE_REFUSED,
                STORAGE_TRANSFER,
                STORAGE_BACKUP,
                STORAGE_DATA_VIEW,
            )
        ),
    ]
    for sample in samples:
        assert not FRENCH_LEAK.search(sample), sample


def test_server_api_returns_english_errors_by_default(tmp_path):
    app = create_app(tmp_path / "workspace", allow_local_import=True)
    try:
        code, body, _ = request(app, "GET", "/api/projects/not-a-valid-id")
        assert code == 404
        assert json.loads(body)["error"]["message"] == "Workbook not found"

        raw = b"not-a-zip"
        code, body, _ = request(
            app,
            "POST",
            "/api/projects/restore",
            CONTENT_TYPE="application/octet-stream",
            CONTENT_LENGTH=str(len(raw)),
            **{"wsgi.input": io.BytesIO(raw)},
        )
        assert code == 400
        assert json.loads(body)["error"]["message"] == "Invalid or incomplete backup"

        code, body, _ = request(
            app,
            "POST",
            "/api/projects/local",
            {"path": "relative/book.xlsx"},
            REMOTE_ADDR="127.0.0.1",
            HTTP_HOST="localhost:8765",
        )
        assert code == 400
        assert (
            json.loads(body)["error"]["message"] == "Absolute local file path required"
        )
    finally:
        app.close()
