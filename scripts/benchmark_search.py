"""Time the workspace search of a long ledger: typing, another cell, deep pages.

    uv run --extra screenshots python scripts/benchmark_search.py
    uv run --extra screenshots python scripts/benchmark_search.py --source ../main/src

Builds a ledger ("Revenue n" in A, numbers in B and C, a formula in D), imports
it into a disposable `linexcel serve`, types "Revenue" in the list of cells at
250 ms a letter and, as soon as the last letter is in, opens another cell. Then
times searches alone and deep pages of the cells that match "1". ``--source``
measures another checkout with the same script and browser, also one whose list
of cells is the Nodes tab. Prints one JSON object; exits 1 when a
``--max-*`` limit given on the command line is passed.
"""

from __future__ import annotations

import argparse
import io
import json
import sys
import tempfile
import threading
import time
import urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def ledger(rows: int) -> bytes:
    from openpyxl import Workbook

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Ledger"
    sheet.append(["Line", "Quantity", "Price", "Amount"])
    for n in range(1, rows + 1):
        sheet.append([f"Revenue {n}", n, round(n * 1.25, 2), f"=B{n + 1}*C{n + 1}"])
    out = io.BytesIO()
    workbook.save(out)
    return out.getvalue()


def serve(directory: Path):
    from socketserver import ThreadingMixIn
    from wsgiref.simple_server import WSGIRequestHandler, WSGIServer, make_server

    from linexcel.web import create_app

    class Server(ThreadingMixIn, WSGIServer):
        daemon_threads = True

    class Handler(WSGIRequestHandler):
        def log_message(self, format, *args):
            pass

    app = create_app(directory, resolve_user=lambda environ: "bench")
    server = make_server("127.0.0.1", 0, app, Server, Handler)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    return app, server, f"http://127.0.0.1:{server.server_port}"


def call(url: str, method="GET", body=None, headers=None):
    request = urllib.request.Request(
        url, data=body, method=method, headers=headers or {}
    )
    with urllib.request.urlopen(request, timeout=600) as response:
        return json.loads(response.read())


def upload(url: str, data: bytes) -> str:
    with urllib.request.urlopen(url) as response:
        response.read()
    manifest = {"workbook": {"name": "ledger.xlsx", "size": len(data)}}
    origin = {"Origin": url, "Content-Type": "application/json"}
    session = call(url + "/api/uploads", "POST", json.dumps(manifest).encode(), origin)[
        "upload"
    ]["id"]
    call(
        f"{url}/api/uploads/{session}/files/0",
        "PUT",
        data,
        {**origin, "Content-Type": "application/octet-stream", "X-Upload-Offset": "0"},
    )
    done = call(f"{url}/api/uploads/{session}/complete", "POST", b"{}", origin)
    while True:
        task = call(f"{url}/api/tasks/{done['task']['id']}")["task"]
        if task["status"] not in {"queued", "running"}:
            break
        time.sleep(0.1)
    if task["status"] != "succeeded":
        raise SystemExit(f"Import failed: {task['error']}")
    return done["project"]["id"]


def typing(url: str, project: str, delay: int) -> dict:
    import os

    from playwright.sync_api import sync_playwright

    with sync_playwright() as driver:
        browser = driver.chromium.launch(
            channel=os.environ.get("LINEXCEL_BROWSER_CHANNEL") or None
        )
        page = browser.new_page(viewport={"width": 1440, "height": 900})
        sent: list[str] = []
        page.on(
            "request",
            lambda r: sent.append(r.url) if "/nodes?" in r.url else None,
        )
        page.goto(f"{url}/?project={project}")
        page.locator("#tab-nodes, #graph-list-mode").first.click()
        page.locator("#node-list [data-node]").first.wait_for()
        sent.clear()
        started = time.perf_counter()
        page.locator("#search").press_sequentially("Revenue", delay=delay)
        typed = time.perf_counter()
        # What opening another cell asks the server for, while searches run.
        opened = page.evaluate(
            """async project => {
              const from = performance.now(), base = `api/projects/${project}/`;
              const id = encodeURIComponent('Ledger!D12');
              await (await fetch(base + 'node?nodeId=' + id)).json();
              await (await fetch(base + 'neighborhood?depth=1&limit=200&nodeId=' + id)).json();
              return (performance.now() - from) / 1000;
            }""",
            project,
        )
        # The count says when the list loads, in every version of the page; the
        # last letter is searched for only after a pause.
        deadline = time.monotonic() + 300
        while not any("q=Revenue&" in url + "&" for url in sent):
            if time.monotonic() > deadline:
                raise SystemExit("The page never searched for the whole word")
            page.wait_for_timeout(20)
        page.wait_for_function(
            """() => document.querySelector('#node-list [data-node]:enabled')
              && !/Chargement|Loading/.test(
                document.querySelector('#node-count').textContent)""",
            timeout=300_000,
        )
        ready = time.perf_counter()
        count = page.locator("#node-count").inner_text()
        browser.close()
    return {
        "searchesSent": len(sent),
        "listReadyAfterFirstLetterSeconds": round(ready - started, 2),
        "listReadyAfterLastLetterSeconds": round(ready - typed, 2),
        "otherCellSeconds": round(opened, 2),
        "count": count,
    }


def main() -> int:
    parser = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter
    )
    parser.add_argument("--source", type=Path, default=ROOT / "src")
    parser.add_argument("--rows", type=int, default=20_000)
    parser.add_argument("--delay-ms", type=int, default=250)
    parser.add_argument("--offsets", type=int, nargs="*", default=[10_000, 40_000])
    parser.add_argument("--queries", nargs="*", default=["R", "Revenue", "e", "1", "0"])
    parser.add_argument("--max-typing", type=float, help="seconds after last letter")
    parser.add_argument("--max-other-cell", type=float, help="seconds")
    parser.add_argument("--max-deep-page", type=float, help="seconds")
    args = parser.parse_args()
    if not (args.source / "linexcel").is_dir():
        # The installed linexcel would be measured under the name of another.
        parser.error(f"no linexcel package in {args.source}")
    sys.path.insert(0, str(args.source.resolve()))

    import linexcel
    from linexcel.lazy_store import INDEX_FILENAME, graph_page

    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as folder:
        app, server, url = serve(Path(folder))
        try:
            project = upload(url, ledger(args.rows))
            index = next(Path(folder).glob(f"*/projects/{project}/{INDEX_FILENAME}"))

            def timed(query: str, offset: int) -> dict:
                started = time.perf_counter()
                page = graph_page(index, query=query, offset=offset)["pagination"]
                return {
                    "seconds": round(time.perf_counter() - started, 2),
                    "total": page["total"],
                    "partial": page.get("partial"),
                }

            report = {
                "source": str(Path(linexcel.__file__).parent),
                "rows": args.rows,
                "alone": {query: timed(query, 0) for query in args.queries},
                "deepPages": {str(o): timed("1", o) for o in args.offsets},
                "typing": typing(url, project, args.delay_ms),
            }
        finally:
            server.shutdown()
            server.server_close()
            app.close()
    print(json.dumps(report, indent=1, ensure_ascii=False))
    deepest = max((p["seconds"] for p in report["deepPages"].values()), default=0)
    passed = [
        (args.max_typing, report["typing"]["listReadyAfterLastLetterSeconds"]),
        (args.max_other_cell, report["typing"]["otherCellSeconds"]),
        (args.max_deep_page, deepest),
    ]
    return int(any(limit is not None and value > limit for limit, value in passed))


if __name__ == "__main__":
    raise SystemExit(main())
