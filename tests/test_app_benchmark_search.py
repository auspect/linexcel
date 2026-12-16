"""The search benchmark times pages that never set aria-busy, as main's did."""

import importlib.util
import sys
import threading
from pathlib import Path
from socketserver import ThreadingMixIn
from wsgiref.simple_server import WSGIRequestHandler, WSGIServer, make_server

import pytest

from linexcel.web import create_app

pytest.importorskip("playwright.sync_api")
SCRIPT = Path(__file__).parents[1] / "scripts/benchmark_search.py"


@pytest.mark.parametrize("busy", [True, False], ids=["aria-busy", "no-aria-busy"])
def test_the_typing_benchmark_ends_with_the_whole_word_found(tmp_path, busy):
    spec = importlib.util.spec_from_file_location("benchmark_search", SCRIPT)
    assert spec and spec.loader
    benchmark = sys.modules["benchmark_search"] = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(benchmark)
    app = create_app(tmp_path, resolve_user=lambda environ: "bench")

    def served(environ, start_response):
        if busy or environ["PATH_INFO"] != "/":
            return app(environ, start_response)
        head = []
        body = b"".join(app(environ, lambda *args: head.extend(args)))
        assert b"'aria-busy'" in body
        body = body.replace(b"'aria-busy'", b"'data-busy'")
        kept = [h for h in head[1] if h[0] not in {"Content-Length", "ETag"}]
        start_response(head[0], [*kept, ("Content-Length", str(len(body)))])
        return [body]

    class Server(ThreadingMixIn, WSGIServer):
        daemon_threads = True

    class Quiet(WSGIRequestHandler):
        def log_message(self, format, *args):
            pass

    server = make_server("127.0.0.1", 0, served, Server, Quiet)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    try:
        url = f"http://127.0.0.1:{server.server_port}"
        project = benchmark.upload(url, benchmark.ledger(30))
        found = benchmark.typing(url, project, 50)
    finally:
        server.shutdown()
        server.server_close()
        app.close()
        del sys.modules["benchmark_search"]
    # "Revenue 1" to "Revenue 30" name the three other cells of their lines.
    assert "120 sur 120" in found["count"]
    assert found["listReadyAfterLastLetterSeconds"] < 60
