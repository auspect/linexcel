"""Owner-scoped, read-only Datasette views of the complete imported source index.

The SQLite database is derived from stored values, never from calculation
results or browser samples. Datasette runs in this process behind WebApp's
authentication; it does not bind a second HTTP port.
"""

from __future__ import annotations

import asyncio
import hashlib
import json
import os
import queue
import sqlite3
import tempfile
import threading
import uuid
import zipfile
from collections import OrderedDict
from concurrent.futures import Future
from contextlib import closing
from pathlib import Path
from typing import Any
from urllib.parse import quote, unquote, urlencode
from xml.etree import ElementTree as ET

from datasette.app import Datasette, PrefixedUrlString, Urls
from datasette.database import Database
from openpyxl.utils.cell import get_column_letter

from linexcel.graph_store import generation
from linexcel.lazy_store import INDEX_FILENAME, WorkbookIndex
from linexcel.web_limits import STORAGE_DATA_VIEW, storage_quota_message

DATA_VERSION = 5
MAX_GRID_COLUMNS = 512
MAX_INSTANCES = 8
#: The background copy may take minutes on a large table (ONS: 745 s); the
#: storage quota and cancellation still stop it.
BUILD_BUDGET = {"seconds": 3600, "memoryMb": 512}


def data_signature(revision: str, index_generation) -> str:
    """Identity of the Data tab copy built from one index of one revision."""
    return hashlib.sha256(
        f"{DATA_VERSION}:{revision}:{index_generation}".encode()
    ).hexdigest()


def publish_source_database(project: Path, built: Path, task: dict, metadata: dict):
    """Move a finished copy into the project under a name of its own.

    Called by the coordinator. A new name, never a replacement, so Datasette
    instances still reading the previous copy are not disturbed.
    """
    from linexcel.web import _write

    name = f"source-data-{task['id']}.sqlite"
    built.replace(project / name)
    _write(
        project / "source-data.json",
        {
            "signature": data_signature(task["revision"], task["graphGeneration"]),
            "metadata": metadata,
            "file": name,
        },
    )


def _json(value):
    return json.dumps(value, ensure_ascii=False, separators=(",", ":"), allow_nan=False)


def _sqlite_value(value):
    # Keep the exact JSON representation in cells.value_json alongside the
    # browsable SQLite scalar. SQLite has no boolean or arbitrary-size integer.
    if isinstance(value, int) and not -(2**63) <= value < 2**63:
        return str(value)
    if isinstance(value, (dict, list)):
        return _json(value)
    return value


def _value_kind(value):
    if value is None:
        return "null"
    if isinstance(value, bool):
        return "boolean"
    if isinstance(value, int):
        return "integer"
    if isinstance(value, float):
        return "number"
    if isinstance(value, str):
        return "string"
    return "json"


def _worksheet_source_cell(node, source_sha256, sheet):
    """Exclude dependency placeholders and inputs from reference workbooks."""
    provenance = node.get("sourceValueProvenance") or {}
    return (
        provenance.get("workbookSha256") == source_sha256
        and provenance.get("sheet") == sheet
        and provenance.get("cell") == node.get("cell")
        and bool(provenance.get("worksheetPart"))
    )


def build_source_database(index: Path, destination: Path, *, max_bytes: int) -> dict:
    """Stream every indexed worksheet cell into a provenance table and grids.

    A sheet wider than SQLite's useful grid width uses the complete cells table;
    it is never silently truncated. Formatting-only blanks and synthetic blank
    dependency placeholders do not become source records.
    """
    descriptor, temporary = tempfile.mkstemp(
        prefix="data-", suffix=".building", dir=destination.parent
    )
    os.close(descriptor)
    temporary_path = Path(temporary)
    try:
        with (
            WorkbookIndex(index) as source,
            closing(sqlite3.connect(temporary)) as output,
        ):
            metadata = source.meta
            output.executescript("""
                PRAGMA journal_mode=DELETE;
                PRAGMA cache_size=-8192;
                PRAGMA temp_store=FILE;
                CREATE TABLE cells (
                    sheet TEXT NOT NULL, cell TEXT NOT NULL,
                    row INTEGER NOT NULL, column INTEGER NOT NULL,
                    value, value_kind TEXT NOT NULL, value_json TEXT NOT NULL,
                    source_type TEXT, value_role TEXT, value_status TEXT,
                    number_format TEXT, source_formula TEXT, canonical_formula TEXT,
                    formula_xml_text TEXT, formula_status TEXT,
                    worksheet_part TEXT, workbook_sha256 TEXT,
                    raw_xml_value TEXT, formula_provenance TEXT,
                    value_provenance TEXT, diagnostics TEXT,
                    PRIMARY KEY (sheet, cell)
                );
                CREATE INDEX cells_position ON cells(sheet,row,column);
                CREATE TABLE source_metadata (key TEXT PRIMARY KEY,value TEXT NOT NULL);
            """)
            sheets = []
            for sequence, sheet in enumerate(metadata.get("sheets", []), 1):
                count, rows, maximum, previous_row = 0, 0, 0, None
                for node in source.sheet_cells(sheet):
                    if not _worksheet_source_cell(node, metadata.get("sha256"), sheet):
                        continue
                    count += 1
                    maximum = max(maximum, node["column"])
                    if node["row"] != previous_row:
                        rows += 1
                        previous_row = node["row"]
                table = (
                    f"sheet_{sequence:03d}" if maximum <= MAX_GRID_COLUMNS else "cells"
                )
                columns = [get_column_letter(c) for c in range(1, maximum + 1)]
                if table != "cells":
                    column_sql = ",".join(f'"{column}"' for column in columns)
                    output.execute(
                        f'CREATE TABLE "{table}" (row INTEGER PRIMARY KEY'
                        + ("," + column_sql if column_sql else "")
                        + ")"
                    )
                sheets.append(
                    {
                        "sheet": sheet,
                        "table": table,
                        "rowCount": rows,
                        "cellCount": count,
                        "columns": columns if table != "cells" else [],
                        "layout": "grid" if table != "cells" else "cells",
                    }
                )
                current_row = None
                row_values = {}

                def flush_row():
                    if table == "cells" or current_row is None:
                        return
                    present = sorted(row_values)
                    names = ",".join(f'"{get_column_letter(c)}"' for c in present)
                    placeholders = ",".join("?" for _ in present)
                    output.execute(
                        f'INSERT INTO "{table}" (row'
                        + ("," + names if names else "")
                        + ") VALUES (?"
                        + ("," + placeholders if placeholders else "")
                        + ")",
                        (current_row, *(row_values[c] for c in present)),
                    )

                for node in source.sheet_cells(sheet):
                    if not _worksheet_source_cell(node, metadata.get("sha256"), sheet):
                        continue
                    node = source.resolve_array_ownership(node)
                    value = node.get("value")
                    provenance = node.get("sourceValueProvenance") or {}
                    formula = node.get("formulaProvenance") or {}
                    output.execute(
                        "INSERT INTO cells VALUES ("
                        + ",".join("?" for _ in range(21))
                        + ")",
                        (
                            sheet,
                            node["cell"],
                            node["row"],
                            node["column"],
                            _sqlite_value(value),
                            _value_kind(value),
                            _json(value),
                            node.get("sourceDataType"),
                            provenance.get("role"),
                            provenance.get("status"),
                            node.get("numberFormat"),
                            node.get("sourceFormula"),
                            node.get("canonicalFormula"),
                            formula.get("xmlText"),
                            formula.get("status"),
                            provenance.get("worksheetPart"),
                            provenance.get("workbookSha256"),
                            provenance.get("rawXmlValue"),
                            _json(formula),
                            _json(provenance),
                            _json(node.get("diagnostics") or []),
                        ),
                    )
                    if node["row"] != current_row:
                        flush_row()
                        current_row = node["row"]
                        row_values = {}
                    if table != "cells":
                        row_values[node["column"]] = _sqlite_value(value)
                    if output.total_changes % 10000 == 0:
                        output.commit()
                        if temporary_path.stat().st_size > max_bytes:
                            raise DataLimitError
                flush_row()
                output.commit()
            result = {
                "sourceSha256": metadata.get("sha256"),
                "sheets": sheets,
                "sourceStatus": metadata.get("status", "unknown"),
                "diagnostics": metadata.get("diagnostics", []),
                "semantics": {
                    "values": "Stored input values and saved formula caches; "
                    "no recalculation.",
                    "formatting": "Excel number formats are recorded in cells; "
                    "grids show decoded values, not Excel display formatting.",
                    "coverage": "Worksheet cells retained by the structural index "
                    "with source evidence from this workbook. Formatting-only "
                    "blanks and synthetic dependency placeholders are excluded; "
                    "index diagnostics remain applicable.",
                    "coordinates": "Column names are Excel letters; row is the "
                    "original Excel row number. No header inference.",
                    "types": "cells.value_json and value_kind retain JSON types; "
                    "grids use SQLite scalars (booleans are 0/1).",
                    "formulas": "source_formula adds presentation '='; "
                    "formula_xml_text is exact decoded <f> text; canonical_formula "
                    "may be translated or normalized.",
                },
            }
            for key, value in result.items():
                output.execute(
                    "INSERT INTO source_metadata VALUES (?,?)", (key, _json(value))
                )
            output.commit()
        if temporary_path.stat().st_size > max_bytes:
            raise DataLimitError
        os.replace(temporary_path, destination)
        return result
    finally:
        temporary_path.unlink(missing_ok=True)


def _described(french: str, english: str) -> str:
    """One description in the two languages of the application.

    An instance is kept for both: `assets/datasette/base.html` shows the
    language of the page that frames it. No text of a workbook goes here.
    """
    return f'<span lang="fr">{french}</span> <span lang="en">{english}</span>'


class DataLimitError(Exception):
    """The derived source snapshot would exceed the configured storage limit."""


class SourceDatabase(Database):
    """Keep native paths for metadata, and escape Windows SQLite URI paths."""

    def connect(self, write=False):
        if os.name != "nt":
            return super().connect(write=write)
        assert not write and not self.is_mutable
        connection = sqlite3.connect(
            "file:" + quote(str(self.path), safe="/:") + "?immutable=1",
            uri=True,
            check_same_thread=False,
        )
        self._all_file_connections.append(connection)
        return connection


class MountedUrls(Urls):
    """Datasette 0.65 may hand request.path back to its base_url helper."""

    def path(self, path, format=None):
        if path.startswith(self.ds.setting("base_url")):
            path = PrefixedUrlString(path)
        return super().path(path, format=format)


class InternalDatabase(Database):
    """Own Datasette's internal memory connections and its write worker.

    Datasette 0.65 closes file connections, but its internal writer otherwise
    waits forever and retains the database after a project leaves our cache.
    Keep its writes serialized while making their admission and shutdown atomic.
    """

    _STOP = object()

    def __init__(self, ds, *, memory_name):
        super().__init__(ds, memory_name=memory_name)
        self._jobs = queue.Queue()
        self._state_lock = threading.Lock()
        self._close_lock = threading.Lock()
        self._connections = []
        self._closing = False
        self._closed = False

    def connect(self, write=False):
        # Named memory databases use check_same_thread=False in Datasette.
        # Readers are joined before close(), and the writer is joined below.
        with self._state_lock:
            if self._closed:
                raise RuntimeError("The internal database is closed")
            connection = super().connect(write=write)
            self._connections.append(connection)
            return connection

    async def execute_write_fn(self, fn, block=True):
        pending = Future()
        with self._state_lock:
            if self._closing:
                raise RuntimeError("The internal database is closing")
            if self._write_thread is None:
                self._write_thread = threading.Thread(
                    target=self._execute_writes,
                    name="linexcel-datasette-writer",
                    daemon=True,
                )
                self._write_thread.start()
            pending.set_running_or_notify_cancel()
            self._jobs.put((fn, pending))
        # Every accepted job completes before shutdown. Cancelling its HTTP
        # caller must not cancel the concurrent Future or discard queued writes.
        return await asyncio.wrap_future(pending) if block else uuid.uuid4()

    def _execute_writes(self):
        connection = None
        connection_error = None
        try:
            try:
                connection = self.connect(write=True)
                self.ds._prepare_connection(connection, self.name)
            except Exception as error:
                connection_error = error
            while True:
                job = self._jobs.get()
                if job is self._STOP:
                    return
                fn, pending = job
                try:
                    if connection_error is not None:
                        raise connection_error
                    result = fn(connection)
                except Exception as error:
                    pending.set_exception(error)
                else:
                    pending.set_result(result)
        finally:
            if connection is not None:
                connection.close()

    def close(self):
        with self._close_lock:
            with self._state_lock:
                if self._closed:
                    return
                if not self._closing:
                    self._closing = True
                    self._jobs.put(self._STOP)
                writer = self._write_thread
            if writer is not None:
                writer.join(timeout=10)
                if writer.is_alive():
                    raise RuntimeError("The internal database writer did not stop")
            with self._state_lock:
                errors = []
                remaining = []
                for connection in self._connections:
                    try:
                        connection.close()
                    except Exception as error:
                        errors.append(error)
                        remaining.append(connection)
                self._connections = remaining
                self._closed = not remaining
            if errors:
                raise ExceptionGroup("Could not close internal connections", errors)


class EmbeddedDatasette(Datasette):
    def add_database(self, db, name=None, route=None):
        if name == "_internal":
            db = InternalDatabase(self, memory_name=db.memory_name)
        return super().add_database(db, name=name, route=route)

    @property
    def urls(self):
        return MountedUrls(self)


class DataBrowser:
    """A small in-process Datasette cache, confined to authenticated projects."""

    def __init__(self, store):
        self.store = store
        self._lock = threading.RLock()
        self._instances: OrderedDict[tuple, Any] = OrderedDict()
        self._closed = False
        self._loop = asyncio.new_event_loop()
        self._thread = threading.Thread(target=self._loop.run_forever, daemon=True)
        self._thread.start()

    def close(self):
        errors = []
        with self._lock:
            self._closed = True
            remaining = OrderedDict()
            for key, instance in self._instances.items():
                try:
                    self._close_instance(instance)
                except Exception as error:
                    errors.append(error)
                    remaining[key] = instance
            # Retain failed shutdowns so a repeated close can finish cleanup.
            self._instances = remaining
            if not self._loop.is_closed():
                self._loop.call_soon_threadsafe(self._loop.stop)
            self._thread.join(timeout=10)
            if self._thread.is_alive():
                errors.append(RuntimeError("The data browser event loop did not stop"))
            elif not self._loop.is_closed():
                self._loop.close()
        if errors:
            raise ExceptionGroup("Could not completely close the data browser", errors)

    def invalidate(self, owner: str, project_id: str):
        with self._lock:
            for key in list(self._instances):
                if key[:2] == (owner, project_id):
                    self._close_instance(self._instances[key])
                    del self._instances[key]

    @staticmethod
    def _close_instance(instance):
        errors = []
        try:
            instance.executor.shutdown(wait=True)
        except Exception as error:
            errors.append(error)
        for database in instance.databases.values():
            try:
                database.close()
            except Exception as error:
                errors.append(error)
        if errors:
            raise ExceptionGroup("Could not completely close Datasette", errors)

    def _build_state(
        self, owner: str, project_id: str, revision: str, index_generation, retry
    ) -> dict:
        """State of the background copy for this index; starts it if needed."""
        builds = sorted(
            (
                task
                for task in self.store.tasks.values()
                if task["owner"] == owner
                and task["projectId"] == project_id
                and task["operation"] == "build_data"
                and task["revision"] == revision
                and task.get("graphGeneration") == index_generation
            ),
            key=lambda task: task["createdAt"],
        )
        latest = builds[-1] if builds else None
        state = {
            "available": False,
            "presentationAvailable": False,
            "sheets": [],
            "revision": revision,
        }
        if latest is not None and latest["status"] in {"queued", "running"}:
            return {**state, "state": "building", "taskId": latest["id"]}
        if latest is not None and latest["status"] == "cancelled" and not retry:
            # The user's own cancel is not a failure: no reason to show.
            return {**state, "state": "cancelled", "taskId": latest["id"]}
        if latest is not None and latest["status"] != "succeeded" and not retry:
            error = latest.get("error") or {}
            return {
                **state,
                "state": "failed",
                "taskId": latest["id"],
                "error": error.get("message") or latest["status"],
            }
        from linexcel.web import APIError

        try:
            task = self.store.submit(
                owner,
                project_id,
                "build_data",
                None,
                dict(BUILD_BUDGET),
                force=latest is not None,
            )
        except APIError as exc:
            if exc.status != 413:
                raise
            # Storage is already full: the tab says so in its own words, and
            # Refresh data asks again once space is freed (F22).
            return {
                **state,
                "state": "failed",
                "error": storage_quota_message(
                    self.store.config.max_storage_mb, STORAGE_DATA_VIEW
                ),
            }
        return {**state, "state": "building", "taskId": task["id"]}

    def _discard_stale(self, owner, project_id, path, signature, current):
        """Close instances and delete copies of earlier builds of this project."""
        for key in list(self._instances):
            if key[:2] == (owner, project_id) and key[2] != signature:
                self._close_instance(self._instances[key])
                del self._instances[key]
        for stale in path.glob("source-data*.sqlite"):
            if stale.name != current:
                try:
                    stale.unlink()
                except OSError:
                    pass  # Still open elsewhere; removed on a later opening.

    def _snapshot(
        self, owner: str, project_id: str, retry: bool = False
    ) -> tuple[Path | None, dict]:
        from linexcel.web import APIError, _read

        path = self.store.project_path(owner, project_id)
        project = _read(path / "project.json")
        if self.store._revision(path) != project["revision"]:
            raise APIError(409, "Sources modifiées ; importez une nouvelle version")
        if project["filename"].lower().endswith((".xla", ".xlam")):
            return None, {
                "available": False,
                "reason": "macro_only",
                "sheets": [],
                "revision": project["revision"],
            }
        index = path / INDEX_FILENAME
        if not index.is_file():
            raise self.store.missing_index_error(
                owner, project_id, "Importez le classeur avant de parcourir les données"
            )
        index_generation = generation(index)
        signature = data_signature(project["revision"], index_generation)
        stamp_path = path / "source-data.json"
        saved: dict[str, Any] = _read(stamp_path) if stamp_path.exists() else {}
        name = saved.get("file")
        destination = path / name if isinstance(name, str) else None
        if (
            saved.get("signature") != signature
            or destination is None
            or not destination.is_file()
        ):
            # The copy is built by a worker task, never inside this request:
            # it read every indexed cell under the coordinator lock and froze
            # every other request for its whole duration (F18).
            return None, self._build_state(
                owner, project_id, project["revision"], index_generation, retry
            )
        self._discard_stale(owner, project_id, path, signature, destination.name)
        prefix = f"{self.store.config.mount_path}/api/projects/{project_id}/datasette"
        metadata = dict(saved["metadata"])
        metadata.update(
            available=True,
            presentationAvailable=True,
            revision=project["revision"],
            url=prefix + "/source",
            cellsUrl=prefix + "/source/cells",
        )
        metadata["sheets"] = [
            {
                **sheet,
                "url": prefix
                + "/source/"
                + quote(sheet["table"])
                + (
                    "?" + urlencode({"sheet__exact": sheet["sheet"]})
                    if sheet["layout"] == "cells"
                    else ""
                ),
            }
            for sheet in metadata["sheets"]
        ]
        return destination, {"signature": signature, **metadata}

    def metadata(self, owner: str, project_id: str, retry: bool = False) -> dict:
        with self._lock, self.store.lock:
            _, metadata = self._snapshot(owner, project_id, retry)
            metadata.pop("signature", None)
            return metadata

    def presentation(
        self,
        owner: str,
        project_id: str,
        sheet: str,
        *,
        row=1,
        column=1,
        rows=60,
        columns=20,
    ) -> dict:
        """Return a static source worksheet window behind the same owner check."""
        from linexcel.excel_presentation import (
            PresentationLimitError,
            SheetSourceUnavailableError,
            sheet_presentation,
        )
        from linexcel.lazy_store import file_sha256
        from linexcel.web import APIError, _read

        with self._lock, self.store.lock:
            path = self.store.project_path(owner, project_id)
            project = _read(path / "project.json")
            if self.store._revision(path) != project["revision"]:
                raise APIError(409, "Sources modifiées ; importez une nouvelle version")
            if project["filename"].lower().endswith((".xla", ".xlam")):
                raise APIError(409, "Cet add-in ne contient pas de feuille de calcul")
            index = path / INDEX_FILENAME
            if not index.is_file():
                raise self.store.missing_index_error(
                    owner,
                    project_id,
                    "Importez le classeur avant de parcourir les données",
                )
            before = generation(index)
            with WorkbookIndex(index) as source:
                source_sha = source.meta.get("sha256")
                partial = any(
                    detail.get("name") == sheet and detail.get("status") != "complete"
                    for detail in source.meta.get("sheetDetails", [])
                )
            if file_sha256(path / "workbook.xlsx") != source_sha:
                raise APIError(409, "Sources modifiées ; importez une nouvelle version")
            try:
                result = sheet_presentation(
                    path / "workbook.xlsx",
                    path / INDEX_FILENAME,
                    sheet,
                    row=row,
                    column=column,
                    rows=rows,
                    columns=columns,
                )
            except SheetSourceUnavailableError as exc:
                raise APIError(409, str(exc)) from None
            except KeyError:
                raise APIError(404, "Feuille introuvable") from None
            except PresentationLimitError as exc:
                raise APIError(413, str(exc)) from None
            except (ValueError, OSError, zipfile.BadZipFile, ET.ParseError):
                if partial:
                    # The import already found this sheet damaged (F22).
                    raise APIError(
                        409,
                        "Cette feuille n’a été lue que partiellement à l’import "
                        "(voir Diagnostics) : sa présentation est indisponible. "
                        "Les autres feuilles restent consultables.",
                    ) from None
                raise APIError(400, "Présentation de la feuille indisponible") from None
            if (
                self.store._revision(path) != project["revision"]
                or generation(index) != before
                or result.get("sourceSha256") != source_sha
            ):
                # Shown alone by the interface: say that a retry can help.
                raise APIError(
                    409,
                    "Sources modifiées pendant la lecture ; "
                    "réessayez avec Afficher la zone.",
                )
            return {"available": True, "revision": project["revision"], **result}

    def request(
        self,
        owner: str,
        project_id: str,
        method: str,
        path: str,
        query: str,
        *,
        origin: str = "http://localhost",
    ):
        from linexcel.web import APIError

        # Keep introspection, plugin endpoints, actor management and other
        # database names outside this read-only, per-project view.
        if method not in {"GET", "HEAD"}:
            raise APIError(405, "La vue des données est en lecture seule")
        decoded = unquote(path)
        if any(part in {".", ".."} for part in decoded.split("/")) or "\\" in decoded:
            raise APIError(404, "Ressource Datasette introuvable")
        if not (
            path in {"", "/", "/source", "/source.json"}
            or path.startswith(("/source/", "/-/static/"))
        ):
            raise APIError(404, "Ressource Datasette introuvable")
        if len(query) > 8192:
            raise APIError(400, "Recherche Datasette trop longue")
        with self._lock, self.store.lock:
            if self._closed:
                raise APIError(503, "La vue des données est fermée")
            database, metadata = self._snapshot(owner, project_id)
            if database is None and metadata.get("state") == "building":
                raise APIError(409, "Vue des données en préparation ; réessayez")
            if database is None and metadata.get("state") == "cancelled":
                raise APIError(
                    409,
                    "Préparation de la vue des données annulée. "
                    "Actualiser les données la relance.",
                )
            if database is None and metadata.get("state") == "failed":
                raise APIError(
                    409, "Vue des données indisponible : " + metadata["error"]
                )
            if database is None:
                raise APIError(
                    409, "Cet add-in contient des sources VBA, sans vue de données"
                )
            key = (owner, project_id, metadata["signature"])
            existing = self._instances.get(key)
            if existing is not None and existing.databases["_internal"]._closing:
                # A previous shutdown may have timed out. Retry it before
                # replacing the instance; never reuse its stopped executor.
                self._close_instance(existing)
                del self._instances[key]
            if key not in self._instances:
                if len(self._instances) >= MAX_INSTANCES:
                    oldest = next(iter(self._instances))
                    self._close_instance(self._instances[oldest])
                    del self._instances[oldest]
                # Titles are plain text, in English where they do not name a
                # sheet: the template holds their French.
                tables = {
                    sheet["table"]: {
                        "title": sheet["sheet"],
                        "description_html": _described(
                            "Lignes Excel et valeurs enregistrées de la feuille. "
                            "Aucun recalcul.",
                            "Excel rows and saved values of the sheet. "
                            "No recalculation.",
                        ),
                    }
                    for sheet in metadata["sheets"]
                    if sheet["layout"] == "grid"
                }
                tables["cells"] = {
                    "title": "All cells",
                    "description_html": _described(
                        "Cellules sources et valeurs enregistrées, avec formules "
                        "et provenance. Les formats Excel sont décrits, pas "
                        "reproduits.",
                        "Source cells and saved values, with formulas and "
                        "provenance. Excel formats are described, not "
                        "reproduced.",
                    ),
                }
                tables["source_metadata"] = {
                    "title": "Import metadata",
                    "description_html": _described(
                        "Ce que l’import a noté du classeur : empreinte, "
                        "feuilles, diagnostics.",
                        "What the import recorded of the workbook: hash, "
                        "sheets, diagnostics.",
                    ),
                }
                instance = EmbeddedDatasette(
                    immutables=[str(database)],
                    metadata={
                        "title": "Excel data",
                        "description_html": _described(
                            "Données enregistrées, en lecture seule. Aucune "
                            "formule ni macro exécutée.",
                            "Saved data, read only. No formula or macro is run.",
                        ),
                        "databases": {
                            "source": {
                                "title": "Workbook data",
                                "description": "SHA-256 " + metadata["sourceSha256"],
                                "tables": tables,
                            }
                        },
                    },
                    settings={
                        "base_url": metadata["url"].removesuffix("source"),
                        "allow_download": False,
                        "default_allow_sql": False,
                        "default_page_size": 50,
                        "max_returned_rows": 200,
                        "sql_time_limit_ms": 1000,
                        "num_sql_threads": 2,
                        "truncate_cells_html": 80,
                        "default_cache_ttl": 0,
                    },
                    cache_headers=False,
                    # Datasette's pages in the colours, the type and the language of
                    # the application: assets/datasette/base.html.
                    template_dir=str(Path(__file__).parent / "assets" / "datasette"),
                )
                # A stable public name avoids leaking the file name/path and
                # ensures each instance contains only its project's source DB.
                instance.remove_database(Path(database).stem)
                instance.add_database(
                    SourceDatabase(instance, path=str(database), is_mutable=False),
                    name="source",
                    route="source",
                )
                self._instances[key] = instance
            instance = self._instances[key]
            self._instances.move_to_end(key)
            route = origin + instance.setting("base_url").rstrip("/") + (path or "/")
            if query:
                route += "?" + query
            pending = asyncio.run_coroutine_threadsafe(
                instance.client.request(method, route, avoid_path_rewrites=True),
                self._loop,
            )
            try:
                response = pending.result(timeout=30)
            except TimeoutError:
                pending.cancel()
                raise APIError(
                    504, "Délai dépassé pendant la lecture des données"
                ) from None
            headers = [
                (name, value)
                for name, value in response.headers.items()
                if name.lower() in {"content-type", "location", "content-disposition"}
            ]
            return response.status_code, headers, response.content
