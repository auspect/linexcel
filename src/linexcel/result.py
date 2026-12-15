"""High-level API, usable as a library (marimo, Jupyter, scripts).

Minimal example, without backend or AI key:

    from linexcel import analyze
    result = analyze("my_workbook.xlsx")
    result                      # interactive graph in marimo
    result.save_html("out.html")
    print(result.stats)

AI documentation is optional. Pick a provider explicitly (no default):

    result.document(base_url="http://localhost:11434/v1", model="qwen3.8")
"""

from __future__ import annotations

import json
import uuid
from collections.abc import Mapping, Sequence
from pathlib import Path
from typing import TYPE_CHECKING, Any, BinaryIO, TextIO, cast

from linexcel.analyzer import analyze_workbook
from linexcel.execution import ExecutionPolicy
from linexcel.limits import validate_limits
from linexcel.viewer import render_html, wrap_iframe

if TYPE_CHECKING:  # aidoc stays lazily imported at runtime
    from linexcel.aidoc import ProviderLike, TokenUsage

Source = str | Path | bytes | bytearray | BinaryIO
# Covariant containers: callers commonly hold a list[Path] / dict[str, list[Path]].
Screenshots = Sequence[str | Path] | Mapping[str, Sequence[str | Path]]


def _write_json(out: TextIO, value: Any, indent: int | None, level: int = 0) -> None:
    """Write ``json.dumps(value)`` as it would read, element by element.

    The graph, its lists and its metadata are opened here, and each element
    below them is encoded on its own. ``json.dump`` would stream too, but from
    Python 3.13 only ``json.dumps`` encodes indented text in C: ``json.dump``
    took four times as long on a graph of 30,000 nodes.
    """
    keyed = isinstance(value, dict) and all(isinstance(key, str) for key in value)
    if level >= 2 or not value or not (keyed or isinstance(value, list)):
        text = json.dumps(value, ensure_ascii=False, indent=indent, default=str)
        # JSON escapes a newline inside a string: each one in the text indents.
        out.write(text.replace("\n", "\n" + " " * (indent * level)) if indent else text)
        return
    inner = "" if indent is None else "\n" + " " * (indent * (level + 1))
    items = value.items() if keyed else enumerate(value)
    out.write("{" if keyed else "[")
    for index, (key, item) in enumerate(items):
        out.write(("," if indent is not None else ", ") if index else "")
        out.write(inner)
        if keyed:
            out.write(json.dumps(key, ensure_ascii=False) + ": ")
        _write_json(out, item, indent, level + 1)
    out.write(inner[: len(inner) - (indent or 0)] + ("}" if keyed else "]"))


def _first_shot(shots: str | Path | Sequence[str | Path]) -> str | Path | None:
    """The image standing for one sheet, whether it came alone or in a list.

    A lone ``str`` is a path, not a sequence of characters: indexing it would
    hand the model the letter ``C`` of ``C:\\shots\\Sales.png``.
    """
    if isinstance(shots, (str, Path)):
        return shots
    listed = list(shots)
    return listed[0] if listed else None


def _read_source(source: Source, filename: str | None) -> tuple[bytes, str]:
    """Normalize path / bytes / file object into (bytes, filename)."""
    if isinstance(source, (bytes, bytearray)):
        return bytes(source), filename or "workbook.xlsx"
    if isinstance(source, (str, Path)):
        path = Path(source)
        return path.read_bytes(), filename or path.name
    if hasattr(source, "read"):
        data = source.read()
        if not isinstance(data, (bytes, bytearray)):
            raise TypeError("Stream must be opened in binary mode ('rb').")
        name = filename or getattr(source, "name", None) or "workbook.xlsx"
        return bytes(data), Path(str(name)).name
    raise TypeError("source must be a path, bytes, or a binary file object.")


def read_macros(source: Source, filename: str | None = None) -> dict[str, Any]:
    """Read decoded VBA modules, procedures and provenance, without execution.

    Accepts OOXML macro workbooks/add-ins and legacy OLE XLA files. This
    extracts source only; use :func:`analyze` for a graph. A legacy XLA graph
    explicitly omits worksheet values and calculation.
    """
    from linexcel.macros import read_macro_project, valid_excel_header

    data, name = _read_source(source, filename)
    if not valid_excel_header(data[:8], name):
        raise ValueError("Expected an OOXML workbook/add-in or an OLE .xla file")
    return read_macro_project(data, name)


def analyze(
    source: Source,
    filename: str | None = None,
    *,
    verbose: bool = False,
    refs_dir: str | Path | None = None,
    step_seconds: float | None = None,
    targets: Sequence[str] | None = None,
    max_cells_per_sheet: int | None = None,
    max_nodes_per_sheet: int | None = None,
    max_chain_depth: int | None = None,
    max_dense_cells: int | None = None,
    execution: ExecutionPolicy | None = None,
) -> LineageResult:
    """Analyze an Excel workbook and return a :class:`LineageResult`.

    Parameters
    ----------
    source : str | Path | bytes | binary file
        Path to the file, raw content, or file object opened in ``rb``.
    filename : str, optional
        Logical name (used for labels and VBA detection).
    verbose : bool, optional
        Print per-phase timing to stderr.
    execution : ExecutionPolicy, optional
        Default: isolated analysis with a 120-second budget and 2 GiB memory
        limit. Source reading, AI, screenshots and exports are separate.
        In isolated mode ``result.engine`` is None. Explicitly use
        ``ExecutionPolicy(isolated=False)`` for the legacy live engine without
        hard resource guarantees. Interrupted analysis returns a report whose
        ``graph['meta']['execution']['status']`` explains the incomplete result.
    step_seconds : float, optional
        Wall-clock ceiling on the step-by-step decomposition, in seconds
        (default 300). Past it, cells keep their values and lose only their
        breakdown, and a warning says so. ``None`` keeps the default; pass a
        large number to let a dense workbook finish, or a small one to get a
        report quickly.
    refs_dir : str | Path, optional
        Folder holding the workbooks this one links to, and the add-ins whose
        VBA it calls. Without it a cell reading ``'[Budget.xlsx]Annual'!B4`` is
        named but left unresolved; with it the referenced file is read and the
        reference evaluates to the value it stands for. The report states, per
        workbook, whether it was read from the folder, taken from the cache
        Excel left in the file, or not read at all.
    targets : sequence of str, optional
        Sheet-qualified cells (``["Sheet1!A1", ...]``). When given, only the
        static upstream subgraph of these cells is traced and graphed;
        the rest of the workbook is omitted from the lineage. No global
        recalculation is requested, but dynamic references or a truncated
        trace can make the engine evaluate precedents omitted from the graph.
    max_cells_per_sheet, max_nodes_per_sheet : int, optional
    max_chain_depth, max_dense_cells : int, optional
        Non-negative integers; None keeps the default and zero is a real
        ceiling. Cells bounds cache retention and formula extraction in row-major
        order per sheet (targeted mode counts traced cells and rejects an
        incomplete closure). Nodes bounds detailed formula groups, with excess
        groups aggregated in a misc node; inputs and names are additional nodes.
        Chain depth bounds only fallback precedent recovery. Dense cells controls
        admission to the dense cache reader, including external files; external
        reads also retain their separate 200,000-cell ceiling per sheet.
        These are not global limits on native engine memory, work or runtime.
    """
    validate_limits(
        max_cells_per_sheet=max_cells_per_sheet,
        max_nodes_per_sheet=max_nodes_per_sheet,
        max_chain_depth=max_chain_depth,
        max_dense_cells=max_dense_cells,
    )
    if execution is not None and not isinstance(execution, ExecutionPolicy):
        raise TypeError("execution must be an ExecutionPolicy")
    data, name = _read_source(source, filename)
    try:
        kwargs = {} if step_seconds is None else {"step_seconds": step_seconds}
        payload = analyze_workbook(
            data,
            filename=name,
            verbose=verbose,
            refs_dir=refs_dir,
            targets=list(targets) if targets else None,
            max_cells_per_sheet=max_cells_per_sheet,
            max_nodes_per_sheet=max_nodes_per_sheet,
            max_chain_depth=max_chain_depth,
            max_dense_cells=max_dense_cells,
            execution=execution,
            **kwargs,
        )
    except MemoryError:
        # This process ran out reading the worker's graph back: a limit to
        # name (linexcel.cli), not a fault of the file.
        raise
    except Exception as exc:
        # Frontière publique : transformer l'erreur brute (BadZipFile, Rust)
        # en message clair sur le vrai problème.
        from linexcel.macros import OLE_MAGIC

        legacy_addin = name.lower().endswith(".xla") and data.startswith(OLE_MAGIC)
        if not data[:4] == b"PK\x03\x04" and not legacy_addin:
            raise ValueError(
                f"{name!r} is not an Excel file (xlsx/xlsm/xlam or OLE xla). "
                "Legacy .xls is not supported — re-save it as .xlsx first."
            ) from exc
        raise ValueError(f"Could not analyze {name!r}: {exc}") from exc
    return LineageResult(
        graph=payload["graph"],
        engine=payload["engine"],
        analysis_id=payload["analysisId"],
        source_data=data,
        filename=name,
    )


class LineageResult:
    """Analysis result: deterministic graph + computation engine + renderers.

    The object is directly displayable in a notebook (``_repr_html_``) and
    exposes the JSON graph, convenience accessors, standalone HTML export,
    and optional AI documentation.
    """

    def __init__(
        self,
        graph: dict[str, Any],
        engine: Any,
        analysis_id: str | None = None,
        source_data: bytes | None = None,
        filename: str | None = None,
    ):
        self.graph = graph
        self.engine = engine
        self.analysis_id = analysis_id or uuid.uuid4().hex[:16]
        self._by_id = {n["id"]: n for n in graph.get("nodes", [])}
        self._source_data = source_data
        self._source_filename = filename or graph.get("meta", {}).get(
            "filename", "workbook.xlsx"
        )
        self._workbook_context: dict[str, Any] | None = None
        self._token_usage: TokenUsage | None = None

    # -- convenience accessors --------------------------------------------
    @property
    def nodes(self) -> list[dict[str, Any]]:
        return self.graph["nodes"]

    @property
    def edges(self) -> list[dict[str, Any]]:
        return self.graph["edges"]

    @property
    def sheets(self) -> list[str]:
        return self.graph.get("sheets", [])

    @property
    def stats(self) -> dict[str, Any]:
        return self.graph["meta"]["stats"]

    @property
    def warnings(self) -> list[str]:
        return self.graph["meta"]["warnings"]

    @property
    def workbook_context(self) -> dict[str, Any]:
        """Bounded sheet previews, comments, and layout markers.

        Context is extracted with ``openpyxl`` only; Excel or LibreOffice is
        not launched. It deliberately preserves first rows and columns rather
        than assuming a tabular header convention.
        """
        if self._workbook_context is None:
            if self.graph.get("meta", {}).get("macroOnly"):
                self._workbook_context = {
                    "sheets": [],
                    "macroOnly": True,
                    "limitations": ["Add-in worksheet context was not extracted."],
                }
                return self._workbook_context
            from linexcel.insights import extract_workbook_context

            self._workbook_context = extract_workbook_context(
                self._source_bytes(), self._source_filename
            )
        return self._workbook_context

    @property
    def token_usage(self) -> TokenUsage:
        """Tokens consumed by every :meth:`document` / :meth:`document_workbook`
        call made on this result.

        Counts come from the provider when it reports them (an
        OpenAI-compatible endpoint fills in a ``usage`` block); otherwise they
        are approximated and :attr:`TokenUsage.estimated` is set. Zero until an
        AI call is made.

            >>> result.document(provider=my_llm)          # doctest: +SKIP
            >>> print(result.token_usage)                 # doctest: +SKIP
            ~12,480 tokens (~11,120 in + ~1,360 out) over 4 request(s)
        """
        if self._token_usage is None:
            from linexcel.aidoc import TokenUsage as _TokenUsage

            self._token_usage = _TokenUsage()
        return self._token_usage

    def node(self, node_id: str) -> dict[str, Any] | None:
        """Return the node with the given id (or ``None``)"""
        return self._by_id.get(node_id)

    def find(self, text: str) -> list[dict[str, Any]]:
        """
        Nodes whose label or formula contains ``text`` (case-insensitive)
        """
        q = text.lower()
        return [
            n
            for n in self.nodes
            if q in (n.get("label", "").lower())
            or q in (n.get("formula", "") or "").lower()
        ]

    def precedents(self, node_id: str) -> list[dict[str, Any]]:
        """Nodes that feed into ``node_id``"""
        return [
            self._by_id[e["source"]]
            for e in self.edges
            if e["target"] == node_id and e["source"] in self._by_id
        ]

    def dependents(self, node_id: str) -> list[dict[str, Any]]:
        """Nodes fed by ``node_id``"""
        return [
            self._by_id[e["target"]]
            for e in self.edges
            if e["source"] == node_id and e["target"] in self._by_id
        ]

    # -- serialization -----------------------------------------------------
    def to_dict(self) -> dict[str, Any]:
        return self.graph

    def to_json(self, *, indent: int | None = None) -> str:
        return json.dumps(self.graph, ensure_ascii=False, indent=indent, default=str)

    def write_json(self, out: TextIO, *, indent: int | None = None) -> None:
        """Write the text of :meth:`to_json` to ``out``, one node at a time.

        The graph of a large workbook is then held once, as objects, and not a
        second time as text several times larger.
        """
        _write_json(out, self.graph, indent)

    def save_json(self, path: str | Path, *, indent: int | None = 1) -> Path:
        """Write the graph to ``path``, which is left untouched on failure."""
        path = Path(path)
        # A name of its own, created exclusively, in the folder of the target so
        # the rename stays atomic; open() keeps the usual file permissions.
        partial = path.with_name(f".{path.name}.{uuid.uuid4().hex}.partial")
        try:
            with partial.open("x", encoding="utf-8") as out:
                self.write_json(out, indent=indent)
            partial.replace(path)
        except BaseException:
            partial.unlink(missing_ok=True)
            raise
        return path

    def save_screenshots(
        self,
        output_dir: str | Path,
        *,
        dpi: int = 144,
        timeout: int = 180,
        per_sheet: bool = True,
    ) -> dict[str, list[Path]] | list[Path]:
        """Render the workbook to PNG using LibreOffice headless.

        Works on Linux, macOS and Windows. The optional renderer requires
        LibreOffice and ``pdftoppm`` from Poppler; both are found on ``PATH`` or
        in their standard install directory, since the Windows and macOS
        installers do not extend ``PATH``. Use :attr:`workbook_context` when
        only the non-rendered context is needed.

        By default each sheet is rendered whole, onto one image, and the result
        is a ``{sheet name: [png]}`` mapping, the shape :meth:`to_html` shows
        under each sheet in its Sheets tab:

            >>> result.save_html(                          # doctest: +SKIP
            ...     "report.html",
            ...     screenshots=result.save_screenshots("shots/"),
            ... )

        ``per_sheet=False`` returns the flat ``list[Path]`` of print pages
        instead, laid out by the workbook's own page setup; the report then
        shows them in a separate tab, since no page can be tied to a sheet.
        A mapping is also downgraded to that flat list when the renderer does
        not produce exactly one page per sheet, rather than filing images under
        sheets they may not belong to.

        Raises :class:`linexcel.insights.WorkbookRenderError` when the
        renderer is missing or fails. The message says what was not found
        and how to install it, so callers (the CLI does) can show it and
        still write the report without screenshots.
        """
        from linexcel.insights import render_workbook_screenshots

        return render_workbook_screenshots(
            self._source_bytes(),
            self._source_filename,
            output_dir,
            dpi=dpi,
            timeout=timeout,
            per_sheet=per_sheet,
        )

    # -- AI documentation (optional) --------------------------------------
    def document(
        self,
        node_ids: list[str] | None = None,
        *,
        api_key: str | None = None,
        model: str | None = None,
        base_url: str | None = None,
        provider: ProviderLike | None = None,
        language: str = "en",
        max_workers: int = 4,
        max_tokens: int | None = None,
        token_budget: int | None = None,
        validation_results: dict[str, Any] | None = None,
        specialized_review: bool = True,
    ) -> dict[str, str]:
        """Document nodes via AI from the deterministic lineage.

        Without ``node_ids``, documents all calculation nodes
        (cells, groups, VBA).

        Provider resolution (first match wins, no implicit default and no
        preferred vendor):

        1. ``provider``, a custom LLMProvider instance or callable
        2. ``base_url`` + ``model`` (or ``LINEXCEL_AI_BASE_URL`` +
           ``LINEXCEL_AI_MODEL``), for any OpenAI-compatible endpoint, local or
           hosted

        ``language`` selects the system prompt; see :data:`linexcel.i18n.LANGUAGES`.
        ``max_workers`` caps the number of concurrent requests. Nodes that fail
        are skipped with a :class:`UserWarning`; the cards that succeeded are
        still returned.

        ``specialized_review=True`` requests a draft and a separate editorial
        review from the same provider. Both requests count toward usage; the
        review is not independent factual certification. ``False`` explicitly
        opts out. Failed reviews never silently publish their draft.

        ``max_tokens`` caps output per request (approximate; provider-dependent).

        ``token_budget`` caps what the whole documentation run may cost, input
        and output tokens together. It is counted against :attr:`token_usage`,
        which spans the result's lifetime, so one ceiling covers this call and
        every earlier one. The figure to set is the total you are willing to
        pay for this workbook, not a per-node allowance. Nodes still queued when
        the budget is reached are left undocumented with a :class:`UserWarning`
        rather than silently billed; requests already in flight are allowed to
        finish, so treat the ceiling as approximate.

            >>> docs = result.document(base_url=..., token_budget=200_000)
            ... # doctest: +SKIP

        Tokens consumed are added to :attr:`token_usage`.
        Supply ``validation_results`` to retain quotation-check reports and raw
        responses, keyed by node ID. These checks do not certify general prose.
        """
        from linexcel.aidoc import document_nodes

        if node_ids is None:
            node_ids = [
                n["id"] for n in self.nodes if n.get("kind") in ("cell", "group", "vba")
            ]
        return document_nodes(
            self.graph,
            node_ids,
            model=model,
            api_key=api_key,
            base_url=base_url,
            provider=provider,
            language=language,
            max_workers=max_workers,
            usage=self.token_usage,
            max_tokens=max_tokens,
            token_budget=token_budget,
            validation_results=validation_results,
            specialized_review=specialized_review,
        )

    def document_workbook(
        self,
        *,
        api_key: str | None = None,
        model: str | None = None,
        base_url: str | None = None,
        provider: ProviderLike | None = None,
        language: str = "en",
        max_tokens: int | None = None,
        token_budget: int | None = None,
        include_context: bool = True,
        validation_results: dict[str, Any] | None = None,
        specialized_review: bool = True,
    ) -> str:
        """Document the workbook structure and calculation flow via AI.

        The response is grounded in workbook-level deterministic lineage data.
        Pass it to :meth:`to_html` or :meth:`save_html` as ``workbook_doc`` to
        display it in the viewer's separate overview tab.

        ``include_context`` adds :attr:`workbook_context` to the dossier: the
        sheet previews, cell comments, merged ranges, frozen panes and hidden
        columns, which are the same cues the sheet screenshots show. Without it
        the model sees how the workbook computes but not what it looks like, and
        describes a graph rather than a file. Set it to ``False`` to keep cell
        contents local; the lineage (formulas and their values) is sent either
        way.

        Provider resolution is the same as :meth:`document`, and tokens
        consumed are added to :attr:`token_usage`. ``max_tokens`` caps the
        output length per request (approximate; provider-dependent), while
        ``token_budget`` caps cumulative spend on this result and raises
        :class:`AiDocError` if earlier calls already exhausted it.
        By default, ``specialized_review`` makes a draft request followed by a
        separate editorial review request to the same provider. Both consume
        tokens; ``False`` opts out explicitly. An exhausted budget after the
        draft prevents the review. A complete final response already in flight
        may exceed the approximate ceiling and is retained with its usage.
        ``validation_results`` receives the quotation-check report and raw
        response under ``workbook``. No unqualified factual verdict is implied.
        """
        from linexcel.aidoc import document_workbook

        # Context needs the workbook bytes; a result rebuilt from a graph alone
        # has none, and a structural overview is better than an exception.
        context = (
            self.workbook_context
            if include_context and self._source_data is not None
            else None
        )
        return document_workbook(
            self.graph,
            model=model,
            api_key=api_key,
            base_url=base_url,
            provider=provider,
            language=language,
            usage=self.token_usage,
            max_tokens=max_tokens,
            token_budget=token_budget,
            context=context,
            validation_results=validation_results,
            specialized_review=specialized_review,
        )

    def describe_screenshots(
        self,
        screenshots: Screenshots,
        *,
        api_key: str | None = None,
        model: str | None = None,
        base_url: str | None = None,
        provider: ProviderLike | None = None,
        language: str = "en",
        max_tokens: int | None = None,
        token_budget: int | None = None,
        validation_results: dict[str, Any] | None = None,
        evidence_dir: str | Path | None = None,
    ) -> dict[str, str]:
        """Describe each sheet screenshot with a multimodal model.

        Everything else linexcel documents is grounded in the graph. A
        screenshot is the exception: its printed labels and values belong to
        the renderer's pixels. Each page is covered by native crops. The model
        returns short local quotations; the program computes their scope.
        Interpretations of layout or calculation are excluded.

        Takes what :meth:`save_screenshots` returns and gives back
        ``{sheet name: markdown}``, ready for :meth:`save_html` as
        ``screenshot_docs``. A flat list of print pages is described page by
        page, keyed by file name, since no page belongs to a single sheet.

        ``model=`` names the model that looks at the images, which is where a
        vision model is named when it differs from the writing one; provider
        resolution is otherwise :meth:`document`'s. A text-only endpoint
        raises :class:`~linexcel.aidoc.AiDocError` rather than dropping the
        picture from the request. Tokens are added to :attr:`token_usage`.
        ``validation_results`` retains complete regional evidence and raw
        responses; ``evidence_dir`` saves the exact crop bytes for review.
        """
        from linexcel.aidoc import describe_images

        if isinstance(screenshots, Mapping):
            images = dict(screenshots)
        else:
            images = {Path(shot).stem: shot for shot in screenshots}
        return describe_images(
            images,
            model=model,
            api_key=api_key,
            base_url=base_url,
            provider=provider,
            language=language,
            usage=self.token_usage,
            max_tokens=max_tokens,
            token_budget=token_budget,
            validation_results=validation_results,
            evidence_dir=evidence_dir,
        )

    # -- visualization -----------------------------------------------------
    def to_html(
        self,
        *,
        title: str | None = None,
        full_document: bool = True,
        docs: dict[str, str] | None = None,
        workbook_doc: str | None = None,
        screenshots: Screenshots | None = None,
        screenshot_docs: dict[str, str] | None = None,
        language: str = "en",
    ) -> str:
        """Standalone HTML document (Cytoscape), openable in a browser.

        If ``docs`` is provided (from :meth:`document`), AI documentation
        for each node is embedded in the detail panel. If ``workbook_doc`` is
        provided (from :meth:`document_workbook`), it is shown in a separate
        overview tab. If ``screenshots`` is provided (paths or base64), they
        are displayed in a preview tab, each under the description
        ``screenshot_docs`` carries for it (from :meth:`describe_screenshots`).
        """
        graph = self.graph
        meta = dict(graph.get("meta", {}))
        # Result built without the source bytes: drop the sheet-preview tab
        # rather than failing the whole export. Tested on the attribute rather
        # than by catching RuntimeError, which would also swallow a genuine
        # extraction failure (WorkbookRenderError subclasses it).
        meta["workbookContext"] = (
            self.workbook_context
            if self._source_data is not None
            and meta.get("execution", {}).get("status", "completed") == "completed"
            else None
        )

        if workbook_doc:
            meta["workbookDoc"] = workbook_doc

        if screenshots:
            import base64

            def _embed(s: str | Path) -> str:
                p = Path(s) if isinstance(s, (str, Path)) else None
                if p and p.exists() and p.suffix.lower() == ".png":
                    b64 = base64.b64encode(p.read_bytes()).decode("ascii")
                    return f"data:image/png;base64,{b64}"
                return str(s)

            if isinstance(screenshots, Mapping):
                # cast: isinstance() alone leaves the Sequence arm of the union
                # in play, which erases the value type.
                by_sheet = cast("Mapping[str, Sequence[str | Path]]", screenshots)
                meta["screenshots"] = {
                    name: [_embed(s) for s in s_list]
                    for name, s_list in by_sheet.items()
                }
            else:
                # Keep the identity used by describe_screenshots before paths
                # become anonymous data URIs, so page prose follows its image.
                meta["screenshotNames"] = [
                    None if str(s).startswith("data:") else Path(s).stem
                    for s in screenshots
                ]
                meta["screenshots"] = [_embed(s) for s in screenshots]

        if screenshot_docs:
            meta["screenshotDocs"] = dict(screenshot_docs)

        graph = {
            **graph,
            "meta": meta,
            "nodes": [
                {**n, "doc": docs.get(n["id"], "") if docs else ""}
                for n in graph["nodes"]
            ],
        }
        return render_html(
            graph,
            title=title or self._title(),
            full_document=full_document,
            language=language,
        )

    def save_html(
        self,
        path: str | Path,
        *,
        title: str | None = None,
        docs: dict[str, str] | None = None,
        workbook_doc: str | None = None,
        screenshots: Screenshots | None = None,
        screenshot_docs: dict[str, str] | None = None,
        language: str = "en",
    ) -> Path:
        path = path if isinstance(path, Path) else Path(path)
        path.write_text(
            self.to_html(
                title=title,
                docs=docs,
                workbook_doc=workbook_doc,
                screenshots=screenshots,
                screenshot_docs=screenshot_docs,
                language=language,
            ),
            encoding="utf-8",
        )
        return path

    def _title(self) -> str:
        return self.graph.get("meta", {}).get("filename", "Lineage Excel")

    def _source_bytes(self) -> bytes:
        if self._source_data is None:
            raise RuntimeError(
                "Workbook bytes are unavailable. Create the result with analyze()."
            )
        return self._source_data

    def _repr_html_(self) -> str:
        """Inline rendering for marimo / Jupyter (isolated iframe)."""
        return wrap_iframe(self.to_html(), height=640)

    def __repr__(self) -> str:
        s = self.stats
        return (
            f"<LineageResult {self._title()!r}: "
            f"{s['totalFormulas']} formulas, {s['totalNodes']} nodes, "
            f"{s['totalEdges']} edges, {s['vbaProcs']} VBA procs>"
        )
