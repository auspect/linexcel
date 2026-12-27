import React, { useEffect, useState, useRef } from "react";
import { AskQuestion, AskTrace } from "./ask.jsx";
import { displayValue } from "./ask-evidence.jsx";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import { countLabel, mount } from "./flow.jsx";
import "./app.css";
import "./library-search.css";
import { revisionLineageView } from './aggregation.js';
export { compressNeighborhood, revisionLineageView } from './aggregation.js';
export { mount, placeEdgeLabels, separateReciprocalEdge } from "./flow.jsx";

// A cell's coordinate. A range address already carries its sheet.
function coordinate(node) {
  const address = node.address || node.cell || "";
  return address.includes("!") ? address : [node.sheet, address].filter(Boolean).join("!");
}
// The saved value beside an occurrence, when it says more than the card's headline.
function occurrenceValue(occurrence, hit, english) {
  if (occurrence.value === undefined || occurrence.value === null || occurrence.value === hit.value) return "";
  const shown = searchText(occurrence.value, english);
  return ` · ${shown.length > 40 ? `${shown.slice(0, 40)}…` : shown}`;
}
const SEARCH_BOUNDARY_LABELS = {
  input_constant: ["Origine valide · donnée source", "Valid origin · source value"],
  unresolved_external: ["Classeur externe introuvable", "External workbook not found"],
  ambiguous_external: ["Plusieurs classeurs possibles", "Multiple workbooks are possible"],
  unsupported_reference: ["Référence non prise en charge", "Unsupported reference"],
  cache_only: ["Cache seul · source indisponible", "Cache only · source unavailable"],
  macro: ["Arrêt · macro non exécutée", "Stop · macro not executed"],
  power_query: ["Arrêt · Power Query non exécuté", "Stop · Power Query not executed"],
  cycle: ["Arrêt · cycle détecté", "Stop · cycle detected"],
  source_unavailable: ["Source indisponible", "Source unavailable"],
  source_index_incomplete: ["Index source incomplet", "Source index incomplete"],
  possible_unresolved_reader: ["Lecteur potentiel non résolu", "Possible unresolved reader"],
  depth: ["Arrêt · limite de profondeur", "Stop · depth limit"],
  node_budget: ["Arrêt · limite de nœuds", "Stop · node budget"],
  edge_budget: ["Arrêt · limite de relations", "Stop · edge budget"],
  workbook_budget: ["Arrêt · limite de classeurs", "Stop · workbook budget"],
  time_budget: ["Arrêt · limite de durée", "Stop · time budget"],
  response_bytes: ["Arrêt · limite de réponse", "Stop · response size limit"],
  link_budget: ["Arrêt · limite de liens", "Stop · link budget"],
  link_build_time: ["Arrêt · durée de construction des liens", "Stop · link build time"],
  index_rebuild_required: ["Réindexation requise", "Index rebuild required"],
};
const SEARCH_KIND_LABELS = {
  cell: ["cellule", "cell"],
  sheet: ["feuille", "sheet"],
  name: ["nom défini", "defined name"],
  table: ["tableau", "table"],
  column: ["colonne", "column"],
  formula: ["formule", "formula"],
  input: ["valeur source", "source value"],
  range: ["plage", "range"],
  boundary: ["frontière", "boundary"],
};
const SEARCH_ROLE_LABELS = {
  table_column: ["colonne déclarée", "declared column"],
  defined_name: ["nom défini", "defined name"],
  column: ["colonne", "column"],
  row_context: ["contexte de ligne", "row context"],
  row: ["étiquette de ligne", "row label"],
};
const SEARCH_STATUS_LABELS = {
  ambiguous: ["plusieurs cibles possibles", "multiple possible targets"],
  unresolved: ["cible introuvable", "target not found"],
  pinned: ["cible choisie", "chosen target"],
  resolved_by_name: ["cible trouvée par nom", "target matched by name"],
};
const SEARCH_CAP_LABELS = {
  hits: ["limite de résultats atteinte", "result limit reached"],
  // What a limit of the header reading left out, in the words of a workbook.
  header_candidate_rows: ["lignes d’en-tête lues en partie", "header rows partly read"],
  header_scan_cells: ["cellules d’en-tête lues en partie", "header cells partly read"],
  header_columns: ["colonnes d’en-tête lues en partie", "header columns partly read"],
  header_row_labels: ["libellés de ligne écartés : trop de colonnes de libellés", "row labels left out: too many label columns"],
  header_bands: ["zones d’en-tête repérées en partie", "header areas partly found"],
  header_regions: ["tableaux et fusions lus en partie", "tables and merged cells partly read"],
  header_merge_metadata_unavailable: ["métadonnées des cellules fusionnées indisponibles", "merged-cell metadata unavailable"],
  catalog_refresh_pending: ["index en cours de mise à jour", "index is updating"],
  catalog_build_failed: ["la construction du catalogue a échoué", "catalog build failed"],
  catalog_source_snapshot_failed: ["capture des classeurs source échouée", "source-workbook snapshot failed"],
  entries_per_workbook: ["limite d’entrées du classeur", "workbook entry limit"],
  entries_per_sheet: ["limite d’entrées de la feuille", "worksheet entry limit"],
  scan_entries: ["limite de balayage des entrées", "catalog scan limit"],
  numeric_cells_per_workbook: ["limite de cellules numériques du classeur", "workbook numeric-cell limit"],
  text_chars: ["texte indexé tronqué", "indexed text truncated"],
  build_seconds: ["durée de construction du catalogue atteinte", "catalog build time limit reached"],
  catalog_bytes: ["capacité de stockage du catalogue atteinte", "catalog storage limit reached"],
  stale_generation: ["catalogue modifié pendant la recherche", "catalog changed during search"],
  index_rebuild_required: ["réindexation requise", "index rebuild required"],
  page_limit: ["limite de page d’occurrences atteinte", "occurrence page limit reached"],
  query_ms: ["durée maximale de recherche atteinte", "search time limit reached"],
  response_bytes: ["taille maximale de réponse atteinte", "response size limit reached"],
  lineage_nodes: ["limite de cellules atteinte", "cell limit reached"],
  lineage_depth: ["profondeur maximale atteinte", "maximum depth reached"],
  depth: ["limite de profondeur atteinte", "depth limit reached"],
  node_budget: ["limite de nœuds de lignage atteinte", "lineage node limit reached"],
  edge_budget: ["limite de relations de lignage atteinte", "lineage relationship limit reached"],
  workbook_budget: ["limite de classeurs de lignage atteinte", "lineage workbook limit reached"],
  time_budget: ["durée maximale du lignage atteinte", "lineage time limit reached"],
  link_budget: ["limite de liens atteinte", "link limit reached"],
  link_build_time: ["durée de construction des liens atteinte", "link build time limit reached"],
  source_index_incomplete: ["index source incomplet", "source index incomplete"],
  external_facts_rebuild_required: ["reconstruction des liens externes requise", "external-link rebuild required"],
};
// The limit behind each of these stops, under its name in `library/status`, with what it counts. The
// application has no setting for them: the program that runs the server sets them (`catalog_limits`).
const SEARCH_CAP_LIMITS = {
  hits: ["hits", "", ""],
  header_candidate_rows: ["header_candidate_rows", "par feuille", "per sheet"],
  header_scan_cells: ["header_scan_cells", "par feuille", "per sheet"],
  header_columns: ["header_columns", "par feuille", "per sheet"],
  header_row_labels: ["header_row_labels", "par en-tête", "per header"],
  header_bands: ["header_bands", "par feuille", "per sheet"],
  header_regions: ["header_regions", "par feuille", "per sheet"],
  entries_per_workbook: ["entries_per_workbook", "", ""],
  scan_entries: ["scan_entries", "", ""],
  numeric_cells_per_workbook: ["numeric_cells_per_workbook", "", ""],
  text_chars: ["text_chars", "caractères", "characters"],
  build_seconds: ["build_seconds", "s", "s"],
  link_build_time: ["build_seconds", "s", "s"],
  catalog_bytes: ["catalog_bytes", "Mio", "MiB", 1048576],
  response_bytes: ["response_bytes", "Mio", "MiB", 1048576],
  query_ms: ["query_ms", "s", "s", 1000],
  time_budget: ["lineage_ms", "s", "s", 1000],
  lineage_nodes: ["lineage_nodes", "", ""],
  node_budget: ["lineage_nodes", "", ""],
  lineage_depth: ["lineage_depth", "", ""],
  depth: ["lineage_depth", "", ""],
  edge_budget: ["lineage_edges", "", ""],
  workbook_budget: ["lineage_workbooks", "", ""],
  link_budget: ["lineage_links", "", ""],
};
const SEARCH_BUDGET_LABELS = {
  limit: ["cellules", "cells"],
  nodes: ["cellules", "cells"],
  edges: ["relations", "relationships"],
  workbooks: ["classeurs", "workbooks"],
  depth: ["profondeur", "depth"],
  milliseconds: ["millisecondes", "milliseconds"],
  responseBytes: ["octets de réponse", "response bytes"],
  readerSamples: ["liens lecteurs détaillés", "reader links detailed"],
  unresolvedReaderSamples: ["liens lecteurs non résolus détaillés", "unresolved reader links detailed"],
  connections: ["classeurs ouverts simultanément", "workbooks open at once"],
};

function searchText(value, english) {
  if (Array.isArray(value)) return value[english ? 1 : 0];
  if (value && typeof value === "object") return JSON.stringify(value);
  // Saved numbers read as Excel shows them: 6600, not 6600.000000000001.
  if (typeof value === "number") return displayValue(value);
  return value == null ? "" : String(value);
}

function provenanceLabel(value, english) {
  const labels = {
    saved_input: ["valeur saisie", "saved input"],
    saved_cache: ["cache enregistré · non recalculé", "saved cache · not recalculated"],
    calculated: ["valeur calculée", "calculated value"],
    formula: ["résultat de formule enregistré", "saved formula result"],
  };
  return searchText(labels[value] || ["origine enregistrée", "saved provenance"], english);
}

function workspaceNodeId(hit) {
  if (!hit) return null;
  if (hit.sheet && hit.address) {
    const quoted = /^[A-Za-z_][A-Za-z_0-9.]*$/.test(hit.sheet)
      ? hit.sheet
      : `'${hit.sheet.replaceAll("'", "''")}'`;
    return `${quoted}!${hit.address}`;
  }
  if (typeof hit.objectId === "string" && hit.objectId && !hit.objectId.startsWith("catalog:")) {
    return hit.objectId;
  }
  return null;
}

function LibrarySearch({ apiBase = "api/", language = "fr", onClose, onOpenInWorkspace, translate = (message) => message }) {
  const english = language === "en";
  const text = (fr, en) => (english ? en : fr);
  const [query, setQuery] = useState("");
  const [intent, setIntent] = useState("search");
  const [askRun, setAskRun] = useState(null);
  const [askEpoch, setAskEpoch] = useState(0);
  const [askQuestion, setAskQuestion] = useState("");
  const [askConfig, setAskConfig] = useState(null);
  const [aiConfigFailed, setAiConfigFailed] = useState(false);
  const [mode, setMode] = useState("library");
  const [projects, setProjects] = useState([]);
  const [projectId, setProjectId] = useState("");
  const [revisionId, setRevisionId] = useState("");
  const [kinds, setKinds] = useState(["cell", "table", "column", "name", "sheet"]);
  const [search, setSearch] = useState(null);
  const [selected, setSelected] = useState(null);
  const [lineage, setLineage] = useState(null);
  const [direction, setDirection] = useState("upstream");
  const [status, setStatus] = useState(null);
  const [statusScope, setStatusScope] = useState(null);
  const [catalogPollTimedOut, setCatalogPollTimedOut] = useState(false);
  const [links, setLinks] = useState([]);
  const [linksLoading, setLinksLoading] = useState(false);
  const [linksPagination, setLinksPagination] = useState(null);
  const [linksCoverage, setLinksCoverage] = useState(null);
  const [linkStatus, setLinkStatus] = useState("");
  const [pinTargets, setPinTargets] = useState({});
  const [traceEvents, setTraceEvents] = useState([]);
  const [pending, setPending] = useState({ search: null, lineage: null, upload: false });
  const busy = Object.values(pending).some(Boolean);
  const [error, setError] = useState("");
  const [attachment, setAttachment] = useState(null);
  const [recoverableAttachments, setRecoverableAttachments] = useState([]);
  const [uploadProgress, setUploadProgress] = useState("");
  const [occurrences, setOccurrences] = useState({});
  const [visibleResultCount, setVisibleResultCount] = useState(10);
  const [expandedRevision, setExpandedRevision] = useState(null);
  const traceSummary = useRef(null);
  const controllers = useRef({ search: null, lineage: null });
  const canvas = useRef(null);
  const flow = useRef(null);
  const searchRequestId = useRef(0);
  const lineageRequestId = useRef(0);
  const statusRequestId = useRef(0);
  const linksRequestId = useRef(0);
  const traceId = useRef(0);
  const restoredAttachments = useRef(false);
  const currentStatusScope = useRef(attachment?.scopeId || null);
  currentStatusScope.current = attachment?.scopeId || null;
  const currentLinkScope = useRef(attachment?.scopeId || null);
  currentLinkScope.current = attachment?.scopeId || null;

  useEffect(() => {
    const summary = traceSummary.current, main = summary.closest("main");
    const observer = new ResizeObserver(() => {
      const height = summary.getBoundingClientRect().height;
      if (height) main.style.setProperty("--library-trace-height", `${height}px`);
    });
    observer.observe(summary);
    return () => {
      observer.disconnect();
      main.style.removeProperty("--library-trace-height");
      Object.values(controllers.current).forEach(controller => controller?.abort());
    };
  }, []);

  const request = async (path, options = {}) => {
    let response;
    try {
      response = await fetch(`${apiBase}${path}`, {
        ...options,
        headers: { "Content-Type": "application/json", ...(options.headers || {}) },
      });
    } catch (error) {
      // A request given up on purpose keeps its name: its callers look for it.
      if (error.name === "AbortError") throw error;
      // The browser says "Failed to fetch"; the page says what to do.
      throw new Error(text("Serveur injoignable : vérifiez qu’il est démarré, puis réessayez.", "Server unreachable: check that it is running, then try again."));
    }
    let data;
    try {
      data = await response.json();
    } catch {
      throw new Error(text("Réponse du serveur illisible.", "Unreadable server response."));
    }
    if (!response.ok) {
      const raw = data.error?.message || data.message || `HTTP ${response.status}`;
      const error = new Error(translate(raw));
      error.rawMessage = raw;
      throw error;
    }
    return data;
  };
  useEffect(() => {
    let active = true;
    request("library/ask/config")
      .then(value => { if (active) setAskConfig(value); })
      .catch(() => { if (active) setAiConfigFailed(true); });
    return () => { active = false; };
  }, []);
  const showIntent = (value) => {
    invalidateAnswer();
    if (value === "ask") setAskQuestion(query);
    setIntent(value);
    if (value === "search") requestAnimationFrame(() => document.getElementById("library-search-query")?.focus());
  };
  const scopedParams = (scope = attachment?.scopeId) => {
    const params = new URLSearchParams();
    if (scope) params.set("scope", scope);
    return params;
  };
  const refreshStatus = async (scope = attachment?.scopeId) => {
    const requestId = ++statusRequestId.current;
    const params = scopedParams(scope);
    const value = await request(`library/status${params.size ? `?${params}` : ""}`);
    if (
      requestId !== statusRequestId.current
      || (scope || null) !== currentStatusScope.current
    ) return value;
    setStatus(value);
    setStatusScope(scope || null);
    return value;
  };
  const refreshLinks = async (scope = attachment?.scopeId, statusFilter = linkStatus, offset = 0) => {
    const requestId = ++linksRequestId.current;
    const scopeId = scope || null;
    const params = scopedParams(scopeId);
    params.set("limit", "50");
    params.set("offset", String(offset));
    if (statusFilter) params.set("status", statusFilter);
    setLinksLoading(true);
    try {
      const value = await request(`library/links?${params}`);
      if (requestId !== linksRequestId.current || scopeId !== currentLinkScope.current) return;
      setLinks((current) => offset ? [...current, ...(value.links || [])] : value.links || []);
      setLinksPagination(value.pagination || null);
      setLinksCoverage(value.coverage || null);
    } finally {
      if (requestId === linksRequestId.current) setLinksLoading(false);
    }
  };
  useEffect(() => {
    let active = true;
    Promise.all([request("projects"), request("library/attachments")])
      .then(([projectData, attachmentData]) => {
        if (!active) return;
        setProjects(projectData.projects || []);
        const available = attachmentData.attachments || [];
        setRecoverableAttachments(available);
        if (!restoredAttachments.current && available.length) {
          restoredAttachments.current = true;
          const recover = available[0];
          setAttachment({ project: recover.project, scopeId: recover.scopeId });
          setProjectId(recover.project.id);
          setMode("attachment");
        }
      })
      .catch((cause) => active && setError(cause.message));
    return () => { active = false; };
  }, []);

  useEffect(() => {
    let active = true;
    refreshStatus().catch((cause) => {
      if (active) setError(cause.message);
    });
    return () => { active = false; };
  }, [attachment?.scopeId]);

  useEffect(() => {
    const scope = attachment?.scopeId || null;
    if (statusScope !== scope) {
      ++linksRequestId.current;
      setLinksLoading(false);
      setLinks([]);
      setLinksPagination(null);
      setLinksCoverage(null);
      return undefined;
    }
    const state = status?.buildState?.status;
    if (state === "queued" || state === "building") {
      ++linksRequestId.current;
      setLinksLoading(false);
      setLinks([]);
      setLinksPagination(null);
      setLinksCoverage(null);
      return undefined;
    }
    let active = true;
    refreshLinks(scope).catch((cause) => {
      if (active) setError(cause.message);
    });
    return () => { active = false; };
  }, [attachment?.scopeId, linkStatus, statusScope, status?.buildState?.status]);

  useEffect(() => {
    const state = status?.buildState?.status;
    if (state !== "queued" && state !== "building" && !(state === "ready" && status?.stale)) {
      setCatalogPollTimedOut(false);
      return undefined;
    }
    let active = true;
    let attempts = 0;
    let timer;
    const poll = async () => {
      if (!active) return;
      attempts += 1;
      try {
        await refreshStatus();
      } catch (cause) {
        if (active) setError(cause.message);
      }
      if (!active) return;
      if (attempts >= 130) {
        setCatalogPollTimedOut(true);
        return;
      }
      timer = setTimeout(poll, 1000);
    };
    timer = setTimeout(poll, 1000);
    return () => {
      active = false;
      clearTimeout(timer);
    };
  }, [status?.buildState?.status, status?.stale, attachment?.scopeId]);

  const addTrace = (type, trace, detail = "") => {
    setTraceEvents((events) => [...events, { type, trace, detail, status: "completed", at: new Date().toISOString() }]);
  };
  const supersedeRequests = (types) => {
    for (const type of types) {
      if (type === "search") ++searchRequestId.current;
      if (type === "lineage") ++lineageRequestId.current;
      controllers.current[type]?.abort();
      controllers.current[type] = null;
    }
    setPending((current) => ({ ...current, ...Object.fromEntries(types.map(type => [type, null])) }));
    setTraceEvents(events => events.map(event => types.includes(event.type) && event.status === "pending"
      ? { ...event, status: "superseded" } : event));
  };
  const invalidateAnswer = (clearSearch = true) => {
    setAskRun(null);
    setAskEpoch(value => value + 1);
    supersedeRequests(["search", "lineage"]);
    setLineage(null);
    setExpandedRevision(null);
    if (clearSearch) {
      setSearch(null);
      setSelected(null);
      setOccurrences({});
    }
  };
  const apiScope = (selectedMode = mode, selectedProject = projectId, selectedRevision = revisionId) => {
    const params = scopedParams();
    if (selectedMode === "project" && selectedProject) params.set("project", selectedProject);
    if (selectedMode === "attachment" && attachment?.project?.id) params.set("project", attachment.project.id);
    if (selectedMode === "revision" && selectedRevision) {
      const separator = selectedRevision.indexOf(":");
      params.set("revision", selectedRevision);
      if (separator > 0) params.set("project", selectedRevision.slice(0, separator));
    }
    return params;
  };
  const performSearch = async (offset = 0, generation = "") => {
    const appendResults = offset > 0 && search?.generation === generation;
    supersedeRequests(appendResults ? ["search"] : ["search", "lineage"]);
    const requestId = ++searchRequestId.current;
    const controller = new AbortController();
    controllers.current.search = controller;
    setPending(current => ({ ...current, search: requestId }));
    setError("");
    if (!appendResults) {
      setSearch(null);
      setLineage(null);
      setSelected(null);
      setVisibleResultCount(10);
      setExpandedRevision(null);
    }
    const traceRequestId = ++traceId.current;
    setTraceEvents((events) => [...events, {
      type: "search",
      status: "pending",
      trace: null,
      detail: query,
      queryText: query,
      scopeLabel: mode === "project"
        ? projects.find((project) => project.id === projectId)?.filename || text("classeur choisi", "selected workbook")
        : mode === "revision"
          ? revisionLabel(revisions.find((item) => item.revision?.id === revisionId) || {})
          : mode === "attachment"
            ? attachment?.project?.filename || text("fichier temporaire", "temporary file")
            : text("toute la bibliothèque", "whole library"),
      requestId: traceRequestId,
      at: new Date().toISOString(),
    }]);
    try {
      const params = apiScope();
      params.set("q", query);
      params.set("kinds", kinds.join(","));
      params.set("limit", "50");
      params.set("offset", String(offset));
      if (generation) params.set("generation", generation);
      const result = await request(`library/search?${params}`, { signal: controller.signal });
      if (requestId !== searchRequestId.current) return;
      setSearch((previous) => appendResults && previous?.generation === generation
        ? { ...result, results: [...previous.results, ...(result.results || [])] }
        : result);
      if (!appendResults) setOccurrences({});
      setTraceEvents((events) => events.map((event) =>
        event.requestId === traceRequestId
          ? { ...event, status: "completed", trace: result.trace, detail: `${result.results?.length || 0}`, complete: result.coverage?.complete }
          : event,
      ));
    } catch (cause) {
      if (requestId === searchRequestId.current) {
        const message = friendlyError(cause);
        setSearch(null);
        setError(message);
        setTraceEvents((events) => events.map((event) =>
          event.requestId === traceRequestId ? { ...event, status: "failed", error: message, technicalError: cause.message } : event,
        ));
      }
    } finally {
      setPending(current => current.search === requestId ? { ...current, search: null } : current);
    }
  };
  const selectResult = async (hit, requestedDirection = direction, scope = attachment?.scopeId) => {
    supersedeRequests(["lineage"]);
    const requestId = ++lineageRequestId.current;
    setSelected(hit);
    setLineage(null);
    if (!hit.handle) return;
    const controller = new AbortController();
    controllers.current.lineage = controller;
    setPending(current => ({ ...current, lineage: requestId }));
    setError("");
    const traceRequestId = ++traceId.current;
    setTraceEvents((events) => [...events, {
      type: "lineage", status: "pending", trace: null, detail: requestedDirection,
      requestId: traceRequestId, at: new Date().toISOString(),
    }]);
    try {
      const params = scopedParams(scope);
      params.set("handle", hit.handle);
      params.set("direction", requestedDirection);
      params.set("depth", "20");
      params.set("limit", "200");
      const result = await request(`library/lineage?${params}`, { signal: controller.signal });
      if (requestId !== lineageRequestId.current) return;
      setLineage(result);
      setTraceEvents((events) => events.map((event) =>
        event.requestId === traceRequestId
          ? { ...event, status: "completed", trace: result.trace, complete: result.coverage?.complete }
          : event,
      ));
    } catch (cause) {
      if (requestId === lineageRequestId.current) {
        const message = friendlyError(cause);
        setLineage(null);
        setError(message);
        setTraceEvents((events) => events.map((event) =>
          event.requestId === traceRequestId ? { ...event, status: "failed", error: message, technicalError: cause.message } : event,
        ));
      }
    } finally {
      setPending(current => current.lineage === requestId ? { ...current, lineage: null } : current);
    }
  };
  const graphView = lineage ? revisionLineageView(lineage, expandedRevision) : null;
  const boundaryText = (boundaries) => [...new Set(boundaries.map(boundary => boundary.stalePin
    ? text("Épingle périmée : choisissez à nouveau la cible", "Stale pin: choose the target again")
    : searchText(SEARCH_BOUNDARY_LABELS[boundary.reason] || ["Source à vérifier", "Source to verify"], english)))].join(" · ");
  useEffect(() => {
    if (!canvas.current || !lineage) return undefined;
    const view = revisionLineageView(lineage, expandedRevision);
    const instance = mount(canvas.current, {
      compact: true,
      stack: !view.expandedRevision,
      onSelect: (node) => {
        if (node.collapsed) setExpandedRevision(node.id);
        else {
          const found = (lineage.nodes || []).find(item => item.id === node.id);
            if (found && intent === "search") selectResult(found, direction);
        }
      },
      relationshipStatus: (model) => {
        const drawn = model.edges.filter(edge => !edge.hidden);
        const represented = drawn.reduce((count, edge) => count + (edge.weight || 1), 0);
        return `${countLabel(drawn.length, english, ["liaison affichée", "liaisons affichées"], ["link drawn", "links drawn"])} · ${countLabel(represented, english, ["dépendance", "dépendances"], ["dependency", "dependencies"])} · ${countLabel(0, english, ["lien synthétique", "liens synthétiques"], ["synthetic link", "synthetic links"])}`;
      },
    });
    flow.current = instance;
    const nodes = view.nodes.map(node => {
      const revision = node.revision || node.workbookRevision || {};
      const stops = boundaryText(node.boundaries || []);
      const stopped = (node.boundaries || []).some(boundary => boundary.reason !== "input_constant");
      if (node.collapsed) return {
        ...node, type: "sheet", kindLabel: `${text("Révision", "Revision")} ${revision.projectId?.slice(0, 8) || ""} · ${revision.sha256?.slice(0, 8) || ""}`,
        title: node.filename || revision.projectId,
        subtitle: `${countLabel(node.members.length, english, ["cellule", "cellules"], ["cell", "cells"])} · ${countLabel(node.internalEdges, english, ["relation interne", "relations internes"], ["internal relationship", "internal relationships"])}`,
        valueLabel: stops || text("Développer pour suivre les cellules", "Expand to follow cells"),
        count: node.members.length, tone: stopped ? "boundary" : "", original: node,
      };
      return {
        ...node, nodeId: node.id,
        kindLabel: kindLabel(node.kind), title: `${node.sheet}!${node.address || node.cell || ""}`,
        subtitle: stops || provenanceLabel(node.valueProvenance, english),
        valueLabel: node.value == null ? text("Sans valeur enregistrée", "No saved value") : searchText(node.value, english),
        tone: stopped ? "boundary" : node.boundaries.length ? "origin" : "",
        original: node,
      };
    });
    const edges = view.edges.map(edge => ({ ...edge, label: edge.kind === "external_link"
      ? text("lien externe", "external link") : edge.kind === "range"
        ? text("plage", "range") : text("formule", "formula") }));
    const frame = requestAnimationFrame(() => {
      if (flow.current === instance) instance.render(nodes, edges, { language: english ? "en" : "fr" });
    });
    return () => { cancelAnimationFrame(frame); instance.destroy(); flow.current = null; };
  }, [lineage, expandedRevision, english, intent]);

  const toggleKind = (kind) => {
    invalidateAnswer();
    setKinds((selectedKinds) => selectedKinds.includes(kind)
      ? selectedKinds.filter((item) => item !== kind)
      : [...selectedKinds, kind]);
  };
  const changeScope = (update, value) => {
    invalidateAnswer();
    setError("");
    update(value);
  };
  const addOccurrences = async (hit) => {
    const group = hit.occurrenceGroup;
    if (!group) return;
    const currentPage = occurrences[hit.handle] || { rows: hit.occurrences || [], after: 0 };
    const params = scopedParams();
    params.set("generation", group.generation);
    params.set("group", group.id);
    params.set("after", String(currentPage.after));
    params.set("limit", "50");
    try {
      const page = await request(`library/occurrences?${params}`);
      setOccurrences((state) => ({
        ...state,
        [hit.handle]: {
          rows: [...currentPage.rows, ...(page.results || []).filter((row) =>
            !currentPage.rows.some((existing) => existing.address === row.address && (existing.sheet || hit.sheet) === (row.sheet || hit.sheet)),
          )],
          after: page.pagination?.nextAfter ?? currentPage.after,
          done: page.pagination?.nextAfter == null,
        },
      }));
      addTrace("occurrences", { generation: group.generation, capsHit: page.coverage?.capsHit || [], complete: page.coverage?.complete }, `${page.results?.length || 0}`);
    } catch (cause) {
      setError(friendlyError(cause));
      addTrace("occurrences", null, friendlyError(cause));
    }
  };
  const attachFile = async (file) => {
    const previous = attachment;
    invalidateAnswer();
    setPending(current => ({ ...current, upload: true }));
    setError("");
    let uploadId = "";
    let scopeId = "";
    const traceRequestId = ++traceId.current;
    setTraceEvents((events) => [...events, {
      type: "upload", status: "pending", trace: null, detail: text("Import en préparation", "Preparing import"),
      requestId: traceRequestId, at: new Date().toISOString(),
    }]);
    try {
      if (previous) {
        await request(`library/attachments/${previous.scopeId}`, { method: "DELETE", body: "{}" });
        setAttachment(null);
        setRecoverableAttachments((items) => items.filter((item) => item.scopeId !== previous.scopeId));
      }
      const started = await request("uploads", {
        method: "POST",
        body: JSON.stringify({
          workbook: { name: file.name, size: file.size },
          name: file.name,
          searchScoped: true,
        }),
      });
      uploadId = started.upload.id;
      const chunkBytes = started.upload.chunkBytes || 8 * 1024 * 1024;
      for (let offset = 0; offset < file.size; offset += chunkBytes) {
        setUploadProgress(`${text("Envoi", "Uploading")} ${Math.min(file.size, offset + chunkBytes)} / ${file.size}`);
        const response = await fetch(`${apiBase}uploads/${uploadId}/files/0?offset=${offset}`, {
          method: "PUT",
          headers: { "Content-Type": "application/octet-stream", "X-Upload-Offset": String(offset) },
          body: file.slice(offset, Math.min(file.size, offset + chunkBytes)),
        });
        if (!response.ok) throw new Error(`${text("Envoi interrompu", "Upload interrupted")} (${response.status})`);
      }
      setUploadProgress(text("Import structurel en cours…", "Structural import running…"));
      const imported = await request(`uploads/${uploadId}/complete`, { method: "POST", body: "{}" });
      scopeId = imported.project.searchScopeId || uploadId;
      let task = imported.task;
      let polls = 0;
      while (task.status !== "succeeded" && task.status !== "failed" && task.status !== "cancelled" && polls < 1200) {
        setUploadProgress(`${text("Import", "Import")} · ${task.progress?.phase || task.status}`);
        setTraceEvents((events) => events.map((event) =>
          event.requestId === traceRequestId
            ? { ...event, detail: `${text("Import", "Import")} · ${task.progress?.phase || task.status}` }
            : event,
        ));
        await new Promise((resolve) => setTimeout(resolve, 350));
        task = (await request(`tasks/${task.id}`)).task;
        polls += 1;
      }
      if (polls >= 1200 && task.status !== "succeeded") {
        throw new Error(text("Délai d’import dépassé. Le fichier temporaire peut être retiré ci-dessous.", "Import timed out. The temporary file can be removed below."));
      }
      if (task.status !== "succeeded") {
        const raw = task.error?.message || "";
        const error = new Error(raw ? translate(raw) : text("Import échoué.", "Import failed."));
        error.rawMessage = raw;
        throw error;
      }
      setAttachment({ project: imported.project, scopeId });
      setProjectId(imported.project.id);
      setMode("attachment");
      setUploadProgress(text("Fichier joint à cette recherche uniquement.", "File attached to this search only."));
      setRecoverableAttachments((items) => [{ project: imported.project, scopeId, expiresAt: imported.project.searchScopeExpiresAt }, ...items.filter((item) => item.scopeId !== scopeId)]);
      setTraceEvents((events) => events.map((event) =>
        event.requestId === traceRequestId
          ? { ...event, status: "completed", detail: text("Import terminé · fichier temporaire récupérable pendant 24 h", "Import complete · temporary file recoverable for 24 hours") }
          : event,
      ));
    } catch (cause) {
      let cleanupError = "";
      if (scopeId) {
        try {
          await request(`library/attachments/${scopeId}`, { method: "DELETE", body: "{}" });
        } catch {
          cleanupError = text("Le nettoyage a échoué ; récupérez ou retirez le fichier dans la liste des fichiers temporaires.", "Cleanup failed; recover or remove the file in the temporary files list.");
          try {
            const data = await request("library/attachments");
            setRecoverableAttachments(data.attachments || []);
          } catch (listError) {
            cleanupError = `${cleanupError} ${listError.message}`;
          }
        }
      } else if (uploadId) {
        try { await request(`uploads/${uploadId}`, { method: "DELETE", body: "{}" }); } catch { /* Preserve the original import failure. */ }
      }
      setTraceEvents((events) => events.map((event) =>
        event.requestId === traceRequestId ? { ...event, status: "failed", error: friendlyError(cause), technicalError: cause.message } : event,
      ));
      setError([friendlyError(cause), cleanupError].filter(Boolean).join(" · "));
    } finally {
      setPending(current => ({ ...current, upload: false }));
    }
  };
  const keepAttachment = async () => {
    if (!attachment) return;
    const current = attachment;
    const root = selected;
    invalidateAnswer(false);
    const mutationGeneration = searchRequestId.current;
    setSearch(null);
    setError("");
    try {
      await request(`library/attachments/${current.scopeId}/keep`, { method: "POST", body: "{}" });
      setAttachment(null);
      setRecoverableAttachments((items) => items.filter((item) => item.scopeId !== current.scopeId));
      setMode("project");
      setUploadProgress(text("Classeur conservé dans la bibliothèque.", "Workbook kept in the library."));
      const data = await request("projects");
      setProjects(data.projects || []);
      await Promise.all([refreshStatus(null), refreshLinks(null)]);
      if (root && mutationGeneration === searchRequestId.current) await selectResult(root, direction, null);
    } catch (cause) {
      setError(cause.message);
    }
  };
  const removeAttachment = async () => {
    if (!attachment) return;
    const current = attachment;
    invalidateAnswer();
    setError("");
    try {
      await request(`library/attachments/${current.scopeId}`, { method: "DELETE", body: "{}" });
      setAttachment(null);
      setRecoverableAttachments((items) => items.filter((item) => item.scopeId !== current.scopeId));
      setMode("library");
      setUploadProgress("");
      await Promise.all([refreshStatus(null), refreshLinks(null)]);
    } catch (cause) {
      setError(cause.message);
    }
  };
  const pin = async (link, remove = false) => {
    const root = selected;
    invalidateAnswer(false);
    const mutationGeneration = searchRequestId.current;
    setError("");
    try {
      const params = scopedParams();
      if (remove) {
        await request(`library/pins/${encodeURIComponent(link.id)}${params.size ? `?${params}` : ""}`, { method: "DELETE", body: "{}" });
      } else {
        const currentPin = link.pin && `${link.pin.projectId}:${link.pin.sha256}`;
        const [targetProject, targetSha256] = (pinTargets[link.id] || currentPin || "").split(":");
        if (!targetProject || !targetSha256) throw new Error(text("Choisissez une révision cible.", "Choose a target revision."));
        await request("library/pins", {
          method: "POST",
          body: JSON.stringify({ linkId: link.id, targetProject, targetSha256, ...(attachment ? { scope: attachment.scopeId } : {}) }),
        });
      }
      await refreshLinks();
      await refreshStatus();
      if (root && mutationGeneration === searchRequestId.current) await selectResult(root, direction);
    } catch (cause) {
      setError(cause.message);
    }
  };
  const openWorkspaceTarget = (hit) => {
    const targetProjectId = hit?.revision?.projectId;
    if (!onOpenInWorkspace || !targetProjectId) return;
    onOpenInWorkspace({
      projectId: targetProjectId,
      nodeId: workspaceNodeId(hit),
      sheet: hit.sheet || null,
    });
  };
  const results = search?.results || [];
  const revisions = status?.revisions || [];
  const complete = search?.coverage?.complete;
  const caps = search?.coverage?.capsHit || search?.trace?.capsHit || [];
  const linksPending = linksLoading
    || statusScope !== (attachment?.scopeId || null)
    || status?.buildState?.status === "queued"
    || status?.buildState?.status === "building";
  const lineageCoverage = lineage?.coverage;
  const lineageNodes = lineage?.nodes || [];
  const lineageEdges = lineage?.edges || [];
  const lineageBoundaries = lineage?.boundaries || [];
  const lineageNodeLabels = new Map(lineageNodes.map((node) => [
    node.id,
    [
      node.filename || node.revision?.projectId || node.projectId,
      node.revision?.sha256?.slice(0, 8),
      node.sheet && coordinate(node),
      searchText(SEARCH_KIND_LABELS[node.kind] || node.kind, english),
    ].filter(Boolean).join(" · "),
  ]));
  const traceTime = (value) => value == null ? "" : `${value} ms`;
  const revisionLabel = (revision) => {
    const sha = revision?.sha256 || "";
    return `${revision?.filename || ""} · ${revision?.projectId?.slice(0, 8) || ""} · ${sha.slice(0, 8)}`;
  };
  const kindLabel = (kind) => searchText(SEARCH_KIND_LABELS[kind] || kind, english);
  const roleLabel = (role) => searchText(SEARCH_ROLE_LABELS[role] || role || text("étiquette", "label"), english);
  const statusLabel = (value) => searchText(SEARCH_STATUS_LABELS[value] || value, english);
  const capLabel = (value) => {
    const label = searchText(SEARCH_CAP_LABELS[value] || ["limite de traitement atteinte", "processing limit reached"], english);
    const [name, unit, unitEnglish, scale = 1] = SEARCH_CAP_LIMITS[value] || [];
    const limit = status?.limits?.[name];
    if (!Number.isFinite(limit)) return label;
    const shown = (limit / scale).toLocaleString(english ? "en-US" : "fr-FR", { maximumFractionDigits: 1 });
    return `${label} (${text("limite du serveur\u00a0:", "server limit:")} ${[shown, english ? unitEnglish : unit].filter(Boolean).join(" ")})`;
  };
  const friendlyError = (cause) => {
    const raw = String(cause?.rawMessage || cause?.message || cause || "");
    const message = String(cause?.message || cause || "");
    if (raw.includes("query_chars")) return text("La requête est trop longue. Raccourcissez-la puis réessayez.", "The query is too long. Shorten it and try again.");
    if (raw.includes("Catalog building")) return text("L’indexation est en cours. Réessayez dans quelques instants.", "The index is building. Try again shortly.");
    if (raw.includes("Library revision or cell not found")) return text("Cette révision ou cette cellule n’est plus disponible.", "This revision or cell is no longer available.");
    if (raw.includes("Library build failed")) return text("L’indexation a échoué. Vérifiez le stockage et réimportez un classeur.", "Indexing failed. Check storage and reimport a workbook.");
    if (raw.toLowerCase().includes("not a zip file")) return text("Le fichier Excel est endommagé ou incomplet.", "The Excel file is damaged or incomplete.");
    return message;
  };
  const latestTraceEvent = traceEvents[traceEvents.length - 1];
  const latestTraceSummary = !latestTraceEvent
    ? text("Aucune requête effectuée. La trace apparaîtra ici, même sans résultat.", "No request yet. The trace will appear here, including when no results are found.")
    : latestTraceEvent.status === "pending"
      ? (latestTraceEvent.type === "search" ? text("Recherche en cours…", "Searching…") : latestTraceEvent.type === "lineage" ? text("Lignage en cours…", "Tracing lineage…") : latestTraceEvent.detail)
    : latestTraceEvent.status === "superseded"
      ? text("Requête remplacée · lancez la recherche dans le périmètre choisi.", "Request superseded · search the selected scope.")
    : latestTraceEvent.error
      ? `${latestTraceEvent.type === "search" ? text("Échec de la recherche", "Search failed") : latestTraceEvent.type === "lineage" ? text("Échec du lignage", "Lineage failed") : text("Échec de l’import", "Import failed")} · ${friendlyError(latestTraceEvent.error)}`
        : latestTraceEvent.type === "lineage"
          ? `${latestTraceEvent.detail === "downstream" ? text("En aval", "Downstream") : text("En amont", "Upstream")} · ${latestTraceEvent.complete === false ? text("parcours incomplet ou limité", "incomplete or capped traversal") : text("couverture indiquée près du graphe", "coverage shown beside the graph")}`
      : (latestTraceEvent.complete ?? latestTraceEvent.trace?.complete) === false
        ? text("Résultat incomplet ou limité · détails de la trace ci-dessous", "Incomplete or capped result · trace details below")
        : latestTraceEvent.type === "search"
          ? text("Recherche terminée · consultez la couverture des résultats", "Search complete · see results coverage")
          : latestTraceEvent.detail;
  const catalogFailureReason = status?.buildState?.errorType === "OSError"
    ? text("Le stockage disponible est insuffisant pour créer l’index.", "There is not enough storage to build the index.")
    : status?.buildState?.errorType
      ? text("Le classeur n’a pas pu être indexé.", "The workbook could not be indexed.")
      : "";
  const lineageGroups = [...lineageNodes.reduce((groups, node) => {
    const revision = node.revision || node.workbookRevision || {};
    const key = revision.id || `${node.projectId || ""}:${revision.sha256 || ""}`;
    if (!groups.has(key)) groups.set(key, { key, title: revisionLabel({ filename: node.filename || node.projectName, projectId: revision.projectId || node.projectId, sha256: revision.sha256 || node.sha256 }), nodes: [] });
    groups.get(key).nodes.push(node);
    return groups;
  }, new Map()).values()];
  return (
    <div className="library-search-view" onFocusCapture={(event) => {
      const bar = traceSummary.current, target = event.target;
      if (!bar || bar.contains(target)) return;
      const bottom = bar.getBoundingClientRect().bottom + 8;
      const top = target.getBoundingClientRect().top;
      if (top < bottom) bar.closest("main").scrollBy({ top: top - bottom });
    }}>
      <header className="library-search-heading">
        <div className="library-search-title">
          <button type="button" className="library-back" onClick={onClose}>
            <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" aria-hidden="true"><path d="m12 5-7 7 7 7M5 12h14" /></svg>
            {text("Retour au classeur", "Back to workbook")}
          </button>
          <h2>{text("Rechercher", "Search")}</h2>
        </div>
        <p>{text("Retrouvez une valeur, une cellule ou un libellé dans les classeurs importés.", "Find a value, cell or label in imported workbooks.")}</p>
      </header>
      <section ref={traceSummary} className="library-trace-summary" aria-live="polite">
        <strong>{text("Dernière opération", "Latest operation")}</strong>
        <span>{intent === "ask" ? askRun?.status === "running" ? text("Question en cours · trace disponible", "Question running · trace available") : askRun ? text("Question terminée · consultez la trace", "Question finished · see trace") : text("Aucune question exécutée.", "No question run yet.") : latestTraceSummary}</span>
        <a href="#library-trace-heading" onClick={(event) => {
          event.preventDefault();
          document.getElementById("library-trace")?.setAttribute("open", "");
          requestAnimationFrame(() => {
            const heading = document.getElementById("library-trace-heading");
            heading?.focus({ preventScroll: true });
            heading?.scrollIntoView({ block: "start" });
          });
        }}>{text("Trace détaillée", "Detailed trace")}</a>
      </section>
      <section className="library-search-controls" aria-label={text("Requête et portée", "Query and scope")}>
        {intent === "ask" && <>
          <button type="button" className="library-search-return" onClick={() => showIntent("search")}>{text("Retour à la recherche", "Back to search")}</button>
          <AskQuestion key={`${apiScope().toString()}:${askEpoch}`} config={askConfig} initialQuestion={query} draftQuestion={askQuestion} onQuestionChange={setAskQuestion} sourceOptions={revisions} sourceProjectId={apiScope().get("project") || ""} sourceLocked={mode === "revision" || mode === "attachment"} onSourceChange={(value) => changeScope(() => { setProjectId(value); setMode(value ? "project" : "library"); })} request={request} scope={Object.fromEntries(apiScope())} english={english} onRun={setAskRun} onClear={() => { setSearch(null); setSelected(null); setLineage(null); }} onEvidence={(answer, index = 0) => { setSelected(answer.cells[index]); setLineage(answer.lineages[index]); setDirection("upstream"); setExpandedRevision(null); }} />
        </>}
        {intent === "search" && <form onSubmit={(event) => { event.preventDefault(); performSearch(); }}>
          <label htmlFor="library-search-query">{text("Valeur, cellule ou libellé", "Value, cell or label")}</label>
          <div className="library-search-form-row">
            <input id="library-search-query" type="search" placeholder={text("Ex. : chiffre d’affaires, A12, 42", "E.g. revenue, A12, 42")} aria-describedby="library-search-help" value={query} onChange={(event) => { setQuery(event.target.value); invalidateAnswer(); setError(""); }} />
            <button type="submit" className="primary" disabled={busy}>{text("Rechercher", "Search")}</button>
            {askConfig?.available && <button type="button" className="library-ask-entry" onClick={() => showIntent("ask")}>{text("Poser une question à l’IA", "Ask AI a question")}</button>}
          </div>
          <p id="library-search-help" className="help">{text("Recherche sans IA · tous les termes doivent correspondre.", "Search without AI · all terms must match.")}</p>
          {aiConfigFailed && <p className="help" role="status">{text("La configuration IA est indisponible. Vous pouvez continuer la recherche sans IA.", "AI configuration is unavailable. You can continue searching without AI.")}</p>}
        </form>}
        <details className="library-advanced">
          <summary>{text("Recherche avancée", "Advanced search")}<span>{mode === "attachment" ? attachment?.project.filename : mode === "project" ? projects.find(project => project.id === projectId)?.filename || text("Choisir un classeur", "Choose a workbook") : mode === "revision" ? text("Une révision", "One revision") : text("Toute la bibliothèque", "Whole library")}{intent === "search" && kinds.length !== 5 ? ` · ${kinds.length} ${kinds.length === 1 ? text("type sélectionné", "selected kind") : text("types sélectionnés", "selected kinds")}` : ""}</span></summary>
          <div className="library-advanced-content">
        <fieldset className="library-scope">
          <legend>{text("Portée", "Scope")}</legend>
          {[
            ["library", text("Toute la bibliothèque", "Whole library")],
            ["project", text("Classeurs", "Workbooks")],
            ["revision", text("Révision", "Revision")],
            ["attachment", text("Fichier joint", "Attached file")],
          ].map(([value, label]) => (
            <button key={value} type="button" className={mode === value ? "is-active" : ""} aria-pressed={mode === value} disabled={value === "attachment" && !attachment} onClick={() => changeScope(setMode, value)}>{label}</button>
          ))}
          {mode === "project" && <label>{text("Classeur", "Workbook")}<select value={projectId} onChange={(event) => changeScope(setProjectId, event.target.value)}><option value="">{text("Choisir…", "Choose…")}</option>{projects.map((project) => <option key={project.id} value={project.id}>{project.filename} · {project.id.slice(0, 8)}</option>)}</select></label>}
          {mode === "revision" && <label>{text("Révision", "Revision")}<select value={revisionId} onChange={(event) => changeScope(setRevisionId, event.target.value)}><option value="">{text("Choisir…", "Choose…")}</option>{revisions.map((revision) => <option key={revision.revision?.id || revision.projectId} value={revision.revision?.id}>{revisionLabel({ filename: revision.filename, projectId: revision.projectId, sha256: revision.revision?.sha256 })}</option>)}</select></label>}
          {mode === "attachment" && attachment && <span>{attachment.project.filename} · {attachment.project.id.slice(0, 8)}</span>}
        </fieldset>
        {intent === "search" && <fieldset className="library-kind-filter">
          <legend>{text("Types", "Kinds")}</legend>
          {["cell", "sheet", "name", "table", "column"].map((kind) => <label key={kind}><input type="checkbox" checked={kinds.includes(kind)} onChange={() => toggleKind(kind)} />{kindLabel(kind)}</label>)}
        </fieldset>}
        <div className="library-attach-control">
          <label htmlFor="library-attach-file">{text("Joindre un classeur à cette recherche", "Attach a workbook to this search")}</label>
          <input id="library-attach-file" className="library-file-input" type="file" accept=".xlsx,.xlsm,.xlam,.xla" disabled={busy} onChange={(event) => { const file = event.target.files?.[0]; if (file) attachFile(file); event.target.value = ""; }} />
          <label className="library-file-picker" htmlFor="library-attach-file"><span>{text("Choisir un fichier Excel", "Choose an Excel file")}</span><span>{attachment?.project?.filename || text("Aucun fichier sélectionné", "No file selected")}</span></label>
          {uploadProgress && <p role="status">{uploadProgress}</p>}
          {attachment && <div className="library-attachment-actions"><button type="button" onClick={keepAttachment}>{text("Conserver dans la bibliothèque", "Keep in library")}</button><button type="button" onClick={removeAttachment}>{text("Retirer le fichier joint", "Remove attached file")}</button></div>}
          {recoverableAttachments.length > 0 && <div className="library-recoverable-attachments"><strong>{text("Fichiers temporaires récupérables (expiration après 24 h)", "Recoverable temporary files (expire after 24 h)")}</strong>{recoverableAttachments.map((item) => <div key={item.scopeId}><button type="button" onClick={() => changeScope(() => { setAttachment({ project: item.project, scopeId: item.scopeId }); setProjectId(item.project.id); setMode("attachment"); })}>{text("Récupérer", "Recover")} · {item.project.filename} · {item.project.id.slice(0, 8)}</button>{attachment?.scopeId !== item.scopeId && <button type="button" onClick={async () => { try { await request(`library/attachments/${item.scopeId}`, { method: "DELETE", body: "{}" }); setRecoverableAttachments((items) => items.filter((entry) => entry.scopeId !== item.scopeId)); } catch (cause) { setError(cause.message); } }}>{text("Supprimer", "Remove")}</button>}</div>)}</div>}
        </div>
          </div>
        </details>
      </section>
      <section className="library-catalog-state" aria-live="polite">
        <strong>{text("Catalogue", "Catalog")}</strong>
        <span>{({
          queued: text("Mise à jour en attente", "Update queued"),
          building: text("Mise à jour en cours", "Update in progress"),
          failed: text("Mise à jour échouée", "Update failed"),
          ready: status?.stale || status?.pending ? text("Mise à jour en attente", "Update pending") : text("À jour", "Up to date"),
        })[status?.buildState?.status] || text("État inconnu", "Unknown state")}</span>
        {status?.stale && <span>{text("Les résultats peuvent être incomplets pendant la mise à jour.", "Results may be incomplete while the index updates.")}</span>}
        {status?.buildState?.status === "failed" && <span>{catalogFailureReason} {text("Vérifiez l’espace disponible.", "Check available storage.")}</span>}
        {catalogPollTimedOut && <span>{text("La mise à jour prend trop de temps.", "The update is taking too long.")}</span>}
        {(status?.buildState?.status === "failed" || catalogPollTimedOut) && <button type="button" onClick={() => document.getElementById("library-attach-file")?.click()}>{text("Choisir un classeur pour reconstruire l’index", "Choose a workbook to rebuild the index")}</button>}
      </section>
      {error && <p className="notice error" role="alert">{error}</p>}

      <div className="library-search-columns">
        <section className="library-results" hidden={intent === "ask"} aria-labelledby="library-results-heading">
          <h3 id="library-results-heading">{text("Résultats", "Results")}</h3>
          {search && <p className={`library-result-coverage ${complete ? "is-complete" : "is-incomplete"}`} role="status">
            {complete ? text("Recherche complète dans le périmètre et le contenu indexé.", "Search complete for the indexed content in this scope.") : text("Résultats partiels.", "Partial results.")}
            {/* Each limit that was reached: what it left out, and its value. */}
            {!!caps.length && <span> {caps.map(capLabel).join(" · ").replace(/^./u, (first) => first.toLocaleUpperCase())}.</span>}
            {search.pagination?.hasMore && <span> {text("D’autres résultats sont disponibles.", "More results are available.")}</span>}
          </p>}
          {search?.trace?.numericMatch && <p className="help library-result-rule">{text("Nombres enregistrés qui s’affichent ainsi, arrondis au nombre de décimales saisi. Ceux qui n’ont pas de libellé indexé sont lus directement dans les classeurs, sans libellé.", "Saved numbers that display this way, rounded to the decimals typed. Those without an indexed label are read straight from the workbooks, without a label.")}</p>}
          {search?.trace?.addressMatch && <p className="help library-result-rule">{text(`Aucun texte ne correspond : cellules situées à l’adresse ${search.trace.addressMatch.address}.`, `No text matches: cells located at address ${search.trace.addressMatch.address}.`)}</p>}
          {!search && !error && <p className="library-empty">{pending.search ? text("Recherche en cours…", "Searching…") : text("Lancez une recherche : les résultats s’affichent ici.", "Run a search: its results appear here.")}</p>}
          {search && results.length === 0 && <p className="library-empty">{text("Aucun résultat affiché pour cette requête et cette portée.", "No results are displayed for this query and scope.")}</p>}
          {results.slice(0, visibleResultCount).map((hit) => {
            const labels = hit.labels || [];
            const occurrenceState = occurrences[hit.handle];
            const shownOccurrences = occurrenceState?.rows || hit.occurrences || [];
            return <article className={`library-result ${selected?.handle === hit.handle ? "is-selected" : ""}`} key={`${hit.revision?.id}:${hit.kind}:${hit.address}:${hit.sheet}:${hit.entryId || ""}`}>
              <button type="button" className="library-result-select" onClick={() => selectResult(hit)}>
                <strong className="library-result-value">{searchText(hit.value, english)}</strong>
                <span>{revisionLabel({ filename: hit.filename, projectId: hit.revision?.projectId, sha256: hit.revision?.sha256 })}</span>
                <span>{hit.sheet}{hit.address ? `!${hit.address}` : ""} · {kindLabel(hit.kind)}</span>
                {/* The name of the button is what it shows, then what it does: speech input finds it by the words on screen. */}
                <span className="sr-only">{text("Afficher la piste", "Show lineage")}</span>
              </button>
              {hit.formula && <p className="library-evidence">{text("Formule enregistrée\u00a0:", "Saved formula:")} <code>{hit.formula}</code></p>}
              {hit.valueProvenance && <p className="library-evidence">{text("Origine de la valeur\u00a0:", "Value source:")} {provenanceLabel(hit.valueProvenance, english)}{hit.valueProvenance === "saved_cache" && ` · ${text("aucune formule n’a été recalculée", "no formula was recalculated")}`}</p>}
              {!!labels.length && <ul className="library-labels">{labels.map((label, index) => {
                const declared = ["table_column", "defined_name"].includes(label.method) || ["table_column", "defined_name"].includes(label.role);
                const heuristic = label.certainty === "heuristic" || !declared;
                const source = [label.sourceSheet || label.sheet, label.sourceCell || label.cell].filter(Boolean).join("!");
                return <li key={`${label.text}:${label.role}:${index}`}><span>{roleLabel(label.role || label.method)}</span><strong>{label.text}</strong><small>{declared ? text("Déclaré dans le classeur", "Declared in workbook") : heuristic ? text("Inféré · heuristique", "Inferred · heuristic") : text("Source non vérifiée", "Unverified source")}{source ? ` · ${text("source", "source")} ${source}` : ""}{label.certainty ? ` · ${label.certainty === "heuristic" ? text("certitude faible", "low certainty") : text("certitude déclarée", "declared certainty")}` : ""}</small></li>;
              })}</ul>}
              {hit.occurrenceCount !== undefined && <div className="library-occurrences">
                <span>{hit.occurrenceCount} {hit.occurrenceCount === 1 ? text("occurrence", "occurrence") : text("occurrences", "occurrences")} · {hit.occurrenceCountComplete ? text("comptage complet", "complete count") : text("comptage partiel", "partial count")}</span>
                {shownOccurrences.map((occurrence) => <button key={occurrence.handle || occurrence.address} type="button" onClick={() => selectResult({ ...hit, handle: occurrence.handle, sheet: occurrence.sheet || hit.sheet, address: occurrence.address })}>{occurrence.sheet || hit.sheet}!{occurrence.address}{occurrenceValue(occurrence, hit, english)}</button>)}
                {hit.occurrenceGroup && !occurrenceState?.done && (hit.occurrencesOmitted > 0 || !hit.occurrenceCountComplete) && <button type="button" onClick={() => addOccurrences(hit)}>{text("Afficher la page suivante", "Show next page")}</button>}
              </div>}
              {onOpenInWorkspace && hit.revision?.projectId && (workspaceNodeId(hit) || hit.sheet) && <div className="library-result-actions">
                <button
                  type="button"
                  className="library-open-workspace"
                  onClick={() => openWorkspaceTarget(hit)}
                  aria-label={`${text("Ouvrir dans l’espace de travail", "Open in workspace")} — ${[hit.filename, hit.sheet && hit.address ? `${hit.sheet}!${hit.address}` : hit.sheet || hit.name].filter(Boolean).join(" ")}`}
                >{text("Ouvrir dans l’espace de travail", "Open in workspace")}</button>
              </div>}
            </article>;
          })}
          {results.length > visibleResultCount && <button type="button" onClick={() => setVisibleResultCount((count) => count + 10)}>{text("Afficher 10 résultats supplémentaires", "Show 10 more results")}</button>}
          {search?.pagination?.hasMore && <button type="button" onClick={() => performSearch((search.pagination.offset || 0) + search.pagination.limit, search.generation)}>{text("Page de résultats suivante", "Next results page")}</button>}
        </section>
        <section className="library-lineage" hidden={intent === "ask" && !lineage} aria-labelledby="library-lineage-heading">
          <div className="library-section-heading"><h3 id="library-lineage-heading">{text("Piste de lignage", "Lineage trail")}</h3>
            <div className="library-lineage-controls">
              {onOpenInWorkspace && selected?.revision?.projectId && (workspaceNodeId(selected) || selected.sheet) && <button type="button" className="library-open-workspace" onClick={() => openWorkspaceTarget(selected)}>{text("Ouvrir dans l’espace de travail", "Open in workspace")}</button>}
              {intent === "search" && <label>{text("Sens", "Direction")}<select value={direction} onChange={(event) => { const nextDirection = event.target.value; setDirection(nextDirection); if (selected) selectResult(selected, nextDirection); }}><option value="upstream">{text("En amont", "Upstream")}</option><option value="downstream">{text("En aval", "Downstream")}</option></select></label>}
            </div>
          </div>
          {selected && lineageCoverage && <p className={`library-verdict ${lineageCoverage.complete ? "is-complete" : "is-incomplete"}`} role="status">
            {lineageCoverage.exhaustive ? text("Parcours exhaustif dans le périmètre chargé.", "Traversal exhaustive within the loaded scope.") : text("Parcours non exhaustif.", "Traversal is not exhaustive.")}
            {" "}{lineageCoverage.complete ? text("Lignage complet.", "Lineage complete.") : text("Lignage incomplet.", "Lineage incomplete.")}
            {lineageCoverage.boundaries?.length > 0 && ` ${text("Arrêts\u00a0:", "Stops:")} ${lineageCoverage.boundaries.map((reason) => searchText(SEARCH_BOUNDARY_LABELS[reason] || reason, english)).join(", ")}.`}
            {lineageCoverage.capsHit?.length > 0 && ` ${text("Limites\u00a0:", "Limits:")} ${lineageCoverage.capsHit.map(capLabel).join(", ")}.`}
            {lineageBoundaries.some((boundary) => boundary.stalePin) && ` ${text("Une épingle périmée empêche de confirmer la cible.", "A stale pin prevents confirmation of the target.")}`}
          </p>}
          {lineage && <div className="library-diagnostics">
            {(lineage.edges || []).filter((edge) => edge.resolutionStatus === "resolved_by_name").length > 0 && <p>{text("Résolution par nom : ", "Matched by name: ")}{countLabel((lineage.edges || []).filter((edge) => edge.resolutionStatus === "resolved_by_name").length, english, ["relation", "relations"], ["link", "links"])}{text(" ; la révision peut différer de celle visée lors de l’enregistrement du lien.", "; the revision may differ from the one the link was saved against.")}</p>}
            {(lineage.edges || []).flatMap((edge, index) => (edge.cacheDiagnostic || []).map((diagnostic, diagnosticIndex) => <p key={`cache:${index}:${diagnosticIndex}`}>{text("Valeur mise en cache comparée à la cible actuelle", "Saved cache compared with current target")} · {diagnostic.address}: {searchText(diagnostic.cached, english)} → {searchText(diagnostic.current, english)} · {diagnostic.agreement === false ? text("différent", "different") : diagnostic.agreement === true ? text("identique", "same") : text("comparaison inconnue", "comparison unknown")}</p>))}
          </div>}
          {lineage ? <div className="library-graph-layout">
            <nav className="library-revision-navigation" aria-label={text("Classeurs du graphe et cellules regroupées", "Graph workbooks and member cells")}>
              {graphView.expandedRevision && <button type="button" onClick={() => setExpandedRevision(null)}>{text("Vue des classeurs", "Workbook overview")}</button>}
              {graphView.groups.map(group => <div key={group.id}>
                <button type="button" aria-pressed={graphView.expandedRevision === group.id} onClick={() => setExpandedRevision(group.id)}>{text("Développer", "Expand")} · {group.filename} · {group.revision.projectId?.slice(0, 8)} · {group.revision.sha256?.slice(0, 8)}</button>
                <span>{group.members.slice(0, 12).map(coordinate).join(", ")}{group.members.length > 12 ? ` ${text("et", "and")} ${countLabel(group.members.length - 12, english, ["autre cellule", "autres cellules"], ["other cell", "other cells"])}` : ""}</span>
                {!!group.boundaries.length && <span className="library-boundary-summary">{boundaryText(group.boundaries)}</span>}
              </div>)}
            </nav>
            <p className="help library-graph-counts" role="status">{countLabel(graphView.edges.length, english, ["liaison affichée représentant", "liaisons affichées représentant"], ["link drawn representing", "links drawn representing"])} {countLabel(graphView.edges.reduce((sum, edge) => sum + (edge.weight || 1), 0), english, ["dépendance", "dépendances"], ["dependency", "dependencies"])} · {countLabel(0, english, ["lien synthétique", "liens synthétiques"], ["synthetic link", "synthetic links"])}. {countLabel(graphView.internalEdgesGrouped, english, ["relation interne regroupée", "relations internes regroupées"], ["internal relationship grouped", "internal relationships grouped"])}{text(". Développez un classeur pour suivre ses cellules. Les arrêts sont indiqués sur les cartes et dans les preuves.", ". Expand a workbook to follow its cells. Stops appear on cards and in evidence.")}</p>
            <div className="library-graph-canvas" ref={canvas} role="application" aria-label={text("Graphe de lignage. Une alternative en liste suit.", "Lineage graph. A list alternative follows.")} />
            <details className="library-accessible-graph" open>
              <summary>{text("Preuves détaillées par classeur et révision", "Evidence grouped by workbook revision")}</summary>
              {lineageGroups.map((group) => <section key={group.key} className="library-revision-group"><h4>{group.title || text("Révision inconnue", "Unknown revision")}</h4><ul>
                {group.nodes.map((node) => <li key={node.id}><strong>{lineageNodeLabels.get(node.id)}</strong>
                  <span>{text("Valeur enregistrée\u00a0:", "Saved value:")} {node.value == null ? text("aucune", "none") : searchText(node.value, english)} · {provenanceLabel(node.valueProvenance, english)}{node.valueProvenance === "saved_cache" && ` · ${text("aucune formule n’a été recalculée", "no formula was recalculated")}`}</span>
                  {node.formula && <span>{text("Formule\u00a0:", "Formula:")} <code>{node.formula}</code></span>}
                  {(node.labels || []).map((label, index) => <span key={`${node.id}:label:${index}`}>{roleLabel(label.role || label.method)} · {label.text} · {label.certainty === "heuristic" || !["table_column", "defined_name"].includes(label.method) ? text("inféré · certitude indicative", "inferred · indicative certainty") : text("déclaré", "declared")}{[label.sourceSheet || label.sheet, label.sourceCell || label.cell].filter(Boolean).length ? ` · ${text("source", "source")} ${[label.sourceSheet || label.sheet, label.sourceCell || label.cell].filter(Boolean).join("!")}` : ""}</span>)}
                </li>)}
              </ul></section>)}
              {lineageEdges.length > 0 && <ul>{lineageEdges.map((edge, index) => <li key={`${edge.source}:${edge.target}:${index}`}>{lineageNodeLabels.get(edge.source) || edge.source} → {lineageNodeLabels.get(edge.target) || edge.target} · {edge.kind === "external_link" ? text("lien externe", "external link") : edge.kind === "range" ? text("plage", "range") : text("dépendance de formule", "formula dependency")}{edge.resolutionStatus ? ` · ${statusLabel(edge.resolutionStatus)}` : ""}{edge.relationshipPath ? ` · ${text("référence", "reference")} ${edge.relationshipPath}` : ""}</li>)}</ul>}
              {lineageBoundaries.map((boundary, index) => {
                const nodeId = boundary.nodeId || boundary.node || boundary.sourceNode;
                return <p key={`boundary:${index}`}>{text("Frontière", "Boundary")} · {searchText(SEARCH_BOUNDARY_LABELS[boundary.reason] || boundary.reason, english)} · {lineageNodeLabels.get(nodeId) || ""}{boundary.stalePin ? ` · ${text("Épingle périmée", "Stale pin")}` : ""}{boundary.relationshipPath ? ` · ${boundary.relationshipPath}` : ""}{boundary.reference ? ` · ${boundary.reference}` : ""}</p>;
              })}
            </details>
          </div> : <p className="library-empty">{text("Choisissez un résultat pour suivre ses sources.", "Choose a result to follow its sources.")}</p>}
        </section>
      </div>
      <details className="library-links" open>
        <summary>{text("Liens externes", "External links")}</summary>
        <label>{text("État du lien", "Link status")}<select value={linkStatus} onChange={(event) => { setLinks([]); setLinkStatus(event.target.value); }}><option value="">{text("Tous", "All")}</option>{["ambiguous", "unresolved", "pinned", "resolved_by_name"].map((value) => <option key={value} value={value}>{statusLabel(value)}</option>)}</select></label>
        {linksCoverage?.complete === false && <p className="library-result-coverage is-incomplete">{text("Liste partielle :", "Partial list:")} {(linksCoverage.capsHit || []).map(capLabel).join(" · ")}</p>}
        {linksPending
          ? <p role="status">{text("Les liens apparaîtront lorsque l’indexation sera terminée.", "Links will appear when indexing completes.")}</p>
          : links.length === 0
            ? <p>{text("Aucun lien dans cette portée.", "No links in this scope.")}</p>
            : links.map((link) => {
          const pinned = link.status === "pinned" || link.pin;
          const targetOptions = revisions.filter((item) => item.revision?.sha256);
          const needsPin = ["ambiguous", "unresolved"].includes(link.status) || link.stalePin || pinned;
          const sourceRevision = link.sourceRevision || {};
          const sourceProject = revisions.find((item) => item.projectId === sourceRevision.projectId);
          const currentPin = link.pin && `${link.pin.projectId}:${link.pin.sha256}`;
          return <article key={link.id} className="library-link">
            <div><strong>{sourceProject?.filename || link.filename || sourceRevision.projectId || text("Classeur source", "Source workbook")}</strong>
              <span>{revisionLabel({ filename: sourceProject?.filename, projectId: sourceRevision.projectId, sha256: sourceRevision.sha256 })}</span>
              <span>{text("Cellule source", "Source cell")} · {link.sourceNode || text("non précisée", "not specified")}</span>
              <span>{link.reference || link.relationshipPath || text("Référence externe indisponible", "External reference unavailable")}</span>
              <span>{statusLabel(link.status)}{link.stalePin ? ` · ${text("épingle périmée", "stale pin")}` : ""}</span>
              {!!link.candidates?.length && <span>{text("Cibles possibles\u00a0:", "Possible targets:")} {link.candidates.map((candidate) => {
                const candidateProject = revisions.find((item) => item.projectId === candidate.projectId);
                return revisionLabel({ filename: candidateProject?.filename, projectId: candidate.projectId, sha256: candidate.sha256 });
              }).join(" · ")}</span>}
              {link.pin && <span>{text("Cible épinglée", "Pinned target")} · {revisionLabel({ filename: revisions.find((item) => item.projectId === link.pin.projectId)?.filename, projectId: link.pin.projectId, sha256: link.pin.sha256 })}</span>}
            </div>
            {needsPin && <>
              <label>{text("Révision cible", "Target revision")}<select aria-label={`${text("Révision cible pour", "Target revision for")} ${link.id}`} value={pinTargets[link.id] || currentPin || ""} onChange={(event) => setPinTargets((state) => ({ ...state, [link.id]: event.target.value }))}><option value="">{text("Choisir une révision", "Choose a revision")}</option>{targetOptions.map((item) => <option key={item.revision.id} value={`${item.projectId}:${item.revision.sha256}`}>{revisionLabel({ filename: item.filename, projectId: item.projectId, sha256: item.revision.sha256 })}</option>)}</select></label>
              <button type="button" onClick={() => pin(link)}>{pinned ? text("Confirmer cette cible", "Confirm this target") : text("Épingler cette cible", "Pin this target")}</button>
              {pinned && <button type="button" onClick={() => pin(link, true)}>{text("Retirer l’épingle", "Unpin")}</button>}
            </>}
          </article>;
        })}
        {linksPagination?.hasMore && <button type="button" onClick={() => refreshLinks(attachment?.scopeId, linkStatus, (linksPagination.offset || 0) + linksPagination.limit)}>{text("Afficher les liens suivants", "Show next links")}</button>}
      </details>
      <details id="library-trace" className="library-trace" open={intent === "ask" ? true : undefined}>
        <summary><h3 id="library-trace-heading" tabIndex={-1}>{text("Trace complète des opérations", "Full operation trace")}</h3></summary>
        {intent === "ask" && <AskTrace run={askRun} english={english} />}
        {intent === "search" && traceEvents.length === 0 && <p>{text("Aucune requête effectuée. La trace apparaîtra ici, y compris si aucun résultat n’est trouvé.", "No request yet. The trace will appear here, including when a search has no results.")}</p>}
        <ol>{traceEvents.map((event, index) => {
          const trace = event.trace || {};
          const scope = trace.scope || {};
          const counts = trace.counts || {};
          const operation = event.type === "search" ? text("Recherche", "Search") : event.type === "lineage" ? text("Lignage", "Lineage") : event.type === "occurrences" ? text("Occurrences", "Occurrences") : text("Import", "Import");
          const eventStatus = { pending: text("en cours", "pending"), completed: text("terminé", "completed"), failed: text("échec", "failed"), superseded: text("remplacé", "superseded") }[event.status];
          const directionName = event.detail === "upstream" ? text("En amont", "Upstream") : event.detail === "downstream" ? text("En aval", "Downstream") : event.detail;
          const revisionsInTrace = (trace.revisions || []).filter(Boolean).map((item) => revisionLabel({
            filename: revisions.find((revision) => revision.projectId === item.projectId)?.filename,
            projectId: item.projectId,
            sha256: item.sha256,
          }));
          return <li key={`${event.type}:${index}`}>
            <strong>{operation}{eventStatus ? ` · ${eventStatus}` : ""}</strong>
            <span>{event.type === "search"
              ? `${text("Requête\u00a0:", "Query:")} ${event.queryText} · ${text("Termes normalisés\u00a0:", "Normalized terms:")} ${(trace.terms || []).join(", ")} · ${text("Portée\u00a0:", "Scope:")} ${event.scopeLabel} · ${text("types\u00a0:", "types:")} ${(scope.kinds || []).map(kindLabel).join(", ")}`
              : event.type === "lineage"
                ? `${directionName} · ${text("révisions consultées\u00a0:", "revisions consulted:")} ${revisionsInTrace.join(", ") || text("en attente", "pending")}`
                : event.detail}</span>
            {event.error && <p className="library-trace-error">{text("Échec\u00a0:", "Failure:")} {event.error}</p>}
            {trace.normalization && <span>{text("Normalisation\u00a0:", "Normalization:")} {text("accents neutralisés, minuscules, tous les termes doivent correspondre", "accents folded, lower case, all terms must match")}</span>}
            {trace.scope?.scope && <span>{text("Périmètre\u00a0:", "Scope:")} {trace.scope.scope}</span>}
            {trace.limits && <span>{text("Budgets\u00a0:", "Budgets:")} {Object.entries(trace.limits).filter(([key]) => SEARCH_BUDGET_LABELS[key]).map(([key, value]) => `${searchText(SEARCH_BUDGET_LABELS[key], english)}: ${value}`).join(" · ")}</span>}
            <small>{trace.durationMs !== undefined ? traceTime(trace.durationMs) : ""}{trace.backend ? ` · ${trace.backend === "fts5" ? "FTS5" : text("recherche de secours", "fallback search")}` : ""}{trace.tool ? ` · ${operation}` : ""}{trace.capsHit?.length ? ` · ${text("arrêts\u00a0:", "stops:")} ${trace.capsHit.map(capLabel).join(", ")}` : ""}{trace.complete !== undefined ? ` · ${trace.complete ? text("couverture complète", "complete coverage") : text("couverture incomplète", "incomplete coverage")}` : event.complete !== undefined ? ` · ${event.complete ? text("couverture complète", "complete coverage") : text("couverture incomplète", "incomplete coverage")}` : ""}{trace.exhaustive !== undefined ? ` · ${trace.exhaustive ? text("parcours exhaustif", "exhaustive traversal") : text("parcours non exhaustif", "non-exhaustive traversal")}` : ""}</small>
            <details className="library-technical-trace"><summary>{text("Détails techniques", "Technical details")}</summary><pre>{JSON.stringify({ error: event.technicalError, generation: trace.generation, scope, revisions: trace.revisions, counts, limits: trace.limits, capsHit: trace.capsHit, direction: trace.direction }, null, 2)}</pre></details>
          </li>;
        })}</ol>
        {intent === "search" && <p className={`library-trace-last ${complete === false ? "is-incomplete" : ""}`}>{search ? (complete === false ? text("La recherche dans ce périmètre est incomplète ou tronquée.", "The scoped search is incomplete or truncated.") : text("La recherche du contenu indexé est complète dans ce périmètre.", "The indexed-content search is complete in this scope.")) : text("Aucune recherche exécutée.", "No search performed.")} {text("Une recherche complète du contenu indexé ne prouve pas l’absence d’une valeur dans les classeurs.", "A complete search of indexed content does not prove that a value is absent from workbooks.")}</p>}
      </details>
    </div>
  );
}

export function mountLibrarySearch(element, options = {}) {
  const root = createRoot(element);
  let update;
  function SearchRoot() {
    const [language, setLanguage] = useState(options.language || "fr");
    update = setLanguage;
    return <LibrarySearch apiBase={options.apiBase} language={language} onClose={options.onClose} onOpenInWorkspace={options.onOpenInWorkspace} translate={options.translate} />;
  }
  flushSync(() => root.render(<SearchRoot />));
  return {
    setLanguage: (language) => update(language),
    destroy: () => root.unmount(),
  };
}
