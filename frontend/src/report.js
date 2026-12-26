// The lineage view of the report that `linexcel analyze` writes: a list of the
// nodes, the graph around one of them, and its record. The page works from its
// own data, without a server; `viewer.py` writes the records and every word.
import { mount } from "./flow.jsx";

const data = JSON.parse(document.getElementById("lineage-data").textContent);
const $ = (id) => document.getElementById(id);
const say = (key, values = {}) =>
  data.words[key].replace(/\{(\w+)\}/g, (all, name) => values[name] ?? all);
const number = (n) => n.toLocaleString(data.language);

const DRAWN = 40; // Cards beyond this are too small to read.
const BESIDE = 8; // Cards in one column that can be read without zooming in.
const OUTSIDE = 12; // Cards of other sheets beside those of a large one.
const PAGE = 50;
const NO_SHEET = ":none"; // The filter for nodes on no sheet; no sheet is named so.
const nodes = new Map(data.nodes.map((node) => [node.id, node]));
// One for each node, in the same order, written and escaped by viewer.py.
const records = new Map(data.nodes.map((node, at) => [node.id, $("records").children[at]]));
const links = { sources: new Map(), uses: new Map() };
for (const [source, target, kind] of data.edges) {
  for (const [side, at, other] of [["sources", target, source], ["uses", source, target]]) {
    if (!links[side].has(at)) links[side].set(at, []);
    links[side].get(at).push({ id: other, kind });
  }
}
const linked = (id, side) => links[side].get(id) || [];
const address = (id) => `#${new URLSearchParams({ node: id })}`;

let selected = null;
let depth = 1;
let listed = PAGE;
let beside = BESIDE; // Links drawn on each side of a node.
let flow = null;

function element(tag, attributes = {}, ...children) {
  const made = document.createElement(tag);
  for (const [name, value] of Object.entries(attributes)) made.setAttribute(name, value);
  made.append(...children.filter((child) => child != null));
  return made;
}

/* ---------------------------------------------------------------- the list */

/** A cell as Excel or a person writes it: `'My sheet'!$B$6`, `B6`. */
function cellOf(query) {
  const found = /^(?:(.+)!)?\$?([a-z]{1,3})\$?(\d+)$/i.exec(query);
  if (!found) return null;
  const column = [...found[2].toUpperCase()].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
  const sheet = found[1]?.replace(/^'|'$/g, "").replaceAll("''", "'").toLowerCase();
  return { sheet, row: Number(found[3]), column };
}

function holds(node, cell) {
  if (!node.box || (cell.sheet && cell.sheet !== node.sheet.toLowerCase())) return false;
  const [top, left, bottom, right] = node.box;
  return cell.row >= top && cell.row <= bottom && cell.column >= left && cell.column <= right;
}

/** How well a node answers a query: 0 is best, -1 is not at all. */
function rank(node, query, cell) {
  if (cell && holds(node, cell)) return 0;
  const names = [node.name, node.label, node.id].map((text) => text.toLowerCase());
  if (names.includes(query)) return 0;
  if (names.some((text) => text.includes(query))) return 1;
  return node.formula.toLowerCase().includes(query) ? 2 : -1;
}

const filters = ["sheet", "kind", "state"];
const chosen = () => filters.filter((name) => $(`filter-${name}`).value);
const sheetOf = (node) => node.sheet || NO_SHEET;
const kept = (node) =>
  chosen().every((name) => {
    const value = name === "sheet" ? sheetOf(node) : node[name];
    return value === $(`filter-${name}`).value;
  });

function matches() {
  const query = $("search").value.trim().toLowerCase();
  const found = query
    ? data.nodes
        .map((node) => ({ node, rank: rank(node, query, cellOf(query)) }))
        .filter((item) => item.rank >= 0)
        .sort((a, b) => a.rank - b.rank)
        .map((item) => item.node)
    : data.nodes;
  const shown = found.filter(kept);
  return { shown, outside: found.length - shown.length };
}

function list() {
  const { shown, outside } = matches();
  $("shown").textContent = shown.length ? say("nodes", { n: number(shown.length) }) : say("none");
  const clear = $("clear-filters");
  clear.hidden = !outside || !$("search").value.trim();
  clear.textContent = say("outside", { n: number(outside) });
  $("node-list").replaceChildren(...shown.slice(0, listed).map(entry));
  $("more-nodes").hidden = shown.length <= listed;
}

function entry(node) {
  const detail = [node.label && node.name, node.value || node.formula].filter(Boolean).join(" · ");
  const link = element(
    "a",
    { href: address(node.id), "data-node": node.id },
    element("strong", {}, node.label || node.name),
    detail ? element("small", {}, detail) : null,
  );
  if (node.state === "different" || node.state === "refused") {
    link.append(
      element("span", { class: "verdict", "data-verdict": node.state }, data.words[node.state]),
    );
  }
  if (node.id === selected) link.setAttribute("aria-current", "true");
  return element("li", {}, link);
}

/* ---------------------------------------------------------------- the graph */

/** The nodes at most `depth` links away, nearest first, up to what can be read. */
function around(id) {
  const tones = new Map([[id, "focus"]]);
  let edge = [id];
  let left = 0;
  for (let step = 0; step < depth; step++) {
    const next = [];
    for (const at of edge) {
      for (const side of ["sources", "uses"]) {
        let drawn = 0;
        for (const { id: other } of linked(at, side)) {
          if (tones.has(other)) continue;
          if (tones.size >= DRAWN || drawn >= beside) {
            left += 1;
            continue;
          }
          drawn += 1;
          const tone = side === "sources" ? "source" : "usage";
          tones.set(other, at === id ? tone : tones.get(at) === tone ? tone : "context");
          next.push(other);
        }
      }
    }
    edge = next;
  }
  return {
    tones,
    notice: left ? say("cut", { n: number(tones.size) }) : "",
    more: left > 0 && beside < DRAWN && tones.size < DRAWN,
  };
}

function card(node, tone = "") {
  return {
    id: node.id,
    nodeId: node.id,
    original: node,
    type: node.kind === "group" ? "formulaGroup" : "cell",
    kindLabel: [node.kindLabel, node.label].filter(Boolean).join(" · "),
    title: node.name,
    count: node.count > 1 ? number(node.count) : undefined,
    subtitle: node.formula,
    valueLabel: node.value,
    tone: node.outside && tone !== "focus" ? "outside" : tone,
  };
}

/** One card for each sheet, when there are too many nodes to draw. */
function sheetMap(shown) {
  const sheets = new Map();
  for (const node of shown) sheets.set(sheetOf(node), (sheets.get(sheetOf(node)) || 0) + 1);
  const weights = new Map();
  for (const [source, target] of data.edges) {
    const pair = [source, target].map((id) => sheetOf(nodes.get(id)));
    if (pair[0] === pair[1] || !pair.every((sheet) => sheets.has(sheet))) continue;
    const key = JSON.stringify(pair);
    weights.set(key, (weights.get(key) || 0) + 1);
  }
  const cards = [...sheets].map(([sheet, count]) => ({
    id: sheet,
    original: { sheet },
    type: "sheet",
    kindLabel: say("sheet"),
    title: sheet === NO_SHEET ? say("no_sheet") : sheet,
    count: number(count),
  }));
  const edges = [...weights].map(([key, weight]) => {
    const [source, target] = JSON.parse(key);
    return { source, target, weight };
  });
  return { cards, edges, notice: say("sheet_map") };
}

function drawing() {
  if (selected) {
    const { tones, notice, more } = around(selected);
    return { cards: [...tones].map(([id, tone]) => card(nodes.get(id), tone)), notice, more };
  }
  const { shown } = matches();
  const narrowed = chosen().length || $("search").value.trim();
  const sheets = new Set(shown.map((node) => node.sheet));
  if (shown.length > DRAWN && !narrowed && sheets.size > 1) return sheetMap(shown);
  const degree = (node) => linked(node.id, "sources").length + linked(node.id, "uses").length;
  const drawn = [...shown].sort((a, b) => degree(b) - degree(a)).slice(0, DRAWN);
  const cards = drawn.map((node) => card(node));
  const notices = [];
  if (shown.length > DRAWN) {
    notices.push(say("most_linked", { n: number(drawn.length), total: number(shown.length) }));
  }
  if ($("filter-sheet").value) {
    // What the sheet reads and feeds elsewhere, or its formulas cannot be followed.
    const beyond = new Map();
    for (const node of drawn) {
      for (const { id } of [...linked(node.id, "sources"), ...linked(node.id, "uses")]) {
        if (sheetOf(nodes.get(id)) === $("filter-sheet").value) continue;
        beyond.set(id, (beyond.get(id) || 0) + 1);
      }
    }
    const room = Math.max(OUTSIDE, DRAWN - drawn.length);
    const nearest = [...beyond].sort((a, b) => b[1] - a[1]).slice(0, room);
    cards.push(...nearest.map(([id]) => card(nodes.get(id), "outside")));
    const left = beyond.size - nearest.length;
    if (left) notices.push(say("outside_cut", { n: number(left) }));
  }
  return { cards, notice: notices.join(" ") };
}

function draw() {
  for (const button of document.querySelectorAll("[data-depth]")) {
    button.setAttribute("aria-pressed", String(Number(button.dataset.depth) === depth));
    button.disabled = !selected;
  }
  const { cards, edges, notice, more } = drawing();
  $("graph-notice").hidden = !notice;
  $("graph-notice").querySelector("span").textContent = notice || "";
  $("graph-notice").querySelector("button").hidden = !more;
  if (!flow) return;
  const ids = new Set(cards.map((made) => made.id));
  const shown =
    edges ||
    data.edges
      .filter(([source, target]) => ids.has(source) && ids.has(target))
      .map(([source, target, , approximate]) => ({ source, target, membership: approximate }));
  flow.render(cards, shown, { language: data.language === "fr" ? "fr" : "en", selected });
}

/** The graph as it is on screen, for a message or a document. */
function picture() {
  const stage = $("graph").getBoundingClientRect();
  const canvas = element("canvas", { width: stage.width * 2, height: stage.height * 2 });
  const pen = canvas.getContext("2d");
  const { x, y, zoom } = flow.getViewport();
  const paint = (style) => ({ fill: style.backgroundColor, line: style.borderTopColor });
  pen.scale(2, 2);
  pen.fillStyle = getComputedStyle($("graph")).backgroundColor;
  pen.fillRect(0, 0, stage.width, stage.height);
  pen.save();
  pen.translate(x, y);
  pen.scale(zoom, zoom);
  for (const path of $("graph").querySelectorAll(".react-flow__edge-path")) {
    const end = path.getPointAtLength(path.getTotalLength());
    const before = path.getPointAtLength(path.getTotalLength() - 8);
    const turn = Math.atan2(end.y - before.y, end.x - before.x);
    pen.strokeStyle = pen.fillStyle = getComputedStyle(path).stroke;
    pen.lineWidth = parseFloat(getComputedStyle(path).strokeWidth);
    pen.stroke(new Path2D(path.getAttribute("d")));
    pen.beginPath();
    pen.moveTo(end.x, end.y);
    for (const side of [0.45, -0.45]) {
      pen.lineTo(end.x - 9 * Math.cos(turn + side), end.y - 9 * Math.sin(turn + side));
    }
    pen.fill();
  }
  pen.restore();
  for (const made of $("graph").querySelectorAll(".flow-card")) {
    const box = made.getBoundingClientRect();
    const left = box.left - stage.left;
    const top = box.top - stage.top;
    const { fill, line } = paint(getComputedStyle(made));
    pen.fillStyle = fill;
    pen.strokeStyle = line;
    pen.lineWidth = zoom;
    pen.fillRect(left, top, box.width, box.height);
    pen.strokeRect(left, top, box.width, box.height);
    for (const part of made.querySelectorAll(".flow-kind, strong, .flow-count, .flow-subtitle, .flow-value")) {
      const place = part.getBoundingClientRect();
      const style = getComputedStyle(part);
      pen.save();
      pen.beginPath();
      pen.rect(place.left - stage.left, place.top - stage.top, place.width, place.height);
      pen.clip();
      pen.font = `${style.fontWeight} ${parseFloat(style.fontSize) * zoom}px ${style.fontFamily}`;
      pen.fillStyle = style.color;
      pen.textBaseline = "middle";
      pen.fillText(part.textContent, place.left - stage.left, (place.top + place.bottom) / 2 - stage.top);
      pen.restore();
    }
  }
  canvas.toBlob((blob) => {
    const link = element("a", { href: URL.createObjectURL(blob), download: "linexcel-lineage.png" });
    link.click();
    // The download reads it after this turn.
    setTimeout(() => URL.revokeObjectURL(link.href), 10000);
  });
}

/* ---------------------------------------------------------------- the record */

function relations(id, side) {
  const found = linked(id, side);
  if (!found.length) return null;
  const rows = element("ul", { class: "plain" });
  const more = element("button", { type: "button" }, say("show_more"));
  let shown = 0;
  more.onclick = () => {
    for (const { id: other, kind } of found.slice(shown, shown + PAGE)) {
      const node = nodes.get(other);
      rows.append(
        element(
          "li",
          {},
          element("a", { href: address(other) }, element("code", {}, node.name)),
          node.label ? ` ${node.label}` : null,
          kind === "dep" ? null : element("small", { class: "muted" }, ` ${kind}`),
        ),
      );
    }
    shown += PAGE;
    more.hidden = shown >= found.length;
  };
  more.onclick();
  const title = element("h3", {}, `${say(side)} (${number(found.length)})`);
  return element("div", {}, title, rows, more);
}

function show() {
  const node = nodes.get(selected);
  for (const link of $("node-list").querySelectorAll("a")) {
    if (link.dataset.node === selected) {
      link.setAttribute("aria-current", "true");
      const index = $("node-list").parentElement;
      const [place, frame] = [link, index].map((shown) => shown.getBoundingClientRect());
      if (place.top < frame.top || place.bottom > frame.bottom) {
        index.scrollTop += place.top - frame.top - frame.height / 3;
      }
    } else link.removeAttribute("aria-current");
  }
  const record = $("record");
  record.replaceChildren((records.get(selected) || $("placeholder")).content.cloneNode(true));
  record.scrollTop = 0;
  record
    .querySelector(".relations")
    ?.append(...[relations(node.id, "sources"), relations(node.id, "uses")].filter(Boolean));
}

async function copy(button) {
  // The page may have moved to a sheet since: the link is the one of this record.
  const text = button.dataset.copy ?? new URL(address(selected), location.href).href;
  let done = true;
  try {
    await navigator.clipboard.writeText(text);
  } catch {
    // Refused to a page opened from a file or shown in a notebook.
    const field = element("textarea", { class: "offscreen" });
    field.value = text;
    document.body.append(field);
    field.select();
    done = document.execCommand("copy");
    field.remove();
    button.focus();
  }
  button.textContent = say(done ? "copied" : "copy_failed");
}

/* ---------------------------------------------------------------- navigation */

// The address says what is shown: a link to a node can be kept and sent, and
// the browser's own buttons go back and forward through the nodes opened.
function follow() {
  const place = location.hash.slice(1);
  const id = new URLSearchParams(place).get("node");
  if (id && nodes.has(id)) selected = id;
  else if (place === "explorer") selected = null;
  else {
    const target = place && document.getElementById(decodeURIComponent(place));
    if (target instanceof HTMLDetailsElement) target.open = true;
    return;
  }
  const asked = $("explorer").contains(document.activeElement);
  beside = BESIDE;
  show();
  draw();
  if (!id) return;
  const box = $("record").getBoundingClientRect();
  if (box.top < 0 || box.bottom > innerHeight + 80) $("explorer").scrollIntoView();
  // The link that was followed may be gone with the record that held it.
  if (!asked || document.activeElement === document.body) {
    $("record").querySelector("h3")?.focus({ preventScroll: true });
  }
}

function narrow() {
  listed = PAGE;
  list();
  if (selected) location.hash = "explorer";
  else draw();
}

function start() {
  for (const name of filters) $(`filter-${name}`).onchange = narrow;
  $("search").oninput = () => {
    listed = PAGE;
    list();
    if (!selected) draw();
  };
  $("search").onkeydown = (event) => {
    if (event.key === "Enter") $("node-list").querySelector("a")?.click();
    if (event.key === "ArrowDown") $("node-list").querySelector("a")?.focus();
    if (!["Enter", "ArrowDown"].includes(event.key)) return;
    event.preventDefault();
  };
  $("node-list").onkeydown = (event) => {
    const step = { ArrowDown: 1, ArrowUp: -1 }[event.key];
    if (!step) return;
    event.preventDefault();
    const all = [...$("node-list").querySelectorAll("a")];
    const next = all.indexOf(document.activeElement) + step;
    (all[next] || (next < 0 ? $("search") : all.at(-1))).focus();
  };
  $("clear-filters").onclick = () => {
    for (const name of filters) $(`filter-${name}`).value = "";
    narrow();
    $("search").focus();
  };
  $("more-nodes").onclick = () => {
    const first = listed;
    listed += PAGE;
    list();
    $("node-list").querySelectorAll("a")[first]?.focus();
  };
  for (const button of document.querySelectorAll("[data-depth]")) {
    button.onclick = () => {
      depth = Number(button.dataset.depth);
      draw();
    };
  }
  $("graph-notice").querySelector("button").onclick = () => {
    beside = DRAWN;
    draw();
  };
  $("save-picture").onclick = picture;
  $("record").onclick = (event) => {
    const button = event.target.closest("[data-copy], [data-copy-link]");
    if (button) copy(button);
  };
  addEventListener("keydown", (event) => {
    const typing = event.target.closest?.("input, select, textarea");
    if (event.key === "/" && !typing && !event.ctrlKey && !event.metaKey && !event.altKey) {
      event.preventDefault();
      $("search").focus();
    }
    if (event.key === "Escape" && !typing && selected) location.hash = "explorer";
  });
  addEventListener("hashchange", follow);
  const opened = mount($("graph"), {
    // The report keeps its graph in a frame of its own height at every window size.
    wheelZooms: true,
    onSelect: (node) => {
      if (node.id) location.hash = address(node.id);
      else {
        $("filter-sheet").value = sheetOf(node);
        narrow();
      }
    },
  });
  // React reports its failure to the console and leaves the place empty. The
  // list and the records stay: they tell the same links in words.
  if ($("graph").childElementCount) flow = opened;
  else {
    $("graph").textContent = say("no_graph");
    $("save-picture").disabled = true;
  }
  list();
  show();
  draw();
  follow();
}

if (data.nodes.length) start();
