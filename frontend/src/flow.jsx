// The graph of cards: the canvas of the application and of the report that
// `linexcel analyze` writes (report.js), from one source.
import React, { memo, useEffect, useState, useRef } from "react";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import {
  ReactFlow,
  ReactFlowProvider,
  MiniMap,
  Controls,
  Background,
  Handle,
  Position,
  MarkerType,
  Panel,
  BaseEdge,
} from "@xyflow/react";
import dagre from "@dagrejs/dagre";
import "@xyflow/react/dist/style.css";
import "./flow.css";

const Card = memo(({ data, selected }) => (
  <article
    data-no-i18n=""
    className={`flow-card ${data.tone || ""} ${selected ? "is-selected" : ""}`}
    title={[data.kindLabel, data.title, data.subtitle, data.valueLabel].filter(Boolean).join('\n')}
  >
    {Object.entries({left:Position.Left,right:Position.Right,top:Position.Top,bottom:Position.Bottom}).flatMap(([side,position])=>['source','target'].map(type=><Handle key={`${type}-${side}`} id={`${type}-${side}`} type={type} position={position} isConnectable={false} />))}
    <span className="flow-kind">{data.kindLabel}</span>
    <div className="flow-title-row"><strong>{data.title}</strong>{data.count!==undefined&&<span className="flow-count">{data.count}</span>}</div>
    <span className="flow-subtitle">{data.subtitle}</span>
    {data.valueLabel&&<span className="flow-value">{data.valueLabel}</span>}
  </article>
));
const nodeTypes = { cell: Card, formulaGroup: Card, sheet: Card, cellGroup: Card };
export function countLabel(count, english, french, en) {
  const forms = english ? en : french;
  const singular = Number(count) === 1 || (!english && Number(count) === 0);
  return `${count} ${forms[singular ? 0 : 1]}`;
}
function LayeredEdge({
  id,
  sourceX,
  sourceY,
  targetX,
  targetY,
  sourcePosition,
  targetPosition,
  markerEnd,
  data,
  label,
}) {
  const points = (
    data?.points || [
      { x: sourceX, y: sourceY },
      { x: targetX, y: targetY },
    ]
  ).map((p) => ({ ...p }));
  if (!data?.bundle) {
    const boundary=(x,y,side)=>({x:x+(side==='right'?-3:side==='left'?3:0),y:y+(side==='bottom'?-3:side==='top'?3:0)});
    // A direction of a cycle leaves and reaches the border too, slid along it
    // as far as the layout slid its route (separateReciprocalEdge).
    const port=(x,y,side,shift)=>{const p=boundary(x,y,side);return shift?{x:p.x+shift.x,y:p.y+shift.y}:p};
    const start=port(sourceX,sourceY,sourcePosition,data?.reciprocal?.source);
    const end=port(targetX,targetY,targetPosition,data?.reciprocal?.target);
    const first=points[0],last=points.at(-1);
    // Dagre's terminal intersection need not be at the handle's midpoint.
    // Join along the card border; replacing the intersection with the handle
    // made a new diagonal that could cut through an unrelated card.
    if(!data?.reciprocal||Math.hypot(start.x-first.x,start.y-first.y)>4)points.unshift(start,sourcePosition==='left'||sourcePosition==='right'?{x:first.x,y:start.y}:{x:start.x,y:first.y});
    if(!data?.reciprocal||Math.hypot(end.x-last.x,end.y-last.y)>4)points.push(targetPosition==='left'||targetPosition==='right'?{x:last.x,y:end.y}:{x:end.x,y:last.y},end);
  }
  const path = points.map((p, i) => `${i ? "L" : "M"}${p.x},${p.y}`).join(" "),
    center = data?.labelPoint || (data?.bundle ? {x:(points[0].x+points.at(-1).x)/2,y:(points[0].y+points.at(-1).y)/2} : points[Math.floor(points.length / 2)]);
  return (
    <>
      <BaseEdge
        id={id}
        path={path}
        markerEnd={markerEnd}
        label={data?.bundleLabel || label}
        labelX={center.x}
        labelY={center.y}
      />
    </>
  );
}
const edgeTypes = { layered: LayeredEdge };

// The two directions of a cycle share one route. Each is drawn beside it for
// its whole length, ends included, so the two never meet: to the right of its
// direction between left and right ports, to the left between top and bottom
// ones. `spacing` is how far, per axis. The ends slide along the card border;
// the edge keeps by how much, for LayeredEdge to start again from the border
// once a card has been moved. The route is orthogonal, as layered() draws it.
// Exported with placeEdgeLabels: the tests also give them routes and cards
// that no Dagre layout produces, such as a cycle within one rank.
export function separateReciprocalEdge(edge, points, sourceSide, spacing = { x: 12, y: 12 }) {
  const hand = sourceSide === 'left' || sourceSide === 'right' ? 1 : -1;
  const route = points.filter((p, i) => !i || p.x !== points[i - 1].x || p.y !== points[i - 1].y);
  if (route.length < 2) return; // A route without a segment has no side.
  // A segment's direction turned a quarter towards its side, scaled per axis.
  const normals = route.slice(1).map((end, i) => ({
    x: -Math.sign(end.y - route[i].y) * spacing.x * hand,
    y: Math.sign(end.x - route[i].x) * spacing.y * hand,
  }));
  const moved = route.map((point, i) => {
    const before = normals[i - 1], after = normals[i];
    // A corner moves along both normals; an end or a straight joint along one.
    const shifts = before && after && (before.x !== after.x || before.y !== after.y)
      ? [before, after] : [before || after];
    return shifts.reduce((p, n) => ({ x: p.x + n.x, y: p.y + n.y }), point);
  });
  const shift = (from, to) => ({ x: to.x - from.x, y: to.y - from.y });
  edge.data = {
    ...edge.data,
    reciprocal: { source: shift(route[0], moved[0]), target: shift(route.at(-1), moved.at(-1)) },
  };
  points.splice(0, points.length, ...moved);
}

// A count drawn on its link is moved when it would sit on a card, on another
// count or on the stroke of another link; a count that is clear stays where
// it was. It moves along its own link. On a phone's stack it moves rightwards
// along the gap above the card it points to instead: its link runs in the
// corridor left of the cards, which a view framed on the cards may cut.
export function placeEdgeLabels(nodes, edges, stack = false) {
  const occupied = [];
  const cards = nodes.map(({position: {x, y}}) => ({left:x, right:x+232, top:y, bottom:y+104}));
  const column = {
    left: Math.min(...cards.map(card => card.left)) - 16,
    right: Math.max(...cards.map(card => card.right)),
  };
  const intersects = (a, b) =>
    a.left < b.right && a.right > b.left && a.top < b.bottom && a.bottom > b.top;
  const strokes = edges.flatMap(edge => {
    const points = edge.data?.points;
    if (edge.hidden || !points) return [];
    return points.slice(1).map((end, index) => {
      const start = points[index];
      return {edge, left: Math.min(start.x, end.x)-1, right: Math.max(start.x, end.x)+1,
        top: Math.min(start.y, end.y)-1, bottom: Math.max(start.y, end.y)+1};
    });
  });
  for (const edge of edges) {
    const {data, label, hidden} = edge;
    if (!label || hidden || data?.bundle || !data?.points) continue;
    const {points} = data;
    const original = data.labelPoint || points[Math.floor(points.length / 2)];
    const half = 7 + 4 * String(label).length;
    const box = ({x, y}) => ({left:x-half, right:x+half, top:y-10, bottom:y+10});
    const clear = point => {
      const bounds = box(point);
      return !occupied.some(other => intersects(bounds, other)) &&
        !strokes.some(stroke => stroke.edge !== edge && intersects(bounds, stroke)) &&
        !cards.some(card => intersects(bounds, card)) &&
        (!stack || (bounds.left >= column.left && bounds.right <= column.right));
    };
    let point = original;
    if (!clear(point)) {
      const candidates = stack
        ? Array.from({ length: 8 }, (_, step) => ({ x: original.x + (step + 1) * (2 * half + 4), y: original.y }))
        : points.slice(1).flatMap((end, index) => {
          const start = points[index];
          return [.5, .25, .75].map(fraction => ({
            x: start.x + (end.x-start.x)*fraction,
            y: start.y + (end.y-start.y)*fraction,
          }));
        }).sort((a,b) =>
          Math.hypot(a.x-original.x,a.y-original.y) - Math.hypot(b.x-original.x,b.y-original.y));
      point = candidates.find(clear) || original;
    }
    edge.data = {...data, labelPoint: point};
    occupied.push(box(point));
  }
}

function Dock({ elements = [] }) {
  const ref = useRef(null);
  useEffect(() => {
    const slots = elements.map((element) => {
      const slot = document.createComment("graph control position");
      element.before(slot);
      ref.current.append(element);
      return { element, slot };
    });
    return () =>
      slots.forEach(({ element, slot }) => {
        slot.after(element);
        slot.remove();
      });
  }, []);
  return <div ref={ref} className="graph-docked-controls" />;
}

function layered(nodes, edges, portrait, aspect, availableWidth, availableHeight, stack = false) {
  const links = new Set(edges.map(({ source, target }) => JSON.stringify([source, target])));
  const reciprocal = ({ source, target }) => source !== target && links.has(JSON.stringify([target, source]));
  if (stack) {
    const positions = new Map(nodes.map((node, index) => [node.id, { x: 30, y: 30 + index * 144 }]));
    // The two directions of a cycle share the lane of the first one given,
    // moved 4 px right, and run 4 px either side of it: apart, and no
    // further left than the corridor's other lanes.
    const pairs = new Map();
    for (const [index, edge] of edges.entries()) {
      const a = positions.get(edge.source), b = positions.get(edge.target);
      const pair = JSON.stringify([edge.source, edge.target].sort());
      if (!pairs.has(pair)) pairs.set(pair, index);
      const lane = reciprocal(edge) ? 16 - (pairs.get(pair) % 3) * 5 : 12 - (index % 3) * 5;
      edge.sourceHandle = 'source-left';
      edge.targetHandle = 'target-left';
      // The narrow left corridor holds the path; keep its label in the gap
      // above the lower card so the viewport never clips the relationship.
      const points = [{ x: a.x, y: a.y + 52 }, { x: lane, y: a.y + 52 }, { x: lane, y: b.y + 52 }, { x: b.x, y: b.y + 52 }];
      if (reciprocal(edge)) separateReciprocalEdge(edge, points, 'left', { x: 4, y: 12 });
      edge.data = { ...edge.data, labelPoint: { x: lane + 42, y: Math.max(a.y, b.y) - 20 }, points };
    }
    return nodes.map(node => ({ ...node, position: positions.get(node.id) }));
  }
  const owned=nodes.filter(n=>n.data.tone!=='outside'),outside=nodes.find(n=>n.data.tone==='outside');
  const ownedIds=new Set(owned.map(n=>n.id));
  const leaf=owned.length>1&&owned.every(n=>n.data.original.nodeId)&&!edges.some(e=>ownedIds.has(e.source)&&ownedIds.has(e.target));
  if(leaf){
    const columns=Math.max(1,Math.min(6,Math.ceil(Math.sqrt(owned.length*aspect/2.23))));
    owned.forEach((n,i)=>{n.position={x:(i%columns)*272,y:Math.floor(i/columns)*144};});
    const width=columns*272-40,height=Math.ceil(owned.length/columns)*144-40;
    if(outside)outside.position={x:width+110,y:Math.max(0,(height-104)/2)};
    // All exact cell relationships remain in the text list/model. Render only
    // one weighted link per direction between the grid boundary and outside.
    // Individual bidirectional buses used to draw a box around every card.
    for (const incoming of [false, true]) {
      const bundle = edges.filter(e => outside && (incoming ? e.source : e.target) === outside.id);
      bundle.forEach(e => {e.hidden = true;});
      if (!bundle.length) continue;
      const edge = bundle[0], y = height/2 + (incoming ? -14 : 14);
      const grid = {x:width+8,y}, rest = {x:outside.position.x,y:outside.position.y+52+(incoming?-14:14)};
      edge.hidden = false;
      edge.sourceHandle = incoming ? 'source-left' : 'source-right';
      edge.targetHandle = incoming ? 'target-right' : 'target-left';
      edge.data = {...edge.data,bundle:true,points:incoming?[rest,grid]:[grid,rest],
        bundleLabel:String(bundle.reduce((sum,e)=>sum+(e.weight||1),0))};
    }
    return nodes;
  }
  const build = (direction, align, ranker='network-simplex', nodesep=20) => {
  const graph = new dagre.graphlib.Graph({ multigraph: true });
  graph.setGraph({
    rankdir: direction,
    ranksep: 70,
    nodesep,
    edgesep: 8,
    align,
    ranker,
    marginx: 30,
    marginy: 30,
  });
  graph.setDefaultEdgeLabel(() => ({}));
  [...nodes].sort((a,b)=>a.id.localeCompare(b.id)).forEach((node) => graph.setNode(node.id, { width: 232, height: 104 }));
  edges.forEach((edge) =>
    graph.setEdge(
      edge.source,
      edge.target,
      { weight: Math.min(Number(edge.label) || 1, 100) },
      edge.id,
    ),
  );
  dagre.layout(graph);
  // Cards of one layer that have the same links can be drawn in any order
  // without adding a crossing, and Dagre's choice for them changed between
  // its versions. Keep the order in which their links were given: the server
  // lists the sources of a cell in a stable order.
  const links = new Map(nodes.map((node) => [node.id, new Set()]));
  const given = new Map();
  edges.forEach((edge, index) => {
    links.get(edge.source)?.add(`>${edge.target}`);
    links.get(edge.target)?.add(`<${edge.source}`);
    for (const id of [edge.source, edge.target]) if (!given.has(id)) given.set(id, index);
  });
  const [along, across] = direction === "LR" ? ["x", "y"] : ["y", "x"];
  const interchangeable = new Map();
  for (const node of nodes) {
    const key = `${graph.node(node.id)[along]}|${[...links.get(node.id)].sort().join(" ")}`;
    if (!interchangeable.has(key)) interchangeable.set(key, []);
    interchangeable.get(key).push(node.id);
  }
  for (const ids of interchangeable.values()) {
    if (ids.length < 2) continue;
    const places = ids.map((id) => graph.node(id)[across]).sort((a, b) => a - b);
    ids
      .sort((a, b) => (given.get(a) ?? Infinity) - (given.get(b) ?? Infinity) || a.localeCompare(b))
      .forEach((id, index) => {
        graph.node(id)[across] = places[index];
      });
  }
  return graph;
  };
  const fit = g => Math.min(availableWidth/(g.graph().width-60), availableHeight/(g.graph().height-60));
  let graph = build("LR");
  // Dagre offers several legal alignments. Choose a tighter layered variant
  // for a small neighborhood before considering any oversized-rank fallback.
  if(nodes.length<=40 && fit(graph)<.5){
    for(const ranker of ['network-simplex','longest-path'])for(const align of ['UL','DL']){
      const candidate=build('LR',align,ranker,8);
      if(fit(candidate)>fit(graph))graph=candidate;
    }
  }
  if (portrait) {
    const vertical = build("TB");
    portrait = fit(vertical)>fit(graph);
    if (portrait) graph = vertical;
  }
  // Pack unusually broad ranks after Dagre assigns their dependency layers.
  // The bounded overview remains useful even when siblings cannot be grouped.
  const ranks=new Map();
  for(const n of nodes){const p=graph.node(n.id),key=portrait?p.y:p.x;
    if(!ranks.has(key))ranks.set(key,[]);ranks.get(key).push(n);}
  const maxRank=Math.max(...[...ranks.values()].map(rank=>rank.length));
  // Normal neighborhoods retain Dagre's dependency layers. A capped heterogeneous
  // fanout can still exceed the viewport after semantic grouping; only wrap
  // genuinely oversized ranks, inside their own dependency layer.
  if(nodes.length>40 && maxRank>16 && availableHeight/(maxRank*124)<.35){
    let offset=30;
    for(const [,rank] of [...ranks].sort((a,b)=>a[0]-b[0])){
      const wraps=rank.length>16?Math.min(4,Math.ceil(rank.length/Math.max(8,Math.floor(availableHeight/(144*.45))))):1;
      const rows=portrait?wraps:Math.ceil(rank.length/wraps),columns=portrait?Math.ceil(rank.length/wraps):wraps;
      rank.sort((a,b)=>(portrait?graph.node(a.id).x-graph.node(b.id).x:graph.node(a.id).y-graph.node(b.id).y));
      rank.forEach((n,i)=>{const p=graph.node(n.id),col=portrait?i%columns:Math.floor(i/rows),row=portrait?Math.floor(i/columns):i%rows;
        p.x=(portrait?30:offset)+col*272+116;
        p.y=(portrait?offset:30)+row*144+52;});
      offset+=(portrait?rows*144:columns*272)+100;
    }
    const top=Math.min(...nodes.map(n=>graph.node(n.id).y-52))-24;
    const left=Math.min(...nodes.map(n=>graph.node(n.id).x-116))-24;
    for(const edge of edges){const a=graph.node(edge.source),b=graph.node(edge.target);
      const s=portrait?{x:a.x,y:a.y+52}:{x:a.x+116,y:a.y},t=portrait?{x:b.x,y:b.y-52}:{x:b.x-116,y:b.y};
      // Corridors stay outside every packed column/row and above/left of the
      // whole graph, so no link cuts through a sibling card.
      const points=portrait?[s,{x:s.x,y:s.y+18},{x:left,y:s.y+18},{x:left,y:t.y-18},{x:t.x,y:t.y-18},t]
        :[s,{x:s.x+18,y:s.y},{x:s.x+18,y:top},{x:t.x-18,y:top},{x:t.x-18,y:t.y},t];
      const sourceSide=portrait?'bottom':'right',targetSide=portrait?'top':'left';
      if(reciprocal(edge))separateReciprocalEdge(edge,points,sourceSide);
      edge.sourceHandle='source-'+sourceSide;edge.targetHandle='target-'+targetSide;
      edge.data={...edge.data,points};
    }
    return nodes.map(n=>({...n,position:{x:graph.node(n.id).x-116,y:graph.node(n.id).y-52}}));
  }
  const top=Math.min(...nodes.map(n=>graph.node(n.id).y-52))-24;
  const left=Math.min(...nodes.map(n=>graph.node(n.id).x-116))-24;
  edges.forEach((edge) => {
    const a=graph.node(edge.source),b=graph.node(edge.target);
    let points,sourceSide,targetSide;
    if(!portrait){
      const direction=Math.sign(b.x-a.x);
      sourceSide=direction>=0?'right':'left';targetSide=direction>0?'left':'right';
      const s={x:a.x+(sourceSide==='right'?116:-116),y:a.y},t={x:b.x+(targetSide==='right'?116:-116),y:b.y};
      if(direction&&Math.abs(b.x-a.x)<=312){const mid=(s.x+t.x)/2;points=[s,{x:mid,y:s.y},{x:mid,y:t.y},t];}
      else if(!direction){sourceSide=targetSide='left';s.x=a.x-116;t.x=b.x-116;const x=Math.min(s.x,t.x)-24;points=[s,{x,y:s.y},{x,y:t.y},t];}
      else points=[s,{x:s.x+direction*24,y:s.y},{x:s.x+direction*24,y:top},{x:t.x-direction*24,y:top},{x:t.x-direction*24,y:t.y},t];
    }else{
      const direction=Math.sign(b.y-a.y);
      sourceSide=direction>=0?'bottom':'top';targetSide=direction>0?'top':'bottom';
      const s={x:a.x,y:a.y+(sourceSide==='bottom'?52:-52)},t={x:b.x,y:b.y+(targetSide==='bottom'?52:-52)};
      if(direction&&Math.abs(b.y-a.y)<=184){const mid=(s.y+t.y)/2;points=[s,{x:s.x,y:mid},{x:t.x,y:mid},t];}
      else if(!direction){sourceSide=targetSide='top';s.y=a.y-52;t.y=b.y-52;const y=Math.min(s.y,t.y)-24;points=[s,{x:s.x,y},{x:t.x,y},t];}
      else points=[s,{x:s.x,y:s.y+direction*24},{x:left,y:s.y+direction*24},{x:left,y:t.y-direction*24},{x:t.x,y:t.y-direction*24},t];
    }
    if(reciprocal(edge))separateReciprocalEdge(edge,points,sourceSide);
    edge.sourceHandle='source-'+sourceSide;edge.targetHandle='target-'+targetSide;
    edge.data = {...edge.data,points};
  });
  return nodes.map((node) => {
    const p = graph.node(node.id);
    return { ...node, position: { x: p.x - 116, y: p.y - 52 } };
  });
}

// The height under which the application scrolls as a page: the limit of app.css.
const PAGE_SCROLLS = "(max-height: 420px)";
// What stands over the bottom of the canvas (flow.css). The status and the map can cover a
// card; the zoom buttons stand beside the cards, in the margin a fit leaves on their left.
const OVER_CARDS = [".graph-status-panel", ".react-flow__minimap"];
const BESIDE_CARDS = ".react-flow__controls";

export function mount(element, options) {
  let instance,
    update,
    current = { nodes: [], edges: [], language: "fr" };
  // How far up from the bottom of the canvas the highest of these overlays reaches: its
  // place counts with its height, a narrow canvas lifts the status above the zoom buttons.
  const reach = (selectors) => {
    const edge = element.getBoundingClientRect().bottom;
    return Math.max(0, ...selectors.map((selector) => {
      const box = element.querySelector(selector)?.getBoundingClientRect();
      return box?.height ? edge - box.top : 0;
    }));
  };
  const cardCovered = () => {
    const free = element.getBoundingClientRect().bottom - reach(OVER_CARDS);
    return [...element.querySelectorAll(".react-flow__node")].some(
      (card) => card.getBoundingClientRect().bottom > free,
    );
  };
  const root = createRoot(element);
  function Graph() {
    const hudRef = useRef(null);
    const statusRef = useRef(null);
    const [model, setModel] = useState(current);
    const [isMobile, setIsMobile] = useState(
      () => window.matchMedia("(max-width: 650px)").matches,
    );
    update = setModel;
    const en = model.language === "en";
    const showMinimap = !isMobile && model.nodes.length >= 15;
    useEffect(() => {
      const mobile = window.matchMedia("(max-width: 650px)");
      const updateMobile = () => setIsMobile(mobile.matches);
      mobile.addEventListener("change", updateMobile);
      return () => mobile.removeEventListener("change", updateMobile);
    }, []);
    // In a very short window the page scrolls as a document (app.css, "short
    // windows"). The wheel then moves the page, also over the canvas; Ctrl and
    // the wheel, a pinch and the buttons still zoom the graph.
    const [pageScrolls, setPageScrolls] = useState(
      () => !options.wheelZooms && window.matchMedia(PAGE_SCROLLS).matches,
    );
    useEffect(() => {
      if (options.wheelZooms) return undefined;
      const short = window.matchMedia(PAGE_SCROLLS);
      const updateShort = () => setPageScrolls(short.matches);
      short.addEventListener("change", updateShort);
      return () => short.removeEventListener("change", updateShort);
    }, []);
    useEffect(() => {
      let previousSize=`${element.clientWidth}:${element.clientHeight}`;
      const stageObserver = new ResizeObserver(() => {
        element.style.setProperty('--graph-stage-width', `${element.clientWidth}px`);
        const size=`${element.clientWidth}:${element.clientHeight}`;
        if(size!==previousSize&&element.clientWidth&&element.clientHeight){
          previousSize=size;requestAnimationFrame(()=>api.fit());
        }
      });
      stageObserver.observe(element);
      const observer = new ResizeObserver(([entry]) =>
        element.style.setProperty(
          "--graph-hud-height",
          `${entry.contentRect.height}px`,
        ),
      );
      if (hudRef.current) observer.observe(hudRef.current);
      // Part of the status is worded once the view is framed (the hint to zoom in depends on
      // the zoom that was found), and a sentence can wrap. A view that nobody has moved is
      // framed again when the status grows over a card; not while the next cards are loading.
      const statusObserver = new ResizeObserver(() => requestAnimationFrame(() => {
        if (statusRef.current && current.fit && !element.querySelector(".graph-pending-overlay") && cardCovered())
          api.fit();
      }));
      if (statusRef.current) statusObserver.observe(statusRef.current);
      return () => { observer.disconnect(); stageObserver.disconnect(); statusObserver.disconnect(); };
    }, []);
    useEffect(() => {
      requestAnimationFrame(() => {
        if (model.focus) api.focus(model.focus);
        else if (model.fit) api.fit();
      });
    }, [model]);
    return (
      <ReactFlow
        className={model.portrait ? "flow-portrait" : undefined}
        nodes={model.nodes}
        edges={model.edges}
        nodeTypes={nodeTypes}
        edgeTypes={edgeTypes}
        onInit={(flow) => {
          instance = flow;
          element._flow = api;
          // React Flow calls onInit from a timeout once the viewport exists. A
          // fit asked for in an earlier animation frame found no instance.
          if (current.focus || current.fit) api.fit();
        }}
        onNodesChange={(changes) => {
          const movedOrSelected =
            changes.getByType("position").length > 0 ||
            changes.getByType("select").length > 0;
          current = {
            ...current,
            fit: movedOrSelected ? false : current.fit,
            nodes: changes.applyTo(current.nodes),
          };
          setModel(current);
        }}
        onNodeClick={(_, node) => {
          if (node.data.original) options.onSelect(node.data.original);
        }}
        onKeyDown={(event) => {
          if (event.repeat || (event.key !== 'Enter' && event.key !== ' ')) return;
          const element = event.target;
          if (!(element instanceof HTMLElement) || !element.matches('.react-flow__node')) return;
          event.preventDefault();
          api.select(element.dataset.id);
        }}
        onMove={(_, viewport) => options.onMove?.(viewport)}
        onMoveStart={(event) => {if(event)current.fit=false;}}
        nodesConnectable={false}
        edgesFocusable={false}
        preventScrolling={!pageScrolls}
        // React Flow 13 follows the system colour mode unless told otherwise;
        // the page is designed for a light theme only.
        forceColorMode="light"
        deleteKeyCode={null}
        minZoom={0.001}
        maxZoom={3}
        ariaLabelConfig={
          en
            ? {
                "node.a11yDescription.default":
                  "Press Enter or Space to select a node. Arrow keys move it; Escape clears selection.",
                "edge.a11yDescription.default":
                  "Press Enter or Space to select a relationship; Escape clears selection.",
              }
            : {
                "node.a11yDescription.default":
                  "Entrée ou Espace sélectionne un nœud. Les flèches le déplacent ; Échap annule la sélection.",
                "node.a11yDescription.keyboardDisabled":
                  "Entrée ou Espace sélectionne un nœud ; Échap annule la sélection.",
                "node.a11yDescription.ariaLiveMessage": ({ direction, x, y }) =>
                  `Nœud déplacé vers ${{ left: "la gauche", right: "la droite", up: "le haut", down: "le bas" }[direction] || direction}. Position x : ${x}, y : ${y}`,
                "edge.a11yDescription.default":
                  "Entrée ou Espace sélectionne une relation ; Échap annule la sélection.",
                "controls.ariaLabel": "Commandes du graphe",
                "handle.ariaLabel": "Point de liaison",
                "controls.zoomIn.ariaLabel": "Agrandir",
                "controls.zoomOut.ariaLabel": "Réduire",
                "controls.fitView.ariaLabel": "Ajuster la vue",
                "controls.interactive.ariaLabel": "Activer les interactions",
                "minimap.ariaLabel": "Carte du graphe",
              }
        }
      >
        {showMinimap && (
          <MiniMap
            style={model.portrait ? { width: 120, height: 90 } : { width: 200, height: 150 }}
            pannable
            zoomable
            nodeColor={(node) =>
              node.data.tone === "focus"
                ? "#145b4b"
                : node.type === "sheet"
                  ? "#c6dff5"
                  : "#cde9df"
            }
            ariaLabel={en ? "Graph overview" : "Carte du graphe"}
          />
        )}
        {/* The button frames the view as the page does: these options were measured before what is
            drawn here, so the view is framed again with those of the moment. */}
        <Controls orientation={model.portrait?'horizontal':'vertical'} showInteractive={false} fitViewOptions={api.fitOptions()} onFitView={() => { current.fit = true; api.fit(); }} />
        <Background gap={22} size={1} color="#ccd9d4" />
        {options.toolbar?.length ? (
          <Panel ref={hudRef} position="top-left" className="graph-hud">
            <Dock elements={options.toolbar} />
          </Panel>
        ) : null}
        <Panel position="top-left" className="graph-breadcrumb-panel">
          <Dock elements={options.breadcrumbs} />
        </Panel>
        <Panel ref={statusRef} position="bottom-left" className="graph-status-panel">
          <span className="flow-mobile-status" role="status">{options.relationshipStatus
            ? options.relationshipStatus(model)
            : `${countLabel(model.nodes.length, en, ["carte", "cartes"], ["card", "cards"])} · ${countLabel(model.edges.filter(e => !e.hidden).length, en, ["liaison", "liaisons"], ["link", "links"])}`}</span>
          <Dock elements={options.status} />
        </Panel>
      </ReactFlow>
    );
  }
  const api = {
    render(
      nodes,
      edges,
      { language = "fr", selected, fit = true, focus = null } = {},
    ) {
      const mapped = nodes.map((n) => ({
        id: n.id,
        type: n.type || "cell",
        position: n.position || { x: 0, y: 0 },
        selected: selected != null && (n.nodeId === selected || n.id === selected),
        data: {
          ...n,
          original: n.original || n,
          kindLabel: n.kindLabel || "",
          title: n.title || n.label || n.id,
          subtitle: n.subtitle || "",
          tone: n.tone || "",
          portrait: element.clientWidth < 550,
        },
      }));
      const frequencies=new Map();
      for(const e of edges)frequencies.set(e.weight,(frequencies.get(e.weight)||0)+1);
      const links = edges.map((e, i) => ({
        ...e,
        id: e.id || `edge-${i}`,
        type: "layered",
        markerEnd: { type: MarkerType.ArrowClosed },
        label: e.label ?? (e.weight>1&&frequencies.get(e.weight)<8 ? String(e.weight) : undefined),
        className: e.boundary ? "lineage-boundary" : e.membership ? "membership" : "",
      }));
      const aspect=Math.max(.3,element.clientWidth/Math.max(1,element.clientHeight));
      const padding=api.fitOptions().padding;
      const stack=!!options.stack&&element.clientWidth<550;
      const placed = layered(mapped, links, element.clientWidth<550,aspect,
        element.clientWidth-96,Math.max(60,element.clientHeight-parseFloat(padding.top)-parseFloat(padding.bottom)), stack);
      placeEdgeLabels(placed, links, stack);
      current = { nodes: placed, edges: links, language, fit, focus,portrait:element.clientWidth<550 };
      flushSync(() => update(current));
    },
    getNodes: () => current.nodes,
    getEdges: () => current.edges,
    getNode: (id) => current.nodes.find((n) => n.id === id),
    getNodePoint: (id) => {
      const n = api.getNode(id),
        v = api.getViewport();
      return n
        ? {
            x: (n.position.x + 116) * v.zoom + v.x,
            y: (n.position.y + 52) * v.zoom + v.y,
          }
        : { x: -1, y: -1 };
    },
    getNodeBounds: (id, rendered = false) => {
      const n = api.getNode(id);
      if (!n) return null;
      const v = rendered ? api.getViewport() : { x: 0, y: 0, zoom: 1 };
      return {
        x1: n.position.x * v.zoom + v.x,
        y1: n.position.y * v.zoom + v.y,
        x2: (n.position.x + 232) * v.zoom + v.x,
        y2: (n.position.y + 104) * v.zoom + v.y,
      };
    },
    getViewport: () => instance?.getViewport() || { x: 0, y: 0, zoom: 1 },
    setViewport: (viewport) => {current.fit=false;return instance?.setViewport(viewport);},
    setPositions: (positions) => {
      current = {
        ...current,
        nodes: current.nodes.map((n) => ({
          ...n,
          position: positions[n.id] || n.position,
        })),
        fit: false,
      };
      flushSync(() => update(current));
    },
    fitOptions: () => {
      const hudEl = element.querySelector(".graph-hud");
      const hud = hudEl ? hudEl.getBoundingClientRect().height + 26 : 12;
      const breadcrumbs = element.querySelector("#graph-breadcrumbs");
      const panel=element.querySelector('.graph-breadcrumb-panel');
      const trail=breadcrumbs&&!breadcrumbs.hidden&&panel
        ? panel.getBoundingClientRect().bottom-element.getBoundingClientRect().top+12 : 0;
      // The cards end 12 px above the highest overlay. In a short canvas the zoom buttons do
      // not take more than a third of it, and nothing takes more than 60 %: the cards would
      // be too small to be seen.
      const height=element.clientHeight,gap=12;
      const top=options.compact?12:Math.max(hud,trail),bottom=Math.min(
        reach([...OVER_CARDS,BESIDE_CARDS])+gap,Math.max(reach(OVER_CARDS)+gap,height*.34),height*.6);
      return {
        padding: {
          top: `${top}px`,
          right: options.compact ? "16px" : "48px",
          bottom: `${bottom}px`,
          left: options.compact ? "16px" : "48px",
        },
        minZoom: 0.001,
        maxZoom: 1.2,
        duration: 0,
      };
    },
    fit: () => instance?.fitView(api.fitOptions()),
    focus: () => instance?.fitView(api.fitOptions()),
    select: (id) => {
      const n = api.getNode(id);
      if (n) options.onSelect(n.data.original);
    },
    zoom: (factor) => {current.fit=false;return instance?.zoomTo((instance?.getZoom() || 1) * factor);},
    panBy: (delta) => {
      current.fit=false;
      const v = api.getViewport();
      instance?.setViewport({ ...v, x: v.x + delta.x, y: v.y + delta.y });
    },
    resize: () => {},
    destroy: () => {
      root.unmount();
      delete element._flow;
    },
  };
  flushSync(() =>
    root.render(
      <ReactFlowProvider>
        <Graph />
      </ReactFlowProvider>,
    ),
  );
  return api;
}
