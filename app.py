"""
app.py — DeltaV Architecture Generator
Aesthetic: Dark industrial-luxury control room
"""

import os, sys, io, tempfile, subprocess, shutil
import pandas as pd
import streamlit as st

sys.path.insert(0, os.path.dirname(__file__))
from parser     import parse_bom
from classifier import classify_dataframe, load_rules, save_user_correction
from grouper    import group_bom
from generator  import generate_pptx

# ── LAYOUT EDITOR CONSTANTS ───────────────────────────────────────────────────
_CLASS_COLORS = {
    'CONTROLLER': '#1A3A6B', 'CIOC': '#2E5FA3',
    'CHARM_BASE': '#8B4513', 'CHARM_AI': '#C96A00',
    'CHARM_AO':  '#B85C00', 'CHARM_DI': '#A85000',
    'CHARM_DO':  '#963D00', 'POWER':    '#CC3300',
    'UPS':       '#B8860B', 'WORKSTATION': '#2B5EA7',
    'SWITCH':    '#2D6A2D', 'SCREEN':   '#555566',
    'FOPP':      '#7B3F9E', 'MEDIA_CONV': '#00A0B0',
    'SOFTWARE':  '#4A8C3F', 'MONITOR':  '#4488AA',
    'PRINTER':   '#888888', 'OPERATOR_WS': '#1E4F9E',
    'FIREWALL':  '#C03030', 'UNKNOWN':  '#404560',
}
_ROOM_OPTS = ['PDC ROOM', 'OPERATOR ROOM']
_CAB_OPTS  = ['Server Cabinet', 'IO Cabinet', 'FOPP Panel', 'Operator Desk', 'Misc Cabinet']

# ── DRAG-DROP COMPONENT (declared once, served as local static HTML) ──────────
import pathlib, json as _json
import streamlit.components.v1 as _stc

_COMP_DIR = pathlib.Path(tempfile.gettempdir()) / 'dv_drag_v3'
_COMP_DIR.mkdir(exist_ok=True)

(_COMP_DIR / 'index.html').write_text(r"""<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<style>
*{box-sizing:border-box;margin:0;padding:0;}
body{
  background:#0B0E14;
  font-family:'JetBrains Mono','Courier New',monospace;
  color:#E8EAF0;
  padding:14px;
  overflow-x:auto;
}
#board{display:flex;gap:10px;align-items:flex-start;min-width:600px;}
.room{
  border-radius:10px;padding:10px 10px 14px 10px;
  min-height:120px;flex:1;
}
.room-pdc{
  border:1.5px dashed rgba(255,160,30,0.35);
  background:rgba(255,160,30,0.022);
  flex:3;
}
.room-op{
  border:1.5px dashed rgba(74,222,128,0.3);
  background:rgba(74,222,128,0.015);
  flex:2;
}
.room-label{
  font-size:9px;letter-spacing:.22em;text-transform:uppercase;
  margin-bottom:8px;padding-bottom:7px;
  border-bottom:1px solid rgba(255,255,255,0.05);
}
.room-pdc .room-label{color:#FFA01E;}
.room-op  .room-label{color:#4ADE80;}
.cabs-row{display:flex;gap:8px;flex-wrap:wrap;}
.cab{
  background:rgba(255,255,255,0.03);
  border:1px solid rgba(255,255,255,0.07);
  border-radius:7px;padding:7px 7px 10px 7px;
  min-width:100px;flex:1;min-height:60px;
  transition:border-color .15s,background .15s;
}
.cab.drag-over{
  border-color:rgba(255,160,30,.7)!important;
  background:rgba(255,160,30,.07)!important;
  box-shadow:0 0 18px rgba(255,160,30,.18);
}
.cab-label{
  font-size:8px;letter-spacing:.12em;text-transform:uppercase;
  color:#404560;margin-bottom:5px;
}
.chip{
  border-radius:3px;padding:3px 6px;margin-bottom:3px;
  font-size:9px;color:#fff;
  display:flex;justify-content:space-between;align-items:center;
  cursor:grab;user-select:none;
  transition:opacity .15s,transform .1s,box-shadow .15s;
  white-space:nowrap;overflow:hidden;
}
.chip:hover{filter:brightness(1.18);box-shadow:0 2px 8px rgba(0,0,0,.45);}
.chip:active{cursor:grabbing;opacity:.85;transform:scale(.97);}
.chip.dragging{opacity:.4;transform:scale(.95);}
.chip-qty{
  opacity:.55;font-size:8px;margin-left:4px;
  flex-shrink:0;background:rgba(0,0,0,.25);
  padding:0 3px;border-radius:2px;
}
.chip-drag-icon{
  opacity:.35;margin-right:4px;font-size:8px;flex-shrink:0;
}
.chip-name{overflow:hidden;text-overflow:ellipsis;}
.empty-cab{
  font-size:8px;color:#252840;text-align:center;
  padding:6px 0;font-style:italic;
}
/* Drop ghost line */
.drop-indicator{
  height:2px;background:rgba(255,160,30,.6);
  border-radius:1px;margin-bottom:2px;
  display:none;
}
.drop-indicator.active{display:block;}
/* Reset btn */
#reset-btn{
  margin-top:10px;
  background:rgba(255,255,255,.04);
  border:1px solid rgba(255,255,255,.1);
  color:#7A8099;border-radius:6px;
  padding:5px 14px;font-size:9px;
  letter-spacing:.1em;text-transform:uppercase;
  cursor:pointer;font-family:inherit;
  transition:all .2s;
}
#reset-btn:hover{border-color:rgba(255,160,30,.4);color:#FFA01E;}
#info{
  font-size:9px;color:#404560;margin-bottom:10px;
  letter-spacing:.06em;
}
</style>
</head>
<body>
<div id="info">⬡ &nbsp;Drag any component chip into a different cabinet or room</div>
<div id="board"></div>
<div style="display:flex;gap:8px;align-items:center;margin-top:8px;">
  <button id="reset-btn">↺ Reset to Auto-Layout</button>
  <span id="status" style="font-size:9px;color:#404560;"></span>
</div>

<script>
// ── Streamlit component protocol ─────────────────────────────────────────────
let _args = null;
let _layout = {};  // {itemId: {room, cabinet}}

window.addEventListener("message", function(e) {
  if (!e.data || typeof e.data !== "object") return;
  if (e.data.type === "streamlit:render") {
    _args = e.data.args || {};
    if (!_args.items) return;
    // First render only — init layout from args
    if (Object.keys(_layout).length === 0) {
      _args.items.forEach(function(it) {
        _layout[it.id] = {room: it.room, cabinet: it.cabinet};
      });
    }
    render();
    // Set frame height after render
    setTimeout(setHeight, 80);
  }
});

function sendToStreamlit(val) {
  window.parent.postMessage({
    isStreamlitMessage: true,
    type: "streamlit:setComponentValue",
    value: val
  }, "*");
}

function setHeight() {
  var h = document.body.scrollHeight + 28;
  window.parent.postMessage({
    isStreamlitMessage: true,
    type: "streamlit:setFrameHeight",
    height: h
  }, "*");
}

// Signal ready
window.parent.postMessage({
  isStreamlitMessage: true,
  type: "streamlit:componentReady",
  apiVersion: 1
}, "*");

// ── Drag state ───────────────────────────────────────────────────────────────
let dragId = null;

// ── Render board ─────────────────────────────────────────────────────────────
function render() {
  if (!_args) return;
  var items   = _args.items   || [];
  var colors  = _args.colors  || {};
  var rooms   = _args.rooms   || ["PDC ROOM","OPERATOR ROOM"];
  var cabOpts = _args.cab_opts || ["Server Cabinet","IO Cabinet","FOPP Panel","Operator Desk","Misc Cabinet"];

  // Build nested: room → cabinet → [items]
  var tree = {};
  rooms.forEach(function(r){ tree[r] = {}; });
  items.forEach(function(it) {
    var r = _layout[it.id] ? _layout[it.id].room    : it.room;
    var c = _layout[it.id] ? _layout[it.id].cabinet : it.cabinet;
    if (!tree[r]) tree[r] = {};
    if (!tree[r][c]) tree[r][c] = [];
    tree[r][c].push(it);
  });

  var board = document.getElementById("board");
  board.innerHTML = "";

  rooms.forEach(function(room) {
    var isOp = room === "OPERATOR ROOM";
    var roomDiv = document.createElement("div");
    roomDiv.className = "room " + (isOp ? "room-op" : "room-pdc");

    var lbl = document.createElement("div");
    lbl.className = "room-label";
    lbl.textContent = room;
    roomDiv.appendChild(lbl);

    var cabsRow = document.createElement("div");
    cabsRow.className = "cabs-row";

    // Show all known cabinet types for this room (non-empty ones)
    // Plus ensure we show current cabinets even if not in cabOpts
    var shownCabs = new Set();
    Object.keys(tree[room] || {}).forEach(function(c){ shownCabs.add(c); });
    // Always show a few key cabinets per room
    var defaultCabs = isOp
      ? ["Operator Desk"]
      : ["Server Cabinet","IO Cabinet","FOPP Panel"];
    defaultCabs.forEach(function(c){ shownCabs.add(c); });

    Array.from(shownCabs).forEach(function(cab) {
      var cabDiv = document.createElement("div");
      cabDiv.className = "cab";
      cabDiv.dataset.room = room;
      cabDiv.dataset.cab  = cab;

      var cl = document.createElement("div");
      cl.className = "cab-label";
      cl.textContent = cab;
      cabDiv.appendChild(cl);

      // Drop indicator line
      var dropLine = document.createElement("div");
      dropLine.className = "drop-indicator";
      cabDiv.appendChild(dropLine);

      var cabItems = (tree[room] && tree[room][cab]) ? tree[room][cab] : [];
      if (cabItems.length === 0) {
        var empty = document.createElement("div");
        empty.className = "empty-cab";
        empty.textContent = "drop here";
        cabDiv.appendChild(empty);
      } else {
        cabItems.forEach(function(it) {
          cabDiv.appendChild(makeChip(it, colors));
        });
      }

      // Drop events on cabinet
      cabDiv.addEventListener("dragover", function(e) {
        e.preventDefault();
        e.dataTransfer.dropEffect = "move";
        cabDiv.classList.add("drag-over");
        dropLine.classList.add("active");
      });
      cabDiv.addEventListener("dragleave", function(e) {
        if (!cabDiv.contains(e.relatedTarget)) {
          cabDiv.classList.remove("drag-over");
          dropLine.classList.remove("active");
        }
      });
      cabDiv.addEventListener("drop", function(e) {
        e.preventDefault();
        cabDiv.classList.remove("drag-over");
        dropLine.classList.remove("active");
        var id = e.dataTransfer.getData("text/plain");
        if (id !== null && id !== "") {
          _layout[id] = {room: room, cabinet: cab};
          render();
          setHeight();
          sendToStreamlit(JSON.parse(JSON.stringify(_layout)));
          showStatus("✓ Layout updated");
        }
      });

      cabsRow.appendChild(cabDiv);
    });

    roomDiv.appendChild(cabsRow);
    board.appendChild(roomDiv);
  });
}

function makeChip(it, colors) {
  var chip = document.createElement("div");
  chip.className = "chip";
  chip.draggable = true;
  chip.dataset.id = it.id;

  var bg = colors[it.cls] || "#404560";
  chip.style.background = hexWithAlpha(bg, 0.88);

  var icon = document.createElement("span");
  icon.className = "chip-drag-icon";
  icon.textContent = "⠿";
  chip.appendChild(icon);

  var name = document.createElement("span");
  name.className = "chip-name";
  var lbl = (it.label || it.cls || "");
  name.textContent = lbl.length > 22 ? lbl.substring(0,22)+"…" : lbl;
  name.title = lbl;
  chip.appendChild(name);

  if (it.qty && it.qty > 1) {
    var qb = document.createElement("span");
    qb.className = "chip-qty";
    qb.textContent = "×" + it.qty;
    chip.appendChild(qb);
  }

  chip.addEventListener("dragstart", function(e) {
    dragId = String(it.id);
    e.dataTransfer.setData("text/plain", dragId);
    e.dataTransfer.effectAllowed = "move";
    setTimeout(function(){ chip.classList.add("dragging"); }, 0);
  });
  chip.addEventListener("dragend", function() {
    chip.classList.remove("dragging");
    dragId = null;
  });
  return chip;
}

function hexWithAlpha(hex, a) {
  hex = hex.replace("#","");
  if (hex.length === 3) hex = hex[0]+hex[0]+hex[1]+hex[1]+hex[2]+hex[2];
  var r=parseInt(hex.substr(0,2),16);
  var g=parseInt(hex.substr(2,2),16);
  var b=parseInt(hex.substr(4,2),16);
  return "rgba("+r+","+g+","+b+","+a+")";
}

function showStatus(msg) {
  var s = document.getElementById("status");
  s.textContent = msg;
  setTimeout(function(){ s.textContent = ""; }, 2000);
}

document.getElementById("reset-btn").addEventListener("click", function() {
  _layout = {};
  if (_args && _args.items) {
    _args.items.forEach(function(it) {
      _layout[it.id] = {room: it.room, cabinet: it.cabinet};
    });
  }
  render();
  setHeight();
  sendToStreamlit(null);   // null = reset
  showStatus("↺ Reset to auto-layout");
});

window.addEventListener("resize", setHeight);
</script>
</body>
</html>
""", encoding='utf-8')

_drag_board = _stc.declare_component('dv_drag_layout_v3', path=str(_COMP_DIR))

st.set_page_config(
    page_title='DeltaV Architecture Generator',
    page_icon='⚡',
    layout='wide',
    initial_sidebar_state='expanded'
)

CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Syne:wght@400;600;700;800&family=JetBrains+Mono:wght@300;400;500&family=Inter:wght@300;400;500&display=swap');

*, *::before, *::after { box-sizing: border-box; }

html, body, [data-testid="stAppViewContainer"] {
    background: #0B0E14 !important;
    color: #E8EAF0 !important;
    font-family: 'Inter', sans-serif !important;
}

[data-testid="stAppViewContainer"] {
    background:
        radial-gradient(ellipse 80% 60% at 50% -10%, rgba(255,160,30,0.07) 0%, transparent 70%),
        repeating-linear-gradient(0deg, transparent, transparent 39px, rgba(255,255,255,0.018) 39px, rgba(255,255,255,0.018) 40px),
        repeating-linear-gradient(90deg, transparent, transparent 39px, rgba(255,255,255,0.018) 39px, rgba(255,255,255,0.018) 40px),
        #0B0E14 !important;
    background-attachment: fixed !important;
}

[data-testid="stSidebar"] {
    background: #0D1018 !important;
    border-right: 1px solid rgba(255,160,30,0.15) !important;
}
[data-testid="stSidebar"] * { color: #B8BCC8 !important; }

#MainMenu, footer, header { visibility: hidden; }
[data-testid="stDecoration"] { display: none; }
.block-container { padding: 0 2rem 2rem 2rem !important; max-width: 1400px !important; }

h1, h2, h3 { font-family: 'Syne', sans-serif !important; }

.hero { padding: 3rem 0 2.5rem 0; }
.hero-eyebrow {
    font-family: 'JetBrains Mono', monospace;
    font-size: 11px; font-weight: 500;
    letter-spacing: 0.22em; color: #FFA01E;
    text-transform: uppercase; margin-bottom: 0.8rem;
}
.hero-title {
    font-family: 'Syne', sans-serif;
    font-size: clamp(2rem, 5vw, 3.6rem);
    font-weight: 800; line-height: 1.05;
    color: #F0F2F8; margin: 0 0 1rem 0;
    letter-spacing: -0.02em;
}
.hero-title .accent { color: #FFA01E; }
.hero-sub {
    font-size: 15px; color: #7A8099;
    font-weight: 300; max-width: 580px; line-height: 1.7;
}
.hero-divider {
    height: 1px;
    background: linear-gradient(90deg, #FFA01E 0%, rgba(255,160,30,0.2) 40%, transparent 100%);
    margin: 2.5rem 0 2rem 0;
}

.metrics-row {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 1rem; margin-bottom: 2rem;
}
.metric-card {
    background: rgba(255,255,255,0.033);
    border: 1px solid rgba(255,255,255,0.07);
    border-radius: 8px; padding: 1.2rem 1.4rem;
    position: relative; overflow: hidden;
}
.metric-card::before {
    content: ''; position: absolute;
    top: 0; left: 0; right: 0; height: 2px;
    background: linear-gradient(90deg, #FFA01E, transparent);
}
.metric-label {
    font-family: 'JetBrains Mono', monospace;
    font-size: 10px; letter-spacing: 0.15em;
    color: #5A6080; text-transform: uppercase; margin-bottom: 0.5rem;
}
.metric-value {
    font-family: 'Syne', sans-serif;
    font-size: 2.2rem; font-weight: 700;
    color: #F0F2F8; line-height: 1;
}
.metric-value.amber { color: #FFA01E; }
.metric-value.green { color: #4ADE80; }
.metric-value.red   { color: #F87171; }
.metric-sub { font-size: 11px; color: #5A6080; margin-top: 0.3rem; font-family: 'JetBrains Mono', monospace; }

.steps-row { display: flex; align-items: center; gap: 0; margin-bottom: 2rem; }
.step-item {
    display: flex; align-items: center; gap: 0.5rem;
    padding: 0.5rem 1.2rem;
    font-family: 'JetBrains Mono', monospace;
    font-size: 11px; letter-spacing: 0.08em;
    color: #404560; text-transform: uppercase;
}
.step-item.active { color: #FFA01E; }
.step-item.done   { color: #4ADE80; }
.step-num {
    width: 22px; height: 22px; border-radius: 50%;
    border: 1px solid currentColor;
    display: flex; align-items: center; justify-content: center;
    font-size: 10px; flex-shrink: 0;
}
.step-arrow { color: #252840; font-size: 18px; padding: 0 0.2rem; }

.section-header { display: flex; align-items: center; gap: 1rem; margin-bottom: 1rem; }
.section-num {
    font-family: 'JetBrains Mono', monospace; font-size: 10px;
    color: #FFA01E; letter-spacing: 0.1em;
    background: rgba(255,160,30,0.08);
    border: 1px solid rgba(255,160,30,0.2);
    border-radius: 4px; padding: 3px 8px; flex-shrink: 0;
}
.section-title { font-family: 'Syne', sans-serif; font-size: 18px; font-weight: 700; color: #E8EAF0; }
.section-line { flex: 1; height: 1px; background: rgba(255,255,255,0.06); }

[data-testid="stFileUploader"] > div {
    border: 1.5px dashed rgba(255,160,30,0.25) !important;
    background: rgba(255,160,30,0.025) !important;
    border-radius: 12px !important; padding: 1.5rem !important;
}
[data-testid="stFileUploader"] > div:hover {
    border-color: rgba(255,160,30,0.55) !important;
    background: rgba(255,160,30,0.05) !important;
}
[data-testid="stFileUploader"] label { color: #7A8099 !important; font-family: 'JetBrains Mono', monospace !important; font-size: 12px !important; }
[data-testid="stFileUploader"] button {
    background: rgba(255,160,30,0.12) !important;
    border: 1px solid rgba(255,160,30,0.35) !important;
    color: #FFA01E !important; border-radius: 6px !important;
    font-family: 'JetBrains Mono', monospace !important; font-size: 11px !important;
}

[data-testid="stDataFrame"] { background: transparent !important; }
[data-testid="stDataFrame"] th {
    background: rgba(255,160,30,0.08) !important; color: #FFA01E !important;
    font-family: 'JetBrains Mono', monospace !important; font-size: 10px !important;
    letter-spacing: 0.1em !important; text-transform: uppercase !important;
    border-bottom: 1px solid rgba(255,160,30,0.2) !important; padding: 10px 14px !important;
}
[data-testid="stDataFrame"] td {
    background: rgba(255,255,255,0.02) !important; color: #B8BCC8 !important;
    border-bottom: 1px solid rgba(255,255,255,0.04) !important;
    font-family: 'JetBrains Mono', monospace !important; font-size: 11px !important;
    padding: 8px 14px !important;
}

.cab-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(240px,1fr)); gap: 0.8rem; margin-top: 1rem; }
.cab-card {
    background: rgba(255,255,255,0.03);
    border: 1px solid rgba(255,255,255,0.07);
    border-radius: 8px; padding: 1rem 1.2rem;
    position: relative; overflow: hidden;
}
.cab-card::before { content: ''; position: absolute; top:0;left:0;right:0;height:2px; }
.cab-card.pdc::before  { background: linear-gradient(90deg,#3B82F6,transparent); }
.cab-card.op::before   { background: linear-gradient(90deg,#4ADE80,transparent); }
.cab-card.sw::before   { background: linear-gradient(90deg,#A78BFA,transparent); }
.cab-room { font-family:'JetBrains Mono',monospace; font-size:9px; letter-spacing:0.15em; text-transform:uppercase; color:#5A6080; margin-bottom:0.3rem; }
.cab-name { font-family:'Syne',sans-serif; font-size:13px; font-weight:600; color:#D0D4E8; margin-bottom:0.5rem; }
.cab-count { font-family:'JetBrains Mono',monospace; font-size:22px; font-weight:700; color:#FFA01E; }
.cab-label { font-size:10px; color:#5A6080; margin-top:2px; }

[data-testid="stSelectbox"] > div {
    background: rgba(255,255,255,0.04) !important;
    border: 1px solid rgba(255,255,255,0.1) !important;
    border-radius: 6px !important; color: #E8EAF0 !important;
}
[data-testid="stTextInput"] input {
    background: rgba(255,255,255,0.04) !important;
    border: 1px solid rgba(255,255,255,0.1) !important;
    border-radius: 6px !important; color: #E8EAF0 !important;
    font-family: 'JetBrains Mono', monospace !important; font-size: 13px !important;
}
[data-testid="stTextInput"] input:focus { border-color: rgba(255,160,30,0.4) !important; }
[data-testid="stTextInput"] label {
    font-family: 'JetBrains Mono', monospace !important; font-size: 10px !important;
    letter-spacing: 0.1em !important; text-transform: uppercase !important; color: #5A6080 !important;
}

[data-testid="stButton"] button {
    background: linear-gradient(135deg,#FFA01E 0%,#FF7A00 100%) !important;
    color: #0B0E14 !important; border: none !important; border-radius: 8px !important;
    font-family: 'Syne', sans-serif !important; font-size: 14px !important;
    font-weight: 700 !important; letter-spacing: 0.04em !important;
    box-shadow: 0 4px 24px rgba(255,160,30,0.25) !important;
    text-transform: uppercase !important; transition: all 0.2s !important;
}
[data-testid="stButton"] button:hover { transform: translateY(-1px) !important; box-shadow: 0 8px 32px rgba(255,160,30,0.4) !important; }

[data-testid="stDownloadButton"] button {
    background: rgba(74,222,128,0.1) !important; color: #4ADE80 !important;
    border: 1px solid rgba(74,222,128,0.3) !important; border-radius: 8px !important;
    font-family: 'Syne', sans-serif !important; font-size: 14px !important;
    font-weight: 700 !important; width: 100% !important;
    text-transform: uppercase !important; transition: all 0.2s !important;
}
[data-testid="stDownloadButton"] button:hover { background: rgba(74,222,128,0.18) !important; box-shadow: 0 4px 20px rgba(74,222,128,0.2) !important; }

[data-testid="stExpander"] {
    background: rgba(255,255,255,0.02) !important;
    border: 1px solid rgba(255,255,255,0.07) !important; border-radius: 8px !important;
}

.output-card {
    background: linear-gradient(135deg,rgba(74,222,128,0.05) 0%,rgba(255,160,30,0.04) 100%);
    border: 1px solid rgba(74,222,128,0.2); border-radius: 12px;
    padding: 2rem; text-align: center; position: relative; overflow: hidden; margin-bottom: 1rem;
}
.output-card::before { content:''; position:absolute; top:0;left:0;right:0;height:2px; background:linear-gradient(90deg,#4ADE80,#FFA01E); }
.output-title { font-family:'Syne',sans-serif; font-size:20px; font-weight:700; color:#E8EAF0; margin-bottom:0.4rem; }
.output-sub { font-family:'JetBrains Mono',monospace; font-size:11px; color:#5A6080; margin-bottom:1.5rem; }

.sidebar-brand { font-family:'Syne',sans-serif; font-size:20px; font-weight:800; letter-spacing:-0.02em; }
.sidebar-ver { font-family:'JetBrains Mono',monospace; font-size:10px; letter-spacing:0.1em; color:#404560; margin-bottom:1.5rem; }
.sidebar-sec { font-family:'JetBrains Mono',monospace; font-size:9px; letter-spacing:0.18em; text-transform:uppercase; color:#404560; margin:1.2rem 0 0.6rem 0; padding-bottom:0.4rem; border-bottom:1px solid rgba(255,255,255,0.05); }
.tag-pill { display:inline-block; font-family:'JetBrains Mono',monospace; font-size:10px; padding:2px 8px; border-radius:20px; border:1px solid rgba(255,160,30,0.3); color:#FFA01E; background:rgba(255,160,30,0.07); margin:2px; }

::-webkit-scrollbar { width:6px; height:6px; }
::-webkit-scrollbar-track { background:transparent; }
::-webkit-scrollbar-thumb { background:rgba(255,160,30,0.2); border-radius:3px; }

/* ── DIAGRAM PREVIEW ── */
.preview-wrap {
    position: relative;
    border-radius: 12px;
    overflow: hidden;
    border: 1px solid rgba(255,160,30,0.18);
    box-shadow:
        0 0 0 1px rgba(255,255,255,0.04),
        0 24px 64px rgba(0,0,0,0.6),
        0 0 80px rgba(255,160,30,0.06);
    background: #141720;
    margin-bottom: 1.5rem;
}
.preview-topbar {
    display: flex;
    align-items: center;
    justify-content: space-between;
    padding: 0.65rem 1rem;
    background: rgba(255,255,255,0.03);
    border-bottom: 1px solid rgba(255,255,255,0.06);
}
.preview-dots { display:flex; gap:6px; }
.preview-dot {
    width: 10px; height: 10px; border-radius: 50%;
}
.preview-dot-r { background: #FF5F57; }
.preview-dot-y { background: #FFBD2E; }
.preview-dot-g { background: #28CA41; }
.preview-label {
    font-family: 'JetBrains Mono', monospace;
    font-size: 10px;
    color: #404560;
    letter-spacing: 0.1em;
}
.preview-badge {
    font-family: 'JetBrains Mono', monospace;
    font-size: 9px;
    color: #4ADE80;
    background: rgba(74,222,128,0.08);
    border: 1px solid rgba(74,222,128,0.2);
    border-radius: 4px;
    padding: 2px 7px;
    letter-spacing: 0.08em;
}
.preview-img-wrap {
    padding: 0;
    background: #0D0F16;
}
.preview-footer {
    padding: 0.6rem 1rem;
    background: rgba(255,255,255,0.02);
    border-top: 1px solid rgba(255,255,255,0.04);
    display: flex;
    justify-content: space-between;
    align-items: center;
}
.preview-footer-left {
    font-family: 'JetBrains Mono', monospace;
    font-size: 10px;
    color: #2A2E40;
}
.preview-zoom-hint {
    font-family: 'JetBrains Mono', monospace;
    font-size: 10px;
    color: #2A2E40;
}

/* ── LAYOUT EDITOR ── */
.le-board {
    display: flex;
    gap: 10px;
    margin-bottom: 1.5rem;
    align-items: flex-start;
}
.le-room-pdc {
    flex: 3;
    background: rgba(255,160,30,0.025);
    border: 1.5px dashed rgba(255,160,30,0.28);
    border-radius: 10px;
    padding: 12px 12px 14px 12px;
    min-height: 160px;
}
.le-room-op {
    flex: 2;
    background: rgba(74,222,128,0.018);
    border: 1.5px dashed rgba(74,222,128,0.25);
    border-radius: 10px;
    padding: 12px 12px 14px 12px;
    min-height: 160px;
}
.le-room-label-pdc {
    font-family: 'JetBrains Mono', monospace;
    font-size: 9px; letter-spacing: 0.2em; text-transform: uppercase;
    color: #FFA01E; margin-bottom: 9px; padding-bottom: 7px;
    border-bottom: 1px solid rgba(255,255,255,0.05);
}
.le-room-label-op {
    font-family: 'JetBrains Mono', monospace;
    font-size: 9px; letter-spacing: 0.2em; text-transform: uppercase;
    color: #4ADE80; margin-bottom: 9px; padding-bottom: 7px;
    border-bottom: 1px solid rgba(255,255,255,0.05);
}
.le-cabs-row { display: flex; gap: 8px; flex-wrap: wrap; }
.le-cab {
    background: rgba(255,255,255,0.03);
    border: 1px solid rgba(255,255,255,0.07);
    border-radius: 7px;
    padding: 7px 8px;
    min-width: 88px;
    flex: 1;
}
.le-cab-label {
    font-family: 'JetBrains Mono', monospace;
    font-size: 8px; letter-spacing: 0.12em; text-transform: uppercase;
    color: #404560; margin-bottom: 5px;
}
.le-chip {
    border-radius: 3px; padding: 2px 6px; margin-bottom: 2px;
    font-family: 'JetBrains Mono', monospace;
    font-size: 9px; color: #fff;
    display: flex; justify-content: space-between; align-items: center;
    white-space: nowrap; overflow: hidden;
}
.le-chip-qty { opacity: 0.55; font-size: 8px; margin-left: 4px; flex-shrink: 0; }
.le-table-hdr {
    font-family: 'JetBrains Mono', monospace;
    font-size: 9px; letter-spacing: 0.12em; text-transform: uppercase;
    color: #FFA01E; padding: 0 0 4px 0;
}
.le-row-desc {
    font-family: 'JetBrains Mono', monospace;
    font-size: 11px; color: #C0C4D8;
    white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
    display: flex; align-items: center; gap: 6px; padding: 5px 0;
}
.le-dot {
    width: 9px; height: 9px; border-radius: 2px; flex-shrink: 0;
}
.le-qty {
    font-family: 'JetBrains Mono', monospace;
    font-size: 12px; font-weight: 700; color: #FFA01E;
    padding: 5px 0; text-align: center;
}
.le-divider {
    border: none; border-top: 1px solid rgba(255,255,255,0.04);
    margin: 4px 0 8px 0;
}

/* ── DRAG-AND-DROP SORTABLES OVERRIDE ── */
/* Target streamlit-sortables rendered output */
div[data-testid="stCustomComponentV1"] iframe {
    border-radius: 0 !important;
    border: none !important;
}
/* Inject styles into sortable via parent wrapper */
.dnd-wrap {
    background: transparent;
    margin-bottom: 0.5rem;
}
.dnd-room-header {
    font-family: 'JetBrains Mono', monospace;
    font-size: 10px; letter-spacing: 0.2em; text-transform: uppercase;
    padding: 6px 12px 6px 14px;
    border-radius: 6px 6px 0 0;
    margin-bottom: 0;
    display: flex; align-items: center; gap: 8px;
}
.dnd-room-header.pdc  { background: rgba(255,160,30,0.1);  color: #FFA01E; border: 1px solid rgba(255,160,30,0.25);  border-bottom: none; }
.dnd-room-header.op   { background: rgba(74,222,128,0.08); color: #4ADE80; border: 1px solid rgba(74,222,128,0.2);   border-bottom: none; }
.dnd-room-wrap {
    border-radius: 0 8px 8px 8px;
    padding: 10px 10px 12px 10px;
    margin-bottom: 1.2rem;
}
.dnd-room-wrap.pdc { background: rgba(255,160,30,0.022); border: 1px solid rgba(255,160,30,0.22); }
.dnd-room-wrap.op  { background: rgba(74,222,128,0.015); border: 1px solid rgba(74,222,128,0.18); }
.dnd-cols { display: flex; gap: 8px; flex-wrap: wrap; align-items: flex-start; }
.dnd-col-wrap { flex: 1; min-width: 120px; }
.dnd-col-header {
    font-family: 'JetBrains Mono', monospace;
    font-size: 8px; letter-spacing: 0.15em; text-transform: uppercase;
    color: #404560; padding: 4px 0 5px 2px;
    margin-bottom: 0;
}
.dnd-hint {
    font-family: 'JetBrains Mono', monospace;
    font-size: 10px; color: #404560;
    display: flex; align-items: center; gap: 6px; margin-bottom: 1rem;
}
.dnd-hint-pulse {
    display: inline-block;
    width: 6px; height: 6px; border-radius: 50%;
    background: #FFA01E; opacity: 0.7;
    animation: dnd-pulse 1.8s ease-in-out infinite;
}
@keyframes dnd-pulse { 0%,100%{opacity:0.3;} 50%{opacity:1;} }
.dnd-legend {
    display: flex; flex-wrap: wrap; gap: 6px;
    margin-bottom: 1rem;
}
.dnd-legend-item {
    display: flex; align-items: center; gap: 4px;
    font-family: 'JetBrains Mono', monospace;
    font-size: 9px; color: #5A6080;
}
.dnd-legend-dot {
    width: 8px; height: 8px; border-radius: 2px; flex-shrink: 0;
}
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)


# ── SIDEBAR ──────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown('<div class="sidebar-brand" style="color:#FFA01E">⚡ DeltaV</div>', unsafe_allow_html=True)
    st.markdown('<div style="color:#C0C4D8;font-family:\'Syne\',sans-serif;font-size:13px;font-weight:600;margin-bottom:2px;">Architecture Generator</div>', unsafe_allow_html=True)
    st.markdown('<div class="sidebar-ver">v2.0 · EMERSON PUNE · FREE</div>', unsafe_allow_html=True)

    st.markdown('<div class="sidebar-sec">Project Settings</div>', unsafe_allow_html=True)
    project_title = st.text_input('PROJECT TITLE', value='CO2 Capture Plant')

    st.markdown('<div class="sidebar-sec">Supported Formats</div>', unsafe_allow_html=True)
    st.markdown('<span class="tag-pill">.xlsx</span><span class="tag-pill">.xls</span><span class="tag-pill">.csv</span>', unsafe_allow_html=True)

    st.markdown('<div class="sidebar-sec">Classification Levels</div>', unsafe_allow_html=True)
    st.markdown('<div style="font-family:\'JetBrains Mono\',monospace;font-size:11px;color:#5A6080;line-height:1.9;">① Part number prefix<br>② Exact phrase match<br>③ Keyword scoring<br>④ Category fallback</div>', unsafe_allow_html=True)

    st.markdown('<div class="sidebar-sec">Engine</div>', unsafe_allow_html=True)
    st.markdown('<div style="font-family:\'Inter\',sans-serif;font-size:12px;color:#5A6080;line-height:1.7;">100% rule-based · no API · fully offline · self-learning</div>', unsafe_allow_html=True)


# ── HERO ──────────────────────────────────────────────────────────────────────
st.markdown("""
<div class="hero">
    <div class="hero-eyebrow">⬡ Emerson Automation Solutions · Pune · DCS Engineering</div>
    <h1 class="hero-title">BOM <span class="accent">→</span> Architecture<br>in Seconds</h1>
    <p class="hero-sub">Upload any Bill of Materials. The rule engine classifies every component, groups it into cabinets, and renders a one-slide DeltaV architecture diagram.</p>
</div>
<div class="hero-divider"></div>
""", unsafe_allow_html=True)


# ── STEPS ─────────────────────────────────────────────────────────────────────
def step_html(n, label, state):
    return f'<div class="step-item {state}"><div class="step-num">{n}</div>{label}</div>'

classified = 'classified_df' in st.session_state
generated  = 'pptx_bytes'   in st.session_state
s1 = 'done' if classified else 'active'
s2 = ('done' if generated else 'active') if classified else 'idle'
s3 = 'active' if generated else 'idle'

st.markdown(f"""
<div class="steps-row">
    {step_html(1,'Upload BOM',s1)}
    <span class="step-arrow">›</span>
    {step_html(2,'Classify & Review',s2)}
    <span class="step-arrow">›</span>
    {step_html(3,'Generate & Download',s3)}
</div>
""", unsafe_allow_html=True)


# ── STEP 1 ────────────────────────────────────────────────────────────────────
st.markdown('<div class="section-header"><span class="section-num">01</span><span class="section-title">Upload Bill of Materials</span><div class="section-line"></div></div>', unsafe_allow_html=True)

uploaded_file = st.file_uploader('Drop your BOM file — Excel or CSV, any format', type=['xlsx','xls','csv'])

if uploaded_file is None:
    st.markdown("""
    <div style="margin-top:1rem;padding:1.5rem;background:rgba(255,255,255,0.02);
         border:1px solid rgba(255,255,255,0.05);border-radius:8px;">
        <div style="font-family:'JetBrains Mono',monospace;font-size:11px;color:#404560;line-height:2.2;">
        ◦ &nbsp;Any column order — parser auto-detects Description, Qty, Area, Part No<br>
        ◦ &nbsp;Headers on any row (1–15), merged cells, section labels all handled<br>
        ◦ &nbsp;UTF-8, Latin-1, Windows-1252 encodings supported<br>
        ◦ &nbsp;Multi-sheet Excel — best sheet auto-selected
        </div>
    </div>
    """, unsafe_allow_html=True)
    st.stop()


# ── PARSE + CLASSIFY ──────────────────────────────────────────────────────────
suffix = os.path.splitext(uploaded_file.name)[1]
with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
    tmp.write(uploaded_file.read())
    tmp_path = tmp.name

with st.spinner('Parsing and classifying…'):
    try:
        df = parse_bom(tmp_path)
    except Exception as e:
        st.error(f'**Parse error:** {e}')
        st.stop()
    rules = load_rules()
    df    = classify_dataframe(df, rules)

unknowns = df[df['diagram_class'] == 'UNKNOWN']
known    = df[df['diagram_class'] != 'UNKNOWN']
pct      = int(len(known) / len(df) * 100) if len(df) else 0

# ── METRICS ───────────────────────────────────────────────────────────────────
st.markdown(f"""
<div class="metrics-row">
    <div class="metric-card">
        <div class="metric-label">Total Items</div>
        <div class="metric-value">{len(df)}</div>
        <div class="metric-sub">{uploaded_file.name[:22]}</div>
    </div>
    <div class="metric-card">
        <div class="metric-label">Classified</div>
        <div class="metric-value green">{len(known)}</div>
        <div class="metric-sub">{pct}% auto-resolved</div>
    </div>
    <div class="metric-card">
        <div class="metric-label">Unknowns</div>
        <div class="metric-value {'red' if len(unknowns) else 'green'}">{len(unknowns)}</div>
        <div class="metric-sub">{'need review' if len(unknowns) else 'all clear ✓'}</div>
    </div>
    <div class="metric-card">
        <div class="metric-label">PDC Items</div>
        <div class="metric-value amber">{len(df[df['area']=='PDC ROOM'])}</div>
        <div class="metric-sub">{len(df[df['area']=='OPERATOR ROOM'])} operator room</div>
    </div>
</div>
""", unsafe_allow_html=True)


# ── STEP 2 ────────────────────────────────────────────────────────────────────
st.markdown('<div class="section-header"><span class="section-num">02</span><span class="section-title">Review Classification</span><div class="section-line"></div></div>', unsafe_allow_html=True)

display_df = df[['sr_no','area','description','qty','diagram_class','confidence','part_number']].copy()
display_df.columns = ['SR','AREA','DESCRIPTION','QTY','CLASS','CONFIDENCE','PART NO']
st.dataframe(display_df, use_container_width=True, height=300)

corrections = {}
if len(unknowns) > 0:
    st.markdown(f'<div style="font-family:\'Syne\',sans-serif;font-size:15px;font-weight:600;color:#F87171;margin:1.2rem 0 0.8rem;">⚠ {len(unknowns)} item{"s" if len(unknowns)>1 else ""} need manual classification</div>', unsafe_allow_html=True)
    all_classes = sorted(rules.keys())
    for idx, row in unknowns.iterrows():
        c1, c2 = st.columns([3, 1])
        with c1:
            st.markdown(f'<div style="padding:0.5rem 0;font-size:13px;color:#E8EAF0;font-family:Inter,sans-serif;">{row["description"][:80]}<br><span style="font-family:JetBrains Mono,monospace;font-size:10px;color:#404560;">{row.get("part_number","")}</span></div>', unsafe_allow_html=True)
        with c2:
            choice = st.selectbox('', ['— select —'] + all_classes, key=f'fix_{idx}', label_visibility='collapsed')
            if choice != '— select —':
                corrections[idx] = choice

    if corrections:
        if st.button('💾  Save to rules.json', key='save_rules'):
            for idx, cls in corrections.items():
                save_user_correction(df.loc[idx, 'description'], cls)
            st.success(f'✅ Saved {len(corrections)} corrections — auto-classifies next time')
        for idx, cls in corrections.items():
            df.at[idx, 'diagram_class'] = cls
    else:
        df.loc[df['diagram_class'] == 'UNKNOWN', 'diagram_class'] = 'WORKSTATION'
else:
    st.success('✅  All items classified automatically — no review needed')

with st.expander('◈  Cabinet grouping preview'):
    structure = group_bom(df)
    room_cls  = {'PDC ROOM':'pdc', 'OPERATOR ROOM':'op'}
    html = '<div class="cab-grid">'
    for room, cabs in structure.items():
        for cab, items in cabs.items():
            if not items: continue
            rc = room_cls.get(room, 'sw')
            html += f'<div class="cab-card {rc}"><div class="cab-room">{room}</div><div class="cab-name">{cab.replace("_"," ").title()}</div><div class="cab-count">{len(items)}</div><div class="cab-label">components</div></div>'
    html += '</div>'
    st.markdown(html, unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════════════════════
# STEP 2B — DRAG & DROP LAYOUT EDITOR
# ══════════════════════════════════════════════════════════════════════════════
st.markdown(
    '<div class="section-header" style="margin-top:2rem;">'
    '<span class="section-num">02B</span>'
    '<span class="section-title">Customize Component Layout</span>'
    '<div class="section-line"></div></div>',
    unsafe_allow_html=True
)

# ── Build flat ordered list from auto-grouped structure ──────────────────────
_base_struct = group_bom(df)
_flat: list[dict] = []
for _room, _cabs in _base_struct.items():
    for _cab, _items in _cabs.items():
        for _it in _items:
            _flat.append({'room': _room, 'cabinet': _cab, 'item': _it})

# ── Auto-clear overrides when BOM changes ────────────────────────────────────
if st.session_state.get('_flat_sig') != len(_flat):
    st.session_state['layout_overrides'] = {}
    st.session_state['_flat_sig'] = len(_flat)
if 'layout_overrides' not in st.session_state:
    st.session_state['layout_overrides'] = {}

# ── Prepare payload for the drag-drop component ───────────────────────────────
_comp_items = []
for _i, _entry in enumerate(_flat):
    _it = _entry['item']
    _comp_items.append({
        'id':      _i,
        'label':   _it.get('description', ''),
        'cls':     _it.get('diagram_class', 'UNKNOWN'),
        'qty':     int(_it.get('qty', 1)),
        'room':    _entry['room'],
        'cabinet': _entry['cabinet'],
    })

# ── Render the drag-drop component ───────────────────────────────────────────
_drag_result = _drag_board(
    items    = _comp_items,
    colors   = _CLASS_COLORS,
    rooms    = _ROOM_OPTS,
    cab_opts = _CAB_OPTS,
    key      = 'drag_board_main',
    default  = None,
    height   = 540,
)

# ── Apply returned layout to session state ────────────────────────────────────
if _drag_result is None:
    # Reset button pressed in component
    st.session_state['layout_overrides'] = {}
elif isinstance(_drag_result, dict) and _drag_result:
    _new_ov = {}
    for _k, _v in _drag_result.items():
        try:
            _new_ov[int(_k)] = {'room': _v['room'], 'cabinet': _v['cabinet']}
        except (KeyError, ValueError, TypeError):
            pass
    if _new_ov:
        st.session_state['layout_overrides'] = _new_ov

# ── Show moved-count badge ────────────────────────────────────────────────────
_moved = sum(
    1 for _i in range(len(_flat))
    if (st.session_state['layout_overrides'].get(_i, {}).get('room',    _flat[_i]['room'])    != _flat[_i]['room']
     or st.session_state['layout_overrides'].get(_i, {}).get('cabinet', _flat[_i]['cabinet']) != _flat[_i]['cabinet'])
)
if _moved:
    st.markdown(
        f'<div style="font-family:\'JetBrains Mono\',monospace;font-size:10px;'
        f'color:#FFA01E;margin-top:4px;">⬡ &nbsp;{_moved} component(s) reassigned — '
        f'will be reflected in the generated diagram</div>',
        unsafe_allow_html=True
    )





# ── STEP 3 ────────────────────────────────────────────────────────────────────
st.markdown('<div class="section-header" style="margin-top:2rem;"><span class="section-num">03</span><span class="section-title">Generate Architecture Diagram</span><div class="section-line"></div></div>', unsafe_allow_html=True)

col_btn, _ = st.columns([1, 2])
with col_btn:
    go = st.button('⚡  Generate Architecture PPT', type='primary', use_container_width=True)


def pptx_to_preview_image(pptx_bytes: bytes) -> bytes | None:
    """
    Render first slide of PPTX to high-quality PNG bytes.

    Strategy (in order of preference):
      1. LibreOffice → PDF → pdftoppm   (pixel-perfect, uses system fonts & gradients)
      2. Pure-Python Pillow renderer     (fallback, no external tools needed)
    """
    # ══════════════════════════════════════════════════════════════════════════
    # PATH 1 — LibreOffice pipeline  (fast, pixel-perfect)
    # ══════════════════════════════════════════════════════════════════════════
    try:
        import subprocess, tempfile, shutil, os as _os, socket as _socket
        from pathlib import Path as _Path

        # Check soffice available
        if not shutil.which('soffice'):
            raise RuntimeError('soffice not found')

        # Write PPTX to temp file
        _tmp_dir  = tempfile.mkdtemp()
        _pptx_path = _os.path.join(_tmp_dir, 'slide.pptx')
        _pdf_path  = _os.path.join(_tmp_dir, 'slide.pdf')

        with open(_pptx_path, 'wb') as _f:
            _f.write(pptx_bytes)

        # Build LibreOffice env — handle sandboxed AF_UNIX restriction
        _lo_env = _os.environ.copy()
        _lo_env['SAL_USE_VCLPLUGIN'] = 'svp'
        _lo_env['HOME'] = _tmp_dir      # isolate LO user profile

        # Check if we need the socket shim
        def _needs_shim() -> bool:
            try:
                s = _socket.socket(_socket.AF_UNIX, _socket.SOCK_STREAM)
                s.close(); return False
            except OSError:
                return True

        if _needs_shim():
            _shim = _Path(tempfile.gettempdir()) / 'lo_socket_shim.so'
            if not _shim.exists():
                _src = _Path(tempfile.gettempdir()) / 'lo_socket_shim.c'
                _src.write_text(r"""
#define _GNU_SOURCE
#include <dlfcn.h>
#include <errno.h>
#include <sys/socket.h>
#include <stdlib.h>
#include <stdio.h>
#include <unistd.h>
static int (*real_socket)(int,int,int);
static int (*real_socketpair)(int,int,int,int[2]);
__attribute__((constructor)) static void init(void){
    real_socket=dlsym(RTLD_NEXT,"socket");
    real_socketpair=dlsym(RTLD_NEXT,"socketpair");
}
int socket(int d,int t,int p){
    if(d==AF_UNIX){int fd=real_socket(d,t,p);if(fd>=0)return fd;
    int sv[2];if(real_socketpair(d,t,p,sv)==0)return sv[0];errno=EPERM;return -1;}
    return real_socket(d,t,p);}
""")
                subprocess.run(['gcc','-shared','-fPIC','-o',str(_shim),str(_src),'-ldl'],
                               check=True, capture_output=True)
                _src.unlink()
            _lo_env['LD_PRELOAD'] = str(_shim)

        # Convert PPTX → PDF
        _res = subprocess.run(
            ['soffice', '--headless', '--convert-to', 'pdf',
             '--outdir', _tmp_dir, _pptx_path],
            env=_lo_env, capture_output=True, timeout=60
        )
        if _res.returncode != 0 or not _os.path.exists(_pdf_path):
            raise RuntimeError(f'soffice failed: {_res.stderr.decode()[:200]}')

        # Convert PDF page 1 → JPEG at 180 DPI via pdftoppm
        if not shutil.which('pdftoppm'):
            raise RuntimeError('pdftoppm not found')

        _img_prefix = _os.path.join(_tmp_dir, 'pg')
        subprocess.run(
            ['pdftoppm', '-jpeg', '-r', '180', '-f', '1', '-l', '1',
             _pdf_path, _img_prefix],
            check=True, capture_output=True, timeout=30
        )

        # Find the generated file (pdftoppm names: pg-1.jpg or pg-01.jpg etc.)
        _imgs = sorted(_Path(_tmp_dir).glob('pg-*.jpg'))
        if not _imgs:
            raise RuntimeError('pdftoppm produced no image')

        _img_bytes = _imgs[0].read_bytes()
        shutil.rmtree(_tmp_dir, ignore_errors=True)

        # Convert JPEG → PNG for consistent output
        from PIL import Image as _PILImg
        import io as _io
        _pil = _PILImg.open(_io.BytesIO(_img_bytes)).convert('RGB')
        _buf = _io.BytesIO()
        _pil.save(_buf, format='PNG', optimize=True)
        return _buf.getvalue()

    except Exception:
        # LibreOffice not available — fall through to Pillow renderer
        pass

    # ══════════════════════════════════════════════════════════════════════════
    # PATH 2 — Improved Pillow renderer  (no external tools)
    # ══════════════════════════════════════════════════════════════════════════
    try:
        from pptx import Presentation
        from pptx.util import Inches, Pt
        from pptx.dml.color import RGBColor
        from pptx.enum.shapes import MSO_SHAPE_TYPE
        from PIL import Image, ImageDraw, ImageFont
        import io as _io, textwrap as _tw

        SCALE    = 150         # ↑ from 96 → 150 dpi — critical for tiny CHARM shapes
        CANVAS_W = int(13.33 * SCALE)
        CANVAS_H = int(7.50  * SCALE)

        prs   = Presentation(_io.BytesIO(pptx_bytes))
        slide = prs.slides[0]

        img  = Image.new('RGB', (CANVAS_W, CANVAS_H), (255, 255, 255))
        draw = ImageDraw.Draw(img)

        def emu_to_px(emu):
            return int((emu or 0) / 914400 * SCALE)

        # ── Font loader with caching ──────────────────────────────────────────
        _font_cache: dict = {}
        _FONT_PATHS = [
            '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',
            '/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf',
            '/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf',
            '/usr/share/fonts/truetype/freefont/FreeSans.ttf',
        ]
        def _get_font(size_px: int, bold: bool = False) -> ImageFont.ImageFont:
            key = (size_px, bold)
            if key in _font_cache:
                return _font_cache[key]
            for path in (_FONT_PATHS[1:] if bold else _FONT_PATHS[:1]) + _FONT_PATHS:
                try:
                    f = ImageFont.truetype(path, max(6, size_px))
                    _font_cache[key] = f
                    return f
                except Exception:
                    pass
            f = ImageFont.load_default()
            _font_cache[key] = f
            return f

        # ── Color extractors ──────────────────────────────────────────────────
        def _shape_fill(shape):
            try:
                f = shape.fill
                if f.type is None:
                    return None
                rgb = f.fore_color.rgb
                return (rgb[0], rgb[1], rgb[2])
            except Exception:
                return None

        def _shape_line(shape):
            """Returns (color_rgb, width_px) or (None, 0)"""
            try:
                ln  = shape.line
                rgb = ln.color.rgb
                col = (rgb[0], rgb[1], rgb[2])
                # width: EMU → pt → px  (1 pt = SCALE/72 px)
                w_px = max(1, round(ln.width / 12700 * SCALE / 72)) if ln.width else 1
                return col, w_px
            except Exception:
                return None, 0

        def _contrast_color(fill):
            if not fill:
                return (30, 30, 30)
            brightness = (fill[0]*299 + fill[1]*587 + fill[2]*114) / 1000
            return (255, 255, 255) if brightness < 140 else (20, 20, 20)

        # ── Draw dashed rectangle border ──────────────────────────────────────
        def _draw_dashed_rect(drw, x, y, w, h, color, lw, dash=8, gap=5):
            """Approximate dashed border for room outlines."""
            x1, y1, x2, y2 = x, y, x+w, y+h
            step = dash + gap
            # top & bottom
            for edge_y in [y1, y2]:
                pos = x1
                while pos < x2:
                    end = min(pos + dash, x2)
                    drw.line([(pos, edge_y), (end, edge_y)], fill=color, width=lw)
                    pos += step
            # left & right
            for edge_x in [x1, x2]:
                pos = y1
                while pos < y2:
                    end = min(pos + dash, y2)
                    drw.line([(edge_x, pos), (edge_x, end)], fill=color, width=lw)
                    pos += step

        # ── Draw background ───────────────────────────────────────────────────
        try:
            bg     = slide.background.fill
            bg_rgb = bg.fore_color.rgb
            img.paste(Image.new('RGB', (CANVAS_W, CANVAS_H),
                                (bg_rgb[0], bg_rgb[1], bg_rgb[2])))
        except Exception:
            pass   # keep white

        # ── Draw shapes in z-order ────────────────────────────────────────────
        for shape in slide.shapes:
            try:
                x = emu_to_px(shape.left)
                y = emu_to_px(shape.top)
                w = emu_to_px(shape.width)
                h = emu_to_px(shape.height)
                if w <= 0 or h <= 0:
                    continue

                fill   = _shape_fill(shape)
                lcolor, lwidth = _shape_line(shape)

                # ── Connector / line shape ────────────────────────────────────
                if shape.shape_type == 10:
                    try:
                        x1 = emu_to_px(shape.begin_x); y1 = emu_to_px(shape.begin_y)
                        x2 = emu_to_px(shape.end_x);   y2 = emu_to_px(shape.end_y)
                        draw.line([(x1,y1),(x2,y2)], fill=lcolor or (160,160,160),
                                  width=max(1, lwidth))
                    except Exception:
                        pass
                    continue

                box = [x, y, x+w, y+h]

                # Filled rectangle
                if fill:
                    draw.rectangle(box, fill=fill)

                # Border — detect dashed (thin border on large shape ≈ room outline)
                if lcolor and lwidth > 0:
                    # Heuristic: dashed if very thin line on a large shape
                    use_dash = (lwidth <= 2 and w > SCALE*1.5 and h > SCALE*1.5)
                    if use_dash:
                        _draw_dashed_rect(draw, x, y, w, h, lcolor, lwidth)
                    else:
                        for t in range(min(lwidth, 4)):
                            draw.rectangle([x+t, y+t, x+w-t-1, y+h-t-1], outline=lcolor)

                # ── Text rendering ────────────────────────────────────────────
                if not shape.has_text_frame:
                    continue
                tf        = shape.text_frame
                full_text = tf.text.strip()
                if not full_text:
                    continue

                # Collect per-paragraph info
                paras_info = []
                for para in tf.paragraphs:
                    p_text = para.text.strip()
                    if not p_text:
                        continue
                    # Font size (pt → px)
                    fsize_pt = 8
                    fbold    = False
                    fcolor   = None
                    for run in para.runs:
                        try:
                            if run.font.size:
                                fsize_pt = run.font.size / 12700
                            if run.font.bold:
                                fbold = True
                            try:
                                c = run.font.color.rgb
                                fcolor = (c[0], c[1], c[2])
                            except Exception:
                                pass
                        except Exception:
                            pass
                        break
                    fsize_px = max(6, int(fsize_pt * SCALE / 72))
                    if fcolor is None:
                        fcolor = _contrast_color(fill)
                    paras_info.append((p_text, fsize_px, fbold, fcolor))

                if not paras_info:
                    continue

                # Render paragraphs top-to-bottom with 2px gap
                PAD      = max(2, int(SCALE * 0.03))
                cursor_y = y + PAD

                for (p_text, fsize_px, fbold, fcolor) in paras_info:
                    font = _get_font(fsize_px, fbold)

                    # Wrap text to shape width
                    avail_w   = max(1, w - PAD * 2)
                    char_w    = max(1, fsize_px * 0.55)
                    max_chars = max(3, int(avail_w / char_w))

                    lines = _tw.wrap(p_text, width=max_chars) or [p_text[:max_chars]]

                    for line in lines:
                        try:
                            bb = draw.textbbox((0, 0), line, font=font)
                            tw2, th2 = bb[2]-bb[0], bb[3]-bb[1]
                        except Exception:
                            tw2, th2 = int(len(line)*char_w), fsize_px

                        # Horizontal: center
                        lx = x + PAD + max(0, (avail_w - tw2) // 2)
                        ly = cursor_y

                        # Don't overflow shape bottom
                        if ly + th2 > y + h - PAD:
                            break

                        # Clip draw to shape bounds via temp crop
                        if lx < x + w and ly < y + h:
                            draw.text((lx, ly), line, fill=fcolor, font=font)

                        cursor_y += th2 + max(1, int(SCALE * 0.01))

                    if cursor_y >= y + h - PAD:
                        break

            except Exception:
                continue

        # ── Encode to PNG bytes ───────────────────────────────────────────────
        buf = _io.BytesIO()
        img.save(buf, format='PNG', optimize=True)
        return buf.getvalue()

    except Exception:
        return None


if go:
    bar = st.progress(0)
    msg = st.empty()
    for pct_val, text in [(20,'Applying layout…'), (50,'Grouping components…'),
                           (75,'Drawing diagram…'), (90,'Rendering preview…')]:
        msg.markdown(f'<div style="font-family:JetBrains Mono,monospace;font-size:11px;color:#5A6080;">{text}</div>', unsafe_allow_html=True)
        bar.progress(pct_val)

    # ── Build structure — respect user layout overrides ───────────────────────
    if st.session_state.get('layout_overrides') and _flat:
        structure = {}
        for _idx, _entry in enumerate(_flat):
            _ov   = st.session_state['layout_overrides'].get(_idx, {})
            _r    = _ov.get('room',    _entry['room'])
            _c    = _ov.get('cabinet', _entry['cabinet'])
            structure.setdefault(_r, {}).setdefault(_c, []).append(_entry['item'])
    else:
        structure = group_bom(df)
    out = tempfile.mktemp(suffix='.pptx')
    generate_pptx(structure, out, project_title=project_title)

    with open(out, 'rb') as f:
        pptx_bytes = f.read()
    os.unlink(out)

    # Generate preview image
    img_bytes = pptx_to_preview_image(pptx_bytes)

    bar.progress(100)
    bar.empty(); msg.empty()

    st.session_state['pptx_bytes']   = pptx_bytes
    st.session_state['preview_img']  = img_bytes
    st.session_state['preview_title'] = project_title


if st.session_state.get('pptx_bytes'):
    fname     = st.session_state.get('preview_title', project_title).replace(' ','_').replace('/','_') + '_Architecture.pptx'
    img_bytes = st.session_state.get('preview_img')

    # ── PREVIEW PANEL ─────────────────────────────────────────────────────────
    st.markdown("""
    <div class="preview-wrap">
        <div class="preview-topbar">
            <div class="preview-dots">
                <div class="preview-dot preview-dot-r"></div>
                <div class="preview-dot preview-dot-y"></div>
                <div class="preview-dot preview-dot-g"></div>
            </div>
            <div class="preview-label">ARCHITECTURE DIAGRAM · SLIDE 1 OF 1</div>
            <div class="preview-badge">✓ GENERATED</div>
        </div>
        <div class="preview-img-wrap">
    """, unsafe_allow_html=True)

    if img_bytes:
        st.image(img_bytes, use_container_width=True)
    else:
        st.markdown("""
        <div style="padding:3rem;text-align:center;font-family:'JetBrains Mono',monospace;
             font-size:12px;color:#404560;">
            Preview unavailable — download the PPT to view
        </div>
        """, unsafe_allow_html=True)

    st.markdown(f"""
        </div>
        <div class="preview-footer">
            <div class="preview-footer-left">DELTAV SYSTEM ARCHITECTURE · {st.session_state.get('preview_title','').upper()}</div>
            <div class="preview-zoom-hint">DOWNLOAD FOR FULL RESOLUTION</div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    # ── DOWNLOAD ROW ──────────────────────────────────────────────────────────
    col_dl, col_info = st.columns([2, 3])
    with col_dl:
        st.download_button(
            '↓  DOWNLOAD ARCHITECTURE.PPTX',
            data=st.session_state['pptx_bytes'],
            file_name=fname,
            mime='application/vnd.openxmlformats-officedocument.presentationml.presentation',
            use_container_width=True
        )
    with col_info:
        st.markdown(f"""
        <div style="padding:0.7rem 1rem;background:rgba(255,255,255,0.02);
             border:1px solid rgba(255,255,255,0.06);border-radius:8px;
             display:flex;gap:2rem;align-items:center;">
            <div>
                <div style="font-family:'JetBrains Mono',monospace;font-size:9px;
                     letter-spacing:0.12em;color:#404560;text-transform:uppercase;margin-bottom:3px;">Format</div>
                <div style="font-family:'Syne',sans-serif;font-size:13px;
                     font-weight:600;color:#C0C4D8;">.pptx · Microsoft PowerPoint</div>
            </div>
            <div>
                <div style="font-family:'JetBrains Mono',monospace;font-size:9px;
                     letter-spacing:0.12em;color:#404560;text-transform:uppercase;margin-bottom:3px;">Slides</div>
                <div style="font-family:'Syne',sans-serif;font-size:13px;
                     font-weight:600;color:#C0C4D8;">1 · Architecture Only</div>
            </div>
            <div>
                <div style="font-family:'JetBrains Mono',monospace;font-size:9px;
                     letter-spacing:0.12em;color:#404560;text-transform:uppercase;margin-bottom:3px;">Size</div>
                <div style="font-family:'Syne',sans-serif;font-size:13px;
                     font-weight:600;color:#C0C4D8;">{len(st.session_state['pptx_bytes'])//1024} KB</div>
            </div>
        </div>
        """, unsafe_allow_html=True)


# ── FOOTER ────────────────────────────────────────────────────────────────────
st.markdown("""
<div style="margin-top:4rem;padding-top:1.5rem;border-top:1px solid rgba(255,255,255,0.05);
     display:flex;justify-content:space-between;flex-wrap:wrap;gap:0.5rem;">
    <div style="font-family:'JetBrains Mono',monospace;font-size:10px;color:#252840;">DELTAV ARCHITECTURE GENERATOR · EMERSON AUTOMATION SOLUTIONS · PUNE</div>
    <div style="font-family:'JetBrains Mono',monospace;font-size:10px;color:#252840;">RULE-BASED ENGINE · 100% FREE · FULLY OFFLINE</div>
</div>
""", unsafe_allow_html=True)