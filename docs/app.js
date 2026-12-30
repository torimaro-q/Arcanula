import { loadLibrary, ensureSource } from "./library.js";
import { SpellRenderer } from "./webgl.js";

const $ = id => document.getElementById(id);
let spells, settings, defaults, names;
let requestId = 0;
const jp = navigator.language.startsWith("ja");
const translate = (en, ja) => jp ? ja : en;
const editor = $("source"), canvas = $("surface"), grid = $("grid");
const drafts = new Map(), compiled = new Map();
const modal = $("modal"), content = $("content");
let selected, branch = 0, target = "D5", solo = false, offset = 0;
let scene, layers, destination, renderer, previewPoint = [.5, .5];
let progress = .58, playing = false, looping = false, animation, lastTime;
let compileTimer, toastTimer;

function toast(message) {
  $("toast").textContent = message;
  $("toast").hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { $("toast").hidden = true; }, 2300);
}
function dialog(title) {
  $("dialogTitle").textContent = title;
  content.replaceChildren();
  modal.setAttribute("aria-labelledby", "dialogTitle");
  modal.showModal();
}
function paragraph(text) {
  const p = document.createElement("p");
  p.textContent = text;
  content.append(p);
}
function action(label, fn) {
  const button = document.createElement("button");
  button.className = "outlined";
  button.textContent = label;
  button.onclick = fn;
  content.append(button);
}
$("dismiss").onclick = () => modal.close();
modal.onclick = event => { if (event.target === modal) modal.close(); };
$("note").textContent = translate(
  "GPU precision can affect random patterns. Lightning may look different in Excel.",
  "GPU やブラウザーの演算精度により、乱数を使う演出は Excel 版と見え方が異なる場合があります。特に雷属性の魔法で顕著です。"
);
$("help").onclick = () => {
  dialog("Playground guide");
  paragraph(translate(
    "Pick a spell and press Cast or Enter. Drag the timeline to inspect a frame. Solo shows the isolated shader. Click to move its origin.",
    "魔法を選び、Cast または Enter で再生します。スライダーで時間を調整できます。Solo では魔法を単独表示し、クリックした位置から発動できます。"));
  paragraph(translate(
    "The sheet uses sample values. Click an empty cell to move the result. In SUM and AVERAGE, click an input to include or exclude it. In IF, click A1 to switch branches.",
    "模擬シートでは用意した数式例を使います。空のセルを押すと結果が移動します。SUM と AVERAGE は入力値を押して集計対象を選べます。IF は A1 で分岐が切り替わります。"));
  paragraph(translate(
    "Edit the GLSL and press Ctrl + Enter to cast. Changes are kept in this tab until you reload. Export .frag saves the Excel source. Test it in a local copy of ShaderLibrary before use.",
    "GLSL を編集し、Ctrl + Enter で発動します。変更はこのタブを再読み込みするまで保持します。Export .frag で Excel 用の原本を保存し、ShaderLibrary のローカルコピーで確認してください。"));
  paragraph(translate(
    "WebGL 2 translates GLSL 1.20 for preview. Use uOrigin and uSources[32] in bottom-left pixel coordinates, uProgress from 0 to 1, and premultiplied alpha in sheet mode. Compilation here does not verify desktop OpenGL.",
    "プレビューでは GLSL 1.20 を WebGL 2 向けに変換します。uOrigin と uSources[32] は左下原点のピクセル座標、uProgress は 0〜1 です。シートには乗算済みアルファで出力します。Excel での動作は別途確認してください。"));
};
function spellButton(name) {
  const button = document.createElement("button");
  button.className = "spell";
  button.title = name + " · " + spells[name].title;
  button.textContent = name;
  button.setAttribute("aria-pressed", name === selected);
  button.onclick = async () => {
    if (modal.open) modal.close();
    if (await selectSpell(name)) {
      $("deck").querySelector("[aria-pressed=true]").focus({preventScroll:true});
    }
  };
  return button;
}
function visibleCount() {
  return 2 * Number(getComputedStyle($("deck")).getPropertyValue("--columns"));
}
function showDeck(follow) {
  const count = visibleCount();
  if (follow) offset = Math.floor(names.indexOf(selected ?? names[0]) / count) * count;
  $("deck").replaceChildren(...names.slice(offset, offset + count).map(spellButton));
  $("deckControls").hidden = names.length <= count;
  $("previous").disabled = offset === 0;
  $("next").disabled = offset + count >= names.length;
}
$("previous").onclick = () => { offset -= visibleCount(); showDeck(false); };
$("next").onclick = () => { offset += visibleCount(); showDeck(false); };
$("showAll").onclick = () => {
  dialog("Spellbook");
  const all = document.createElement("div");
  all.className = "choices";
  all.append(...names.map(spellButton));
  content.append(all);
  (all.querySelector("[aria-pressed=true]") || all.firstElementChild).focus();
};

// The worksheet runs named examples. No expression text is evaluated as JavaScript.
function expandRange(address) {
  const [first, last = first] = address.split(":");
  const cells = [];
  for (let row = +first[1]; row <= +last[1]; row++) {
    for (let col = first.charCodeAt(0); col <= last.charCodeAt(0); col++) {
      cells.push(String.fromCharCode(col) + row);
    }
  }
  return cells;
}
function exampleScene(name, index) {
  const ex = spells[name].example;
  const part = ex.scenes?.[index] || ex;
  const cells = { ...(ex.cells || ("input" in ex ? {A1: ex.input} : defaults)), ...part.cells };
  const effects = part.effects || [{function:name, sources:Object.keys(cells)}];
  const active = effects.filter(item => !item.optional || spells[item.function]).slice(0,settings.maxEffects);
  return {
    cells, result:part.result, formula:ex.formula || `=${name}(${ex.args})`,
    effects:active.map(item => ({
      name:item.function, refs:[...new Set(item.sources.flatMap(expandRange))].slice(0,32)
    })),
    highlight:ex.highlight, spell:ex.spellName || ""
  };
}
function canToggle() {
  return selected === "SUM" || selected === "AVERAGE";
}
function setReferences(set) {
  const effect = scene.effects[0];
  const refs = Object.keys(scene.cells).filter(key => set.has(key));
  const sum = refs.reduce((total,key) => total + scene.cells[key],0);
  effect.refs = refs;
  scene.formula = refs.length === Object.keys(scene.cells).length ?
    exampleScene(selected,0).formula : `=${selected}(${refs.join(",")})`;
  scene.result = selected === "SUM" ? sum : refs.length ? Number((sum / refs.length).toPrecision(7)) : "#DIV/0!";
  drawSheet();
}
function toggleReference(address) {
  const set = new Set(scene.effects[0].refs);
  if (set.has(address)) set.delete(address);
  else set.add(address);
  setReferences(set);
  start(0);
}
function canSwitchBranch() {
  return selected === "IF" && spells.IF.example.scenes?.length === 2;
}
async function swapBranch() {
  if (await selectSpell(selected, {branch:1 - branch, target, point:previewPoint})) start(0);
}
$("branch").onclick = swapBranch;
function addCell(text, type, fn, title) {
  const cell = document.createElement(fn ? "button" : "span");
  cell.className = type;
  cell.textContent = text;
  if (fn) {
    cell.title = title;
    cell.setAttribute("aria-label", title);
    cell.onclick = fn;
  }
  grid.append(cell);
  return cell;
}
function drawSheet() {
  $("address").textContent = target;
  $("formula").replaceChildren();
  for (const token of scene.formula.split(/([A-E]\d+(?::[A-E]\d+)?)/)) {
    if (/^[A-E]\d/.test(token)) {
      const range = document.createElement("b");
      range.textContent = token;
      $("formula").append(range);
    } else $("formula").append(token);
  }
  $("branch").hidden = !canSwitchBranch();
  $("branch").querySelector("span").textContent = "A1 = " + scene.cells.A1;
  $("spellName").textContent = scene.spell;
  grid.replaceChildren();
  const refs = new Set(scene.effects.flatMap(e => e.refs));
  const cols = "ABCDE";
  addCell("", "head corner");
  for (const col of cols) addCell(col, col === target[0] ? "head selected" : "head");
  for (let row = 1; row <= 7; row++) {
    addCell(row, row === +target[1] ? "head selected" : "head");
    for (const col of cols) {
      const addr = col + row;
      let element;
      if (addr === target) {
        element = addCell(scene.result,"target",() => start(0),addr + " · Cast");
      } else if (Object.hasOwn(scene.cells,addr)) {
        const swap = canSwitchBranch() && addr === "A1";
        let type = "value";
        if (refs.has(addr)) type += " reference";
        if (addr === scene.highlight) type += " condition";
        element = addCell(scene.cells[addr],type,swap ? swapBranch :
          canToggle() ? () => toggleReference(addr) : null, addr + (swap ? " · Switch branch" : " · Toggle input"));
      } else {
        element = addCell("", "", () => {
          target = addr;
          drawSheet();
          start(0);
        }, "Move result to " + addr);
      }
      element.id = "cell-" + addr;
    }
  }
  measure();
}
function measure() {
  if (!scene) return;
  const rect = canvas.getBoundingClientRect();
  if (!rect.width || !rect.height) return;
  const width = Math.round(rect.width), height = Math.round(rect.height);
  if (canvas.width !== width) canvas.width = width;
  if (canvas.height !== height) canvas.height = height;
  const center = addr => {
    const cell = $("cell-" + addr).getBoundingClientRect();
    return [cell.x - rect.x + cell.width/2, cell.y - rect.y + cell.height/2];
  };
  destination = solo ? [width*previewPoint[0],height*previewPoint[1]] : center(target);
  layers = solo ? [{name:selected,points:[]}] :
    scene.effects.map(e => ({name:e.name,points:e.refs.map(center)}));
  $("spellName").style.left = destination[0] + "px";
  $("spellName").style.top = Math.max(30,destination[1] - height/12) + "px";
  paint();
}
function updateMode(isSolo) {
  solo = isSolo;
  canvas.parentElement.classList.toggle("solo",solo);
  $("sheetMode").setAttribute("aria-pressed",!solo);
  $("soloMode").setAttribute("aria-pressed",solo);
}
function setMode(isSolo) {
  updateMode(isSolo);
  measure();
  compileDraft();
}
$("sheetMode").onclick = () => setMode(false);
$("soloMode").onclick = () => setMode(true);
canvas.parentElement.onclick = e => {
  if (!solo) return;
  const rect = canvas.getBoundingClientRect();
  previewPoint = [(e.clientX-rect.x)/rect.width,(e.clientY-rect.y)/rect.height];
  measure();
  start(0);
};

function paint() {
  if (!layers) return;
  renderer?.draw(layers,destination,progress,solo);
  const fade = Math.min(1,progress/settings.spellFadeInEnd,(1-progress)/(1-settings.spellFadeOutStart));
  $("spellName").style.opacity = fade*fade*(3-2*fade);
  $("timeline").value = Math.round(progress*1000);
  $("timeline").style.setProperty("--pos", progress*100 + "%");
  $("progress").textContent = Math.round(progress*100) + "%";
}
function stop() {
  cancelAnimationFrame(animation);
  playing = false;
  $("playback").querySelector("use").setAttribute("href","#play");
  $("playback").setAttribute("aria-label","Play");
}
function tick(time) {
  if (lastTime !== null) progress += (time-lastTime) * +$("speed").value * settings.fps / (1000*settings.frameCount);
  lastTime = time;
  if (progress >= 1) {
    if (looping) progress %= 1;
    else {
      stop();
      progress = 1;
    }
  }
  paint();
  if (playing) animation = requestAnimationFrame(tick);
}
function start(from) {
  stop();
  if (!renderer) return;
  playing = true;
  lastTime = null;
  progress = from;
  $("playback").querySelector("use").setAttribute("href","#pause");
  $("playback").setAttribute("aria-label","Pause");
  animation = requestAnimationFrame(tick);
}
$("timeline").oninput = () => {
  stop();
  progress = +$("timeline").value / 1000;
  paint();
};
$("playback").onclick = () => playing ? stop() : start(progress >= 1 ? 0 : progress);
$("repeat").onclick = () => {
  looping = !looping;
  $("repeat").setAttribute("aria-pressed",looping);
  if (looping && !playing) start(0);
};
document.addEventListener("visibilitychange", () => { lastTime = null; });

// Highlight only the visible editing surface. The textarea owns selection, undo and IME.
const tokens = /\/\/[^\n]*|\/\*[\s\S]*?\*\/|#\w+|\b[A-Za-z_]\w*|\b\d+(?:\.\d*)?(?:[eE][+-]?\d+)?/g;
function highlight() {
  const source = editor.value;
  const marked = document.createDocumentFragment();
  let pos = 0;
  for (const m of source.matchAll(tokens)) {
    const word = m[0];
    let type;
    if (word.startsWith("/")) type = "comment";
    else if (/^\d/.test(word)) type = "number";
    else if (/^(float|bool|int|void|[bi]?vec[234]|mat[234]|sampler2D)$/.test(word)) type = "type";
    else if (/^(#\w+|uniform|const|in|out|if|else|for|while|return|break|continue|discard)$/.test(word)) type = "keyword";
    else if (/^(u[A-Z]|gl_)/.test(word)) type = "field";
    else if (source[m.index+word.length] === "(") type = "call";
    if (!type) continue;
    const span = document.createElement("span");
    span.className = type;
    span.textContent = word;
    marked.append(source.slice(pos,m.index),span);
    pos = m.index + word.length;
  }
  marked.append(source.slice(pos) + "\n");
  $("highlight").replaceChildren(marked);
  $("lineNumbers").textContent = source.split("\n").map((_,i) => i + 1).join("\n");
  $("unsaved").hidden = source === spells[selected].source;
  syncScroll();
  cursor();
}
function cursor() {
  const before = editor.value.slice(0,editor.selectionStart);
  $("line").textContent = "Ln " + before.split("\n").length + ", Col " + (before.length-before.lastIndexOf("\n"));
}
function syncScroll() {
  $("highlight").style.width = editor.clientWidth + "px";
  $("highlight").style.height = editor.clientHeight + "px";
  $("highlight").scrollTop = $("lineNumbers").scrollTop = editor.scrollTop;
  $("highlight").scrollLeft = editor.scrollLeft;
}
editor.onscroll = syncScroll;
editor.onselectionchange = cursor;
editor.oninput = () => {
  drafts.set(selected, editor.value);
  highlight();
  clearTimeout(compileTimer);
  $("status").textContent = "Editing";
  compileTimer = setTimeout(() => {
    if (!playing && progress > .8) progress = .52;
    compileDraft();
  },350);
};
function compileDraft() {
  clearTimeout(compileTimer);
  if (!renderer || !layers) return false;
  let problem = "";
  for (const {name} of layers) {
    const source = drafts.get(name) ?? spells[name].source;
    try {
      renderer.prepare(name,source);
      compiled.set(name,source);
    } catch (error) {
      problem += name + " · " + error.message + "\n";
      // A broken new shader must not prevent editing or switching to another one.
      const fallback = compiled.get(name) ?? spells[name].source;
      if (source !== fallback) {
        try { renderer.prepare(name,fallback); }
        catch (fallbackError) { problem += fallbackError.message + "\n"; }
      }
    }
  }
  $("status").textContent = problem ? "Compile error" : "Compiled";
  $("status").classList.toggle("error",Boolean(problem));
  $("log").hidden = !problem;
  $("log").textContent = problem;
  paint();
  return !problem;
}
function notice(text, retry) {
  $("message").textContent = text;
  $("notice").hidden = !text;
  $("retry").hidden = !retry;
  $("retry").onclick = retry || null;
}

async function selectSpell(name, options = {}) {
  // Don't let a slow response replace a more recent selection or its editor draft.
  const request = ++requestId;
  const index = options.branch === 1 && spells[name].example.scenes?.[1] ? 1 : 0;
  const next = exampleScene(name,index);
  const required = new Set([name, ...next.effects.map(effect => effect.name)]);
  notice("");
  const loading = setTimeout(() => {
    if (request === requestId) notice(translate(`Loading ${name}…`, `${name} を取得中…`));
  }, 250);
  try {
    await Promise.all([...required].map(key => ensureSource(spells[key])));
  } catch (error) {
    if (request === requestId) {
      notice(translate(`Could not load ${name}. `, `${name} を取得できませんでした。`) + error.message,
        () => selectSpell(name, options));
    }
    return false;
  } finally {
    clearTimeout(loading);
  }
  if (request !== requestId) return false;
  notice("");
  stop();
  if (options.edits) {
    try {
      const edits = readEdits(options.edits, required);
      for (const [key, text] of Object.entries(edits)) drafts.set(key, text);
    } catch {
      toast(translate("Shared changes don't match this shader.", "共有された変更と現在のシェーダーが一致しません。"));
    }
  }
  selected = name;
  branch = index;
  scene = next;
  target = /^[A-E][1-7]$/.test(options.target) && !Object.hasOwn(scene.cells,options.target) ? options.target : "D5";
  const point = options.point;
  previewPoint = point?.length === 2 && point.every(n => n >= 0 && n <= 1) ? point : [.5,.5];
  progress = Number.isFinite(options.progress) ? Math.min(1, Math.max(0,options.progress)) :
    selected === "SUM" ? .60 : selected === "IF" ? .38 : .47;
  updateMode(options.solo ?? solo);
  $("file").textContent = spells[selected].file;
  editor.value = drafts.get(selected) ?? spells[selected].source;
  editor.setSelectionRange(0,0);
  editor.scrollTo(0,0);
  highlight();
  showDeck(true);
  if (canToggle() && options.refs) setReferences(new Set(options.refs));
  else drawSheet();
  compileDraft();
  document.querySelector(".workspace").inert = false;
  $("exportButton").disabled = $("shareButton").disabled = false;
  if (looping) start(0);
  return true;
}
function cast() {
  if (compileDraft()) start(0);
}
$("cast").onclick = cast;
document.addEventListener("keydown",e => {
  if (e.isComposing || modal.open) return;
  if (e.key === "Escape") document.querySelector(".expanded .expand")?.click();
  if (e.key === "Enter" && (e.ctrlKey || e.metaKey || e.target === document.body)) {
    e.preventDefault();
    cast();
  }
});
function setExpanded(button) {
  const panel = button.closest(".panel");
  const full = panel.classList.toggle("expanded");
  button.querySelector("use").setAttribute("href",full ? "#close" : "#expand");
  button.setAttribute("aria-label",(full ? "Collapse " : "Expand ") + panel.classList[1]);
  for (const element of document.querySelectorAll("header,.library,footer,.panel")) {
    if (element !== panel) element.inert = full;
  }
}
for (const btn of document.querySelectorAll(".expand")) btn.onclick = () => setExpanded(btn);
$("resetCode").onclick = () => {
  if ($("unsaved").hidden) return toast("Original shader loaded");
  dialog("Reset " + spells[selected].file + "?");
  paragraph(translate("This discards edits to the current shader.","このシェーダーを元に戻すと、編集中の変更は失われます。"));
  action("Reset shader", () => {
    drafts.delete(selected);
    editor.value = spells[selected].source;
    highlight();
    compileDraft();
    modal.close();
  });
};
async function copy(text,field) {
  try { await navigator.clipboard.writeText(text); }
  catch {
    field.focus();
    field.select();
    if (!document.execCommand("copy")) return toast("Select the text and copy it manually.");
  }
  if (modal.open) modal.close();
  toast("Copied to clipboard");
}
$("copyCode").onclick = () => copy(editor.value,editor);
function download(filename, type, text) {
  const link = document.createElement("a");
  link.href = URL.createObjectURL(new Blob([text],{type}));
  link.download = filename;
  link.click();
  setTimeout(() => URL.revokeObjectURL(link.href),30000);
}
$("exportButton").onclick = () => download(spells[selected].file,"text/plain;charset=utf-8",editor.value);

function makeState() {
  const edits = {};
  for (const {name} of scene.effects) {
    if (drafts.has(name) && drafts.get(name) !== spells[name].source) edits[name] = drafts.get(name);
  }
  return {name:selected,branch,target,solo,progress,edits,point:previewPoint,refs:scene.effects[0].refs};
}
// A single changed span keeps color tweaks short. Do not apply a patch to another revision.
function sharedEdit(name, text) {
  const {source,revision} = spells[name];
  let start = 0, end = 0;
  while (start < text.length && source[start] === text[start]) start++;
  while (end < Math.min(source.length,text.length) - start &&
         source.at(-1-end) === text.at(-1-end)) end++;
  const patch = [revision,start,end,text.slice(start,text.length-end)];
  return JSON.stringify(patch).length < text.length ? patch : text;
}
function readEdits(value, required) {
  const edits = JSON.parse(value || "{}");
  for (const [name,edit] of Object.entries(edits)) {
    if (!required.has(name)) throw new Error("Unknown shader");
    if (typeof edit === "string") continue;
    const [revision,start,end,replacement] = edit;
    const {source} = spells[name];
    if (revision !== spells[name].revision || !Number.isInteger(start) || !Number.isInteger(end)
        || start < 0 || end < 0 || start + end > source.length || typeof replacement !== "string") {
      throw new Error("Invalid edit");
    }
    edits[name] = source.slice(0,start) + replacement + source.slice(source.length-end);
  }
  return edits;
}
function share() {
  const state = makeState();
  const parameters = new URLSearchParams({spell:state.name});
  if (state.branch) parameters.set("branch",1);
  if (state.target !== "D5") parameters.set("target",state.target);
  if (state.solo) parameters.set("solo",state.point.map(n => n.toFixed(4)).join(","));
  if (canToggle()) parameters.set("refs",state.refs.join(","));
  parameters.set("t",Math.round(progress*1000));
  if (Object.keys(state.edits).length) {
    const patches = {};
    for (const [name,text] of Object.entries(state.edits)) patches[name] = sharedEdit(name,text);
    parameters.set("edits",JSON.stringify(patches));
  }
  const url = new URL(location.pathname,location.origin);
  url.hash = parameters;
  dialog("Share spell");
  paragraph(translate("The link includes this scene and its shader edits. Anyone opening it needs access to this page.",
    "リンクにこの場面とシェーダーの変更を含めます。リンクを開くにはこのページへのアクセス権が必要です。"));
  const field = document.createElement("input");
  field.readOnly = true;
  field.value = url.href;
  field.setAttribute("aria-label","Spell URL");
  field.onclick = () => field.select();
  content.append(field);
  action("Copy link",() => copy(field.value,field));
}
$("shareButton").onclick = share;
function readLink() {
  const params = new URLSearchParams(location.hash.slice(1));
  const name = params.get("spell");
  if (!names.includes(name)) {
    if (name) toast(translate("Unknown spell.", "この関数は登録されていません。"));
    selectSpell(names[0]);
    return;
  }
  const options = {
    branch:Number(params.get("branch")), target:params.get("target"),
    solo:params.has("solo"), point:params.get("solo")?.split(",").map(Number),
    progress:params.has("t") ? +params.get("t")/1000 : null, refs:params.get("refs")?.split(",")
  };
  selectSpell(name,options);
  if (params.has("edits")) {
    dialog("Load edited " + name + "?");
    paragraph(translate("This scene contains custom shader code. Load only if you trust the author.",
      "この場面には編集されたシェーダーが含まれます。信頼できる作者のものだけを読み込んでください。"));
    action("Load shader", () => {
      modal.close();
      selectSpell(name, {...options, edits:params.get("edits")});
    });
  }
}

function setup() {
  try {
    renderer = new SpellRenderer(canvas);
    $("unavailable").hidden = true;
  } catch (error) {
    $("unavailable").textContent = error.message;
    $("unavailable").hidden = false;
    $("status").textContent = "Preview unavailable";
    $("status").classList.add("error");
  }
}
canvas.addEventListener("webglcontextlost",event => {
  event.preventDefault();
  stop();
  renderer = null;
  $("status").textContent = "WebGL context lost";
  $("status").classList.add("error");
});
canvas.addEventListener("webglcontextrestored",() => { setup(); compileDraft(); });
new ResizeObserver(measure).observe(canvas);
new ResizeObserver(syncScroll).observe(editor);
async function init() {
  notice(translate("Loading the spellbook from GitHub…", "GitHub から魔法を取得中…"));
  try {
    ({ spells, settings, defaults } = await loadLibrary());
  } catch (error) {
    notice(translate("Could not load the spellbook. ", "魔法の一覧を取得できませんでした。") + error.message, init);
    return;
  }
  names = Object.keys(spells);
  $("total").textContent = names.length;
  window.addEventListener("resize", () => showDeck(true));
  window.addEventListener("hashchange", readLink);
  showDeck(true);
  setup();
  readLink();
}
init();
