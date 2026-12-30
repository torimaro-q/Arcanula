// Same published branch as the workbook's GitHub library source.
const root = "https://raw.githubusercontent.com/torimaro-q/Arcanula/main/";
const library = "ShaderLibrary/";
const sources = new Map();

async function fetchText(path) {
  const response = await fetch(root + path, {
    credentials: "omit", cache: "no-cache", signal: AbortSignal.timeout(15000)
  });
  if (!response.ok) throw new Error(`${path} (HTTP ${response.status})`);
  return (await response.text()).replace(/\r\n?/g, "\n");
}

async function json(path) {
  return JSON.parse(await fetchText(path));
}

export async function loadLibrary() {
  const [mappings, manifest, settings, examples] = await Promise.all([
    json(library + "effect-mappings.json"),
    json(library + "manifest.json"),
    json(library + "render-settings.json"),
    json("tools/demos/examples.json")
  ]);
  if (manifest.apiVersion !== 1 || !mappings.length || !settings.maxEffects ||
      !(settings.frameCount > 0 && settings.fps > 0)) {
    throw new Error("Invalid or unsupported ShaderLibrary");
  }
  const shaders = new Map(manifest.shaders.map(shader => [shader.id, shader]));
  const spells = Object.create(null);
  for (const row of mappings) {
    const name = row.FunctionName.trim().toUpperCase();
    const shader = shaders.get(row.ShaderID);
    const stage = type => shader?.stages?.find(item => item.type === type)?.source;
    const path = shader?.fragment ?? stage("fragment");
    if (shader?.type !== "program" || !/^(?:[\w.-]+\/)*[\w.-]+\.frag$/.test(path) ||
        path.split("/").includes("..") || (shader.stages && stage("vertex") !== "shaders/render/fullscreen.vert")) {
      throw new Error(`Unsupported shader for ${name}`);
    }
    spells[name] = {
      title: shader.name, file: path.split("/").pop(), path,
      example: examples[name] ?? {args: "A1", cells: {A1: 1}, result: "…"}
    };
  }
  return {spells, settings, defaults: examples.$defaults?.cells ?? {}};
}

async function loadSource(path) {
  const source = await fetchText(library + path);
  if (!source.trim()) throw new Error(`Empty shader: ${path}`);
  // Preserve existing shared links, which identify the original LF-normalized GLSL.
  const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(source));
  const revision = Array.from(new Uint8Array(digest, 0, 8), byte => byte.toString(16).padStart(2, "0")).join("");
  return {source, revision};
}

export async function ensureSource(spell) {
  const {path} = spell;
  if (!sources.has(path)) {
    // Share pending requests as well as completed ones. A failed request can be retried.
    sources.set(path, loadSource(path).catch(error => {
      sources.delete(path);
      throw error;
    }));
  }
  Object.assign(spell, await sources.get(path));
}
