// Keep the workbook's GLSL 1.20 source intact. Only the WebGL compiler sees this dialect.
function browserSource(source) {
  const version = /^[ \t]*#version[ \t]+120[ \t]*$/m;
  if (!version.test(source)) throw new Error("Expected #version 120 for an Arcanula fragment.");
  return source.replace(version, match => `#version 300 es
precision highp float;
precision highp int;
precision highp sampler2D;
out vec4 arcanulaColor;
#line ${match.split("\n").length + 1}`)
    .replace(/\bgl_FragColor\b/g, "arcanulaColor")
    .replace(/\btexture2D\b/g, "texture");
}

export class SpellRenderer {
  constructor(canvas) {
    const gl = canvas.getContext("webgl2", {
      alpha: true, antialias: false, premultipliedAlpha: true,
      preserveDrawingBuffer: true, depth: false
    });
    if (!gl) throw new Error("WebGL 2 is unavailable. Enable hardware acceleration or try another browser.");
    this.gl = gl;
    this.programs = new Map();
    this.vertex = this.compile(gl.VERTEX_SHADER, `#version 300 es
      void main() {
        vec2 p = vec2((gl_VertexID << 1) & 2, gl_VertexID & 2);
        gl_Position = vec4(p * 2.0 - 1.0, 0.0, 1.0);
      }`);
    gl.enable(gl.BLEND);
    gl.blendFunc(gl.ONE, gl.ONE_MINUS_SRC_ALPHA);
    // A complete sampler is required even for modes that never sample the sheet.
    gl.bindTexture(gl.TEXTURE_2D, gl.createTexture());
    gl.texImage2D(gl.TEXTURE_2D, 0, gl.RGBA, 1, 1, 0, gl.RGBA,
      gl.UNSIGNED_BYTE, new Uint8Array([255, 255, 255, 255]));
  }

  compile(type, source) {
    const gl = this.gl;
    const shader = gl.createShader(type);
    gl.shaderSource(shader, source);
    gl.compileShader(shader);
    if (gl.getShaderParameter(shader, gl.COMPILE_STATUS)) return shader;
    const log = gl.getShaderInfoLog(shader);
    gl.deleteShader(shader);
    throw new Error(log || "Shader compilation failed.");
  }

  prepare(name, source) {
    const gl = this.gl;
    const previous = this.programs.get(name);
    if (previous?.source === source) return;
    const fragment = this.compile(gl.FRAGMENT_SHADER, browserSource(source));
    const program = gl.createProgram();
    gl.attachShader(program, this.vertex);
    gl.attachShader(program, fragment);
    gl.linkProgram(program);
    gl.deleteShader(fragment);
    if (!gl.getProgramParameter(program, gl.LINK_STATUS)) {
      const log = gl.getProgramInfoLog(program);
      gl.deleteProgram(program);
      throw new Error(log || "Shader linking failed.");
    }
    const uniform = key => gl.getUniformLocation(program, "u" + key);
    const mode = uniform("SheetMode");
    if (mode === null) {
      gl.deleteProgram(program);
      throw new Error("Arcanula requires an active uSheetMode uniform.");
    }
    if (previous) gl.deleteProgram(previous.program);
    this.programs.set(name, {
      program, source, mode, resolution: uniform("Resolution"), origin: uniform("Origin"),
      progress: uniform("Progress"), count: uniform("SourceCount"), points: uniform("Sources[0]")
    });
  }

  draw(layers, target, progress, solo) {
    const gl = this.gl;
    const w = gl.drawingBufferWidth, h = gl.drawingBufferHeight;
    gl.viewport(0, 0, w, h);
    gl.clear(gl.COLOR_BUFFER_BIT);
    for (const {name, points} of layers) {
      const loc = this.programs.get(name);
      if (!loc) continue;
      gl.useProgram(loc.program);
      gl.uniform2f(loc.resolution, w, h);
      gl.uniform2f(loc.origin, target[0], h - target[1]);
      gl.uniform1f(loc.progress, progress);
      gl.uniform1i(loc.mode, solo ? 0 : 1);
      gl.uniform1i(loc.count, points.length);
      if (loc.points && points.length) {
        gl.uniform2fv(loc.points, points.flatMap(([x, y]) => [x, h - y]));
      }
      gl.drawArrays(gl.TRIANGLES, 0, 3);
    }
  }
}
