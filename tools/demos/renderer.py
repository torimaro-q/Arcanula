"""Run Arcanula's worksheet shaders in a headless Mesa compatibility context."""

import ctypes as c
import os
from contextlib import contextmanager

os.environ["EGL_PLATFORM"] = "surfaceless"
os.environ["LIBGL_ALWAYS_SOFTWARE"] = "1"


def bind(library, name, result, *params):
    function = getattr(library, name)
    function.restype = result
    function.argtypes = params
    return function


P, I, U, F, S = c.c_void_p, c.c_int, c.c_uint, c.c_float, c.c_char_p
egl = c.CDLL("libEGL.so.1")
gl = c.CDLL("libGL.so.1")
bind(egl, "eglGetDisplay", P, P)
bind(egl, "eglInitialize", U, P, P, P)
bind(egl, "eglBindAPI", U, U)
bind(egl, "eglChooseConfig", U, P, P, P, I, P)
bind(egl, "eglCreatePbufferSurface", P, P, P, P)
bind(egl, "eglCreateContext", P, P, P, P, P)
bind(egl, "eglMakeCurrent", U, P, P, P, P)
bind(egl, "eglGetError", U)
bind(egl, "eglTerminate", U, P)
bind(gl, "glCreateShader", U, U)
bind(gl, "glCreateProgram", U)
bind(gl, "glShaderSource", None, U, I, P, P)
bind(gl, "glCompileShader", None, U)
bind(gl, "glGetShaderiv", None, U, U, P)
bind(gl, "glGetShaderInfoLog", None, U, I, P, P)
bind(gl, "glAttachShader", None, U, U)
bind(gl, "glLinkProgram", None, U)
bind(gl, "glGetProgramiv", None, U, U, P)
bind(gl, "glGetProgramInfoLog", None, U, I, P, P)
bind(gl, "glUseProgram", None, U)
bind(gl, "glGetUniformLocation", I, U, S)
bind(gl, "glUniform2f", None, I, F, F)
bind(gl, "glUniform1f", None, I, F)
bind(gl, "glUniform1i", None, I, I)
bind(gl, "glGetError", U)
bind(gl, "glViewport", None, I, I, I, I)
bind(gl, "glClear", None, U)
bind(gl, "glBegin", None, U)
bind(gl, "glVertex3f", None, F, F, F)
bind(gl, "glTexCoord2f", None, F, F)
bind(gl, "glEnd", None)
bind(gl, "glReadPixels", None, I, I, I, I, U, U, P)
bind(gl, "glDeleteShader", None, U)
bind(gl, "glDeleteProgram", None, U)


def attributes(*values):
    return (I * (len(values) + 1))(*values, 0x3038)  # EGL_NONE


@contextmanager
def context(width, height):
    def require(value):
        if not value:
            raise RuntimeError(f"Cannot create Mesa EGL context (0x{egl.eglGetError():x})")
        return value

    display = require(egl.eglGetDisplay(None))
    require(egl.eglInitialize(display, None, None))
    try:
        require(egl.eglBindAPI(0x30A2))  # EGL_OPENGL_API
        config, count = P(), I()
        # Pbuffer, OpenGL, RGBA8 including the premultiplied overlay alpha.
        fmt = attributes(0x3033, 1, 0x3040, 8, 0x3024, 8, 0x3023, 8, 0x3022, 8, 0x3021, 8)
        require(egl.eglChooseConfig(display, fmt, c.byref(config), 1, c.byref(count)) and count.value)
        size = attributes(0x3057, width, 0x3056, height)
        surface = require(egl.eglCreatePbufferSurface(display, config, size))
        profile = attributes(0x3098, 4, 0x30FB, 3, 0x30FD, 2)  # OpenGL 4.3 compatibility
        ctx = require(egl.eglCreateContext(display, config, None, profile))
        require(egl.eglMakeCurrent(display, surface, surface, ctx))
        yield
    finally:
        egl.eglMakeCurrent(display, None, None, None)
        egl.eglTerminate(display)


def compile_program(stages):
    program = gl.glCreateProgram()
    status, log = I(), c.create_string_buffer(4096)
    for stage, kind in (("vertex", 0x8B31), ("fragment", 0x8B30)):
        path = stages[stage]
        shader = gl.glCreateShader(kind)
        source = S(path.read_bytes())
        gl.glShaderSource(shader, 1, c.byref(source), None)
        gl.glCompileShader(shader)
        gl.glGetShaderiv(shader, 0x8B81, c.byref(status))
        if not status.value:
            gl.glGetShaderInfoLog(shader, len(log), None, log)
            raise ValueError(f"{path}: {log.value.decode(errors='replace')}")
        gl.glAttachShader(program, shader)
        gl.glDeleteShader(shader)
    gl.glLinkProgram(program)
    gl.glGetProgramiv(program, 0x8B82, c.byref(status))
    if not status.value:
        gl.glGetProgramInfoLog(program, len(log), None, log)
        raise ValueError(f"{stages['fragment']}: {log.value.decode(errors='replace')}")
    if gl.glGetUniformLocation(program, b"uSheetMode") < 0:
        raise ValueError(f"{stages['fragment']}: missing active uSheetMode")
    return program


def uses_sources(program):
    return gl.glGetUniformLocation(program, b"uSourceCount") >= 0


def render(program, size, target, sources, progress):
    """Mirror OpenGLPass.DrawFullscreen and SheetOverlay.Bind in overlay mode."""
    def uniform(name):
        return gl.glGetUniformLocation(program, name.encode())

    width, height = size
    gl.glUseProgram(program)
    gl.glViewport(0, 0, width, height)
    gl.glUniform1i(uniform("uSheetMode"), 1)
    gl.glUniform2f(uniform("uResolution"), width, height)
    gl.glUniform2f(uniform("uOrigin"), target[0], height - target[1])
    gl.glUniform1i(uniform("uSourceCount"), len(sources))
    for i, (x, y) in enumerate(sources):
        gl.glUniform2f(uniform(f"uSources[{i}]"), x, height - y)
    gl.glUniform1f(uniform("uProgress"), progress)
    gl.glClear(0x4000)
    gl.glBegin(5)  # GL_TRIANGLE_STRIP
    for x, y in [(-1, -1), (1, -1), (-1, 1), (1, 1)]:
        gl.glTexCoord2f((x + 1) / 2, (1 - y) / 2)
        gl.glVertex3f(x, y, 0)
    gl.glEnd()
    pixels = c.create_string_buffer(width * height * 4)
    gl.glReadPixels(0, 0, width, height, 0x80E1, 0x1401, pixels)  # BGRA bytes
    error = gl.glGetError()
    if error:
        raise RuntimeError(f"OpenGL drawing failed (0x{error:x})")
    return pixels
