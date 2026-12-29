"""Draw the example workbook with Cairo and encode cropped frames with libwebp."""

import ctypes as c
import math
import struct
from contextlib import contextmanager

from renderer import I, P, S, bind, render, uses_sources

WIDTH, HEIGHT = 558, 304
GRID = (38, 66, 520, 238)
CELL_WIDTH, CELL_HEIGHT = 104, 34

D = c.c_double
cairo = c.CDLL("libcairo.so.2")
surface = bind(cairo, "cairo_image_surface_create_for_data", P, P, I, I, I, I)
create = bind(cairo, "cairo_create", P, P)
rectangle = bind(cairo, "cairo_rectangle", None, P, D, D, D, D)
set_rgb = bind(cairo, "cairo_set_source_rgb", None, P, D, D, D)
fill = bind(cairo, "cairo_fill", None, P)
move_to = bind(cairo, "cairo_move_to", None, P, D, D)
font = bind(cairo, "cairo_select_font_face", None, P, S, I, I)
font_size = bind(cairo, "cairo_set_font_size", None, P, D)
show_text = bind(cairo, "cairo_show_text", None, P, S)
text_extents = bind(cairo, "cairo_text_extents", None, P, S, P)
text_path = bind(cairo, "cairo_text_path", None, P, S)
line_width = bind(cairo, "cairo_set_line_width", None, P, D)
line_join = bind(cairo, "cairo_set_line_join", None, P, I)
stroke_preserve = bind(cairo, "cairo_stroke_preserve", None, P)
push_group = bind(cairo, "cairo_push_group", None, P)
pop_source = bind(cairo, "cairo_pop_group_to_source", None, P)
paint_alpha = bind(cairo, "cairo_paint_with_alpha", None, P, D)
flush = bind(cairo, "cairo_surface_flush", None, P)
free_surface = bind(cairo, "cairo_surface_destroy", None, P)
destroy = bind(cairo, "cairo_destroy", None, P)
set_source = bind(cairo, "cairo_set_source_surface", None, P, P, D, D)
scale = bind(cairo, "cairo_scale", None, P, D, D)
paint = bind(cairo, "cairo_paint", None, P)

webp = c.CDLL("libwebp.so.7")
encode = bind(webp, "WebPEncodeBGRA", c.c_size_t, P, I, I, I, c.c_float, P)
free = bind(webp, "WebPFree", None, P)


def center(col, row):
    return (GRID[0] + CELL_WIDTH * col + CELL_WIDTH // 2,
            GRID[1] + CELL_HEIGHT * row + CELL_HEIGHT // 2)


TARGET = center(3, 4)  # D5


@contextmanager
def canvas(pixels):
    image = surface(pixels, 0, WIDTH, HEIGHT, WIDTH * 4)  # ARGB32 on little-endian Linux
    cr = create(image)
    try:
        yield cr
    finally:
        flush(image)
        destroy(cr)
        free_surface(image)


def worksheet(formula, cells, condition=None):
    def color(value):
        set_rgb(cr, *(n / 255 for n in bytes.fromhex(value)))

    def rect(x, y, width, height, tint):
        color(tint)
        rectangle(cr, x, y, width, height)
        fill(cr)

    def label(x, y, text, tint, size, bold=False):
        color(tint)
        font(cr, b"Ubuntu Sans", 0, int(bold))
        font_size(cr, size)
        move_to(cr, x, y)
        show_text(cr, text.encode())

    pixels = c.create_string_buffer(WIDTH * HEIGHT * 4)
    with canvas(pixels) as cr:
        white, rule, green, gray = "ffffff", "d6dbe0", "157648", "f3f5f6"
        x0, y0 = GRID[:2]
        cw, rh = CELL_WIDTH, CELL_HEIGHT
        x, y = x0 + cw * 3, y0 + rh * 4
        rect(0, 0, WIDTH, HEIGHT, white)
        rect(0, 0, WIDTH, 40, gray)
        rect(6, 5, 69, 29, white)
        rect(112, 5, WIDTH - 119, 29, white)
        label(19, 25, "D5", green, 15, True)
        for i in range(4):
            rect(54 + i, 18 + i, 7 - 2 * i, 1, "657071")
        label(88, 25, "ƒx", "667276", 16, True)
        label(124, 25, formula, "19292a", 16)
        rect(0, 40, WIDTH, 26, gray)
        rect(0, 40, x0, HEIGHT - 40, gray)
        rect(x, 40, cw, 26, "d8efe3")
        rect(0, y, x0, rh, "d8efe3")
        for j, col in enumerate("ABCDE"):
            rect(x0 + cw * j, 40, 1, HEIGHT - 40, rule)
            label(x0 + cw * j + 47, 58, col, green if j == 3 else "687174", 14, j == 3)
        for i in range(7):
            rect(0, y0 + rh * i, WIDTH, 1, rule)
            label(15, y0 + rh * i + 22, str(i + 1), green if i == 4 else "687174", 14, i == 4)
        for point, value in cells.items():
            cx, cy = point
            text = str(value).rjust(2)
            label(cx + 24 - 9 * (len(text) - 2), cy + 6, text,
                  "985708" if point == condition else "18242d", 16, point in (TARGET, condition))
        for dy in (-1, rh - 1):
            rect(x - 1, y + dy, cw + 2, 2, green)
        for dx in (-1, cw - 1):
            rect(x + dx, y - 1, 2, rh + 2, green)
        rect(x + cw - 3, y + rh - 3, 6, 6, green)
    return pixels


def spell_name(cr, text, progress, settings):
    """Approximate the desktop atlas with a local font on the same playback clock."""
    opacity = min(1.0, progress / settings.spellFadeInEnd,
                  (1.0 - progress) / (1.0 - settings.spellFadeOutStart))
    extents = (D * 6)()
    font(cr, b"Ubuntu Sans", 0, 1)
    font_size(cr, 20)
    text_extents(cr, text.encode(), extents)
    x = TARGET[0] - extents[0] - extents[2] / 2
    baseline = TARGET[1] - CELL_HEIGHT / 2 - 11 - 14 * progress * (2 - progress)
    push_group(cr)
    move_to(cr, x, baseline)
    text_path(cr, text.encode())
    line_width(cr, 3)
    line_join(cr, 1)
    set_rgb(cr, 0.043, 0.133, 0.22)
    stroke_preserve(cr)
    set_rgb(cr, 1, 0.87, 0.56)
    fill(cr)
    pop_source(cr)
    paint_alpha(cr, opacity * opacity * (3 - 2 * opacity))


def layer_bounds(program, points, bounds, margin):
    if not uses_sources(program):
        return bounds
    x, y, w, h = bounds
    xs, ys = zip(TARGET, *points)
    left, top = max(x, min(xs) - margin), max(y, min(ys) - margin)
    right, bottom = min(x + w, max(xs) + margin), min(y + h, max(ys) + margin)
    return left, top, right - left, bottom - top


def composite(background, layers, progress, settings, name=None):
    result = c.create_string_buffer(background.raw, len(background))
    for program, points, (left, top, width, height) in layers:
        target = TARGET[0] - left, TARGET[1] - top
        sources = [(px - left, py - top) for px, py in points]
        pixels = render(program, (width, height), target, sources, progress)
        # OpenGL reads bottom-up. Cairo uses the same premultiplied BGRA layout.
        overlay = surface(pixels, 0, width, height, width * 4)
        with canvas(result) as cr:
            scale(cr, 1, -1)
            set_source(cr, overlay, left, -top - height)
            paint(cr)
        free_surface(overlay)
    if name:
        with canvas(result) as cr:
            spell_name(cr, name, progress, settings)
    return result


def chunk(tag, data):
    return tag + struct.pack("<I", len(data)) + data + bytes(len(data) % 2)


def fields(*values):
    return b"".join(v.to_bytes(3, "little") for v in values)


def animation(scenes, bounds, settings, timing, name=None):
    """Encode a full sheet once per scene, then only its animated rectangle."""
    data = bytearray(chunk(b"VP8X", b"\x02\0\0\0" + fields(WIDTH - 1, HEIGHT - 1)))
    data += chunk(b"ANIM", b"\xff\xff\xff\xff\0\0")  # Infinite loop

    def frame(pixels, crop, delay):
        x, y, w, h = crop
        output = P()
        size = encode(c.byref(pixels, (y * WIDTH + x) * 4), w, h, WIDTH * 4, 92, c.byref(output))
        if not size:
            raise RuntimeError("WebP encoding failed")
        # Strip the still image's RIFF header and replace the entire frame rectangle.
        encoded = c.string_at(output, size)[12:]
        free(output)
        header = fields(x // 2, y // 2, w - 1, h - 1, delay) + b"\x02"
        data.extend(chunk(b"ANMF", header + encoded))

    start, end = timing.get("startMs", 420), timing.get("endMs", 1250)
    speed = timing.get("speed", 1)
    if (not all(type(v) is int and 0 <= v < 2**24 for v in (start, end))
            or type(speed) not in (int, float) or not 0.1 <= speed <= 10):
        raise ValueError("Invalid demo timing")
    last = settings.frameCount - 1
    # Sample every other frame, keeping the final transparent frame even for odd counts.
    stride = 1 if last == 2 else 2
    step = math.ceil(1000 * stride / (settings.fps * speed))
    for background, layers in scenes:
        frame(background, (0, 0, WIDTH, HEIGHT), start)
        prepared = [(program, points, layer_bounds(program, points, bounds, settings.sourceMargin))
                    for program, points in layers]
        for index in [*range(0, last, stride), last]:
            image = composite(background, prepared, index / last, settings, name)
            frame(image, bounds, end if index == last else step)
    return chunk(b"RIFF", b"WEBP" + data)
