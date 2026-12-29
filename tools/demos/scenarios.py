"""Translate the gallery's cell addresses and scenes into worksheet layers."""

import re

from sheet import GRID, HEIGHT, TARGET, WIDTH, animation, center, worksheet


def gallery_paths(mappings, examples):
    # The featured pair follows the order in examples.json, then the mapping order.
    featured = [n for n, item in examples.items() if n in mappings and item.get("featured")]
    images = {}
    for name in featured + [n for n in mappings if n not in featured]:
        image = examples.get(name, {}).get("image")
        if image is None:
            path = f"docs/demos/{name.lower()}.webp"
        else:
            # Custom names belong to illustrations linked outside the generated block.
            if not isinstance(image, str) or not re.fullmatch(r"[a-z0-9][a-z0-9_-]*\.webp", image):
                raise ValueError(f"Invalid illustration filename for {name}")
            path = f"docs/{image}"
        if path in images.values():
            raise ValueError(f"Duplicate illustration path: {path}")
        images[name] = path
    return images


def coordinates(address):
    if not isinstance(address, str) or not re.fullmatch("[A-E][1-7]", address):
        raise ValueError(f"Expected a demo cell in A1:E7, got {address!r}")
    return ord(address[0]) - ord("A"), int(address[1]) - 1


def sources(addresses):
    if not isinstance(addresses, list):
        raise ValueError("Expected a list of source cells or ranges")
    points = {}
    for address in addresses:
        if not isinstance(address, str):
            raise ValueError(f"Expected a cell or range, got {address!r}")
        first, colon, last = address.partition(":")
        x0, y0 = coordinates(first)
        x1, y1 = coordinates(last if colon else first)
        if x0 > x1 or y0 > y1:
            raise ValueError(f"Reversed source range: {address}")
        for row in range(y0, y1 + 1):
            for col in range(x0, x1 + 1):
                point = center(col, row)
                if point != TARGET:
                    points[point] = None
    if len(points) > 32:
        raise ValueError("At most 32 distinct sources per demo layer")
    return list(points)


def crop(bounds):
    # libwebp reads directly from a pixel buffer. Validate before pointer arithmetic.
    if not isinstance(bounds, (tuple, list)) or len(bounds) != 4 or not all(type(n) is int for n in bounds):
        raise ValueError("Expected four integer bounds")
    x, y, w, h = bounds
    if (x < 0 or y < 0 or x % 2 or y % 2 or x + w > WIDTH or y + h > HEIGHT
            or not (x <= TARGET[0] < x + w and y <= TARGET[1] < y + h)):
        raise ValueError(f"Invalid demo bounds: {bounds}")
    return bounds


def demo(name, programs, examples, settings):
    example = examples.get(name, {"args": "…", "result": "…"})
    bounds = crop(example.get("bounds", GRID))
    formula = example.get("formula") or f"={name}({example['args']})"
    shared = example.get("cells", {})
    if "input" in example:
        shared = {"A1": example["input"]}
    elif "scenes" not in example and "cells" not in example:
        shared = examples.get("$defaults", {}).get("cells", {})
    scenes = []
    for scene in example.get("scenes", [example]):
        values = {**shared, **scene.get("cells", {})}
        cells = {center(*coordinates(key)): value for key, value in values.items()}
        cells[TARGET] = scene["result"]
        highlight = scene.get("highlight", example.get("highlight"))
        selected = center(*coordinates(highlight)) if highlight is not None else None
        layers = []
        for layer in scene.get("effects", [{"function": name, "sources": list(values)}]):
            function = layer["function"]
            if function not in programs and layer.get("optional"):
                continue
            if function not in programs:
                raise ValueError(f"Unmapped demo layer: {function}")
            layers.append((programs[function], sources(layer["sources"])))
        if not layers:
            raise ValueError(f"Expected a visible layer for {name}")
        scenes.append((worksheet(formula, cells, selected), layers[:settings.maxEffects]))
    if not scenes:
        raise ValueError(f"Expected at least one scene for {name}")
    return animation(scenes, bounds, settings, example.get("timing", {}), example.get("spellName"))
