"""Refresh the function gallery from the published Excel effect mappings."""

import argparse
import html
import re
from pathlib import Path
from urllib.parse import quote

import renderer
from library import load_library, read_json
from scenarios import demo, gallery_paths
from sheet import HEIGHT, WIDTH

ROOT = Path(__file__).resolve().parents[2]
START, END = "<!-- demos:start -->", "<!-- demos:end -->"


def gallery(mappings, stages, descriptions, images):
    cards = []
    for name in images:
        shader_id = mappings[name]
        source = stages[shader_id]["fragment"].relative_to(ROOT).as_posix()
        title = f"**{name}** · [`{shader_id}`]({quote(source)})"
        alt = descriptions[shader_id] or "Effect preview / エフェクトのプレビュー"
        alt = re.sub(r"([\\|\[\]])", r"\\\1", html.escape(alt, quote=False))
        cards.append((title, f"![{name} — {alt}]({images[name]})"))
    tables = []
    for i in range(0, len(cards), 2):
        headings, previews = zip(*cards[i:i + 2])
        tables.append("\n".join("| " + " | ".join(row) + " |"
                                for row in (headings, ["---"] * len(headings), previews)))
    if len(tables) == 1:
        return tables[0]
    # Blank lines keep the Markdown tables separate from the HTML tags.
    count = len(cards) - 2
    summary = f"<summary>More demos ({count}) / ほかの関数デモを見る（{count}件）</summary>"
    return "\n\n".join([tables[0], "<details>\n" + summary, *tables[1:], "</details>"])


def generate(check):
    readme = ROOT / "README.md"
    text = readme.read_bytes().decode("utf-8")
    if text.count(START) != 1 or text.count(END) != 1 or text.index(START) > text.index(END):
        raise ValueError("Expected exactly one ordered pair of demo markers in README.md")
    before, rest = text.split(START)
    old, after = rest.split(END)
    mappings, stages, descriptions, settings = load_library(ROOT / "ShaderLibrary")
    examples = read_json(Path(__file__).with_name("examples.json"))
    images = gallery_paths(mappings, examples)
    newline = "\r\n" if "\r\n" in text else "\n"
    block = gallery(mappings, stages, descriptions, images).replace("\n", newline)
    updated = before + START + newline * 2 + block + newline * 2 + END + after

    # Finish every render before touching the working tree.
    outputs = {readme: updated.encode()}
    with renderer.context(WIDTH, HEIGHT):
        compiled = {key: renderer.compile_program(files) for key, files in stages.items()}
        programs = {name: compiled[key] for name, key in mappings.items()}
        for name, path in images.items():
            outputs[ROOT / path] = demo(name, programs, examples, settings)

    # Only remove files previously linked by our generated block.
    previous = set(re.findall(r"\((docs/demos/[a-z0-9_.]+\.webp)\)", old))
    stale = [ROOT / p for p in previous - set(images.values()) if (ROOT / p).is_file()]
    changes = [p for p, data in outputs.items() if not p.exists() or p.read_bytes() != data]
    for path in changes + stale:
        print(f"{'Remove' if path in stale else 'Update'} {path.relative_to(ROOT)}")
    print(f"{len(mappings)} functions, {len(stages)} shaders, {len(changes) + len(stale)} changes")
    if check:
        return int(bool(changes or stale))
    for path in changes:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(outputs[path])
    for path in stale:
        path.unlink()
    return 0


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--check", action="store_true", help="Fail on differences without writing files")
    raise SystemExit(generate(parser.parse_args().check))
