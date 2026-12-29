"""Read the same worksheet programs and playback settings as Power Query."""

import json
import re
from dataclasses import dataclass


def read_json(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


@dataclass(frozen=True)
class Playback:
    maxEffects: int
    frameCount: int
    fps: int
    spellFadeInEnd: float
    spellFadeOutStart: float
    sourceMargin: int

    def __post_init__(self):
        for key, low, high in (("maxEffects", 1, 32), ("frameCount", 3, 600),
                               ("fps", 1, 240), ("sourceMargin", 4, 2048)):
            value = getattr(self, key)
            if type(value) not in (int, float) or not low <= value <= high or int(value) != value:
                raise ValueError(f"Invalid {key}: expected an integer in {low}..{high}")
            object.__setattr__(self, key, int(value))
        if (type(self.spellFadeInEnd) not in (int, float) or type(self.spellFadeOutStart) not in (int, float)
                or not 0 < self.spellFadeInEnd <= self.spellFadeOutStart < 1):
            raise ValueError("Expected 0 < spellFadeInEnd <= spellFadeOutStart < 1")


def read_playback(library, manifest):
    if manifest.get("renderSettings") != "render-settings.json":
        raise ValueError("Expected renderSettings to specify render-settings.json")
    return Playback(**read_json(library / manifest["renderSettings"]))


def resolve_stages(shader, profiles):
    profile = None
    if "resourceProfile" in shader:
        key = shader["resourceProfile"]
        if "resources" in shader or not isinstance(key, str) or key not in profiles:
            raise ValueError(f"Invalid resource profile for {shader['id']}: {key}")
        profile = profiles[key]
        if not isinstance(profile.get("resources"), list) or not profile["resources"] or not profile.get("vertex"):
            raise ValueError(f"Incomplete resource profile: {key}")
    if "fragment" in shader:
        if profile is None or "stages" in shader:
            raise ValueError("Expected a profile and a single fragment")
        return [{"type": "vertex", "source": profile["vertex"]},
                {"type": "fragment", "source": shader["fragment"]}]
    return shader["stages"]


def load_library(library):
    manifest = read_json(library / "manifest.json")
    settings = read_playback(library, manifest)
    profiles = (read_json(library / "resource-profiles.json")
                if any("resourceProfile" in sh for sh in manifest["shaders"]) else {})
    rows = read_json(library / "effect-mappings.json")
    if not isinstance(rows, list) or not rows:
        raise ValueError("Expected a non-empty array of effect mappings")
    mappings, programs, descriptions = {}, {}, {}
    for row in rows:
        name = row["FunctionName"].strip().upper()
        shader_id = row["ShaderID"].strip()
        if not re.fullmatch(r"[A-Z_][A-Z0-9_.]*", name) or name in mappings:
            raise ValueError(f"Invalid or duplicate function: {name}")
        mappings[name] = shader_id
        if shader_id in programs:
            continue
        matches = [s for s in manifest["shaders"] if s["id"] == shader_id]
        if (not re.fullmatch(r"[a-z][a-z0-9.-]*", shader_id) or len(matches) != 1
                or matches[0]["type"] != "program"):
            raise ValueError(f"Expected one raster program for {name} -> {shader_id}")
        description = matches[0].get("description", "")
        if not isinstance(description, str):
            raise ValueError(f"Expected a text description for {shader_id}")
        descriptions[shader_id] = " ".join(description.split())
        stages = resolve_stages(matches[0], profiles)
        if sorted(stage["type"] for stage in stages) != ["fragment", "vertex"]:
            raise ValueError(f"Expected vertex and fragment stages for {shader_id}")
        files = {}
        for stage in stages:
            path = (library / stage["source"]).resolve()
            if not path.is_relative_to(library) or not path.is_file():
                raise ValueError(f"Invalid shader path for {shader_id}: {path}")
            files[stage["type"]] = path
        programs[shader_id] = files
    return mappings, programs, descriptions, settings
