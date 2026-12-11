from __future__ import annotations

import importlib.util
import json
import platform
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any

from .caseio import write_json
from .fonts import discover_fonts


def find_command(name: str) -> str | None:
    found = shutil.which(name)
    if found:
        return found
    candidates: list[Path] = []
    if name in {"pdffonts", "pdftotext"}:
        for sibling_name in ("pdftoppm", "pdftotext"):
            sibling = shutil.which(sibling_name)
            if sibling:
                executable = name + (".exe" if platform.system() == "Windows" else "")
                candidates.append(Path(sibling).parent / executable)
    if name == "powerpnt":
        candidates.extend([
            Path("C:/Program Files/Microsoft Office/root/Office16/POWERPNT.EXE"),
            Path("C:/Program Files (x86)/Microsoft Office/root/Office16/POWERPNT.EXE"),
        ])
    if name in {"libreoffice", "soffice"}:
        executable = "soffice.exe" if platform.system() == "Windows" else "soffice"
        candidates.extend([
            Path("C:/Program Files/LibreOffice/program") / executable,
            Path("C:/Program Files (x86)/LibreOffice/program") / executable,
            Path("/usr/bin") / executable,
            Path("/opt/libreoffice/program") / executable,
        ])
    for candidate in candidates:
        if candidate.is_file():
            return str(candidate)
    return None


def command_version(command: str | None) -> str | None:
    if not command:
        return None
    try:
        completed = subprocess.run([command, "--version"], capture_output=True, text=True, timeout=15)
        return (completed.stdout or completed.stderr).strip().splitlines()[0][:300]
    except Exception:
        return None


def collect_probe() -> dict[str, Any]:
    module_names = ["pptx", "PIL", "fontTools", "fitz", "lxml", "yaml", "cairosvg", "matplotlib"]
    command_names = ["libreoffice", "soffice", "powerpnt", "pdftoppm", "pdffonts", "pdftotext", "fc-list"]
    commands = {name: find_command(name) for name in command_names}
    fonts = discover_fonts()
    return {
        "python": sys.version,
        "platform": platform.platform(),
        "modules": {name: bool(importlib.util.find_spec(name)) for name in module_names},
        "commands": commands,
        "command_versions": {name: (None if name == "powerpnt" else command_version(path)) for name, path in commands.items()},
        "fonts": fonts[:250],
        "font_count": len(fonts),
        "chinese_fonts": [font for font in fonts if any(token in font["family"].lower() for token in ("cjk", "han", "hei", "song", "yahei", "simsun", "noto sans sc", "noto serif sc"))][:80],
        "probe_scope": "Runtime capabilities only; no environment variables or credentials collected",
    }


def save_probe(out: Path) -> dict[str, Any]:
    probe = collect_probe()
    write_json(out / "probe.json", probe)
    return probe
