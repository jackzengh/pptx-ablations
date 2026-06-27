from __future__ import annotations

import os
from dotenv import load_dotenv
from pathlib import Path


# Paths (resolved relative to this file, so the runners work from any cwd)
REPO_ROOT = Path(__file__).resolve().parent
load_dotenv(REPO_ROOT / ".env")

# The spec each run builds from.
SPEC_PATH = Path(os.environ.get("ABLATION_SPEC", REPO_ROOT / "specs" / "ttwo_overview.md"))
OUTPUTS_DIR = REPO_ROOT / "outputs"
LOGS_DIR = REPO_ROOT / "logs"
SKILLS_DIR = REPO_ROOT / "skills"

# The canonical persona/task/quality bar — sent byte-identically to every model
# and harness (to keep the ablation honest). Each runner appends its own one-line
# "how this harness runs code" note and, if testing a skill, the skill text.
SYSTEM_PROMPT = (
    "You are an expert presentation builder. Your job is to turn a content "
    "specification into a polished, well-designed PowerPoint (.pptx) deck that "
    "covers every slide and data point in the spec. Apply strong visual design: "
    "a content-informed palette, clear typographic hierarchy, and clean layout "
    "with consistent spacing. Keep slide titles as full takeaway sentences and "
    "cite the sources noted in the spec. Do real QA before finishing: render the "
    "deck, inspect every slide for overlap, overflow, and missing content, and "
    "fix what you find."
)


def build_prompt(
    spec_path: str | Path | None = None, output_filename: str | None = None
) -> str:

    spec = Path(spec_path or SPEC_PATH).read_text(encoding="utf-8")
    instruction = (
        "You are creating a PowerPoint (.pptx) presentation from the content "
        "specification below. Build a complete, well-designed deck that covers "
        "every slide, section, chart, table, stat, and data point described in "
        "the spec — in the order given. Use the layouts, charts, stat cards, and "
        "tables it describes. Keep titles as full takeaway sentences and cite the "
        "sources noted in the spec.\n"
    )
    if output_filename:
        instruction += f"\nSave the finished deck to: {output_filename}\n"
    return f"{instruction}\n----- CONTENT SPECIFICATION -----\n\n{spec}"
