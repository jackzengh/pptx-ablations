"""General OpenAI Agents SDK runner — builds a deck with any OpenRouter model.

This single file replaces the old per-arm ablation scripts for every non-Claude
harness. It drives the OpenAI Agents SDK (`openai-agents`) pointed at OpenRouter,
so any OpenRouter model id works; everything that used to differ between scripts
is now a CLI flag:

    python run_agent.py --model google/gemini-3.1-pro-preview --skill pptx
    python run_agent.py --model openai/gpt-5.5 --skill html-to-pptx --visual-qa
    python run_agent.py --skill none --spec specs/ttwo_overview.md

The model runs inside a local Unix sandbox with a Shell, builds the deck there
(by writing and running a node/python script), and calls the ``finish_deck`` tool
to copy the finished .pptx to ``outputs/``. With ``--visual-qa`` it also gets a
``view_image`` tool so it can SEE rendered slides and fix layout problems.

Modeled on /Users/jackzheng/pptx-gen/run_agent.py, minus that project's in-loop
``check_pptx`` validator (grading here is external, via /pptx-grader).

Env: OPENROUTER_API_KEY (required). Loaded from .env.

Security note: the sandbox runs model-generated shell commands locally. It is
scoped to a per-run scratch dir under ``work/`` and is intended for this trusted,
local ablation only — not a pattern to expose to untrusted input.
"""

from __future__ import annotations

import argparse
import asyncio
import base64
import json
import mimetypes
import os
import shutil
import sys
from pathlib import Path

from openai import AsyncOpenAI

from agents import (
    OpenAIChatCompletionsModel,
    Runner,
    ToolOutputImage,
    function_tool,
    set_default_openai_api,
    set_default_openai_client,
    set_tracing_disabled,
)
from agents.run import RunConfig
from agents.sandbox import Manifest, SandboxAgent, SandboxRunConfig
from agents.sandbox.capabilities.shell import Shell
from agents.sandbox.sandboxes.unix_local import UnixLocalSandboxClient

import common

OPENROUTER_BASE_URL = "https://openrouter.ai/api/v1"
DEFAULT_MODEL = "google/gemini-3.1-pro-preview"
DECK_NAME = "out.pptx"  # the file the agent builds inside the sandbox

# Extra reference docs to inline alongside each skill's SKILL.md. The pptx skill
# ships a pptxgenjs API reference the model needs; html-to-pptx needs only its
# SKILL.md.
SKILL_EXTRAS: dict[str, list[str]] = {"pptx": ["pptxgenjs.md"], "html-to-pptx": []}

_SANDBOX_ROOT: Path | None = None
_OUTPUT_PATH: Path | None = None


@function_tool
def finish_deck(deck_path: str, log: str) -> str:
    # Persist the finished deck and a run-log to the host outputs/ dir.
    src = Path(deck_path)
    if not src.is_absolute() and _SANDBOX_ROOT is not None:
        src = _SANDBOX_ROOT / src
    if not src.exists():
        return json.dumps({"error": f"file not found: {src}"})
    assert _OUTPUT_PATH is not None
    _OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(src, _OUTPUT_PATH)
    _OUTPUT_PATH.with_suffix(".log").write_text(log, encoding="utf-8")
    return json.dumps(
        {"saved_deck": str(_OUTPUT_PATH), "saved_log": str(_OUTPUT_PATH.with_suffix(".log"))}
    )


@function_tool
def view_image(image_path: str) -> ToolOutputImage:
    # view the output pptx - only for when visual QA is enabled and model isn't glm-5.2

    target = Path(image_path)
    if not target.is_absolute() and _SANDBOX_ROOT is not None:
        target = _SANDBOX_ROOT / target
    
    if not target.is_file():
        # A function tool must return its declared type; signal the miss in-band.
        return ToolOutputImage(image_url=f"error: no such image {image_path}")
    mime = mimetypes.guess_type(str(target))[0] or "image/jpeg"
    data = base64.b64encode(target.read_bytes()).decode("ascii")
    return ToolOutputImage(image_url=f"data:{mime};base64,{data}", detail="high")


def build_agent(model_name: str, skill: str, visual_qa: bool, client: AsyncOpenAI) -> SandboxAgent[None]:
    """Construct the sandboxed deck-builder agent for one run."""
    # Inline the skill's SKILL.md (+ any extra reference docs) as context.
    skill_text = ""
    if skill != "none":
        skill_dir = common.SKILLS_DIR / skill
        files = ["SKILL.md", *SKILL_EXTRAS.get(skill, [])]
        skill_text = "\n".join(
            f"===== skills/{skill}/{f} =====\n{(skill_dir / f).read_text(encoding='utf-8')}"
            for f in files
            if (skill_dir / f).exists()
        )

    tools = [finish_deck]

    mechanics = (
        "You are running on a local machine inside a sandbox with a Shell. Create "
        "and edit files with the shell (e.g. write a build script with a "
        "`cat > build.py <<'PY' ... PY` heredoc and rewrite it wholesale to make "
        "changes), then run it to produce the deck. Shell paths are relative to "
        f"the workspace root. Build the deck as `{DECK_NAME}`."
    )
    
    if visual_qa:
        mechanics += (
            " You also have a `view_image` tool: render each slide to an image and "
            "view it to QA the layout before finishing."
        )
        tools.append(view_image)

    return SandboxAgent(
        name="Deck builder",
        model=OpenAIChatCompletionsModel(model=model_name, openai_client=client),
        instructions="\n\n".join(
            [common.SYSTEM_PROMPT, mechanics.strip()]
            + (["----- SKILL INSTRUCTIONS -----\n\n" + skill_text] if skill_text else [])
        )
        + (
            f"\n\nWhen the deck is built and QA'd, call the `finish_deck` tool with the "
            f"path to `{DECK_NAME}` and a short log of what you did to persist it."
        ),
        default_manifest=Manifest(root=str(_SANDBOX_ROOT), entries={}),
        capabilities=[Shell()],
        tools=tools,
    )


def fallback_save() -> None:

    assert _SANDBOX_ROOT is not None and _OUTPUT_PATH is not None
    built = _SANDBOX_ROOT / DECK_NAME
    if not built.exists():
        print(f"No deck found at {built} — the agent did not build {DECK_NAME}.")
        return
    _OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(built, _OUTPUT_PATH)
    print(f"Deck saved (fallback) → {_OUTPUT_PATH}")

def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Build a pptx deck with any OpenRouter model.")
    p.add_argument("--model", default=DEFAULT_MODEL, help="OpenRouter model id (default: %(default)s)")
    p.add_argument(
        "--skill",
        choices=["pptx", "html-to-pptx", "none"],
        default="pptx",
        help="Which skill to inline as context (default: %(default)s)",
    )
    p.add_argument("--spec", default=str(common.SPEC_PATH), help="Path to the content spec markdown")
    p.add_argument("--output", default=None, help="Output .pptx path (default: outputs/<model>_<skill>.pptx)")
    p.add_argument("--visual-qa", action="store_true", help="Give the model a view_image tool for visual QA")
    p.add_argument("--max-turns", type=int, default=None, help="Max agent turns (default: 40, or 60 with --visual-qa)")
    return p.parse_args(argv)


async def main() -> int:
    global _SANDBOX_ROOT, _OUTPUT_PATH
    args = parse_args()

    common.load_env()
    api_key = os.environ.get("OPENROUTER_API_KEY", "").strip()
    if not api_key:
        print(
            "ERROR: OPENROUTER_API_KEY is not set. This runner reaches models "
            "through OpenRouter; add OPENROUTER_API_KEY to .env.",
            file=sys.stderr,
        )
        return 1

    spec_path = Path(args.spec)
    if not spec_path.exists():
        print(f"ERROR: spec not found: {spec_path}", file=sys.stderr)
        return 1

    # file readable name
    model_slug = args.model.split("/")[-1].replace(":", "-")

    out_name = args.output or f"{model_slug}_{args.skill}.pptx"
    _OUTPUT_PATH = Path(out_name) if Path(out_name).is_absolute() else common.OUTPUTS_DIR / out_name
    _SANDBOX_ROOT = common.REPO_ROOT / "work" / f"agent_{model_slug}_{args.skill}"
    _SANDBOX_ROOT.mkdir(parents=True, exist_ok=True)

    max_turns = args.max_turns or (60 if args.visual_qa else 40)

    client = AsyncOpenAI(base_url=OPENROUTER_BASE_URL, api_key=api_key)
    set_default_openai_client(client=client, use_for_tracing=False)
    set_default_openai_api("chat_completions")
    set_tracing_disabled(True)

    print(
        f"[run_agent] model={args.model} skill={args.skill} visual_qa={args.visual_qa} "
        f"→ {_OUTPUT_PATH}  (sandbox: {_SANDBOX_ROOT})"
    )

    agent = build_agent(args.model, args.skill, args.visual_qa, client)
    await Runner.run(
        agent,
        common.build_prompt(spec_path=spec_path, output_filename=DECK_NAME),
        run_config=RunConfig(
            sandbox=SandboxRunConfig(client=UnixLocalSandboxClient()),
            workflow_name="deck build",
        ),
        max_turns=max_turns,
    )

    fallback_save()
    if _OUTPUT_PATH.exists():
        print(f"[run_agent] Done → {_OUTPUT_PATH}")
        return 0
    print(f"[run_agent] Note: {_OUTPUT_PATH} was not produced — inspect the output above.")
    return 0


if __name__ == "__main__":
    raise SystemExit(asyncio.run(main()))
