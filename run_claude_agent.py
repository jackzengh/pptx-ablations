from __future__ import annotations

import argparse
import asyncio
import os
import sys
from pathlib import Path

import common

DEFAULT_MODEL = "claude-opus-4-8"

# Where the Claude Agent SDK discovers filesystem skills (<cwd>/.claude/skills/).
# Assumed to already contain the skill folders (e.g. pptx, html-to-pptx).
CLAUDE_SKILLS_DIR = common.REPO_ROOT / ".claude" / "skills"


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Build a pptx deck with the Claude Agent SDK.")
    p.add_argument("--model", default=DEFAULT_MODEL, help="Claude model id (default: %(default)s)")
    p.add_argument(
        "--skill",
        choices=["pptx", "html-to-pptx", "none"],
        default="pptx",
        help="Which skill to enable (default: %(default)s)",
    )
    p.add_argument("--spec", default=str(common.SPEC_PATH), help="Path to the content spec markdown")
    p.add_argument("--output", default=None, help="Output .pptx path (default: outputs/<model>_<skill>.pptx)")
    return p.parse_args(argv)


async def run() -> int:
    args = parse_args()

    common.load_env()
    if not os.environ.get("ANTHROPIC_API_KEY", "").strip():
        print(
            "ERROR: ANTHROPIC_API_KEY is not set. The Claude Agent SDK calls the "
            "Anthropic API directly; add ANTHROPIC_API_KEY to .env.",
            file=sys.stderr,
        )
        return 1

    spec_path = Path(args.spec)
    if not spec_path.exists():
        print(f"ERROR: spec not found: {spec_path}", file=sys.stderr)
        return 1

    skill = None if args.skill == "none" else args.skill

    out_name = args.output or f"{args.model}_{args.skill}.pptx"
    out_path = Path(out_name) if Path(out_name).is_absolute() else common.OUTPUTS_DIR / out_name
    common.OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)

    from claude_agent_sdk import (
        AssistantMessage,
        ClaudeAgentOptions,
        ClaudeSDKClient,
        TextBlock,
    )

    options = ClaudeAgentOptions(
        model=args.model,
        system_prompt=common.SYSTEM_PROMPT
        + "\n\n"
        + (
            "You are running on a local machine with file and Bash tools"
            + (
                f", and the {skill} skill is available — use it."
                if skill
                else " (no skill is provided)."
            )
            + " Build the deck at the path requested in the prompt."
        ),
        setting_sources=["project"],  # discover skills under CLAUDE_SKILLS_DIR
        skills=[skill] if skill else None,
        permission_mode="bypassPermissions",  # non-interactive run
        cwd=str(common.REPO_ROOT),
    )

    print(f"[run_claude_agent] model={args.model} skill={args.skill} → {out_path}")
    async with ClaudeSDKClient(options=options) as client:
        await client.query(common.build_prompt(spec_path=spec_path, output_filename=str(out_path)))
        async for message in client.receive_response():
            if isinstance(message, AssistantMessage):
                for block in message.content:
                    if isinstance(block, TextBlock):
                        print(block.text, end="", flush=True)
    print()

    if out_path.exists():
        print(f"[run_claude_agent] Done → {out_path}")
        return 0
    print(f"[run_claude_agent] Note: {out_path} was not created — inspect the output above.")
    return 0


if __name__ == "__main__":
    raise SystemExit(asyncio.run(run()))
