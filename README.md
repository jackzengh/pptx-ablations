# pptx-ablations

Build the **same** PowerPoint deck (from a markdown content spec) across many
**model × harness × skill** combinations, so the results can be graded and
compared. Decks are graded externally with the `/pptx-grader` tool (see
`outputs/run_2/GRADING_SUMMARY.md`).

There are just **two runners**, plus a shared helper module:

| File | Harness | Models | Notes |
|------|---------|--------|-------|
| `run_agent.py` | OpenAI Agents SDK → OpenRouter | **any** OpenRouter model (default `gemini-3-pro`) | Sandboxed Shell; builds the deck and calls `finish_deck`. Optional `--visual-qa`. |
| `run_claude_agent.py` | Claude Agent SDK | Claude only (default `claude-opus-4-8`) | Discovers the skill under `.claude/skills/`. |
| `common.py` | — | — | Shared system prompt, build prompt, spec/skill loading. |

The system prompt, build prompt, and quality bar are **identical** across every
run (in `common.py`) — only the model, harness, and skill vary, so the ablation
stays honest.

## Setup

```bash
cd pptx_ablations
uv venv && uv pip install -r requirements.txt   # or: uv sync
npm install                                       # pptxgenjs etc. for the pptx skill
npm i -g @anthropic-ai/claude-code                # only for run_claude_agent.py
playwright install chromium                       # only for the html-to-pptx skill
```

Put your keys in `.env`:

```
OPENROUTER_API_KEY=sk-or-v1-...   # for run_agent.py
ANTHROPIC_API_KEY=sk-ant-...      # for run_claude_agent.py
```

## Usage

General runner (any OpenRouter model):

```bash
# Default: gemini-3-pro + the pptx skill
python run_agent.py

# Pick a model, skill, and spec; turn on visual QA
python run_agent.py --model openai/gpt-5.5 --skill html-to-pptx --visual-qa
python run_agent.py --skill none --spec specs/ttwo_overview.md
```

Claude runner (Claude models):

```bash
python run_claude_agent.py --skill pptx
python run_claude_agent.py --model claude-opus-4-8 --skill html-to-pptx
```

### Flags

| Flag | `run_agent.py` | `run_claude_agent.py` | Default |
|------|:--:|:--:|---------|
| `--model` | ✅ (OpenRouter id) | ✅ (Claude id) | `google/gemini-3.1-pro-preview` / `claude-opus-4-8` |
| `--skill` | ✅ | ✅ | `pptx` (`pptx` \| `html-to-pptx` \| `none`) |
| `--spec` | ✅ | ✅ | `specs/ttwo_overview.md` |
| `--output` | ✅ | ✅ | `outputs/<model>_<skill>.pptx` |
| `--visual-qa` | ✅ | — | off |
| `--max-turns` | ✅ | — | 40 (60 with `--visual-qa`) |

Outputs land in `outputs/`. Grade them with `/pptx-grader`.

## Layout

```
run_agent.py          # OpenAI Agents SDK runner (any OpenRouter model)
run_claude_agent.py   # Claude Agent SDK runner (Claude models)
common.py             # shared prompts + spec/skill loading
specs/                # content specs (default: ttwo_overview.md)
skills/               # pptx and html-to-pptx skills
outputs/              # generated decks + grading summaries
work/                 # per-run sandbox scratch (run_agent.py)
```
