# Collect.rip Portfolio Comparator

Compare a Collect.rip profile with a GetCollectr showcase profile, export cards that appear redeemable on Collect.rip but are not owned on GetCollectr, then optionally select those Collect.rip cards for manual review before redemption.

## What This Skill Does

1. Checks that `browser-harness` is installed and available on `PATH`.
2. Prompts for the agent framework in use if browser-harness is missing: Codex, Claude Code, Hermes, OpenClaw, or another compatible agent.
3. Prompts for two profile links:
   - Collect.rip profile URL.
   - GetCollectr showcase/profile URL.
4. Uses browser-harness to open both pages, scroll lazy-loaded content, and extract card-like records.
5. Normalizes card names and compares unique Collect.rip redeemable cards against unique GetCollectr owned cards.
6. Writes an `.xlsx` workbook listing cards missing from GetCollectr.
7. After the user reviews the workbook and explicitly types `SELECT`, uses browser-harness to select matching Collect.rip cards without clicking final redeem, checkout, confirm, submit, purchase, pay, or claim controls.

## Requirements

- Python 3.10 or newer.
- Chrome or a compatible browser profile that browser-harness can attach to.
- `browser-harness` from <https://github.com/browser-use/browser-harness>.
- No Python package dependencies are required; the script writes `.xlsx` files using the standard library.
- If Chrome prompts for remote-debugging access, click `Allow`, then rerun the script.

## Browser-Harness Setup

Run:

```bash
python3 generic_portfolio_comparator.py --print-install-prompt --framework codex
```

Replace `codex` with `claude`, `hermes`, `openclaw`, or `other` to print framework-specific registration notes.

Recommended install:

```bash
git clone https://github.com/browser-use/browser-harness ~/Developer/browser-harness
cd ~/Developer/browser-harness
uv tool install -e .
command -v browser-harness
```

Framework registration summary:

- Codex: symlink the browser-harness checkout `SKILL.md` into `${CODEX_HOME:-$HOME/.codex}/skills/browser-harness/SKILL.md`.
- Claude Code: add an import to `~/.claude/CLAUDE.md` pointing at the checkout `SKILL.md`.
- Hermes/OpenClaw: register the checkout `SKILL.md` as a global skill named `browser-harness`, or add the setup prompt to the framework's global agent instructions if that framework uses instruction imports.

## Usage

Interactive:

```bash
python3 generic_portfolio_comparator.py
```

Non-interactive:

```bash
python3 generic_portfolio_comparator.py \
  --collect-rip-url "https://collect.rip/user/YOUR_HANDLE" \
  --getcollectr-url "https://app.getcollectr.com/showcase/profile/@YOUR_HANDLE" \
  --output ./missing_collectrip_cards.xlsx \
  --no-mark
```

To run the guarded selection step after workbook generation:

```bash
python3 generic_portfolio_comparator.py \
  --collect-rip-url "https://collect.rip/user/YOUR_HANDLE" \
  --getcollectr-url "https://app.getcollectr.com/showcase/profile/@YOUR_HANDLE" \
  --output ./missing_collectrip_cards.xlsx \
  --mark
```

Without `--mark`, the script asks the user to type `SELECT` after reviewing the workbook.

## Output Workbook

The workbook includes:

- `Summary`: counts, URLs, status mode, and safety notes.
- `Missing on GetCollectr`: unique Collect.rip cards not found on GetCollectr.
- `Collect Redeemable`: normalized Collect.rip redeemable candidates.
- `GetCollectr Owned`: normalized GetCollectr owned candidates.
- `Review Notes`: assumptions and manual review reminders.

## Safety Guarantees

- The script does not redeem cards.
- The selection step avoids controls whose label or ARIA text includes final-action words such as `redeem`, `checkout`, `confirm`, `submit`, `purchase`, `pay`, or `claim`.
- If Collect.rip does not expose clear redemption state in the page text, the workbook marks status mode as `assumed_all_collect_candidates_redeemable`; the user should review the workbook before selecting anything.
- A `.selection-report.json` file is written beside the workbook when the selection step runs.

## Known Limits

The scraper is intentionally generic because Collect.rip and GetCollectr page markup can change. If extraction quality is poor, update the JavaScript selectors in `generic_portfolio_comparator.py` or add a site-specific browser-harness domain skill for Collect.rip/GetCollectr.
