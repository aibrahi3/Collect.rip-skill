---
name: generic-portfolio-comparator
description: Compare Collect.rip and GetCollectr profile links, export an Excel workbook of Collect.rip redeemable cards missing from GetCollectr, and optionally use browser-harness to select those Collect.rip cards for manual review before redemption.
version: 1.1.0
author: Hermes Agent
license: MIT
---

# Generic Portfolio Comparator

Use this skill when a user wants to compare a Collect.rip profile with a GetCollectr profile and identify cards that appear redeemable on Collect.rip but are not owned on GetCollectr.

## Requirements

- `browser-harness` from `https://github.com/browser-use/browser-harness` must be installed and available on `PATH`.
- Chrome or another browser profile must be available for browser-harness to attach to.
- Python 3.10 or newer.

If browser-harness is missing, run:

```bash
python3 generic_portfolio_comparator.py --print-install-prompt --framework <codex|claude|hermes|openclaw|other>
```

Then help the user complete the setup for their agent framework.

## Workflow

1. Run `python3 generic_portfolio_comparator.py` from this skill directory, or pass `--collect-rip-url`, `--getcollectr-url`, and `--output`.
2. Provide the Collect.rip profile URL and the GetCollectr profile/showcase URL when prompted.
3. Let the script scrape both profiles with browser-harness, normalize card names, compare unique cards, and write the `.xlsx` workbook.
4. Review the workbook, especially `Missing on GetCollectr` and `Review Notes`.
5. Only after review, run the guarded selection step by passing `--mark` or by typing `SELECT` when the script prompts.

## Script Behavior

`generic_portfolio_comparator.py`:

- Prompts for Collect.rip and GetCollectr URLs.
- Prints browser-harness install instructions for Codex, Claude Code, Hermes, OpenClaw, or another compatible agent.
- Uses browser-harness to open both profile pages and scroll lazy-loaded content.
- Extracts card-like records, normalizes card names, and compares Collect.rip candidates against GetCollectr owned cards.
- Writes an `.xlsx` workbook with summary, missing cards, Collect.rip candidates, GetCollectr owned cards, and review notes.
- Optionally selects matching cards on Collect.rip and writes a `.selection-report.json` file beside the workbook.

## Safety

Do not treat browser selection as redemption approval. The script must not click final redeem, checkout, confirm, submit, complete, purchase, pay, or claim controls. The user must double-check both the workbook and the Collect.rip page before redeeming anything.

## Notes

If Chrome rejects the browser-harness connection, tell the user to click `Allow` in Chrome if prompted, then rerun the script. If page extraction quality is poor, update the JavaScript selectors in `generic_portfolio_comparator.py` or add a site-specific browser-harness domain skill for Collect.rip/GetCollectr.
