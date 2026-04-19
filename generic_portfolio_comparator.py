#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""Compare Collect.rip and GetCollectr portfolios.

The script uses browser-harness for browser-backed scraping, writes an Excel
workbook of Collect.rip cards that appear redeemable but are not present on the
GetCollectr profile, and can optionally select those cards on Collect.rip.

It never clicks final redemption/checkout/confirm controls. Selection is a
review step only.
"""

from __future__ import annotations

import argparse
import datetime as dt
import html
import json
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import textwrap
import unicodedata
from dataclasses import dataclass
from typing import Any
from urllib.parse import urlparse
from xml.sax.saxutils import escape as xml_escape
from zipfile import ZIP_DEFLATED, ZipFile


BROWSER_HARNESS_REPO = "https://github.com/browser-use/browser-harness"
JSON_START = "__PORTFOLIO_COMPARATOR_JSON_START__"
JSON_END = "__PORTFOLIO_COMPARATOR_JSON_END__"
MARK_START = "__PORTFOLIO_COMPARATOR_MARK_START__"
MARK_END = "__PORTFOLIO_COMPARATOR_MARK_END__"


INSTALL_PROMPT = f"""\
Set up {BROWSER_HARNESS_REPO} for me.
Read `install.md` first to install and connect this repo to my real browser.
Then read `SKILL.md` for normal usage. Always read `helpers.py` because that is
where the functions are. When you open a setup or verification tab, activate it
so I can see the active browser tab.
"""


FRAMEWORK_NOTES = {
    "codex": """\
Codex:
  BROWSER_HARNESS_CHECKOUT="$HOME/Developer/browser-harness"
  mkdir -p "${CODEX_HOME:-$HOME/.codex}/skills/browser-harness"
  ln -sf "$BROWSER_HARNESS_CHECKOUT/SKILL.md" "${CODEX_HOME:-$HOME/.codex}/skills/browser-harness/SKILL.md"
""",
    "claude": """\
Claude Code:
  Add an import to ~/.claude/CLAUDE.md that points at the checkout's SKILL.md,
  for example:
  @~/Developer/browser-harness/SKILL.md
""",
    "hermes": """\
Hermes:
  Register the checkout's SKILL.md as a global Hermes skill named
  browser-harness, or add the setup prompt above to the Hermes global agent
  instructions if your Hermes build uses instruction imports instead of skill
  directories.
""",
    "openclaw": """\
OpenClaw:
  Register the checkout's SKILL.md as a global OpenClaw skill named
  browser-harness. If OpenClaw is using a Claude/Codex-compatible skill folder,
  symlink the checkout's SKILL.md into that folder as browser-harness/SKILL.md.
""",
    "other": """\
Other agents:
  Install the checkout as an editable tool, then register the checkout's
  SKILL.md in the agent's global skill or instruction system. The agent should
  read install.md for first-time setup and SKILL.md plus helpers.py for usage.
""",
}


SCRAPE_JS = r"""
(() => {
  const clean = (value) => String(value || "")
    .replace(/\u00a0/g, " ")
    .replace(/\s+/g, " ")
    .trim();

  const visible = (el) => {
    const style = window.getComputedStyle(el);
    const rect = el.getBoundingClientRect();
    return style.display !== "none" &&
      style.visibility !== "hidden" &&
      Number(style.opacity || 1) > 0 &&
      rect.width > 0 &&
      rect.height > 0;
  };

  const cssPath = (el) => {
    const parts = [];
    let cur = el;
    for (let depth = 0; cur && cur.nodeType === 1 && depth < 5; depth += 1) {
      let part = cur.tagName.toLowerCase();
      if (cur.id) {
        part += "#" + cur.id;
        parts.unshift(part);
        break;
      }
      const cls = Array.from(cur.classList || []).slice(0, 2).join(".");
      if (cls) part += "." + cls;
      const parent = cur.parentElement;
      if (parent) {
        const siblings = Array.from(parent.children).filter((node) => node.tagName === cur.tagName);
        if (siblings.length > 1) part += `:nth-of-type(${siblings.indexOf(cur) + 1})`;
      }
      parts.unshift(part);
      cur = parent;
    }
    return parts.join(" > ");
  };

  const rootSelector = [
    "article",
    "li",
    "[data-card]",
    "[data-collectible]",
    "[data-testid*='card' i]",
    "[data-testid*='collectible' i]",
    "[class*='card' i]",
    "[class*='collectible' i]",
    "[class*='portfolio' i]",
    "a[href*='/card']",
    "a[href*='/cards']"
  ].join(",");

  const scanSelector = [
    rootSelector,
    "button"
  ].join(",");

  const roots = new Map();
  for (const el of Array.from(document.querySelectorAll(scanSelector))) {
    if (!visible(el)) continue;
    const root = el.matches(rootSelector) ? el : (el.closest(rootSelector) || el);
    const rawText = clean(root.innerText || root.textContent || "");
    const href = root.href || root.querySelector("a[href]")?.href || "";
    const img = root.querySelector("img[alt]");
    const heading = root.querySelector("h1,h2,h3,h4,[role='heading'],[data-testid*='name' i],[class*='name' i]");
    const dataName =
      root.getAttribute("data-name") ||
      root.getAttribute("data-title") ||
      root.getAttribute("data-card-name") ||
      "";
    const ariaLabel = root.getAttribute("aria-label") || el.getAttribute("aria-label") || "";

    const searchable = clean([rawText, href, img?.alt, heading?.innerText, dataName, ariaLabel].join(" "));
    if (searchable.length < 3 || searchable.length > 2500) continue;

    const key = [href, clean(dataName || heading?.innerText || img?.alt || rawText).slice(0, 180)].join("|");
    if (roots.has(key)) continue;

    const lower = searchable.toLowerCase();
    const explicitUnredeemed = /\b(unredeemed|not\s+redeemed|ready\s+to\s+redeem|redeemable|eligible\s+for\s+redeem)\b/.test(lower);
    const redeemWord = /\b(redeem|claim)\b/.test(lower);
    const explicitRedeemed = /\b(already\s+redeemed|redeemed\s+on|claimed|not\s+eligible|ineligible)\b/.test(lower);
    const selected = /\b(selected|checked)\b/.test(lower) || root.querySelector("input[type='checkbox']:checked,[aria-checked='true']");

    roots.set(key, {
      rawText,
      href,
      imageAlt: clean(img?.alt || ""),
      heading: clean(heading?.innerText || heading?.textContent || ""),
      dataName: clean(dataName),
      ariaLabel: clean(ariaLabel),
      selectorHint: cssPath(root),
      statusText: clean([
        explicitUnredeemed ? "explicit_unredeemed" : "",
        redeemWord ? "redeem_control_seen" : "",
        explicitRedeemed ? "explicit_redeemed_or_ineligible" : "",
        selected ? "selected" : ""
      ].filter(Boolean).join("; "))
    });
  }

  return JSON.stringify({
    url: location.href,
    title: document.title,
    timestamp: new Date().toISOString(),
    count: roots.size,
    cards: Array.from(roots.values())
  });
})()
"""


MARK_JS_TEMPLATE = r"""
(() => {
  const target = TARGET_PLACEHOLDER;
  const normalize = (value) => String(value || "")
    .normalize("NFKC")
    .toLowerCase()
    .replace(/&amp;/g, "&")
    .replace(/[^a-z0-9]+/g, " ")
    .replace(/\b(redeem|redeemed|unredeemed|claim|claimed|select|selected|owned|quantity|qty|price|view|details)\b/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  const visible = (el) => {
    const style = window.getComputedStyle(el);
    const rect = el.getBoundingClientRect();
    return style.display !== "none" &&
      style.visibility !== "hidden" &&
      Number(style.opacity || 1) > 0 &&
      rect.width > 0 &&
      rect.height > 0;
  };
  const safeLabel = (el) => [
    el.innerText,
    el.textContent,
    el.getAttribute("aria-label"),
    el.getAttribute("title"),
    el.getAttribute("value")
  ].join(" ").toLowerCase();
  const forbidden = /\b(redeem|checkout|confirm|submit|complete|purchase|pay|claim)\b/;
  const positive = /\b(select|add|mark|choose|checkbox)\b/;
  const cardSelector = [
    "article",
    "li",
    "[data-card]",
    "[data-collectible]",
    "[data-testid*='card' i]",
    "[data-testid*='collectible' i]",
    "[class*='card' i]",
    "[class*='collectible' i]",
    "a[href*='/card']",
    "a[href*='/cards']"
  ].join(",");

  const cards = Array.from(document.querySelectorAll(cardSelector)).filter(visible);
  const matches = cards
    .map((card) => ({ card, text: normalize(card.innerText || card.textContent || card.getAttribute("aria-label") || "") }))
    .filter((entry) => entry.text && (entry.text.includes(target.normalized) || target.normalized.includes(entry.text)));

  if (matches.length === 0) {
    return JSON.stringify({ name: target.name, normalized: target.normalized, status: "not_found" });
  }

  const entry = matches[0];
  const card = entry.card;
  card.scrollIntoView({ block: "center", inline: "nearest" });

  const controls = Array.from(card.querySelectorAll(
    "input[type='checkbox'],button,[role='checkbox'],[role='button'],[aria-label],label"
  )).filter(visible);

  for (const control of controls) {
    const label = safeLabel(control);
    const isCheckbox = control.matches("input[type='checkbox'],[role='checkbox']");
    const alreadyChecked = control.checked === true || control.getAttribute("aria-checked") === "true";
    if (alreadyChecked) {
      return JSON.stringify({ name: target.name, normalized: target.normalized, status: "already_selected" });
    }
    if (forbidden.test(label)) continue;
    if (!isCheckbox && label && !positive.test(label)) continue;

    try {
      control.scrollIntoView({ block: "center", inline: "nearest" });
      control.click();
      return JSON.stringify({
        name: target.name,
        normalized: target.normalized,
        status: "selected",
        control: control.tagName.toLowerCase(),
        label: label.slice(0, 120)
      });
    } catch (err) {
      return JSON.stringify({
        name: target.name,
        normalized: target.normalized,
        status: "click_failed",
        error: String(err)
      });
    }
  }

  return JSON.stringify({
    name: target.name,
    normalized: target.normalized,
    status: "no_safe_selection_control",
    matchText: entry.text.slice(0, 180)
  });
})()
"""


@dataclass
class CardRecord:
    source: str
    name: str
    normalized: str
    raw_text: str
    url: str
    image_alt: str
    heading: str
    aria_label: str
    status: str
    redeemable: bool
    confidence: float
    selector_hint: str


def main() -> int:
    args = parse_args()

    if args.print_install_prompt:
        print_install_instructions(args.framework)
        return 0

    browser_harness = ensure_browser_harness(args.framework, args.yes)
    collect_url = args.collect_rip_url or prompt_url("Enter your collect.rip profile URL: ", "collect.rip")
    getcollectr_url = args.getcollectr_url or prompt_url("Enter your getcollectr.com profile URL: ", "getcollectr.com")

    output_path = Path(args.output or default_output_path()).expanduser().resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)

    print("\n[1/4] Scraping both profiles with browser-harness...")
    payload = scrape_profiles(browser_harness, collect_url, getcollectr_url, args.timeout)

    print("[2/4] Normalizing card names and comparing ownership...")
    result = compare_payload(payload)

    print("[3/4] Writing Excel workbook...")
    write_workbook(output_path, result, collect_url, getcollectr_url)
    print(f"Workbook written: {output_path}")
    print_summary(result)

    mark_results: list[dict[str, Any]] = []
    missing = result["missing"]
    if missing and not args.no_mark:
        should_mark = args.mark
        if not should_mark:
            if sys.stdin.isatty():
                print("\nThe workbook is ready for review.")
                answer = input(
                    "After reviewing it, type SELECT to have browser-harness select the missing Collect.rip cards "
                    "without redeeming them, or press Enter to stop here: "
                ).strip()
                should_mark = answer == "SELECT"
            else:
                print("[4/4] Non-interactive run: skipped Collect.rip selection step.")

        if should_mark:
            print("[4/4] Selecting matching cards on Collect.rip for manual review...")
            mark_results = mark_collect_rip_cards(browser_harness, collect_url, missing, args.timeout)
            report_path = output_path.with_suffix(".selection-report.json")
            report_path.write_text(json.dumps(mark_results, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
            print(f"Selection report written: {report_path}")
            print("Browser-harness stopped before any redeem/checkout/confirm action.")
        else:
            print("[4/4] Skipped Collect.rip selection step.")
    else:
        print("[4/4] No selection step needed.")

    return 0


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Compare Collect.rip redeemable cards against a GetCollectr profile and write an Excel workbook."
    )
    parser.add_argument("--collect-rip-url", help="Collect.rip profile URL.")
    parser.add_argument("--getcollectr-url", help="GetCollectr profile URL.")
    parser.add_argument("--output", help="Output .xlsx path. Defaults to collectrip_getcollectr_missing_<timestamp>.xlsx.")
    parser.add_argument(
        "--framework",
        choices=sorted(FRAMEWORK_NOTES),
        help="Agent framework to show browser-harness setup notes for.",
    )
    parser.add_argument("--timeout", type=int, default=180, help="browser-harness subprocess timeout in seconds.")
    parser.add_argument("--no-mark", action="store_true", help="Only write the workbook; do not offer selection.")
    parser.add_argument(
        "--mark",
        action="store_true",
        help="After writing the workbook, run the guarded browser-harness selection step.",
    )
    parser.add_argument("--yes", action="store_true", help="Continue through install confirmation prompts when possible.")
    parser.add_argument(
        "--print-install-prompt",
        action="store_true",
        help="Print browser-harness install instructions and exit.",
    )
    return parser.parse_args()


def ensure_browser_harness(framework: str | None, assume_yes: bool) -> str:
    command = shutil.which("browser-harness")
    if command:
        print(f"browser-harness found: {command}")
        return command

    selected_framework = framework or ask_framework()
    print_install_instructions(selected_framework)

    if not sys.stdin.isatty() or not assume_yes:
        print("\nInstall browser-harness, then rerun this script.")
        raise SystemExit(2)

    command = shutil.which("browser-harness")
    if not command:
        raise SystemExit("browser-harness is still not on PATH.")
    return command


def ask_framework() -> str:
    if not sys.stdin.isatty():
        return "other"

    print("\nbrowser-harness is required but was not found on PATH.")
    print("Which framework are you using?")
    print("  1. codex")
    print("  2. claude")
    print("  3. hermes")
    print("  4. openclaw")
    print("  5. other")
    choice = input("Framework [codex]: ").strip().lower()
    mapping = {
        "": "codex",
        "1": "codex",
        "codex": "codex",
        "2": "claude",
        "claude": "claude",
        "claude code": "claude",
        "3": "hermes",
        "hermes": "hermes",
        "4": "openclaw",
        "openclaw": "openclaw",
        "open claw": "openclaw",
        "5": "other",
        "other": "other",
    }
    return mapping.get(choice, "other")


def print_install_instructions(framework: str | None) -> None:
    framework = framework or "other"
    notes = FRAMEWORK_NOTES.get(framework, FRAMEWORK_NOTES["other"])
    print("\nInstall browser-harness from:")
    print(f"  {BROWSER_HARNESS_REPO}")
    print("\nRecommended setup prompt to paste into your agent:")
    print(indent_block(INSTALL_PROMPT.strip(), "  "))
    print("\nManual install path:")
    print(
        indent_block(
            textwrap.dedent(
                """\
            git clone https://github.com/browser-use/browser-harness ~/Developer/browser-harness
            cd ~/Developer/browser-harness
            uv tool install -e .
            command -v browser-harness
            """
            ).strip(),
            "  ",
        )
    )
    print(f"\nFramework notes for {framework}:")
    print(indent_block(notes.strip(), "  "))


def prompt_url(prompt: str, required_host: str) -> str:
    while True:
        value = input(prompt).strip()
        if not value:
            print("A URL is required.")
            continue
        parsed = urlparse(value)
        host = (parsed.netloc or "").lower()
        if parsed.scheme not in {"http", "https"} or required_host not in host:
            print(f"Please enter a valid {required_host} URL.")
            continue
        return value


def default_output_path() -> str:
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    return f"collectrip_getcollectr_missing_{stamp}.xlsx"


def scrape_profiles(browser_harness: str, collect_url: str, getcollectr_url: str, timeout: int) -> dict[str, Any]:
    script = build_scrape_script(collect_url, getcollectr_url)
    output = run_harness(browser_harness, script, timeout)
    return extract_marked_json(output, JSON_START, JSON_END)


def build_scrape_script(collect_url: str, getcollectr_url: str) -> str:
    scrape_js_literal = json.dumps(SCRAPE_JS)
    collect_literal = json.dumps(collect_url)
    getcollectr_literal = json.dumps(getcollectr_url)
    return textwrap.dedent(
        f"""\
        import json
        import time

        SCRAPE_JS = {scrape_js_literal}

        def scroll_until_stable():
            last = None
            stable = 0
            for _ in range(35):
                metrics = js("JSON.stringify({{height: document.documentElement.scrollHeight, y: scrollY, text: document.body ? document.body.innerText.length : 0}})")
                js("window.scrollTo(0, document.documentElement.scrollHeight)")
                wait(0.8)
                if metrics == last:
                    stable += 1
                else:
                    stable = 0
                last = metrics
                if stable >= 3:
                    break
            js("window.scrollTo(0, 0)")
            wait(0.5)

        def scrape(label, url):
            new_tab(url)
            wait_for_load(25)
            scroll_until_stable()
            raw = js(SCRAPE_JS)
            data = json.loads(raw or "{{}}")
            data["label"] = label
            return data

        result = {{
            "collect_rip": scrape("collect_rip", {collect_literal}),
            "getcollectr": scrape("getcollectr", {getcollectr_literal}),
        }}
        print({json.dumps(JSON_START)})
        print(json.dumps(result, ensure_ascii=False))
        print({json.dumps(JSON_END)})
        """
    )


def run_harness(browser_harness: str, script: str, timeout: int) -> str:
    proc = subprocess.run(
        [browser_harness],
        input=script,
        text=True,
        capture_output=True,
        timeout=timeout,
        check=False,
    )
    output = "\n".join(part for part in [proc.stdout, proc.stderr] if part)
    if proc.returncode != 0 and is_stale_harness_error(output):
        print("browser-harness reported a stale daemon/websocket; restarting daemon once and retrying...")
        restart_browser_harness_daemon(browser_harness)
        proc = subprocess.run(
            [browser_harness],
            input=script,
            text=True,
            capture_output=True,
            timeout=timeout,
            check=False,
        )
        output = "\n".join(part for part in [proc.stdout, proc.stderr] if part)

    if proc.returncode != 0:
        debug_path = write_debug_script(script)
        raise RuntimeError(harness_failure_message(proc.returncode, debug_path, output))
    return output


def is_stale_harness_error(output: str) -> bool:
    lower = output.lower()
    stale_phrases = [
        "no close frame received or sent",
        "stale websocket",
        "stale socket",
        "connection is already closed",
        "websocket connection is closed",
    ]
    return any(phrase in lower for phrase in stale_phrases)


def restart_browser_harness_daemon(browser_harness: str) -> None:
    restart_script = "from admin import restart_daemon\nrestart_daemon()\n"
    proc = subprocess.run(
        [browser_harness],
        input=restart_script,
        text=True,
        capture_output=True,
        timeout=45,
        check=False,
    )
    if proc.returncode != 0:
        output = "\n".join(part for part in [proc.stdout, proc.stderr] if part)
        raise RuntimeError(f"Failed to restart browser-harness daemon.\n\n{output}")


def harness_failure_message(returncode: int, debug_path: Path, output: str) -> str:
    lower = output.lower()
    hints: list[str] = []
    if "click allow in chrome" in lower or "http 403" in lower:
        hints.append("Chrome rejected the CDP connection. Click Allow in Chrome if prompted, then rerun the script.")
    if "devtoolsactiveport" in lower or "remote-debugging" in lower:
        hints.append("Finish browser-harness remote-debugging setup for the active Chrome profile, then rerun the script.")
    if "login" in lower or "sign in" in lower:
        hints.append("One of the profiles may require login in Chrome before scraping.")
    hint_text = ("\n\nHints:\n" + "\n".join(f"- {hint}" for hint in hints)) if hints else ""
    return (
        "browser-harness failed. "
        f"Exit code: {returncode}. Debug script: {debug_path}"
        f"{hint_text}\n\nRaw browser-harness output:\n{output}"
    )


def write_debug_script(script: str) -> Path:
    debug_dir = Path(tempfile.gettempdir()) / "portfolio-comparator-debug"
    debug_dir.mkdir(parents=True, exist_ok=True)
    path = debug_dir / f"harness_{dt.datetime.now().strftime('%Y%m%d_%H%M%S')}.py"
    path.write_text(script, encoding="utf-8")
    return path


def extract_marked_json(output: str, start: str, end: str) -> Any:
    if start not in output or end not in output:
        raise RuntimeError(
            "Could not find structured browser-harness output. "
            "The page may require login, the harness may not be attached, or the site layout may have changed.\n\n"
            f"Raw output:\n{output}"
        )
    body = output.split(start, 1)[1].split(end, 1)[0].strip()
    return json.loads(body)


def compare_payload(payload: dict[str, Any]) -> dict[str, Any]:
    collect_cards = payload.get("collect_rip", {}).get("cards", [])
    getcollectr_cards = payload.get("getcollectr", {}).get("cards", [])

    collect_records = [record_from_item("collect.rip", item) for item in collect_cards]
    getcollectr_records = [record_from_item("getcollectr.com", item) for item in getcollectr_cards]

    collect_records = [record for record in collect_records if record.normalized]
    getcollectr_records = [record for record in getcollectr_records if record.normalized]

    explicit_collect_signals = any("explicit_" in record.status or "redeem_control_seen" in record.status for record in collect_records)
    if explicit_collect_signals:
        redeemable_collect = [record for record in collect_records if record.redeemable]
    else:
        redeemable_collect = [
            replace_status(record, "assumed_redeemable_no_status_signals", True, min(record.confidence, 0.55))
            for record in collect_records
        ]

    unique_collect = dedupe_records(redeemable_collect)
    unique_getcollectr = dedupe_records(getcollectr_records)
    getcollectr_norms = {record.normalized for record in unique_getcollectr}
    missing = [record for record in unique_collect if record.normalized not in getcollectr_norms]

    return {
        "payload": payload,
        "collect_records": collect_records,
        "getcollectr_records": getcollectr_records,
        "redeemable_collect": unique_collect,
        "getcollectr_unique": unique_getcollectr,
        "missing": missing,
        "summary": {
            "collect_candidates": len(collect_records),
            "collect_redeemable_unique": len(unique_collect),
            "getcollectr_candidates": len(getcollectr_records),
            "getcollectr_unique": len(unique_getcollectr),
            "missing_from_getcollectr": len(missing),
            "collect_status_mode": "explicit" if explicit_collect_signals else "assumed_all_collect_candidates_redeemable",
        },
    }


def record_from_item(source: str, item: dict[str, Any]) -> CardRecord:
    raw_text = clean_text(item.get("rawText", ""))
    heading = clean_text(item.get("heading", ""))
    image_alt = clean_text(item.get("imageAlt", ""))
    aria_label = clean_text(item.get("ariaLabel", ""))
    data_name = clean_text(item.get("dataName", ""))
    status = clean_text(item.get("statusText", ""))

    name = choose_name([data_name, heading, image_alt, aria_label, raw_text])
    normalized = normalize_card_name(name)
    redeemable = infer_redeemable(status, raw_text, aria_label)
    confidence = confidence_for(name, normalized, status, raw_text)

    return CardRecord(
        source=source,
        name=name,
        normalized=normalized,
        raw_text=raw_text,
        url=clean_text(item.get("href", "")),
        image_alt=image_alt,
        heading=heading,
        aria_label=aria_label,
        status=status,
        redeemable=redeemable,
        confidence=confidence,
        selector_hint=clean_text(item.get("selectorHint", "")),
    )


def replace_status(record: CardRecord, status: str, redeemable: bool, confidence: float) -> CardRecord:
    return CardRecord(
        source=record.source,
        name=record.name,
        normalized=record.normalized,
        raw_text=record.raw_text,
        url=record.url,
        image_alt=record.image_alt,
        heading=record.heading,
        aria_label=record.aria_label,
        status=status,
        redeemable=redeemable,
        confidence=confidence,
        selector_hint=record.selector_hint,
    )


def clean_text(value: Any) -> str:
    value = html.unescape(str(value or ""))
    value = unicodedata.normalize("NFKC", value)
    return re.sub(r"\s+", " ", value.replace("\u00a0", " ")).strip()


ACTION_LINE = re.compile(
    r"^(redeem|redeemed|unredeemed|claim|claimed|select|selected|owned|not owned|quantity|qty|price|market|"
    r"view|details|share|filter|sort|search|serial|checkout|confirm|add)(\b|:)",
    re.IGNORECASE,
)


def choose_name(candidates: list[str]) -> str:
    for candidate in candidates:
        candidate = clean_text(candidate)
        if not candidate:
            continue
        if "\n" in candidate:
            lines = candidate.splitlines()
        else:
            lines = re.split(r"\s{2,}|[|•]", candidate)
        for line in lines:
            line = clean_text(line)
            if 2 <= len(line) <= 140 and not ACTION_LINE.search(line) and not looks_like_noise(line):
                return line
    return ""


def looks_like_noise(value: str) -> bool:
    lower = value.lower()
    if re.fullmatch(r"[$€£]?\d+(?:[.,]\d+)?", value):
        return True
    if lower in {"profile", "portfolio", "collection", "collectibles", "cards", "showcase"}:
        return True
    if len(value.split()) > 18:
        return True
    return False


def normalize_card_name(value: str) -> str:
    value = clean_text(value).lower()
    value = re.sub(r"https?://\S+", " ", value)
    value = re.sub(r"\b(redeem|redeemed|unredeemed|claim|claimed|select|selected|owned|quantity|qty|price|view|details)\b", " ", value)
    value = re.sub(r"[^a-z0-9]+", " ", value)
    value = re.sub(r"\s+", " ", value).strip()
    return value


def infer_redeemable(status: str, raw_text: str, aria_label: str) -> bool:
    lower = " ".join([status, raw_text, aria_label]).lower()
    explicit_unredeemed = re.search(r"\b(unredeemed|not\s+redeemed|ready\s+to\s+redeem|redeemable|eligible\s+for\s+redeem)\b", lower)
    explicit_redeemed = re.search(r"\b(already\s+redeemed|redeemed\s+on|claimed|not\s+eligible|ineligible)\b", lower)
    redeem_control = re.search(r"\b(redeem|claim)\b", lower)
    if explicit_unredeemed:
        return True
    if explicit_redeemed:
        return False
    return bool(redeem_control)


def confidence_for(name: str, normalized: str, status: str, raw_text: str) -> float:
    if not normalized:
        return 0.0
    score = 0.45
    if name and len(name) <= 80:
        score += 0.2
    if status:
        score += 0.2
    if raw_text and len(raw_text) < 700:
        score += 0.1
    return min(score, 0.95)


def dedupe_records(records: list[CardRecord]) -> list[CardRecord]:
    best: dict[str, CardRecord] = {}
    for record in records:
        current = best.get(record.normalized)
        if current is None or record.confidence > current.confidence:
            best[record.normalized] = record
    return sorted(best.values(), key=lambda item: item.name.lower())


def write_workbook(output_path: Path, result: dict[str, Any], collect_url: str, getcollectr_url: str) -> None:
    summary = result["summary"]
    sheets = [
        (
            "Summary",
            [
                ["Field", "Value"],
                ["Generated", dt.datetime.now().isoformat(timespec="seconds")],
                ["Collect.rip URL", collect_url],
                ["GetCollectr URL", getcollectr_url],
                ["Collect candidates", summary["collect_candidates"]],
                ["Collect redeemable unique", summary["collect_redeemable_unique"]],
                ["GetCollectr candidates", summary["getcollectr_candidates"]],
                ["GetCollectr unique", summary["getcollectr_unique"]],
                ["Missing from GetCollectr", summary["missing_from_getcollectr"]],
                ["Collect status mode", summary["collect_status_mode"]],
                [
                    "Safety note",
                    "Review Missing on GetCollectr before selecting or redeeming anything on Collect.rip.",
                ],
            ],
        ),
        ("Missing on GetCollectr", rows_for_records(result["missing"])),
        ("Collect Redeemable", rows_for_records(result["redeemable_collect"])),
        ("GetCollectr Owned", rows_for_records(result["getcollectr_unique"])),
        (
            "Review Notes",
            [
                ["Check", "Reason"],
                ["Name normalization", "Comparison uses normalized card names. Review near-duplicates manually."],
                ["Status inference", "If Collect.rip exposes no status text, all Collect.rip candidates are assumed redeemable."],
                ["Selection step", "The guarded browser step avoids final redeem, checkout, confirm, submit, purchase, pay, and claim controls."],
            ],
        ),
    ]
    write_xlsx(output_path, sheets)


def rows_for_records(records: list[CardRecord]) -> list[list[Any]]:
    rows: list[list[Any]] = [
        [
            "Name",
            "Normalized Name",
            "Source",
            "Redeemable",
            "Status",
            "Confidence",
            "URL",
            "Image Alt",
            "Heading",
            "ARIA Label",
            "Selector Hint",
            "Raw Text",
        ]
    ]
    for record in records:
        rows.append(
            [
                record.name,
                record.normalized,
                record.source,
                "yes" if record.redeemable else "no",
                record.status,
                round(record.confidence, 2),
                record.url,
                record.image_alt,
                record.heading,
                record.aria_label,
                record.selector_hint,
                record.raw_text,
            ]
        )
    return rows


def write_xlsx(path: Path, sheets: list[tuple[str, list[list[Any]]]]) -> None:
    with ZipFile(path, "w", ZIP_DEFLATED) as xlsx:
        xlsx.writestr("[Content_Types].xml", content_types_xml(len(sheets)))
        xlsx.writestr("_rels/.rels", root_rels_xml())
        xlsx.writestr("xl/workbook.xml", workbook_xml([name for name, _ in sheets]))
        xlsx.writestr("xl/_rels/workbook.xml.rels", workbook_rels_xml(len(sheets)))
        xlsx.writestr("xl/styles.xml", styles_xml())
        for index, (_, rows) in enumerate(sheets, start=1):
            xlsx.writestr(f"xl/worksheets/sheet{index}.xml", worksheet_xml(rows))


def content_types_xml(sheet_count: int) -> str:
    sheet_overrides = "\n".join(
        f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        for i in range(1, sheet_count + 1)
    )
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  {sheet_overrides}
</Types>
"""


def root_rels_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
"""


def workbook_xml(sheet_names: list[str]) -> str:
    sheets_xml = "\n".join(
        f'<sheet name="{xml_escape(safe_sheet_name(name))}" sheetId="{index}" r:id="rId{index}"/>'
        for index, name in enumerate(sheet_names, start=1)
    )
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    {sheets_xml}
  </sheets>
</workbook>
"""


def workbook_rels_xml(sheet_count: int) -> str:
    sheet_rels = "\n".join(
        f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
        for i in range(1, sheet_count + 1)
    )
    style_id = sheet_count + 1
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  {sheet_rels}
  <Relationship Id="rId{style_id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>
"""


def styles_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><name val="Calibri"/></font>
  </fonts>
  <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
  </cellXfs>
</styleSheet>
"""


def worksheet_xml(rows: list[list[Any]]) -> str:
    row_xml = []
    for row_index, row in enumerate(rows, start=1):
        cells = []
        for col_index, value in enumerate(row, start=1):
            ref = f"{column_name(col_index)}{row_index}"
            cells.append(cell_xml(ref, value, header=row_index == 1))
        row_xml.append(f'<row r="{row_index}">{"".join(cells)}</row>')
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetViews>
    <sheetView workbookViewId="0">
      <pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>
    </sheetView>
  </sheetViews>
  <sheetData>
    {''.join(row_xml)}
  </sheetData>
</worksheet>
"""


def cell_xml(ref: str, value: Any, header: bool = False) -> str:
    style = ' s="1"' if header else ""
    if value is None:
        return f'<c r="{ref}"{style}/>'
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f'<c r="{ref}"{style}><v>{value}</v></c>'
    text = xml_escape(xml_safe(str(value)))
    return f'<c r="{ref}" t="inlineStr"{style}><is><t>{text}</t></is></c>'


def xml_safe(value: str) -> str:
    return "".join(
        char
        for char in value
        if char in "\t\n\r" or ord(char) >= 0x20
    )


def column_name(index: int) -> str:
    name = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        name = chr(65 + remainder) + name
    return name


def safe_sheet_name(name: str) -> str:
    return re.sub(r"[\[\]:*?/\\]", " ", name)[:31] or "Sheet"


def print_summary(result: dict[str, Any]) -> None:
    summary = result["summary"]
    print("\nComparison summary")
    print(f"  Collect.rip candidates:       {summary['collect_candidates']}")
    print(f"  Collect.rip redeemable unique:{summary['collect_redeemable_unique']:>8}")
    print(f"  GetCollectr candidates:       {summary['getcollectr_candidates']}")
    print(f"  GetCollectr unique:           {summary['getcollectr_unique']}")
    print(f"  Missing from GetCollectr:     {summary['missing_from_getcollectr']}")
    print(f"  Collect.rip status mode:      {summary['collect_status_mode']}")


def mark_collect_rip_cards(
    browser_harness: str,
    collect_url: str,
    missing: list[CardRecord],
    timeout: int,
) -> list[dict[str, Any]]:
    targets = [{"name": record.name, "normalized": record.normalized} for record in missing]
    script = build_mark_script(collect_url, targets)
    output = run_harness(browser_harness, script, timeout)
    return extract_marked_json(output, MARK_START, MARK_END)


def build_mark_script(collect_url: str, targets: list[dict[str, str]]) -> str:
    collect_literal = json.dumps(collect_url)
    targets_literal = json.dumps(targets, ensure_ascii=False)
    mark_template_literal = json.dumps(MARK_JS_TEMPLATE)
    return textwrap.dedent(
        f"""\
        import json

        MARK_JS_TEMPLATE = {mark_template_literal}
        targets = {targets_literal}

        def scroll_until_stable():
            last = None
            stable = 0
            for _ in range(35):
                metrics = js("JSON.stringify({{height: document.documentElement.scrollHeight, y: scrollY, text: document.body ? document.body.innerText.length : 0}})")
                js("window.scrollTo(0, document.documentElement.scrollHeight)")
                wait(0.8)
                if metrics == last:
                    stable += 1
                else:
                    stable = 0
                last = metrics
                if stable >= 3:
                    break
            js("window.scrollTo(0, 0)")
            wait(0.5)

        new_tab({collect_literal})
        wait_for_load(25)
        scroll_until_stable()

        results = []
        for target in targets:
            expression = MARK_JS_TEMPLATE.replace("TARGET_PLACEHOLDER", json.dumps(target, ensure_ascii=False))
            try:
                raw = js(expression)
                results.append(json.loads(raw or "{{}}"))
                wait(0.25)
            except Exception as exc:
                results.append({{"name": target.get("name"), "normalized": target.get("normalized"), "status": "error", "error": str(exc)}})

        print({json.dumps(MARK_START)})
        print(json.dumps(results, ensure_ascii=False))
        print({json.dumps(MARK_END)})
        """
    )


def indent_block(value: str, prefix: str) -> str:
    return "\n".join(prefix + line if line else line for line in value.splitlines())


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except RuntimeError as exc:
        print(f"\nERROR: {exc}", file=sys.stderr)
        raise SystemExit(1)
    except KeyboardInterrupt:
        raise SystemExit("\nCanceled.")
