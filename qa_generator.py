"""
╔══════════════════════════════════════════════════════════════╗
║   LOCAL AI QA TEST CASE GENERATOR  v4                      ║
║   Playwright  ·  Ollama  ·  qwen  ·  100% Offline          ║
╚══════════════════════════════════════════════════════════════╝

One-time setup:
    pip install playwright python-docx requests
    python -m playwright install chromium

Every run — TWO terminals:
    Terminal 1 → ollama serve
    Terminal 2 → python qa_generator.py
"""

import sys
import re
import json
import time
from datetime import datetime

import requests
from docx import Document
from docx.shared import Pt, RGBColor, Inches, Twips
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ══════════════════════════════════════════════════════════════
# CONFIG  — only edit this section
# ══════════════════════════════════════════════════════════════
OLLAMA_URL    = "http://localhost:11434/api/generate"
OLLAMA_HEALTH = "http://localhost:11434/api/tags"
MODEL_NAME    = "qwen3.5:4b"   # ← update to match: ollama list
TIMEOUT_SEC   = 300
WAIT_MS       = 3500           # ms to wait for JS frameworks to render


# ══════════════════════════════════════════════════════════════
# COLOUR PALETTE
# ══════════════════════════════════════════════════════════════
class C:
    # Brand
    NAVY      = "1A2744"
    NAVY_RGB  = RGBColor(0x1A, 0x27, 0x44)
    BLUE      = "1E3A5F"
    BLUE_RGB  = RGBColor(0x1E, 0x3A, 0x5F)
    TEAL      = "0D7377"
    TEAL_RGB  = RGBColor(0x0D, 0x73, 0x77)

    # Status
    GREEN     = "1A5C38"
    GREEN_RGB = RGBColor(0x1A, 0x5C, 0x38)
    GREEN_LT  = "E8F5EE"
    RED       = "8B1A1A"
    RED_RGB   = RGBColor(0x8B, 0x1A, 0x1A)
    RED_LT    = "FBE9E9"

    # Priority
    PRI_HIGH  = "C0392B"
    PRI_MED   = "E67E22"
    PRI_LOW   = "27AE60"

    # Neutrals
    WHITE     = "FFFFFF"
    ROW_ALT   = "F4F6F9"
    BORDER    = "D0D5DD"
    TEXT_DARK = RGBColor(0x1A, 0x1A, 0x2E)
    TEXT_MID  = RGBColor(0x44, 0x44, 0x55)
    TEXT_GREY = RGBColor(0x88, 0x88, 0x99)

    @staticmethod
    def rgb(hex_str: str) -> RGBColor:
        h = hex_str.lstrip("#")
        return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


# ══════════════════════════════════════════════════════════════
# STEP 0 — PRE-FLIGHT
# ══════════════════════════════════════════════════════════════

def check_ollama():
    _print_step("Pre-flight", "Checking Ollama …")
    try:
        r = requests.get(OLLAMA_HEALTH, timeout=6)
        r.raise_for_status()
    except requests.exceptions.ConnectionError:
        _die(
            "Ollama is NOT running.\n\n"
            "  FIX → open a NEW terminal and run:\n"
            "         ollama serve\n\n"
            "  Keep that terminal open, then run this script again."
        )
    except Exception as e:
        _die(f"Ollama health check failed: {e}")

    try:
        models = r.json().get("models", [])
        names  = [m.get("name", "") for m in models]
        if not any(MODEL_NAME in n for n in names):
            print(f"\n  Your installed models: {names}")
            _die(
                f"Model '{MODEL_NAME}' not found.\n\n"
                f"  FIX A → pull it:  ollama pull {MODEL_NAME}\n"
                f"  FIX B → edit MODEL_NAME at the top of this script\n"
                f"          to match one of the models shown above."
            )
    except Exception:
        pass

    _ok("Ollama running  ·  Model ready")


# ══════════════════════════════════════════════════════════════
# STEP 1 — SCRAPER  (Playwright headless Chromium)
# ══════════════════════════════════════════════════════════════

def scrape_page(url: str) -> dict:
    try:
        from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout
    except ImportError:
        _die(
            "Playwright not installed.\n\n"
            "  FIX:\n"
            "    pip install playwright\n"
            "    python -m playwright install chromium"
        )

    _print_step("Scraping", f"Launching headless Chromium → {url}")

    data = {
        "url": url, "title": "",
        "inputs": [], "textareas": [], "dropdowns": [],
        "buttons": [], "labels": [], "required_fields": [], "forms": [],
    }

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True)
        ctx = browser.new_context(
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0 Safari/537.36"
            ),
            viewport={"width": 1280, "height": 900},
        )
        page = ctx.new_page()

        # Navigate — networkidle is best for SPAs; fall back to domcontentloaded
        try:
            page.goto(url, wait_until="networkidle", timeout=30_000)
        except PWTimeout:
            _warn("networkidle timed out — retrying with domcontentloaded …")
            try:
                page.goto(url, wait_until="domcontentloaded", timeout=20_000)
            except Exception as e:
                _die(f"Could not load page: {e}")
        except Exception as e:
            _die(f"Could not load page: {e}")

        page.wait_for_timeout(WAIT_MS)

        data["title"] = page.title() or "No Title"
        _ok(f"Page loaded → {data['title']}")

        # forms
        for f in page.query_selector_all("form"):
            data["forms"].append({
                "action": f.get_attribute("action") or "",
                "method": (f.get_attribute("method") or "GET").upper(),
                "id":     f.get_attribute("id") or "",
            })

        # inputs
        SKIP   = {"hidden", "image"}
        BTNTYP = {"submit", "button", "reset"}
        for inp in page.query_selector_all("input"):
            t = (inp.get_attribute("type") or "text").lower()
            if t in SKIP:
                continue
            if t in BTNTYP:
                data["buttons"].append({
                    "text": inp.get_attribute("value") or inp.get_attribute("aria-label") or t,
                    "type": t,
                    "id":   inp.get_attribute("id")   or "",
                    "name": inp.get_attribute("name") or "",
                })
                continue
            req = inp.get_attribute("required") is not None
            field = {
                "type":        t,
                "name":        inp.get_attribute("name")        or "",
                "id":          inp.get_attribute("id")          or "",
                "placeholder": inp.get_attribute("placeholder") or "",
                "required":    req,
                "maxlength":   inp.get_attribute("maxlength")   or "",
                "pattern":     inp.get_attribute("pattern")     or "",
            }
            data["inputs"].append(field)
            if req:
                data["required_fields"].append(field["name"] or field["id"] or "input")

        # textareas
        for ta in page.query_selector_all("textarea"):
            req = ta.get_attribute("required") is not None
            field = {
                "name":        ta.get_attribute("name")        or "",
                "id":          ta.get_attribute("id")          or "",
                "placeholder": ta.get_attribute("placeholder") or "",
                "required":    req,
                "maxlength":   ta.get_attribute("maxlength")   or "",
            }
            data["textareas"].append(field)
            if req:
                data["required_fields"].append(field["name"] or field["id"] or "textarea")

        # selects
        for sel in page.query_selector_all("select"):
            req  = sel.get_attribute("required") is not None
            opts = [o.inner_text().strip()
                    for o in sel.query_selector_all("option")
                    if o.inner_text().strip()]
            field = {
                "name":     sel.get_attribute("name") or "",
                "id":       sel.get_attribute("id")   or "",
                "required": req,
                "multiple": sel.get_attribute("multiple") is not None,
                "options":  opts[:12],
            }
            data["dropdowns"].append(field)
            if req:
                data["required_fields"].append(field["name"] or field["id"] or "select")

        # buttons
        for btn in page.query_selector_all("button"):
            txt = btn.inner_text().strip() or btn.get_attribute("aria-label") or "button"
            data["buttons"].append({
                "text": txt[:80],
                "type": btn.get_attribute("type") or "button",
                "id":   btn.get_attribute("id")   or "",
                "name": btn.get_attribute("name") or "",
            })

        # labels
        for lbl in page.query_selector_all("label"):
            txt = lbl.inner_text().strip()
            if txt:
                data["labels"].append({"text": txt[:100], "for": lbl.get_attribute("for") or ""})

        browser.close()

    data["required_fields"] = list(dict.fromkeys(data["required_fields"]))
    return data


# ══════════════════════════════════════════════════════════════
# STEP 2 — OLLAMA  (think mode OFF — required for Qwen3)
# ══════════════════════════════════════════════════════════════

PROMPT = """/no_think
You are a senior QA engineer. Generate manual test cases for the web page below.

PAGE STRUCTURE:
{page_json}

STRICT OUTPUT RULES:
- Output ONLY a raw JSON object. No markdown. No code fences. No extra text.
- Exactly 5 positive and exactly 5 negative test cases. No more, no less.
- Keep ALL string values SHORT and CONCISE (under 120 characters each).
- Steps: exactly 3 steps per test case. Each step under 80 characters.
- Use actual field ids/names from the page structure above.
- priority: "High" or "Medium" or "Low"
- severity: "Critical" or "Major" or "Minor"
- test_type: "Functional" or "Security" or "Boundary" or "UI"
- Negative cases must cover: empty fields, wrong password, SQL injection,
  XSS attack, too-long input.

OUTPUT (return this exact structure, nothing else):
{{
  "page_title": "string",
  "url": "string",
  "page_type": "string",
  "summary": "string under 100 chars",
  "positive_test_cases": [
    {{
      "id": "TC_POS_001",
      "title": "string under 60 chars",
      "description": "string under 100 chars",
      "priority": "High",
      "severity": "Critical",
      "test_type": "Functional",
      "preconditions": "string under 80 chars",
      "steps": ["1. step one", "2. step two", "3. step three"],
      "test_data": "string under 80 chars",
      "expected_result": "string under 100 chars",
      "field_tested": "field name or id"
    }}
  ],
  "negative_test_cases": [
    {{
      "id": "TC_NEG_001",
      "title": "string under 60 chars",
      "description": "string under 100 chars",
      "priority": "High",
      "severity": "Critical",
      "test_type": "Functional",
      "preconditions": "string under 80 chars",
      "steps": ["1. step one", "2. step two", "3. step three"],
      "test_data": "invalid input under 80 chars",
      "expected_result": "error message or behaviour under 100 chars",
      "field_tested": "field name or id"
    }}
  ]
}}"""


def _salvage_json(raw: str) -> dict:
    """
    Recover as many complete test cases as possible from a truncated JSON string.
    Strategy: find every complete {...} object inside each array and rebuild the dict.
    """
    def extract_objects(text: str) -> list:
        """Pull out all complete top-level {...} blocks from an array string."""
        objects = []
        depth, start, in_str, esc = 0, None, False, False
        for i, ch in enumerate(text):
            if esc:
                esc = False
                continue
            if ch == "\\" and in_str:
                esc = True
                continue
            if ch == '"' and not esc:
                in_str = not in_str
                continue
            if in_str:
                continue
            if ch == "{":
                if depth == 0:
                    start = i
                depth += 1
            elif ch == "}":
                depth -= 1
                if depth == 0 and start is not None:
                    fragment = text[start:i + 1]
                    # Attempt to fix trailing commas before parsing
                    fragment = re.sub(r",\s*([}\]])", r"\1", fragment)
                    try:
                        objects.append(json.loads(fragment))
                    except json.JSONDecodeError:
                        pass  # skip malformed object
        return objects

    # Extract top-level metadata fields
    result = {}
    for field in ("page_title", "url", "page_type", "summary"):
        m = re.search(rf'"{field}"\s*:\s*"([^"]*)"', raw)
        if m:
            result[field] = m.group(1)

    # Extract positive test cases
    pm = re.search(r'"positive_test_cases"\s*:\s*\[([^]]*(?:\{[^}]*\}[^]]*)*)',
                   raw, re.DOTALL)
    result["positive_test_cases"] = extract_objects(pm.group(1)) if pm else []

    # Extract negative test cases
    nm = re.search(r'"negative_test_cases"\s*:\s*\[([^]]*(?:\{[^}]*\}[^]]*)*)',
                   raw, re.DOTALL)
    result["negative_test_cases"] = extract_objects(nm.group(1)) if nm else []

    return result


def call_ollama(page_data: dict) -> dict:
    # Keep only essential fields to minimise prompt tokens
    trimmed = {
        "url":             page_data["url"],
        "title":           page_data["title"],
        "inputs":          page_data["inputs"],
        "textareas":       page_data["textareas"],
        "dropdowns":       page_data["dropdowns"],
        "buttons":         page_data["buttons"],
        "required_fields": page_data["required_fields"],
        "labels":          page_data["labels"][:8],   # cap labels
    }

    prompt  = PROMPT.format(page_json=json.dumps(trimmed, indent=2))
    payload = {
        "model":  MODEL_NAME,
        "prompt": prompt,
        "stream": False,
        "think":  False,          # CRITICAL: disables Qwen3 chain-of-thought
        "options": {
            "temperature":    0.1,
            "top_p":          0.9,
            "num_predict":    4096,   # concise prompt → 4096 is plenty for 5+5
            "repeat_penalty": 1.1,
            "num_ctx":        4096,   # prompt + response window
        },
    }

    _print_step("AI", f"Sending to [{MODEL_NAME}]  (thinking mode OFF) …")
    print(f"         Waiting up to {TIMEOUT_SEC // 60} min …\n")

    t0 = time.time()
    try:
        resp = requests.post(OLLAMA_URL, json=payload, timeout=TIMEOUT_SEC)
        resp.raise_for_status()
    except requests.exceptions.Timeout:
        _die(
            f"Ollama timed out ({TIMEOUT_SEC}s).\n"
            "  → Restart: ollama serve  then run script again.\n"
            "  → Or increase TIMEOUT_SEC at the top of this file."
        )
    except requests.exceptions.ConnectionError:
        _die("Lost connection to Ollama. Run 'ollama serve' in a separate terminal.")
    except requests.exceptions.HTTPError as e:
        _die(f"Ollama HTTP error: {e}")

    elapsed = round(time.time() - t0, 1)
    body    = resp.json()
    raw     = body.get("response", "").strip()

    if not raw:
        print("  [DEBUG] Empty response diagnostics:")
        print(f"          eval_count       : {body.get('eval_count', 'N/A')}")
        print(f"          prompt_eval_count: {body.get('prompt_eval_count', 'N/A')}")
        print(f"          done_reason      : {body.get('done_reason', 'N/A')}")
        _die(
            "Model returned an empty response.\n\n"
            "  Most likely: model name mismatch.\n"
            f"  Run: ollama list  and update MODEL_NAME at top of this script.\n"
            f"  Current value: MODEL_NAME = '{MODEL_NAME}'"
        )

    _ok(f"Response received in {elapsed}s  ·  {len(raw)} chars")

    # Strip Qwen3 <think> blocks (safety net)
    raw = re.sub(r"<think>.*?</think>", "", raw, flags=re.DOTALL).strip()
    # Strip markdown fences
    raw = re.sub(r"^```[a-zA-Z]*\n?", "", raw, flags=re.MULTILINE)
    raw = re.sub(r"```\s*$",          "", raw, flags=re.MULTILINE)
    raw = raw.strip()

    # ── Attempt 1: clean parse ─────────────────────────────
    match = re.search(r"\{.*\}", raw, re.DOTALL)
    if match:
        json_str = match.group()
        try:
            data = json.loads(json_str)
            _ok("JSON parsed cleanly")
        except json.JSONDecodeError:
            # Attempt 2: fix trailing commas
            fixed = re.sub(r",\s*([}\]])", r"\1", json_str)
            try:
                data = json.loads(fixed)
                _ok("JSON parsed after fixing trailing commas")
            except json.JSONDecodeError:
                # Attempt 3: salvage complete test cases from truncated JSON
                _warn("JSON truncated — salvaging complete test cases …")
                data = _salvage_json(raw)
                pos_count = len(data.get("positive_test_cases", []))
                neg_count = len(data.get("negative_test_cases", []))
                if pos_count + neg_count == 0:
                    _die(
                        "Could not recover any test cases from model output.\n\n"
                        "  The response was too truncated to salvage.\n"
                        "  Run the script again — the model output varies each time."
                    )
                _ok(f"Salvaged {pos_count} positive + {neg_count} negative test cases")
    else:
        # Attempt 3 directly: no JSON object found at all
        _warn("No JSON object found — attempting salvage …")
        data = _salvage_json(raw)
        pos_count = len(data.get("positive_test_cases", []))
        neg_count = len(data.get("negative_test_cases", []))
        if pos_count + neg_count == 0:
            print(f"  [DEBUG] Raw output ({len(raw)} chars):\n{raw[:1500]}")
            _die("Could not parse or salvage any test cases from model output.")
        _ok(f"Salvaged {pos_count} positive + {neg_count} negative test cases")

    data.setdefault("positive_test_cases", [])
    data.setdefault("negative_test_cases", [])
    data.setdefault("url",        page_data["url"])
    data.setdefault("page_title", page_data["title"])
    return data


# ══════════════════════════════════════════════════════════════
# DOCX HELPERS
# ══════════════════════════════════════════════════════════════

def _cell_shade(cell, hex_fill: str):
    """Apply background fill to a table cell."""
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd  = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  hex_fill.lstrip("#"))
    tcPr.append(shd)


def _cell_valign(cell, align="center"):
    """Vertical alignment of cell content."""
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    vAlign = OxmlElement("w:vAlign")
    vAlign.set(qn("w:val"), align)
    tcPr.append(vAlign)


def _cell_margins(cell, top=80, bottom=80, left=140, right=140):
    tc    = cell._tc
    tcPr  = tc.get_or_add_tcPr()
    mar   = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"),    str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tcPr.append(mar)


def _set_border(cell, color="D0D5DD", sz=4):
    """Thin border on all sides of a cell."""
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBdr = OxmlElement("w:tcBdr")
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"),   "single")
        el.set(qn("w:sz"),    str(sz))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        tcBdr.append(el)
    tcPr.append(tcBdr)


def _para(doc, text="", bold=False, italic=False,
          size=10, color=None, align=None, space_before=0, space_after=0) -> object:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after  = Pt(space_after)
    if align:
        p.alignment = align
    if text:
        r = p.add_run(text)
        r.bold   = bold
        r.italic = italic
        r.font.size = Pt(size)
        if color:
            r.font.color.rgb = color
    return p


def _h_rule(doc, color="D0D5DD", thickness=4):
    p    = doc.add_paragraph()
    pPr  = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bot  = OxmlElement("w:bottom")
    bot.set(qn("w:val"),   "single")
    bot.set(qn("w:sz"),    str(thickness))
    bot.set(qn("w:space"), "1")
    bot.set(qn("w:color"), color)
    pBdr.append(bot)
    pPr.append(pBdr)
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(2)
    return p


def _make_table(doc, headers: list, rows: list,
                col_widths=None, header_fill="1E3A5F"):
    """
    Build a clean table.
    headers  — list of str
    rows     — list of list of str
    col_widths — list of widths in Twips (1440 twips = 1 inch)
    """
    total_cols = len(headers)
    tbl = doc.add_table(rows=1 + len(rows), cols=total_cols)
    tbl.style    = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT

    # Header row
    hdr_row = tbl.rows[0]
    for i, (cell, txt) in enumerate(zip(hdr_row.cells, headers)):
        _cell_shade(cell, header_fill)
        _cell_margins(cell)
        _cell_valign(cell)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(txt)
        r.bold = True
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        r.font.size = Pt(9.5)
        if col_widths:
            cell.width = Twips(col_widths[i])

    # Data rows
    for ri, row_data in enumerate(rows):
        row = tbl.rows[ri + 1]
        fill = C.ROW_ALT if ri % 2 == 0 else C.WHITE
        for i, (cell, txt) in enumerate(zip(row.cells, row_data)):
            _cell_shade(cell, fill)
            _cell_margins(cell)
            _cell_valign(cell)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(str(txt))
            r.font.size = Pt(10)
            r.font.color.rgb = C.TEXT_DARK
            if col_widths:
                cell.width = Twips(col_widths[i])

    return tbl


def _priority_badge_color(priority: str) -> str:
    p = (priority or "").strip().lower()
    if p == "high":   return C.PRI_HIGH
    if p == "medium": return C.PRI_MED
    if p == "low":    return C.PRI_LOW
    return "888899"


def _severity_badge_color(severity: str) -> str:
    s = (severity or "").strip().lower()
    if s == "critical": return C.PRI_HIGH
    if s == "major":    return C.PRI_MED
    if s == "minor":    return C.PRI_LOW
    return "888899"


# ══════════════════════════════════════════════════════════════
# DOCX SECTIONS
# ══════════════════════════════════════════════════════════════

def _cover_page(doc, test_data: dict, page_data: dict):
    """Full-width branded cover page."""

    # ── Big coloured header band ──────────────────────────
    # We simulate it with a 1-row table spanning the full content width
    tbl = doc.add_table(rows=1, cols=1)
    tbl.style = "Table Grid"
    cell = tbl.cell(0, 0)
    _cell_shade(cell, C.NAVY)
    _cell_margins(cell, top=300, bottom=300, left=300, right=300)

    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("QA TEST CASES REPORT")
    r.bold = True
    r.font.size = Pt(26)
    r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    doc.add_paragraph()

    # ── Subtitle / metadata ──────────────────────────────
    tbl2 = doc.add_table(rows=1, cols=1)
    tbl2.style = "Table Grid"
    c2 = tbl2.cell(0, 0)
    _cell_shade(c2, C.TEAL)
    _cell_margins(c2, top=140, bottom=140, left=200, right=200)
    p2 = c2.paragraphs[0]
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r2 = p2.add_run(
        f"AI-Generated  ·  Ollama + {MODEL_NAME}  ·  100% Local & Offline"
    )
    r2.italic = True
    r2.font.size = Pt(10)
    r2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    doc.add_paragraph()

    # ── Summary card ─────────────────────────────────────
    pos = len(test_data.get("positive_test_cases", []))
    neg = len(test_data.get("negative_test_cases", []))

    _make_table(
        doc,
        headers=["Field", "Value"],
        rows=[
            ["Generated On",  datetime.now().strftime("%A, %d %B %Y   %H:%M:%S")],
            ["Page URL",      test_data.get("url",        page_data["url"])],
            ["Page Title",    test_data.get("page_title", page_data["title"])],
            ["Page Type",     test_data.get("page_type",  "Unknown")],
            ["Summary",       test_data.get("summary",    "—")],
            ["Total Positive", str(pos)],
            ["Total Negative", str(neg)],
            ["Grand Total",    str(pos + neg)],
        ],
        col_widths=[2880, 6120],
        header_fill=C.BLUE,
    )


def _elements_section(doc, page_data: dict):
    """Elements detected table + required fields."""
    _h_rule(doc)

    h = doc.add_heading("Page Elements Detected", level=1)
    h.runs[0].font.color.rgb = C.NAVY_RGB
    h.runs[0].font.size = Pt(14)
    h.paragraph_format.space_before = Pt(6)
    h.paragraph_format.space_after  = Pt(6)

    _make_table(
        doc,
        headers=["Element Type", "Count Detected"],
        rows=[
            ["Input Fields",    len(page_data["inputs"])],
            ["Textareas",       len(page_data["textareas"])],
            ["Dropdowns",       len(page_data["dropdowns"])],
            ["Buttons",         len(page_data["buttons"])],
            ["Labels",          len(page_data["labels"])],
            ["Required Fields", len(page_data["required_fields"])],
            ["Forms",           len(page_data["forms"])],
        ],
        col_widths=[3600, 3600],
        header_fill=C.TEAL,
    )

    if page_data["required_fields"]:
        doc.add_paragraph()
        p = doc.add_paragraph()
        r = p.add_run("Required Fields:  ")
        r.bold = True
        r.font.color.rgb = C.TEAL_RGB
        r.font.size = Pt(10)
        r2 = p.add_run(", ".join(page_data["required_fields"]))
        r2.font.size = Pt(10)
        r2.font.color.rgb = C.TEXT_DARK

    # Input field detail table
    if page_data["inputs"]:
        doc.add_paragraph()
        p = doc.add_paragraph()
        r = p.add_run("Input Field Details")
        r.bold = True
        r.font.color.rgb = C.BLUE_RGB
        r.font.size = Pt(11)

        _make_table(
            doc,
            headers=["Name / ID", "Type", "Placeholder", "Required", "Max Length"],
            rows=[
                [
                    f["name"] or f["id"] or "—",
                    f["type"],
                    f["placeholder"] or "—",
                    "Yes" if f["required"] else "No",
                    f["maxlength"] or "—",
                ]
                for f in page_data["inputs"]
            ],
            col_widths=[2000, 1200, 2400, 1000, 1400],
            header_fill=C.BLUE,
        )


def _tc_card(doc, tc: dict, positive: bool, index: int):
    """
    Render one test case as a structured card:
    ┌─────────── coloured header bar ───────────┐
    │  TC_POS_001 — Title                       │
    └───────────────────────────────────────────┘
    then a 2-column metadata table, then steps,
    then expected result highlighted.
    """
    is_pos   = positive
    pfx      = "POS" if is_pos else "NEG"
    tc_id    = tc.get("id",    f"TC_{pfx}_{index:03d}")
    title    = tc.get("title", "Untitled")
    priority = tc.get("priority", "Medium")
    severity = tc.get("severity", "Major")
    t_type   = tc.get("test_type", "Functional")

    # ── Header bar ────────────────────────────────────────
    hdr_tbl = doc.add_table(rows=1, cols=3)
    hdr_tbl.style = "Table Grid"

    # ID cell
    id_cell = hdr_tbl.cell(0, 0)
    _cell_shade(id_cell, C.GREEN if is_pos else C.RED)
    _cell_margins(id_cell, top=100, bottom=100, left=140, right=80)
    _cell_valign(id_cell)
    p = id_cell.paragraphs[0]
    r = p.add_run(tc_id)
    r.bold = True
    r.font.size = Pt(10)
    r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    id_cell.width = Twips(1500)

    # Title cell
    title_cell = hdr_tbl.cell(0, 1)
    _cell_shade(title_cell, C.GREEN if is_pos else C.RED)
    _cell_margins(title_cell, top=100, bottom=100, left=140, right=140)
    _cell_valign(title_cell)
    p2 = title_cell.paragraphs[0]
    r2 = p2.add_run(title)
    r2.bold = True
    r2.font.size = Pt(10.5)
    r2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    title_cell.width = Twips(5220)

    # Type badge cell
    badge_cell = hdr_tbl.cell(0, 2)
    _cell_shade(badge_cell, C.TEAL)
    _cell_margins(badge_cell, top=100, bottom=100, left=100, right=100)
    _cell_valign(badge_cell)
    p3 = badge_cell.paragraphs[0]
    p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r3 = p3.add_run(t_type.upper())
    r3.bold = True
    r3.font.size = Pt(8)
    r3.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    badge_cell.width = Twips(1280)

    # ── Metadata row: priority | severity | field_tested ──
    meta_tbl = doc.add_table(rows=1, cols=3)
    meta_tbl.style = "Table Grid"

    pri_cell  = meta_tbl.cell(0, 0)
    sev_cell  = meta_tbl.cell(0, 1)
    fld_cell  = meta_tbl.cell(0, 2)

    _cell_shade(pri_cell,  "F0F4F8")
    _cell_shade(sev_cell,  "F0F4F8")
    _cell_shade(fld_cell,  "F0F4F8")
    for cell in (pri_cell, sev_cell, fld_cell):
        _cell_margins(cell, top=70, bottom=70)
        _cell_valign(cell)
        cell.width = Twips(2667)

    for cell, label, value, badge_clr in [
        (pri_cell, "Priority", priority, _priority_badge_color(priority)),
        (sev_cell, "Severity", severity, _severity_badge_color(severity)),
        (fld_cell, "Field Tested", tc.get("field_tested", "—"), C.BLUE),
    ]:
        p = cell.paragraphs[0]
        rl = p.add_run(f"{label}: ")
        rl.bold = True
        rl.font.size = Pt(8.5)
        rl.font.color.rgb = C.TEXT_MID
        rv = p.add_run(value)
        rv.bold = True
        rv.font.size = Pt(8.5)
        rv.font.color.rgb = C.rgb(badge_clr)

    # ── Body table ────────────────────────────────────────
    body_rows = [
        ["Description",   tc.get("description",   "—")],
        ["Preconditions", tc.get("preconditions",  "—")],
        ["Test Data",     tc.get("test_data",      "—")],
    ]
    body_tbl = doc.add_table(rows=len(body_rows), cols=2)
    body_tbl.style = "Table Grid"
    for ri, (label, value) in enumerate(body_rows):
        row = body_tbl.rows[ri]
        label_cell = row.cells[0]
        value_cell = row.cells[1]

        _cell_shade(label_cell, "EFF3F8")
        _cell_shade(value_cell, C.WHITE if ri % 2 == 0 else C.ROW_ALT)
        _cell_margins(label_cell, top=80, bottom=80, left=120, right=80)
        _cell_margins(value_cell, top=80, bottom=80)
        _cell_valign(label_cell)

        label_cell.width = Twips(1800)
        value_cell.width = Twips(6200)

        rl = label_cell.paragraphs[0].add_run(label)
        rl.bold = True
        rl.font.size = Pt(9)
        rl.font.color.rgb = C.BLUE_RGB

        rv = value_cell.paragraphs[0].add_run(str(value))
        rv.font.size = Pt(9.5)
        rv.font.color.rgb = C.TEXT_DARK

    # ── Steps ─────────────────────────────────────────────
    steps = tc.get("steps", [])
    if steps:
        steps_tbl = doc.add_table(rows=1 + len(steps), cols=2)
        steps_tbl.style = "Table Grid"

        # Steps header
        hdr_r = steps_tbl.rows[0]
        for ci, (cell, txt) in enumerate(zip(hdr_r.cells, ["#", "Test Step"])):
            _cell_shade(cell, "EFF3F8")
            _cell_margins(cell, top=70, bottom=70, left=120, right=80)
            r = cell.paragraphs[0].add_run(txt)
            r.bold = True
            r.font.size = Pt(9)
            r.font.color.rgb = C.BLUE_RGB
            cell.width = Twips(580 if ci == 0 else 7420)

        for si, step in enumerate(steps):
            row = steps_tbl.rows[si + 1]
            fill = C.ROW_ALT if si % 2 == 0 else C.WHITE

            num_cell  = row.cells[0]
            step_cell = row.cells[1]
            _cell_shade(num_cell,  fill)
            _cell_shade(step_cell, fill)
            _cell_margins(num_cell,  top=70, bottom=70, left=120, right=80)
            _cell_margins(step_cell, top=70, bottom=70)
            _cell_valign(num_cell)

            num_cell.width  = Twips(580)
            step_cell.width = Twips(7420)

            rn = num_cell.paragraphs[0].add_run(str(si + 1))
            rn.bold = True
            rn.font.size = Pt(9)
            rn.font.color.rgb = C.TEAL_RGB

            rs = step_cell.paragraphs[0].add_run(
                re.sub(r"^\d+[.)]\s*", "", str(step))
            )
            rs.font.size = Pt(9.5)
            rs.font.color.rgb = C.TEXT_DARK

    # ── Expected Result ───────────────────────────────────
    exp_tbl = doc.add_table(rows=1, cols=2)
    exp_tbl.style = "Table Grid"
    label_c = exp_tbl.cell(0, 0)
    value_c = exp_tbl.cell(0, 1)

    fill = C.GREEN_LT if is_pos else C.RED_LT
    _cell_shade(label_c, "EFF3F8")
    _cell_shade(value_c, fill)
    _cell_margins(label_c, top=100, bottom=100, left=120, right=80)
    _cell_margins(value_c, top=100, bottom=100)
    label_c.width = Twips(1800)
    value_c.width = Twips(6200)

    rl = label_c.paragraphs[0].add_run("Expected Result")
    rl.bold = True
    rl.font.size = Pt(9)
    rl.font.color.rgb = C.GREEN_RGB if is_pos else C.RED_RGB

    rv = value_c.paragraphs[0].add_run(tc.get("expected_result", "—"))
    rv.bold = True
    rv.font.size = Pt(9.5)
    rv.font.color.rgb = C.GREEN_RGB if is_pos else C.RED_RGB

    # Breathing room after card
    doc.add_paragraph().paragraph_format.space_after = Pt(6)


def _section_heading(doc, text: str, color: RGBColor, count: int):
    _h_rule(doc, color="1E3A5F", thickness=8)
    doc.add_paragraph()
    h = doc.add_heading(f"{text}  ({count})", level=1)
    h.runs[0].font.color.rgb = color
    h.runs[0].font.size = Pt(15)
    h.paragraph_format.space_before = Pt(4)
    h.paragraph_format.space_after  = Pt(10)


def _summary_stats(doc, pos: int, neg: int):
    _h_rule(doc, color="1E3A5F", thickness=8)
    doc.add_paragraph()
    h = doc.add_heading("Summary Statistics", level=1)
    h.runs[0].font.color.rgb = C.NAVY_RGB
    h.runs[0].font.size = Pt(15)

    _make_table(
        doc,
        headers=["Metric", "Count"],
        rows=[
            ["✅  Positive Test Cases", pos],
            ["❌  Negative Test Cases", neg],
            ["📋  Total Test Cases",   pos + neg],
        ],
        col_widths=[5400, 2700],
        header_fill=C.NAVY,
    )

    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(
        f"Generated by Local AI QA Generator  ·  Ollama + {MODEL_NAME}  ·  "
        + datetime.now().strftime("%d %b %Y")
    )
    r.italic = True
    r.font.color.rgb = C.TEXT_GREY
    r.font.size = Pt(9)


# ══════════════════════════════════════════════════════════════
# STEP 3 — SAVE DOCX
# ══════════════════════════════════════════════════════════════

def save_docx(test_data: dict, page_data: dict, filepath: str):
    doc = Document()

    # Page setup
    for sec in doc.sections:
        sec.top_margin    = Inches(0.75)
        sec.bottom_margin = Inches(0.75)
        sec.left_margin   = Inches(0.9)
        sec.right_margin  = Inches(0.9)

    # ── Cover ──────────────────────────────────────────────
    _cover_page(doc, test_data, page_data)

    # ── Elements ───────────────────────────────────────────
    _elements_section(doc, page_data)

    # ── Positive test cases ────────────────────────────────
    pos = test_data.get("positive_test_cases", [])
    _section_heading(doc, "✅  Positive Test Cases", C.GREEN_RGB, len(pos))
    for i, tc in enumerate(pos, 1):
        _tc_card(doc, tc, positive=True, index=i)

    # ── Negative test cases ────────────────────────────────
    neg = test_data.get("negative_test_cases", [])
    _section_heading(doc, "❌  Negative Test Cases", C.RED_RGB, len(neg))
    for i, tc in enumerate(neg, 1):
        _tc_card(doc, tc, positive=False, index=i)

    # ── Summary ────────────────────────────────────────────
    _summary_stats(doc, len(pos), len(neg))

    doc.save(filepath)
    _ok(f"Saved → {filepath}")


# ══════════════════════════════════════════════════════════════
# CONSOLE HELPERS
# ══════════════════════════════════════════════════════════════

def _print_step(step: str, msg: str):
    print(f"\n  ┌─ {step.upper()} {'─' * max(0, 44 - len(step))}")
    print(f"  │  {msg}")

def _ok(msg: str):
    print(f"  └─ ✓  {msg}")

def _warn(msg: str):
    print(f"  │  ⚠  {msg}")

def _die(msg: str):
    print(f"\n{'═'*62}")
    print(f"  ERROR\n  {msg.strip()}")
    print(f"{'═'*62}\n")
    sys.exit(1)

def _banner():
    print()
    print("  ╔══════════════════════════════════════════════════════╗")
    print("  ║   LOCAL AI QA TEST CASE GENERATOR   v4              ║")
    print("  ║   Playwright  ·  Ollama  ·  qwen  ·  Offline        ║")
    print("  ╚══════════════════════════════════════════════════════╝")
    print()


# ══════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════

def main():
    _banner()

    # 0 — Pre-flight
    check_ollama()

    # Get URL
    print()
    url = input("  Enter page URL\n  > ").strip()
    if not url:
        _die("URL cannot be empty.")
    if not url.startswith(("http://", "https://")):
        url = "https://" + url

    # 1 — Scrape
    _print_step("Step 1 / 3", "Scraping page with headless Chromium")
    t0 = time.time()
    page_data = scrape_page(url)
    elapsed = round(time.time() - t0, 1)

    total = sum([
        len(page_data["inputs"]),
        len(page_data["textareas"]),
        len(page_data["dropdowns"]),
        len(page_data["buttons"]),
    ])
    print(f"  │")
    print(f"  │  Inputs     : {len(page_data['inputs'])}")
    print(f"  │  Textareas  : {len(page_data['textareas'])}")
    print(f"  │  Dropdowns  : {len(page_data['dropdowns'])}")
    print(f"  │  Buttons    : {len(page_data['buttons'])}")
    print(f"  │  Labels     : {len(page_data['labels'])}")
    print(f"  │  Required   : {len(page_data['required_fields'])}")
    _ok(f"Scrape complete in {elapsed}s  ·  {total} interactive elements found")

    if total == 0:
        _warn("No interactive elements found after JS render.")
        _warn("Page may be behind auth. AI will use title + URL context.")

    # 2 — AI
    _print_step("Step 2 / 3", "Generating test cases with AI")
    test_data = call_ollama(page_data)
    pos = len(test_data.get("positive_test_cases", []))
    neg = len(test_data.get("negative_test_cases", []))
    print(f"  │  Positive : {pos}  |  Negative : {neg}  |  Total : {pos + neg}")
    _ok("Test cases generated")

    # 3 — DOCX
    _print_step("Step 3 / 3", "Building DOCX report")
    ts       = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"test_cases_{ts}.docx"
    save_docx(test_data, page_data, filename)

    print()
    print("  ╔══════════════════════════════════════════════════════╗")
    print("  ║   ALL DONE — open your report in Microsoft Word     ║")
    print(f"  ║   {filename:<52}║")
    print("  ╚══════════════════════════════════════════════════════╝")
    print()


if __name__ == "__main__":
    main()