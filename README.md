<div align="center">

# 🤖 AI QA Test Case Generator

### Generate professional QA test cases from any website — in seconds.
### Powered by Ollama + Qwen · 100% Local · Zero Cloud · Zero Cost

<br/>

![Python](https://img.shields.io/badge/Python-3.8%2B-3776AB?style=for-the-badge&logo=python&logoColor=white)
![Playwright](https://img.shields.io/badge/Playwright-Headless%20Chrome-45BA4B?style=for-the-badge&logo=playwright&logoColor=white)
![Ollama](https://img.shields.io/badge/Ollama-Local%20AI-FF6B35?style=for-the-badge)
![Qwen](https://img.shields.io/badge/Qwen-3.5%20%2F%209B-7B2FBE?style=for-the-badge)
![License](https://img.shields.io/badge/License-MIT-green?style=for-the-badge)
![Status](https://img.shields.io/badge/Status-Active-success?style=for-the-badge)

<br/>

```
Enter URL → AI scrapes page → Generates test cases → Saves DOCX report
```

</div>

---

## 📸 What It Does

You give it a URL. It gives you a complete, formatted Word document with positive and negative test cases — ready to hand to your team.

```
https://yourapp.com/login
         ↓
  Headless Chrome visits & renders the page
         ↓
  Extracts: inputs · buttons · dropdowns · labels · forms
         ↓
  Sends page structure to local Qwen AI model
         ↓
  AI generates 5 Positive + 5 Negative test cases
  with Priority · Severity · Steps · Test Data · Expected Results
         ↓
  Saves professional DOCX report to your folder
```

**Works with React, Vue, Angular, and any JavaScript-rendered SPA** — because it uses a real headless browser, not just HTML fetching.

---

## ✨ Features

| Feature | Details |
|---------|---------|
| 🌐 **JS-Rendered Pages** | Playwright headless Chromium renders React/Vue/Angular apps fully |
| 🧠 **Local AI** | Ollama + Qwen3.5 runs 100% on your machine — no API keys ever |
| 📄 **Professional DOCX** | Branded report with coloured cards, tables, priority badges |
| ✅ **Positive Test Cases** | Valid flow testing with real field names from your page |
| ❌ **Negative Test Cases** | SQL injection, XSS, empty fields, wrong format, boundary values |
| 🏷️ **Rich Metadata** | Priority · Severity · Test Type per case |
| 🛡️ **Pre-flight Checks** | Verifies Ollama is running and model is available before scraping |
| 🔧 **JSON Salvage** | Recovers partial test cases even if model output is truncated |
| 💻 **Fully Offline** | No internet needed after setup. Your data never leaves your machine |
| 🆓 **Completely Free** | Open source tools only — zero subscriptions, zero cloud costs |

---

## 📋 DOCX Report Preview

Each generated report contains:

```
┌─────────────────────────────────────────────────────┐
│          QA TEST CASES REPORT                       │
│  AI-Generated · Ollama + qwen3.5:4b · 100% Local   │
├─────────────────────────────────────────────────────┤
│  Report Details                                     │
│  ├─ Page URL     : https://yourapp.com/login        │
│  ├─ Page Type    : Authentication / Login Form      │
│  ├─ Generated On : Monday, 24 March 2026            │
│  └─ Total Cases  : 10 (5 Positive + 5 Negative)    │
├─────────────────────────────────────────────────────┤
│  Page Elements Detected                             │
│  ├─ Input Fields    : 2                             │
│  ├─ Buttons         : 2                             │
│  └─ Labels          : 2                             │
├─────────────────────────────────────────────────────┤
│  ✅ Positive Test Cases (5)                          │
│  ┌──────────────────────────────────────────────┐   │
│  │ TC_POS_001 — Successful Login  [FUNCTIONAL]  │   │
│  ├──────────┬──────────┬──────────────────────  │   │
│  │ HIGH     │ CRITICAL │ Field: email, password │   │
│  ├──────────┴──────────┴──────────────────────  │   │
│  │ Steps:  1. Navigate  2. Enter creds  3. Click│   │
│  │ Expected: Redirect to /dashboard             │   │
│  └──────────────────────────────────────────────┘   │
│  ... 4 more positive cases                          │
├─────────────────────────────────────────────────────┤
│  ❌ Negative Test Cases (5)                          │
│  ... SQL injection, XSS, empty fields, etc.         │
└─────────────────────────────────────────────────────┘
```

---

## 🛠️ Requirements

### System
- Windows 10/11 (tested) · macOS · Linux
- Python **3.8+**
- [Ollama](https://ollama.com) installed
- Qwen model pulled (see setup below)

### Python Packages
```
playwright      — headless browser for JS-rendered pages
python-docx     — generate formatted Word documents
requests        — HTTP calls to Ollama API
```

---

## 🚀 Quick Start

### Step 1 — Clone the repo
```bash
git clone https://github.com/YOUR_USERNAME/ai-qa-test-generator.git
cd ai-qa-test-generator
```

### Step 2 — Install Python dependencies
```bash
pip install playwright python-docx requests
python -m playwright install chromium
```

> ⚠️ On Windows, use `python -m playwright install chromium` — not just `playwright install chromium` (PATH issue)

### Step 3 — Install Ollama
Download from **https://ollama.com/download** and install.

Then pull a Qwen model:
```bash
# Recommended — fast, good quality
ollama pull qwen3.5:4b

# Better quality, needs more RAM (8GB+)
ollama pull qwen3:9b
```

### Step 4 — Run it

Open **two terminals**:

```bash
# Terminal 1 — keep this open the whole time
ollama serve

# Terminal 2 — run the tool
python qa_generator.py
```

Then paste any URL when prompted:
```
  Enter page URL
  > https://yourapp.com/login
```

Your DOCX report appears in the same folder within ~60 seconds.

---

## 📁 Project Structure

```
ai-qa-test-generator/
│
├── qa_generator.py          ← Main script (everything in one file)
├── README.md                ← This file
├── requirements.txt         ← Python dependencies
│
└── test_cases_YYYYMMDD_HHMMSS.docx   ← Generated reports (auto-created)
```

---

## ⚙️ Configuration

Open `qa_generator.py` and edit the config block at the top:

```python
# ══════════════════════════════════════
# CONFIG — only edit this section
# ══════════════════════════════════════
OLLAMA_URL  = "http://localhost:11434/api/generate"
MODEL_NAME  = "qwen3.5:4b"    # ← change to match: ollama list
TIMEOUT_SEC = 300              # ← increase if model is slow
WAIT_MS     = 3500             # ← increase for slow SPA pages
```

### Switching Models

```bash
ollama list                    # see what you have
```

Then update `MODEL_NAME` in the script:

```python
MODEL_NAME = "qwen3:9b"        # higher quality
MODEL_NAME = "qwen3.5:4b"      # faster
MODEL_NAME = "llama3.2:3b"     # alternative
```

---

## 🧪 Good URLs to Test With

These pages work great and are publicly accessible:

| URL | Type |
|-----|------|
| `https://www.saucedemo.com` | Login form |
| `https://demoqa.com/automation-practice-form` | Full registration form |
| `https://httpbin.org/forms/post` | Simple HTML form |
| `https://practicetestautomation.com/practice-test-login/` | Login page |
| `https://www.demoblaze.com` | E-commerce |

---

## 🔧 Troubleshooting

<details>
<summary><b>❌ "Ollama is NOT running"</b></summary>

Open a **new terminal window** and run:
```bash
ollama serve
```
Keep it open. Then run the script again in a different terminal.
</details>

<details>
<summary><b>❌ "Model not found"</b></summary>

```bash
ollama list        # see installed models
ollama pull qwen3.5:4b   # pull if missing
```
Then make sure `MODEL_NAME` in the script matches exactly what `ollama list` shows.
</details>

<details>
<summary><b>❌ playwright not recognised on Windows</b></summary>

```bash
# Wrong ❌
playwright install chromium

# Correct ✅
python -m playwright install chromium
```
</details>

<details>
<summary><b>❌ 0 elements found (blank page)</b></summary>

The page is a JavaScript SPA that needs more render time. Increase `WAIT_MS` in the config:
```python
WAIT_MS = 6000    # wait 6 seconds instead of 3.5
```
</details>

<details>
<summary><b>❌ Ollama times out after 300 seconds</b></summary>

```python
TIMEOUT_SEC = 500    # give it more time
```
Or close other apps to free up RAM/CPU for the model.
</details>

<details>
<summary><b>❌ JSON parse error / truncated output</b></summary>

The script has a built-in salvage system that recovers complete test cases even from partial output. If it still fails, try a faster/smaller model:
```bash
ollama pull qwen3.5:4b
```
And update `MODEL_NAME` accordingly.
</details>

---

## 🗺️ Roadmap — Planned Features

These are features identified for future versions. **Contributions welcome!**

- [ ] **📸 Screenshot + Visual AI** — Send page screenshot to the model alongside HTML for visual-aware test cases
- [ ] **🖼️ Screenshot in DOCX** — Embed page screenshot directly in the report as evidence
- [ ] **🌊 Streaming Output** — Show AI response token-by-token instead of waiting in silence  
- [ ] **🔄 Multi-Page Flow Testing** — Chain multiple URLs into end-to-end user journey test cases
- [ ] **♿ Accessibility Testing** — axe-core WCAG violation detection → auto-generated accessibility test cases
- [ ] **📊 Coverage Gap Report** — Show which form fields have NO test cases written for them
- [ ] **🔁 Auto-Retry on Partial Output** — Detect missing test cases and re-prompt for exactly what's missing
- [ ] **⚙️ config.json** — External config file so non-developers don't need to edit Python
- [ ] **📜 Run History Log** — `runs_log.json` tracking every URL tested, when, and output filename
- [ ] **🔐 Severity Auto-Classification** — Deterministic severity scoring based on field types detected

---

## 🧠 How the AI Integration Works

```
┌─────────────────────────────────────────────┐
│  Playwright scrapes the rendered DOM        │
│  → extracts inputs, buttons, labels, forms  │
└──────────────────┬──────────────────────────┘
                   │ Clean JSON
                   ▼
┌─────────────────────────────────────────────┐
│  Structured prompt sent to Ollama           │
│  → /no_think flag disables Qwen3 reasoning  │
│  → think: false in API payload              │
│  → temperature: 0.1 for consistent output  │
└──────────────────┬──────────────────────────┘
                   │ Raw JSON response
                   ▼
┌─────────────────────────────────────────────┐
│  3-layer JSON parser                        │
│  1. Clean parse                             │
│  2. Trailing comma fix + retry              │
│  3. Salvage: extract complete objects       │
└──────────────────┬──────────────────────────┘
                   │ Structured test cases
                   ▼
┌─────────────────────────────────────────────┐
│  python-docx renders professional report   │
│  → Colour-coded cards per test case        │
│  → Priority / Severity / Type badges       │
│  → Alternating row tables for steps        │
└─────────────────────────────────────────────┘
```

### Why `/no_think` and `"think": false`?
Qwen3 models have a built-in chain-of-thought reasoning mode. Without disabling it, the model spends **all available tokens** on internal reasoning (`<think>...</think>` blocks) and has **zero tokens left** for the actual JSON response. Both flags together ensure the model goes straight to output.

---

## 🤝 Contributing

Pull requests are welcome! Here's how:

```bash
# Fork the repo, then:
git clone https://github.com/YOUR_USERNAME/ai-qa-test-generator.git
cd ai-qa-test-generator

# Create a feature branch
git checkout -b feature/screenshot-support

# Make your changes, then push
git push origin feature/screenshot-support

# Open a Pull Request on GitHub
```

### Contribution Ideas
- Implement any item from the Roadmap above
- Add support for more Ollama models
- Improve the DOCX template design
- Add test coverage for the Python functions
- Support for non-English page scraping

---

## 👤 Author

**Qasim** — SQA Engineer · Automation Specialist  
Built with Python · Playwright · Ollama · Qwen

> *This project was started as a practical tool for automating the boring parts of QA — writing boilerplate test cases. The goal is to let QA engineers focus on thinking, not typing.*

---

## ⭐ If This Helped You

If this project saved you time, give it a **star on GitHub** — it helps others find it.

---

<div align="center">

**Built with ❤️ for the QA community · 100% Local · 100% Free · 100% Open Source**

</div>
