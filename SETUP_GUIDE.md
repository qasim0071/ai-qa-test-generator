# 🤖 Local AI QA Test Case Generator
### Powered by Ollama + qwen3.5:4b — 100% Offline, Zero Cloud, Zero Cost

---

## ✅ What It Does

1. You enter any website URL
2. Script visits and scrapes the page (inputs, textareas, dropdowns, buttons, labels, required fields)
3. Converts the page structure to clean JSON
4. Sends JSON to your local **qwen3.5:4b** model via Ollama
5. AI generates **5+ Positive** and **5+ Negative** test cases
6. Saves everything into a formatted **DOCX report**

All offline. No API keys. No Docker. No database. Pure Python.

---

## 🖥️ Your System (HP Omen 16)

| Component | Spec |
|-----------|------|
| CPU | Intel Core Ultra 7 (AI-native) |
| RAM | 16 GB DDR5 |
| SSD | 1 TB Gen 4 NVMe |
| GPU | NVIDIA RTX 5050 8 GB |
| OS | Windows |

> Your machine is **excellent** for running Ollama + qwen3.5:4b locally.

---

## 📁 Folder Structure

```
qa_test_generator/
│
├── qa_generator.py        ← The only file you need
├── requirements.txt       ← Python dependencies
│
└── (output files auto-created here)
    ├── test_cases_20250604_143021.docx
    ├── test_cases_20250604_151200.docx
    └── ...
```

---

## 🛠️ Setup Guide (Step-by-Step for Windows)

### STEP 1 — Verify Ollama is Installed

Open **PowerShell** or **CMD** and run:

```bash
ollama --version
```

Expected output:
```
ollama version 0.x.x
```

If not installed → Download from: https://ollama.com/download/windows

---

### STEP 2 — Verify qwen3.5:4b is Pulled

```bash
ollama list
```

You should see `qwen3.5:4b` in the list. If not, pull it:

```bash
ollama pull qwen3.5:4b
```

---

### STEP 3 — Create Project Folder

```bash
mkdir C:\qa_test_generator
cd C:\qa_test_generator
```

Copy `qa_generator.py` into this folder.

---

### STEP 4 — Install Python Dependencies

Make sure Python 3.8+ is installed:

```bash
python --version
```

Then install the 4 required libraries:

```bash
pip install requests beautifulsoup4 python-docx lxml
```

That's it. **Only 4 packages.**

| Package | Purpose |
|---------|---------|
| `requests` | Fetch web pages + call Ollama API |
| `beautifulsoup4` | Parse HTML and extract form elements |
| `python-docx` | Create the DOCX report |
| `lxml` | Fast HTML parser (used by BeautifulSoup) |

---

### STEP 5 — Create requirements.txt (optional but good practice)

Create a file named `requirements.txt` with:

```
requests>=2.31.0
beautifulsoup4>=4.12.0
python-docx>=1.1.0
lxml>=4.9.0
```

Install with:

```bash
pip install -r requirements.txt
```

---

## 🚀 How to Run

### Every time you use the tool:

**Terminal 1** — Start Ollama (keep this open):
```bash
ollama serve
```

**Terminal 2** — Run the script:
```bash
cd C:\qa_test_generator
python qa_generator.py
```

Then paste your URL when prompted:
```
Enter the page URL to test
> https://www.saucedemo.com/
```

---

## 🔄 Full Execution Flow

```
╔═══════════════════════════════════════════════════╗
║ [1/3] Scraping page …                             ║
║       ✓ Inputs:     3                             ║
║       ✓ Textareas:  0                             ║
║       ✓ Dropdowns:  0                             ║
║       ✓ Buttons:    1                             ║
║       ✓ Labels:     2                             ║
║       ✓ Required:   2                             ║
║                                                   ║
║ [2/3] Generating test cases with AI …             ║
║       → Calling Ollama model [qwen3.5:4b] …      ║
║       ✓ Positive test cases: 7                    ║
║       ✓ Negative test cases: 8                    ║
║       ✓ Total:               15                   ║
║                                                   ║
║ [3/3] Saving DOCX report …                        ║
║       ✓ Saved: test_cases_20250604_143021.docx   ║
╚═══════════════════════════════════════════════════╝
```

---

## 📝 Example Prompt Sent to qwen3.5:4b

```
You are an expert QA software tester.

Below is a JSON description of a web page structure extracted by an automated scraper.

PAGE STRUCTURE JSON:
{
  "url": "https://www.saucedemo.com/",
  "title": "Swag Labs",
  "inputs": [
    {
      "type": "text",
      "name": "user-name",
      "id": "user-name",
      "placeholder": "Username",
      "required": false,
      ...
    },
    {
      "type": "password",
      "name": "password",
      "id": "password",
      "placeholder": "Password",
      "required": false,
      ...
    }
  ],
  "buttons": [
    {"text": "Login", "type": "submit", ...}
  ],
  ...
}

Generate at least 5 positive and 5 negative test cases.
Return ONLY valid JSON in the specified format.
```

---

## 📄 DOCX Output Structure

Your generated DOCX file contains:

```
QA Test Cases Report
AI-Generated • Powered by Ollama + qwen3.5:4b

Report Details
  Generated On: Monday, 04 June 2025  14:30:21
  Page URL:     https://www.saucedemo.com/
  Page Title:   Swag Labs
  Page Type:    Login Form
  Summary:      Login page with username and password fields

Page Elements Detected
  Element          | Count
  Input Fields     | 2
  Textareas        | 0
  Dropdowns        | 0
  Buttons          | 1
  Labels           | 2
  Required Fields  | 0

✅ Positive Test Cases (7)
  ┌─────────────────────────────────────────────┐
  │ TC_POS_001 — Valid Login with Correct Creds │
  ├─────────────────────────────────────────────┤
  │ Description: Verify user can login          │
  │ Field Tested: user-name, password           │
  │ Steps:                                      │
  │   1. Navigate to the login page             │
  │   2. Enter "standard_user" in username      │
  │   3. Enter "secret_sauce" in password       │
  │   4. Click the Login button                 │
  │ Expected Result: User is redirected to      │
  │   /inventory.html with products visible     │
  └─────────────────────────────────────────────┘
  ... (6 more positive cases)

❌ Negative Test Cases (8)
  ... (8 negative cases covering empty fields,
       wrong passwords, SQL injection, etc.)

Summary Statistics
  Positive Test Cases | 7
  Negative Test Cases | 8
  Total Test Cases    | 15
```

---

## ⚠️ Troubleshooting

| Problem | Fix |
|---------|-----|
| `Cannot reach Ollama at localhost:11434` | Run `ollama serve` in a separate terminal |
| `qwen3.5:4b not found` | Run `ollama pull qwen3.5:4b` |
| Script times out | Normal for first run (model loading). Wait up to 90 s. |
| Page has no elements | Some pages need JavaScript. Try a different URL. |
| `ModuleNotFoundError` | Run `pip install requests beautifulsoup4 python-docx lxml` |
| JavaScript-heavy pages | The scraper uses static HTML. JS-rendered content needs Selenium (advanced). |

---

## 💡 Good URLs to Test With

These pages are static and work great:

```
https://www.saucedemo.com/               ← Login form
https://demoqa.com/automation-practice-form  ← Registration form
https://httpbin.org/forms/post           ← Simple HTML form
https://www.w3schools.com/html/html_forms.asp ← Form examples
https://contact.example.com             ← Contact form (any)
```

---

## 🔧 Customisation (Optional)

Change these constants at the top of `qa_generator.py`:

```python
OLLAMA_URL  = "http://localhost:11434/api/generate"
MODEL_NAME  = "qwen3.5:4b"     # ← swap model here
TIMEOUT_SEC = 180               # ← increase if your machine is slow
```

---

*Built for Windows · Python 3.8+ · Ollama · qwen3.5:4b · 100% Local & Free*
