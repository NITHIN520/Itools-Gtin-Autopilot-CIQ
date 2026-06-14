# ⚡ iTools GTIN Automation

> Eliminating manual effort. Zero errors. Maximum speed.

---

## 🎯 What This Does

This automation framework handles the most time-consuming and error-prone tasks in iTools — **completely hands-free**. It reads product data directly from an Excel sheet and performs all operations automatically in the browser, row by row.

| Task | Manual Time | Automated Time |
|------|------------|----------------|
| Adding a GTIN | ~2–3 min/product | ~10 sec/product |
| Removing a GTIN | ~2–3 min/product | ~10 sec/product |
| Updating a GTIN | ~3–4 min/product | ~10 sec/product |
| Splitting merged products | ~5–7 min/product | ~15 sec/product |
| Marking as Irrelevant | ~2–3 min/product | ~10 sec/product |

---

## 🚀 Capabilities

### ➕ GTIN Adding
Automatically reads the **Correct GTIN** from Excel and adds it to the product's General tab in iTools. Verifies the update was successful after saving.

### ➖ GTIN Removal
Reads the **Present GTIN** from Excel, locates the product, clears the GTIN field, saves, and verifies the GTIN no longer appears in search results.

### 🔄 GTIN Updation
Searches by the **Present GTIN**, navigates to the product, replaces it with the **Correct GTIN**, saves, and confirms the new GTIN is live.

### ✂️ Split Merged Products
Before any GTIN operation, the automation detects if a product has **multiple retailers merged together**. If found, it automatically splits them into individual retailer products — a task that previously required careful manual navigation and was a major source of errors.

### 🚫 Mark as Irrelevant
Locates products by Product Number, marks them as **Irrelevant** via the Actions menu, and verifies the operation completed successfully.

---

## 💡 Why This Automation Exists

### The Problem — Manual Processing
- ❌ Each product required **4–7 clicks** minimum
- ❌ Analysts had to switch between Excel and the browser constantly
- ❌ Human errors in GTIN entry caused downstream data quality issues
- ❌ Merged products were often missed before GTIN updates
- ❌ Processing **100 products** could take an entire workday
- ❌ No automatic verification — errors only caught much later

### The Solution — Full Automation
- ✅ Load the Excel file → press one command → walk away
- ✅ Every GTIN is entered exactly as-is from the source data
- ✅ Merged products are **automatically detected and split** before any update
- ✅ Each operation is **verified** immediately after saving
- ✅ Results (success / failed / not found) are written back to the **Comment column** in Excel automatically
- ✅ Processing **100 products** takes minutes, not hours

---

## 📁 Project Structure

```
Playwright/
├── python-tests/                  ← All automation scripts
│   ├── config.py                  ← ⚙️  URLs & cookies (edit this to update auth)
│   ├── conftest.py                ← Shared browser setup
│   ├── test_GTIN_adding.py        ← Add GTIN automation
│   ├── test_GTIN_removal_1.py     ← Remove GTIN automation
│   ├── test_GTIN_updation.py      ← Update GTIN automation
│   ├── test_GTIN_Irrelevent.py    ← Mark Irrelevant automation
│   └── test_GTIN_removal_Candidates.py  ← Remove GTIN + move to Candidate
├── tests/                         ← TypeScript test files (reference)
├── data-test.xlsx                 ← 📊 Input data (Client, Retailer, GTIN, PD NUM)
├── pytest.ini                     ← Test runner config (headed browser)
└── Requirements-to-Run/req        ← Quick-start commands
```

---

## 📊 Excel File Format

The automation reads from `data-test.xlsx` (first sheet). Required columns:

| Column | Description |
|--------|-------------|
| `Client` | Client name |
| `Retailer` | Retailer name |
| `Present GTIN` | Current GTIN on the product |
| `Correct GTIN` | New GTIN to set |
| `PD NUM` | Product Number |
| `Comment` | *(auto-filled by automation)* — result status |

> The `Comment` column is created automatically if it doesn't exist.

---

## ▶️ How to Run

```bash
# 1. Navigate to the project
cd /Users/NithinG/Documents/Playwright

# 2. Activate the Python environment
source .venv/bin/activate

# 3. Run the automation you need
pytest python-tests/test_GTIN_adding.py
pytest python-tests/test_GTIN_removal_1.py
pytest python-tests/test_GTIN_updation.py
pytest python-tests/test_GTIN_Irrelevent.py
pytest python-tests/test_GTIN_removal_Candidates.py

# Run all at once
pytest python-tests/
```

---

## ⚙️ Configuration

All settings are in **one file**: `python-tests/config.py`

```python
# Change the URL
PRODUCTS_URL   = "https://itools-prod.ef.uk.com/www/clientView/products"
CANDIDATES_URL = "https://itools-prod.ef.uk.com/www/clientView/candidates"

# Update cookies when session expires
COOKIES = [
    { "name": "GCP_IAP_UID", "value": "← paste here" },
    { "name": "__Host-GCP_IAP_AUTH_TOKEN_...", "value": "← paste here" },
]
```

**When to update cookies:**
1. Go to `https://itools-prod.ef.uk.com` in Chrome and log in
2. Press `F12` → **Application** → **Cookies**
3. Copy the new values into `config.py`

---

## 🔁 How the Automation Flows

```
Excel Row
    │
    ▼
Select Client & Retailer
    │
    ▼
Enter Product Number / GTIN
    │
    ▼
Product Found?
   ├── NO  → Write "product not found" to Comment column → Next row
   └── YES ▼
       Check Retailers tab
           │
           ▼
       Multiple retailers merged?
          ├── YES → Auto Split → Verify split succeeded
          └── NO  → Continue
               │
               ▼
           Perform GTIN Operation
           (Add / Remove / Update / Mark Irrelevant)
               │
               ▼
           Save & Verify
               │
               ▼
           Write "completed" to Comment column
               │
               ▼
           Next Row
```

---

## 🛠️ Tech Stack

| Tool | Purpose |
|------|---------|
| **Python 3** | Core language |
| **Playwright** | Browser automation |
| **pytest** | Test runner |
| **openpyxl** | Excel read/write |
| **GCP IAP Cookies** | Authentication |

---

*Built to save time, eliminate errors, and speed up resolution — so analysts can focus on what matters.*
