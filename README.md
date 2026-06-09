# 🥛 Shree Milk Center — Automated Billing System

A fully automated Excel-based milk collection and billing system for **75 farmers** (50 Buffalo + 25 Cow), supporting **morning and evening sessions**, auto-calculated rates, dynamic bills, and one-click PDF export.

---

## 📁 File

| File | Description |
|---|---|
| `MilkCenter_v3.xlsx` | Main workbook — open this every day |

> ⚠️ After downloading, **save as `.xlsm`** (Macro-Enabled) before use. See Setup below.

---

## 🗂️ Sheet Overview

| Sheet | Colour Tab | Purpose |
|---|---|---|
| **DASHBOARD** | Yellow | KPI summary cards + farmer-wise overview |
| **DATA ENTRY** | Navy Blue | Daily data input for all 75 farmers |
| **ALL BILLS** | Red | All 75 print-ready farmer bills in one sheet |
| **PAY SHEET** | Red | Combined payment summary per farmer |
| **FARMERS** | Green | Master list of all 75 farmers |
| **VBA & SETUP** | Gray | Full VBA macro code + setup instructions |

---

## 👨‍🌾 Farmer Categories

| Category | Farmer IDs | Count | Min Rate | Rate Formula |
|---|---|---|---|---|
| 🐃 **Buffalo** | F001 – F050 | 50 | ₹57 / Litre | `MAX(FAT × 8.5, 57)` |
| 🐄 **Cow** | F051 – F075 | 25 | ₹36 / Litre | `MAX((FAT + SNF) × 3.3, 36)` |

- If the calculated rate is **below the minimum**, the minimum rate applies automatically.
- If the calculated rate is **above the minimum**, the higher rate is used.
- The system detects farmer type automatically from the FARMERS master sheet — no manual switching needed.

---

## ⚙️ One-Time Setup (Do This First)

### Step 1 — Save as Macro-Enabled

1. Open `MilkCenter_v3.xlsx`
2. Press **Ctrl + Shift + S** → Save As
3. Change **"Save as type"** to → `Excel Macro-Enabled Workbook (*.xlsm)`
4. Name it `MilkCenter_v3.xlsm` → Click **Save**

### Step 2 — Enable Macros

- When the file opens, click **"Enable Content"** in the yellow security bar
- If no bar appears: `File → Options → Trust Center → Trust Center Settings → Macro Settings → Enable all macros → OK`

### Step 3 — Paste the VBA Code

1. Press **Alt + F11** to open the VBA Editor
2. In the left panel, right-click your workbook name → **Insert → Module**
3. Go to the **VBA & SETUP** sheet in Excel
4. Copy all the code starting from `Option Explicit` to the last `End Sub`
5. Paste it into the blank white area in the VBA Editor
6. Press **Ctrl + S** → Close the editor (**Alt + F11**)

### Step 4 — Add Buttons (Optional but Recommended)

1. Go to **DATA ENTRY** sheet
2. Click **Insert → Shapes → Rounded Rectangle** → draw a button
3. Right-click the shape → **Edit Text** → type the button name
4. Right-click again → **Assign Macro** → select from the list below

| Button Label | Macro Name |
|---|---|
| ➕ Add Entry | `AddEntry` |
| 📋 Generate Bills | `GenerateBills` |
| 📄 Export PDFs | `ExportPDFs` |
| 🖨️ Print All Bills | `PrintAllBills` |
| 📅 Filter by Date | `FilterDateRange` |
| ❌ Clear Filter | `ClearFilter` |
| 🐃 Buffalo Only | `FilterBuffalo` |
| 🐄 Cow Only | `FilterCow` |
| 🔄 Refresh Dashboard | `RefreshDashboard` |

---

## 📝 Daily Usage

### What to Enter in DATA ENTRY

| Column | Label | Action |
|---|---|---|
| A | Date | ✍️ Type (e.g. `01-Apr-2026`) |
| B | Farmer ID | ✍️ Type (e.g. `F001`) |
| C | Farmer Name | ✅ Auto-filled |
| D | Milk Type | ✅ Auto-filled (Buffalo / Cow) |
| E | Morning Qty (L) | ✍️ Type litres |
| F | Morning FAT | ✍️ Type FAT reading |
| G | Morning SNF | ✍️ Type SNF *(required for Cow)* |
| H | Morning Calc Rate | ✅ Auto-calculated |
| I | Morning Eff. Rate ₹ | ✅ Auto-calculated |
| J | Morning Amount ₹ | ✅ Auto-calculated |
| K | Evening Qty (L) | ✍️ Type litres |
| L | Evening FAT | ✍️ Type FAT reading |
| M | Evening SNF | ✍️ Type SNF *(required for Cow)* |
| N | Evening Calc Rate | ✅ Auto-calculated |
| O | Evening Eff. Rate ₹ | ✅ Auto-calculated |
| P | Evening Amount ₹ | ✅ Auto-calculated |

> 💡 Only type in the **white/coloured input columns**. Never type in auto-calculated columns (H, I, J, N, O, P).

### End-of-Period Steps

1. Click **Generate Bills** → ALL BILLS refreshes automatically
2. Click **Export PDFs** → 75 individual PDFs saved to `Desktop\MilkBills75\`
3. Click **Print All Bills** → prints all 75 bills directly to printer

---

## 🧾 Bill Format (ALL BILLS Sheet)

Each farmer gets one bill. Two bills are printed side by side per page.

Each bill shows one **row per date** with Morning and Evening data side by side:

```
Date | M-Qty | M-FAT | M-SNF | M-Rate | M-Amt | E-Qty | E-FAT | E-SNF | E-Rate | E-Amt | Day Total
```

- 🐃 Buffalo bills have a **Navy Blue** header
- 🐄 Cow bills have a **Brown** header
- Totals row: morning subtotal + evening subtotal + grand total
- Net Payable row: weighted average rate ₹/L + total payable amount ₹
- Signature lines for farmer and authorised signatory

---

## 💰 PAY SHEET

Simple 8-column combined summary — one row per farmer:

| S.No | Farmer ID | Name | Village | Type | Total Litres (M+E) | Avg Rate ₹/L | Total Amount ₹ |
|---|---|---|---|---|---|---|---|

- Divided into **Buffalo section** (sub-total) and **Cow section** (sub-total)
- **Grand Total row** at the bottom for the entire centre
- Avg Rate = Total Amount ÷ Total Litres (true weighted average, not simple average)

---

## 📊 Dashboard KPIs

| Card | What It Shows |
|---|---|
| 🐃 Buffalo Milk (L) | Total litres from all buffalo farmers |
| 🐃 Buffalo Payout ₹ | Total amount payable to buffalo farmers |
| 🐄 Cow Milk (L) | Total litres from all cow farmers |
| 🐄 Cow Payout ₹ | Total amount payable to cow farmers |
| 🥛 Total Milk (L) | Combined centre total |
| 💰 Total Payout ₹ | Combined payment total |
| ⚖️ Avg Rate ₹/L | Weighted average rate across all farmers |
| 🧑‍🌾 Active Farmers | Farmers with at least one entry |

---

## 🔧 VBA Macros Reference

| Macro | What It Does |
|---|---|
| `AddEntry` | Jumps to next blank row in DATA ENTRY |
| `GenerateBills` | Forces recalculation and opens ALL BILLS |
| `ExportPDFs` | Exports 75 PDFs to `Desktop\MilkBills75\` |
| `PrintAllBills` | Prints all bills with confirmation prompt |
| `FilterDateRange` | Filters DATA ENTRY to a date range you enter |
| `ClearFilter` | Removes all filters, shows all data |
| `FilterBuffalo` | Shows only Buffalo farmer rows |
| `FilterCow` | Shows only Cow farmer rows |
| `RefreshDashboard` | Recalculates and opens Dashboard |

---

## 🛠️ Troubleshooting

| Problem | Cause | Fix |
|---|---|---|
| Buttons don't respond | File saved as `.xlsx` | Re-save as `.xlsm` and re-paste VBA code |
| Name column shows `#N/A` | Farmer ID typed wrongly | Must be exactly `F001` format (capital F, 3 digits) |
| Rate column shows `""` (blank) | FAT or SNF not entered | Enter FAT (and SNF for Cow farmers) |
| ALL BILLS not updating | Needs recalculation | Click **Generate Bills** or press `Ctrl + Alt + F9` |
| PDFs not saving | Folder not created | PDFs go to `Desktop\MilkBills75\` — folder is auto-created |
| VBA code lost | Saved as `.xlsx` | Re-save as `.xlsm`, re-open VBA editor, re-paste code |
| Wrong rate for Cow farmer | SNF not entered | Cow rate formula requires both FAT and SNF |
| Dashboard shows zeros | No data entered yet | Enter at least one row in DATA ENTRY |

---

## 📐 Rate Calculation Examples

### 🐃 Buffalo Farmer (F001–F050)

```
FAT = 6.5
Calculated Rate = 6.5 × 8.5 = ₹55.25
Effective Rate  = MAX(55.25, 57) = ₹57.00   ← minimum applies

FAT = 7.2
Calculated Rate = 7.2 × 8.5 = ₹61.20
Effective Rate  = MAX(61.20, 57) = ₹61.20   ← higher rate applies
```

### 🐄 Cow Farmer (F051–F075)

```
FAT = 3.5,  SNF = 8.2
Calculated Rate = (3.5 + 8.2) × 3.3 = ₹38.61
Effective Rate  = MAX(38.61, 36) = ₹38.61   ← higher rate applies

FAT = 3.0,  SNF = 7.5
Calculated Rate = (3.0 + 7.5) × 3.3 = ₹34.65
Effective Rate  = MAX(34.65, 36) = ₹36.00   ← minimum applies
```

---

## 📋 Quick Reference Card (Print & Keep)

```
OPEN FILE    → Enable Content → go to DATA ENTRY
ENTER DATA   → Date | Farmer ID | M-Qty | M-FAT | M-SNF | E-Qty | E-FAT | E-SNF
AUTO FILLS   → Name, Type, Calc Rate, Eff Rate, Amount (do not type these)
END OF CYCLE → Generate Bills → Export PDFs → Print All Bills
FILTER VIEW  → Use Buffalo Only / Cow Only / Filter by Date buttons
```

---

*Built for Shree Milk Center | 75 Farmers | Morning & Evening Sessions | Buffalo + Cow*
