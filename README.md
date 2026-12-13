# End-to-End Operations Tracking & Reporting System (MS Excel + VBA)

<div align="center">

![Microsoft Excel](https://img.shields.io/badge/Microsoft%20Excel-Macro%20Workbook%20(.xlsm)-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)
![Pivot Tables](https://img.shields.io/badge/Pivot%20Tables-4-1D4ED8?style=for-the-badge)
![Executives Tracked](https://img.shields.io/badge/Records-141%20Executives-0F766E?style=for-the-badge)

**Operational performance monitoring and sales target tracking system built in Microsoft Excel (`.xlsm`) with dynamic formulas, Pivot Tables, Top/Bottom-5 leaderboards, and VBA automation.**

</div>

---

## 🎯 Business Problem & Objective

Regional sales operations teams often track daily representative quotas manually across disconnected sheets, making it difficult to spot underperforming executives or regional quota gaps early in the week. This Excel system centralizes 5-day sales activity across **141 sales executives** and automatically surfaces quota attainment (`Target Hit %`) and remaining quota shortfall (`Away From Target %`).

---

## 🏗️ Workbook Architecture

The repository delivers [`End-to-End Operations Tracking & Reporting System (MS Excel).xlsm`](./End-to-End%20Operations%20Tracking%20%26%20Reporting%20System%20(MS%20Excel).xlsm), organized into two structured worksheets plus VBA automation (`vbaProject.bin`):

### 1. `RAW DATA` Worksheet (Operational Ledger)
Tracks `141` executive records across Indian regional offices (including **Mumbai, Delhi, Nagpur, Chennai, Pune, Patna, Ranchi, Surat**) with dynamic formula columns:

| Column | Formula / Definition | Purpose |
| :--- | :--- | :--- |
| `Emp Code` | Employee identifier (e.g., `Mum-TCL001`) | Unique rep key |
| `Sales Executive` | Executive full name | Individual attribution |
| `Region` | Assigned sales city / hub | Regional slice filtering |
| `Day1` – `Day5` | Daily unit/sales volume | 5-day operational tracking |
| `Total Sales` | `=SUM(D2:H2)` | Automated 5-day cumulative total |
| `Target` | Baseline weekly target (`500`) | Quota benchmark |
| `Target Hit %` | `=I2/J2` | Quota attainment percentage |
| `Away From Target %` | `=100%-K2` | Remaining gap to hit target |

### 2. `DASHBOARD` Worksheet (Management Leaderboard)
Powered by **4 Pivot Tables** and **3 Pivot Charts**, automatically ranking performance across four executive views:
- **Top 5 Sales Executives by Total Sales** (e.g., Jagdish Chandra: `389`, Rachita Anupam: `385`, Nandu Kumar: `317`)
- **Bottom 5 Sales Executives by Total Sales** (flagging low-attainment outliers for coaching)
- **Top Executives by Target Hit %** (e.g., `77.8%`, `77.0%`)
- **Executives Furthest From Target (`Away From Target %`)** (`58.4%`–`63.4%` gap tracking)

---

## 📁 Repository Structure

```text
End-to-End-Operations-Tracking-Reporting-System-MS-Excel-/
├── End-to-End Operations Tracking & Reporting System (MS Excel).xlsm
└── README.md
```

---

## 🚀 Usage & Safety Note

1. **Clone or download the workbook:**
   ```bash
   git clone https://github.com/Ravisudo/End-to-End-Operations-Tracking-Reporting-System-MS-Excel-.git
   ```
2. **Open in Microsoft Excel (Desktop):**
   - Double-click `End-to-End Operations Tracking & Reporting System (MS Excel).xlsm`.
   - Because this is a macro-enabled workbook (`.xlsm`), inspect macros via `Alt + F11` (Developer → Visual Basic) before enabling macro content in Excel's security bar.
3. **Refresh Reports:**
   - Update `Day1`–`Day5` values in `RAW DATA`, then click **Data → Refresh All** to update all Pivot Tables and dashboard charts.

---

## 👤 Author & Connect

**Ravi Kumar** — AI / ML Engineer & Data Analyst  
- **GitHub:** [@Ravisudo](https://github.com/Ravisudo)
- **LinkedIn:** [linkedin.com/in/ravi-kumar-1217b8321](https://www.linkedin.com/in/ravi-kumar-1217b8321/)
- **Email:** raviyadav96440@gmail.com
