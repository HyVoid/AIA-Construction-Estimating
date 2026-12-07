# AIA Construction Estimating & Job Cost Tracking Excel Template — Bid-to-Budget CSI MasterFormat & SOV Workbook

[![License: Apache 2.0](https://img.shields.io/badge/License-Apache%202.0-blue.svg)](LICENSE)
![Excel Workbook: 8-Tab Offline .xlsx](https://img.shields.io/badge/Excel%20Workbook-8--Tab%20Offline%20.xlsx-1E3A8A.svg)
![Browser Trial: Interactive Workflow Demo](https://img.shields.io/badge/Browser%20Trial-Interactive%20Workflow%20Demo-217346.svg)
![Zero VBA · Native Excel](https://img.shields.io/badge/Native%20Excel-Zero%20VBA%20%C2%B7%20Maintained-0F766E.svg)
![Purchase Terms: One-Time · 30-Day Guarantee](https://img.shields.io/badge/Purchase%20Terms-One--Time%20%C2%B7%2030--Day%20Guarantee-D97706.svg)

<img width="1480" height="826" alt="AIA Construction Estimating and Job Cost Tracking Excel Template Dashboard Preview" src="https://github.com/user-attachments/assets/4e138b9f-9b00-4dd4-8691-64e0fd76eae9" />

**Pricing a construction job looks like a single number—until hidden labor burden, markup math, and site variances quietly erode your margin.**

**AIA Construction Estimating & Job Cost Tracking Excel Workbook** is an **8-tab offline Microsoft Excel system** designed for independent contractors, small-to-medium general contractors, specialty subcontractors, and estimators. It connects **quantity takeoff (QTO)**, **CSI MasterFormat / AIA Schedule of Values (SOV) rollups**, **Labor Burden & O&P margin controls**, and **Estimate-vs-Actual job cost tracking** in one continuous, zero-VBA workbook—without requiring a recurring enterprise ERP subscription.

> **Try the workflow:** [**Open the Interactive Browser Trial →**](https://hyvoid.github.io/AIA-Construction-Estimating/)
> Explore a representative estimating workflow in your browser—testing assemblies, labor burden, and O&P markup-vs-margin math before downloading anything. *This browser experience demonstrates the core estimating logic; it does not include the full 8-tab analysis environment, reusable libraries, or post-award job cost tracking of the Excel workbook.*
>
> **Use the Excel workbook:** [**Get the Full 8-Tab Offline `.xlsx` Workbook on Theseus Workshop →**](https://theseusworkshop.com/l/odfkie?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=aia-construction-cost-tracker)
> Complete unlocked offline Excel workbook with customizable Cost & Assembly Libraries, client-ready AIA/CSI summaries, linked Estimate-vs-Actual cost tracking, and SmartSheet CSV export. *(Commercial offer: one-time purchase with a 30-day money-back guarantee.)*

---

## Browser Demo vs. Full 8-Tab Excel Workbook at a Glance

The interactive browser demo on GitHub Pages is a **limited trial experience** built to help you inspect how assemblies, burdened labor, and markup-vs-margin calculations behave in practice. The **Full 8-Tab Offline Excel Workbook (`.xlsx`)** is the complete, local estimating and post-award job cost tracking tool for live projects.

| Capability / Component | Browser Demo (Trial Experience) | Full 8-Tab Excel Workbook (`.xlsx`) |
| :--- | :---: | :---: |
| **Best For** | Exploring a representative estimating workflow in a browser | Producing client-ready bids and tracking live post-award job costs |
| **Privacy & Offline Use** | Runs in browser session; no signup required | **100% local offline `.xlsx` file**—wage rates, vendor quotes, and margins stay on your device |
| **Save & Reuse Work Across Jobs** | Session-only demonstration (no reusable local database) | Save unlimited project files and reuse custom rate & assembly libraries |
| **Core Estimating Logic (QTO, Burden, O&P)** | Representative interactive calculation flow | Full 8-tab native Excel model (`Project Setup` through `Calculation Engine`) |
| **Customizable `Cost Library` & `Assembly Library`** | Sample demonstration items only | **Fully unlocked**—maintain your own regional wages, material quotes, and trade assemblies |
| **Client- & Lender-Ready AIA / CSI Summary** | Simplified summary view | Structured **`AIA Estimate Summary`** aligned with CSI MasterFormat & AIA G702/G703 SOV |
| **Post-Award Estimate-vs-Actual Control** | — | Linked **`Cost Tracking`** tab comparing approved bid baseline vs. actual field spending |
| **PM Software Handover** | — | Dedicated **`SmartSheet Export`** tab formatted for clean CSV import |
| **Access & License Terms** | Free public trial (Apache 2.0 demo code) | Commercial `.xlsx` workbook · One-time purchase · 30-day money-back guarantee |

👉 [**View Full Specifications & Purchase the 8-Tab Offline `.xlsx` Workbook →**](https://theseusworkshop.com/l/odfkie?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=aia-construction-cost-tracker)

---

## What It Helps You Track

This workbook connects pre-construction estimating decisions directly to post-award financial control across six core problem areas:

| User Question / Operational Problem | What the Workbook Handles | Result or Decision Supported |
| :--- | :--- | :--- |
| **Are my blueprint takeoffs turning into accurate, repeatable job costs?** | Links raw takeoff quantities (SF, LF, CY, EA, Man-Hours) in `Estimate Input` to reusable multi-part trade assemblies in `Assembly Library` and unit rates in `Cost Library`. | Standardized, audit-ready direct cost build-ups without rebuilding formulas for each tender. |
| **Is hidden labor burden quietly shrinking my profit?** | Separates every takeoff line into four independent cost buckets—**Labor, Material, Equipment, and Subcontract**—using burdened labor rates rather than blended lump-sum unit prices. | Immediate visibility into labor-heavy divisions and cost-mix drift before the bid is submitted. |
| **Does my markup actually deliver my target gross margin?** | Isolates Direct Hard Costs, Overhead, Contingency Reserve, Markup %, and **True Gross Margin %** side by side inside `Project Setup` and `Calculation Engine`. | Defensible pricing that avoids confusing cost-based markup with contract-price margin. |
| **How do I present a bid that GCs, commercial owners, and lenders trust?** | Automatically aggregates line items by CSI MasterFormat division into a clean **`AIA Estimate Summary`** structured for AIA G702/G703 Schedule of Values (SOV) workflows. | Credible, transparent proposals that reduce price haggling and streamline progress draw approvals. |
| **Are field costs staying inside the bid after we win the contract?** | Converts the approved estimate directly into a locked **Project Budget Baseline** on `Cost Tracking`, recording actual invoices by matching cost codes. | Real-time **Dollar Variance (\$)**, **Variance (%)**, and **Remaining Budget** visibility to trigger timely corrective action or change orders. |
| **How do I hand off estimate data to project management tools?** | Formats division and line-item summary outputs cleanly in `SmartSheet Export`. | Frictionless CSV export into SmartSheet, Procore, Buildertrend, or similar PM workflows. |

---

## Quick Start Workflow

Designed for contractors and estimators rather than spreadsheet programmers, the workbook keeps input zones separate from calculation logic with **zero VBA macros** and **zero manual formula dragging**:

1. **Configure Project Parameters (`Project Setup`)**
   Enter project metadata, target **Overhead & Profit (O&P)** percentages, and **contingency reserve** once. Every downstream calculation and summary sheet reads from this central control tab.
2. **Enter Takeoff Quantities & Assign Assemblies (`Estimate Input`)**
   Paste quantities from **Bluebeam Revu, PlanSwift, STACK, or PDF drawings** and assign standardized **CSI MasterFormat cost codes** or reusable trade assemblies from `Cost Library` and `Assembly Library`.
3. **Audit Cost Ratios & Review the SOV (`Calculation Engine` & `AIA Estimate Summary`)**
   Inspect **Hard Costs vs. Soft Costs**, the **Labor / Material / Equipment / Subcontract split**, true **Gross Margin %**, and CSI / AIA division rollups before sending your proposal.
4. **Track Actual Job Costs & Export (`Cost Tracking` & `SmartSheet Export`)**
   Once awarded, carry the approved bid baseline straight into `Cost Tracking` without re-typing. Log actual invoices to track **Variance (\$ and %)** and **Remaining Budget**, or export structured rows via `SmartSheet Export`.

> **What you can try in the browser vs. Excel:** You can preview representative calculation logic from **Steps 1–3** (project O&P parameters, sample assemblies, and cost-bucket rollups) in the [**Interactive Browser Trial**](https://hyvoid.github.io/AIA-Construction-Estimating/). Customizing your own reusable `Cost Library` and `Assembly Library`, generating full CSI/AIA summaries, logging post-award `Cost Tracking` actuals (**Step 4**), and exporting CSVs require the **offline 8-tab Excel workbook**.

---

## The Business Logic & Methodology

### The Industry Logic Behind Construction Estimating (and 4 Costly Blind Spots)

> *Profit on a construction job is rarely lost on the last day of closeout; it is usually conceded during bidding when hidden cost components and margin mechanics are blended together.*

Most small construction teams do not struggle because of poor craftsmanship in the field. Margin erosion typically starts inside spreadsheets that look tidy on the surface but miss four foundational rules of commercial construction accounting:

#### 1. The "Markup vs. Gross Margin" Math Gap
- **What happens in practice:** An estimator multiplies direct job costs by `1.20` (a 20% markup), assuming this locks in a 20% gross profit margin.
- **Why the common approach fails:** Markup is calculated on *cost*, while Gross Margin is calculated on *contract price*:
  $$\text{Gross Margin} = \frac{\text{Markup}}{1 + \text{Markup}}$$
- **The consequence:** A **20% markup** only produces a **16.67% gross margin**. In an illustrative **\$500,000** contract scenario, mistaking a 20% markup for a 20% margin leaves your expected gross profit cushion roughly **\$16,667** lighter before mobilization even begins.
- **How this workbook addresses it:** Direct Hard Costs, Overhead, Contingency Reserve, and Target Profit are calculated explicitly—showing **Markup %** and **True Gross Margin %** side by side before a bid leaves your desk.

#### 2. Base Hourly Pay vs. Fully Burdened Labor
- **What happens in practice:** Labor is priced using base paycheck wages (for example, **\$35/hr**) or lumped together with materials into one rough "per square foot" unit rate.
- **Why the common approach fails:** Payroll taxes (FICA), workers' compensation, general liability, PTO, and non-billable setup time raise the true field cost of labor well above base hourly pay (in illustrative terms, a **\$35/hr** wage can easily reach **\$46–\$52/hr** fully burdened). Blended unit prices further hide *which* cost component is distorting the quote.
- **The consequence:** Labor-intensive trades silently bleed margin on every crew hour while the estimator cannot pinpoint whether materials, equipment, or productivity caused the overrun.
- **How this workbook addresses it:** Every takeoff line splits cleanly into four independent cost buckets—**Labor, Material, Equipment, and Subcontract**—so burdened labor rates and abnormal labor ratios surface immediately.

#### 3. The "Bid-to-Job-Site Disconnect"
- **What happens in practice:** A contractor builds an estimate to win the work, archives that file once signed, and tracks job receipts in a separate spreadsheet—or watches the company checking account.
- **Why the common approach fails:** Without a shared cost-code structure linking the approved bid to field invoices, actual spending cannot be compared apples-to-apples against estimated scopes.
- **The consequence:** Trade overruns (such as framing, concrete, or MEP) often remain invisible until a division is significantly over budget—too late to adjust crew plans or issue timely change orders.
- **How this workbook addresses it:** The approved estimate feeds directly into the **Project Budget Baseline** on `Cost Tracking`, exposing **Dollar Variance (\$)**, **Variance (%)**, and **Remaining Budget** as real invoices arrive.

#### 4. The Unstructured Quote Credibility Gap
- **What happens in practice:** A small builder sends a brief 3-line lump-sum estimate assuming the owner only cares about the bottom-line price.
- **Why the common approach fails:** Commercial owners, general contractors, and construction lenders treat unitemized lump sums as rough guesses rather than engineered budgets.
- **The consequence:** Unstructured proposals invite aggressive price pushback during negotiation and slow down monthly progress draw approvals.
- **How this workbook addresses it:** Takeoff entries roll automatically into a structured **`AIA Estimate Summary`** aligned with CSI MasterFormat divisions and AIA G702/G703 Schedule of Values logic.

---

### Worked Example: Catching Labor Drift in a 24,000 SF Warehouse Bid

To illustrate how separated cost buckets improve bidding decisions, consider a hypothetical commercial scenario pricing a **24,000 SF warehouse expansion** using three standardized assemblies from `Assembly Library` (Slab Foundation: 24,000 SF · Structural Steel: 145 Tons · Exterior Masonry: 18,000 SF), with **10% Overhead** applied to Direct Hard Cost and **8% Markup** applied to Direct Cost + Overhead:

| Cost Component | Initial Illustrative Output | Diagnostic Signal Flagged by the Workbook |
| :--- | ---: | :--- |
| **Labor** | **\$462,500** | **32.2% of direct hard cost** (above an illustrative 28%–30% warehouse benchmark) |
| **Material** | \$681,400 | Consistent with current vendor quotes |
| **Equipment** | \$103,800 | In line with planned rental allocation |
| **Subcontract** | \$188,600 | Verified against subcontractor bids |
| **Direct Hard Cost** | **\$1,436,300** | — |
| Overhead (10%) + Compounded Markup (8%) | \$270,024 | Overhead (`$143,630`) + Markup (`$126,394`) |
| **Total Initial Bid** | **\$1,706,324** | Uncompetitive total driven by outdated labor productivity assumptions |

- **In an ordinary flat spreadsheet:** You only see the bottom line (`$1,706,324`). If the bid feels high, you are forced to guess—either losing the tender or arbitrarily trimming profit margin.
- **With structured cost-bucket separation:** Because `AIA Estimate Summary` flags Labor exceeding the 30% direct-cost benchmark, the estimator checks the concrete assembly, spots an outdated crew productivity factor, and updates it in `Assembly Library`.
- **The Illustrative Outcome:** Labor drops by **\$33,600** to **\$428,900** (bringing Direct Hard Cost to **\$1,402,700**), and the compounded bid sharpens to **\$1,666,408**—removing **\$39,916** of accidental padding to strengthen competitiveness **while keeping the target O&P structure intact**.

---

### Why Understanding Estimating Logic Is Easy — But Applying It Manually Breaks Down

Understanding markup math, labor burden, and SOV reporting conceptually is straightforward. The difficulty is keeping **six interlocking variables synchronized** under a real bidding deadline. Updating a single wage rate or inserting two takeoff rows in an ad-hoc spreadsheet frequently leaves downstream `SUM` ranges, overhead formulas, or tracking tabs quietly out of sync—skewing a tender without displaying an obvious Excel error.

| Interacting Factor | What Goes Wrong in a DIY Spreadsheet / Manual Process | How This Workbook Handles It |
| :--- | :--- | :--- |
| **1. Takeoff Quantities ↔ Multi-Part Trade Assemblies** | Waste factors, crew hours, and equipment factors are hardcoded row by row, making revisions slow and inconsistent. | `Estimate Input` expands raw quantities through standardized factors stored centrally in `Assembly Library`. |
| **2. Central Unit Rates ↔ Active Bid Lines** | Updating a burdened wage or material quote requires hunting across multiple tabs, leaving stale rates behind. | `Cost Library` acts as a single source of truth feeding unit rates dynamically into `Calculation Engine`. |
| **3. Hard Cost Buckets ↔ CSI / AIA Divisions** | Blended unit rates hide labor vs. material mix, and manual subtotals break when rows are inserted. | `Calculation Engine` computes Labor, Material, Equipment, and Subcontract independently and aggregates via `SUMIFS()` into `AIA Estimate Summary`. |
| **4. Direct Costs ↔ O&P, Contingency & True Margin** | Applying markup on top of inconsistent subtotals obscures true contract gross margin. | `Project Setup` centralizes Overhead, Contingency, and Markup percentages while surfacing true Gross Margin % transparently. |
| **5. Approved Estimate Codes ↔ Post-Award Field Invoices** | Re-typing winning bids into a separate job-cost spreadsheet breaks cost-code alignment and introduces transcription errors. | `Cost Tracking` pulls approved baseline totals directly from the estimate using the same Cost Breakdown Structure (CBS). |
| **6. Estimate Outputs ↔ External PM Imports** | Cleaning merged headers and nested subtotals for CSV import takes manual reformatting on every project. | `SmartSheet Export` organizes flat, structured rows ready for CSV export into PM platforms. |

---

### Everyday DIY Spreadsheets vs. This Workbook

| Real-World Challenge | Common DIY / Ad-Hoc Spreadsheet Approach | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Starting a new bid under time pressure** | Duplicate an old job file, delete rows manually, and risk leaving orphaned references or broken `SUM` ranges. | Start cleanly from centralized `Cost Library` and `Assembly Library` tables with pre-wired lookups and validation rules. |
| **Auditing cost mix and margin before submission** | Hard costs, labor burden, and markups sit mixed together; catching margin drift requires manual spot-checking. | Separates Labor, Material, Equipment, Subcontract, Overhead, Contingency, and True Gross Margin % automatically in `AIA Estimate Summary`. |
| **Transitioning from signed bid to site tracking** | Rebuild a second tracking workbook from scratch, causing budget baselines and actual invoices to drift apart. | Maintains one shared Cost Breakdown Structure from `Estimate Input` straight into `Cost Tracking` for ongoing variance visibility. |
| **Presenting to GCs, clients, or lenders** | Custom internal tabs require reformatting into a clean Schedule of Values before sharing externally. | Generates structured CSI MasterFormat / AIA-style division summaries ready for proposal review and SOV billing preparation. |
| **Delegating estimating within a small team** | Pricing assumptions live inside one person's spreadsheet habits, causing bid consistency to vary across estimators. | Provides a repeatable 8-tab architecture with separated input and calculation zones so junior estimators or office staff follow one standard workflow. |

---

## Who Uses It & Supported Scenarios

Built for individuals and small-to-medium teams who need structured commercial estimating and job-cost visibility inside a familiar offline Excel environment:

- **Independent Contractors & Small General Contractors (GCs):** Standardize proposals, level subcontractor quotes, and produce clean AIA-style summaries without paying for multi-module cloud ERPs.
- **First-Time & Junior Estimators:** Follow a guided, mistake-resistant estimating structure with built-in CSI MasterFormat assemblies and margin checks.
- **Specialty Subcontractors (Concrete, Framing, MEP, Drywall, Roofing):** Translate blueprint SF/LF/CY takeoffs into crew hours, material yields, burdened labor, and defensible quotes.
- **Custom Home Builders & Residential Remodelers:** Manage finish allowances, scope revisions, and O&P markups cleanly during client budget reviews.
- **Project Managers & Quantity Surveyors (QS):** Preserve consistent CSI/AIA cost coding from tender through Estimate-vs-Actual field cost control.

### Common Supported Trade Scenarios
1. **Residential Custom Homes & Remodels:** Structured Schedule of Values (SOV) updates during client allowance and scope revisions.
2. **MEP Estimating (Mechanical, Electrical, Plumbing, HVAC):** Multi-component assemblies linking conduit/piping runs, fixture counts, crew hours, and rigging equipment.
3. **Concrete Flatwork, Foundations & Civil:** Clean separation of equipment rentals, ready-mix yields, rebar tonnage, and burdened labor rates.
4. **Commercial Tenant Improvement (TI) & Renovations:** Clear isolation of demolition labor, disposal fees, off-hours premiums, and contingency reserves.

> **Clear Scope Boundaries:** This workbook is a focused, offline **construction estimating and job-cost tracking engine** built in native Excel. It is intentionally **not** a multi-user cloud ERP, a double-entry accounting ledger (such as QuickBooks), a payroll processor, or a 3D BIM/CAD drawing viewer.

### Frequently Asked Questions

- **Do I need advanced Excel skills to use this without breaking formulas?**
  No. Input zones are separated from the calculation engine, with zero VBA macros to unblock and zero manual formula dragging. Enter your project parameters, rates, and quantities, and the downstream summaries and tracking sheets recalculate automatically.
- **Can I customize the Cost Codes for CSI MasterFormat or my own trade list?**
  Yes. Both `Cost Library` and `Assembly Library` are fully unlocked in the Excel workbook. You can use 16-division or 50-division CSI MasterFormat codes, AIA G702/G703 SOV categories, or your own internal trade coding.
- **Which spreadsheet versions are supported?**
  The `.xlsx` workbook runs natively on **Microsoft 365, Excel 2021, Excel 2024, and modern WPS Office** on Windows and Mac.
- **What if the workflow does not fit my projects?**
  Purchases on Theseus Workshop include a **30-day no-questions-asked money-back guarantee**, allowing you to evaluate the workbook on a real project without risk.

---

## Technical Details

<details>
<summary><strong>Expand technical reference: 8-Sheet Workbook Architecture, Data Flow, Formula Reference, Validation Rules, Browser Trial Scope & Design Principles</strong></summary>

### 8-Sheet Excel Workbook Architecture

| Worksheet | Purpose | Primary Inputs | Primary Outputs |
| :--- | :--- | :--- | :--- |
| `Project Setup` | Global project configuration | Project metadata, O&P, contingency | Global parameters |
| `Cost Library` | Standard unit cost database | Labor, Material, Equipment rates | Unit cost lookup |
| `Assembly Library` | Reusable work assemblies | Cost codes and quantity factors | Expanded estimate components |
| `Estimate Input` | Quantity takeoff | WBS, Assemblies, Quantities | Raw estimating data |
| `Calculation Engine` | Cost calculations | Quantities and unit costs | Detailed cost calculations |
| `AIA Estimate Summary` | Division reporting | Calculation Engine | Bid & SOV summaries |
| `Cost Tracking` | Estimate vs. Actual | Approved baseline and actual costs | Variance reporting (\$ & %) |
| `SmartSheet Export` | Integration layer | Summary outputs | CSV-compatible export |

#### Data Flow

```text
Project Setup
        │
        ▼
Cost Library
        │
        ▼
Assembly Library
        │
        ▼
Estimate Input
        │
        ▼
Calculation Engine
        │
        ├──────────────► AIA Estimate Summary
        │
        ├──────────────► Cost Tracking
        │
        └──────────────► SmartSheet Export
```

---

### Formula Reference

#### Core Cost Breakdown & Assembly Expansion

```excel
Expanded Quantity = EstimateQty * AssemblyFactor
Labor Cost        = ExpandedQty * LaborRate
Material Cost     = ExpandedQty * MaterialRate
Equipment Cost    = ExpandedQty * EquipmentRate
Direct Cost       = SUM(Labor:Subcontract)
Total Estimate    = DirectCost + Overhead + Markup
```

#### Post-Award Variance Tracking

```excel
Variance          = Actual - Estimate
Variance %        = (Actual - Estimate) / Estimate
Remaining Budget  = Estimate - Actual
```

#### Worksheet-Level Formula Map

| Sheet | Purpose | Core Functions / Patterns |
| :--- | :--- | :--- |
| `Project Setup` | Markup, Contingency & Total Bid parameters | `=DirectCost*Markup%`, `=DirectCost*Contingency%`, `=DirectCost+Markup+Contingency` |
| `Cost Library` | Dynamic & Legacy Lookup | `XLOOKUP()`, `INDEX()+MATCH()`, `IFERROR()` |
| `Assembly Library` | Expanded Qty & Multi-Component Cost | `EstimateQty*QtyFactor`, `ExpandedQty*UnitCost`, `SUMIFS()` |
| `Calculation Engine` | Category & Division Rollups | `Qty*LaborRate`, `Qty*MaterialRate`, `Qty*EquipmentRate`, `SUM()`, `SUMIFS()` |
| `AIA Estimate Summary` | Allocation & Division Totals | `SUMIFS()`, `Category/Total` |
| `Cost Tracking` | Variance & Remaining Budget | `Actual-Estimate`, `(Actual-Estimate)/Estimate`, `Estimate-Actual` |

---

### Input Validation Rules

| Field | Rule | Error Behavior |
| :--- | :--- | :--- |
| Project Name | Cannot be blank | Highlight required field |
| Bid Date | Valid date required | Reject invalid date |
| Cost Code | Must exist in Cost Library | Display lookup error |
| Assembly | Must exist in Assembly Library | Prevent calculation |
| Quantity | Greater than zero | Warning message |
| Labor / Material / Equipment Rate | Non-negative numeric | Ignore invalid value |
| Markup % & Contingency % | Between 0% and 100% | Validation warning |
| Actual Cost | Numeric only | Variance not calculated |
| SmartSheet Export | Required fields populated | Export validation failure |

---

### Browser Trial Implementation Scope

The GitHub Pages deployment (`https://hyvoid.github.io/AIA-Construction-Estimating/`) is a lightweight, client-side interactive trial designed to illustrate how project O&P assumptions, sample assemblies, and separated cost buckets calculate in real time. It intentionally omits local persistent databases (`Cost Library` / `Assembly Library` management), full CSI/AIA print formatting, `Cost Tracking` invoice ledgers, and `SmartSheet Export` CSV generation, all of which live in the offline 8-tab `.xlsx` workbook.

### Design Principles

This workbook focuses on one practical mission: **producing structured construction estimates that remain directly usable for job cost tracking after contract award**—using transparent native Excel formulas, zero VBA macros, and clear input/calculation separation.

</details>

---

## Questions, Feedback & Ongoing Product Updates

This workbook is maintained and improved through practical contractor use and user feedback. You can ask questions, suggest workflow improvements, report bugs, or follow release notes through the links below:

- **Questions & workflow fit:** [Ask about quantity takeoff, cost assemblies, AIA-style bid summaries, Schedule of Values, or budget tracking](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
- **Ideas & improvements:** [Suggest missing cost-control workflows, validation rules, reports, or construction cost structures](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas)
- **Report a bug or formula mismatch:** [Open the AIA construction cost tracker bug report form](https://github.com/HyVoid/aia-construction-cost-tracker-excel/issues/new?template=bug-report.yml)
- **Product updates & changelog:** [Follow maintenance and improvement notes](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)

_Privacy reminder: When reporting a mismatch, identify the affected worksheet, cost code, input type, and expected versus actual result using anonymized or sample figures only. Do not attach live bids, client estimates, subcontractor pricing, wage records, or confidential project documents._

---

## About Theseus Workshop

**Practical industry frameworks, simplified into everyday Excel tools.**

Theseus Workshop turns established business and operational logic into practical, lightweight decision tools. Our focus is to make useful analysis accessible through familiar spreadsheets, with clear workflows and without unnecessary software complexity.

- **Get this tool:** [AIA Construction Estimating & Job Cost Tracking Workbook](https://theseusworkshop.com/l/odfkie?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=aia-construction-cost-tracker)
- **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20about%20section&utm_content=aia-construction-cost-tracker)

### Companion Tools

If your construction workflow spans adjacent estimating, takeoff, or post-award financial stages, explore these related toolkits:

- **[Construction Monthly CVR & Accruals Excel Template (Free · \$0+ PWYW)](https://github.com/HyVoid/construction-cvr-accruals-excel-template)** — Reconcile certified value, unbilled site accruals, variation risk, and EAC profit forecasts at month-end *(also a free offline way to inspect our Excel craftsmanship)*.
- **[Foundation Quantity Takeoff, Rebar BBS & BOQ Toolkit](https://github.com/HyVoid/Foundation-Quantity-Takeoff-BBS-BOQ-Cost-Estimation-Excel-Toolkit)** — Calculate foundation concrete volumes ($m^3$), formwork areas ($m^2$), earthwork quantities, bar bending schedules (BBS), and priced substructure BOQs.
- **[Construction Estimating & BOQ Workbench](https://github.com/HyVoid/construction-estimating)** — Standardize large multi-trade tender BOQ estimating and reusable cost libraries with Procore WBS budget exports.
- **[Construction Project Management & Cash Flow Workbook](https://github.com/HyVoid/construction-project-management-excel)** — Manage change orders, SOV progress billings, retainage holdbacks, subcontractor payables, and rolling cash flow across a project lifecycle.
- **[Residential BOQ Template](https://github.com/HyVoid/residential-boq-template)** — Estimate residential construction costs from BOQ takeoffs and rates while tracking approved budgets against actual spending.

---

## License

The open-source interactive browser trial source code and repository documentation are licensed under the **Apache License 2.0** (see the **[LICENSE](LICENSE)** file for full terms). The offline 8-tab Microsoft Excel (`.xlsx`) workbook is a separate commercial product provided under Theseus Workshop's commercial license upon purchase.

---

## Stay Connected with Theseus Workshop

This workbook is part of a wider collection of practical tools for recurring business decisions. **Theseus Workshop** turns established business and industry logic into straightforward Excel tools that everyday operators can use—without unnecessary software complexity.

If you would like to hear about new tools, practical workflow ideas, and updates from our work, you are welcome to follow along *(completely optional)*:

1. **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)
2. **Read the Journal:** [learn the magic here](https://blog.theseusworkshop.com/)
3. **subscribe to our latest updates:** [let's see what's cool next](https://theseusworkshop.com/subscribe)

Thank you again for being part of **Theseus Workshop**. We hope this workbook makes your construction estimating and job cost tracking clearer, smoother, and more rewarding.
