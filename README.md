# Retail and Maquila Inventory Ledger: Multi-Store Inventory, Bulk-to-SKU Breakdown & COGS Excel Template

<img width="1113" height="790" alt="Retail and Maquila Inventory Ledger Dashboard" src="https://github.com/user-attachments/assets/7b862acf-11a5-487b-a113-bab627c483f0" />

[![License: Apache 2.0](https://img.shields.io/badge/License-Apache%202.0-blue.svg)](LICENSE)
![Excel: Microsoft 365 | 2021+](https://img.shields.io/badge/Microsoft%20Excel-365%20%7C%202021%2B-217346)
![Tool: Multi-Store Inventory & COGS Ledger](https://img.shields.io/badge/Tool-Multi--Store%20Inventory%20%26%20COGS%20Ledger-orange)

An **event-driven Multi-Store Inventory Management, Maquila Bulk-to-SKU Breakdown, and COGS Valuation Excel Workbook (`.xlsx`)** built for small business owners, retail store managers, apparel and contract-manufacturing (maquila) planners, warehouse supervisors, and eCommerce operations analysts. It connects **bulk supplier receiving**, **maquila production sorting (`Style-Color-Size` SKU matrices)**, **warehouse-to-store transfers**, **POS sales**, and **categorized shrinkage (*merma*)** inside one structured, macro-free spreadsheet—reconstructing real-time warehouse and store balances, inventory asset value, and replenishment priorities from immutable operational logs.

**Try the workflow:** [Open the Interactive Browser Trial Experience](https://hyvoid.github.io/Multi-Store-Inventory-Ledger/). Explore a representative event-driven inventory and multi-store KPI workflow in your browser to see how receiving, transfers, sales, and shrinkage roll up into stock balances. This browser trial demonstrates the problem-solving process; it does not include the full offline Excel workbook, multi-location matrix capacity, or permanent local archiving.

**Use the Excel workbench:** [Get the Retail & Maquila Inventory Ledger Excel Workbook (`.xlsx`)](https://www.theseusworkshop.com/l/zllojx?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=multistore-retail-maquila-inventory). Run recurring multi-store inventory control, bulk-to-unit reconciliation, and COGS valuation locally on your own POS and warehouse exports while keeping commercial data offline.

---

## Browser Demo vs. Excel Workbook at a Glance

The **Browser Demo** (hosted via GitHub Pages) is a lightweight trial experience that demonstrates how an event-driven inventory ledger tracks stock movements across a central warehouse and retail branches before you adopt the spreadsheet. The **Excel Workbook (`.xlsx`)** is the complete offline operational tool separating master parameters, five operational event logs, dynamic warehouse and store array engines, and an executive KPI dashboard.

| Capability / Component | Browser Demo (Trial Experience) | Excel Workbook (`.xlsx`) |
| :--- | :---: | :---: |
| **Best For** | Exploring event-driven inventory tracking and multi-store KPIs with sample records | Running ongoing daily receiving, maquila breakdown, store transfers, and COGS tracking locally |
| **Access & Format** | Free browser walkthrough (no installation or account required) | Local Microsoft Excel `.xlsx` workbook (available via [Theseus Workshop](https://www.theseusworkshop.com/l/zllojx?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=multistore-retail-maquila-inventory)) |
| **Privacy & Offline Use** | Runs in a web browser; use synthetic test figures only | Runs fully offline on your local drive; unit costs, POS exports, and store balances stay in your own files |
| **Save & Permanent Operational Archive** | Session-based trial only | Save unlimited local records and preserve an immutable transaction audit trail across periods |
| **Centralized Parameters & SKU Master** | Representative sample items | Dedicated `Parameters` setup defining warehouses, store IDs, waste reasons, `Style-Color-Size` SKUs, and standard unit costs |
| **Five Event-Driven Operational Logs** | Simplified preview | Structured intake tables for Bulk Receiving, Production & SKU Breakdown, Shrinkage (*Merma*), Store Transfers, and POS Sales |
| **Dynamic Multi-Store Matrix Expansion** | Fixed sample branches | Automatic cross-tabulation (`UNIQUE`, `FILTER`, `TRANSPOSE`) expanding as new stores or SKUs are added—no extra tabs per branch |
| **Real-Time COGS & Inventory Valuation** | Basic summary view | Links `XLOOKUP()` standard unit costs directly to live stock movements for total asset value and COGS |
| **Cross-Store Safety Stock & Rebalance View** | Representative alert preview | Evaluates combined central warehouse and branch balances to distinguish transfer opportunities from true supplier PO needs |
| **Formula Transparency & Macro-Free Design** | Fixed web interface | Inspectable native modern Excel formulas (`XLOOKUP`, `UNIQUE`, `FILTER`, `TRANSPOSE`, `SUMIFS`); zero VBA macros |

*Note: Current pricing, licensing, and delivery details for the Excel workbook are listed on the [official product page](https://www.theseusworkshop.com/l/zllojx?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=multistore-retail-maquila-inventory).*

---

## What It Helps You Track

Manually overwriting static stock numbers across disconnected sheets erases transaction history and hides where inventory went. This ledger reconstructs stock positions from daily operational events across six core dimensions:

| User Question / Retail & Warehouse Pain Point | What the Workbook Handles | Result or Decision Supported |
| :--- | :--- | :--- |
| **How much usable stock actually sits in our central warehouse?** | Nets bulk receiving and production breakdown outputs against outbound store transfers and logged waste in real time. | Exposes **Net Available Warehouse Stock**, inbound receiving volume, and bulk-to-unit conversion accuracy. |
| **How many units of each SKU are sitting across every retail branch?** | Aggregates transfers, sales, and store-level events into a dynamic multi-store matrix (`UNIQUE` / `TRANSPOSE` / `SUMIFS`) without adding separate tabs per store. | Delivers **Store-Level On-Hand Units**, inter-store transfer balances, and regional stock distribution in one view. |
| **How do we reconcile bulk maquila cartons into individual `Style-Color-Size` SKUs?** | Generates standardized composite SKU keys (`Model-Color-Size`) and ties bulk receiving estimates (`Box Qty` $\times$ `Pieces per Box`) to sorted production outputs. | Isolates bulk unpacking variances, supplier short-shipments, and maquila production defects before they vanish into inventory totals. |
| **What is our real-time inventory asset value and COGS?** | Locks standard unit costs in the SKU master table and binds them dynamically to movement and balance engines via `XLOOKUP()`. | Calculates **Total Inventory Asset Value**, **Real-Time COGS**, and gross margin visibility without waiting for month-end manual valuation. |
| **Where are we losing stock to theft, damage, or production waste (*merma*)?** | Records inventory loss continuously in a dedicated shrinkage log categorized by operational root cause (production defects, transit damage, retail theft). | Tracks **Shrinkage Rate (%)**, financial loss by cause, and cycle-count variance separately from real customer sales. |
| **Should we order more from suppliers or transfer stock between branches?** | Compares combined warehouse plus retail store balances and POS sell-through speed against safety-stock thresholds. | Surfaces **Low-Stock Reorder Triggers**, **Overstock / Dead Stock** exposure, and **Cross-Store Redistribution** opportunities before issuing new POs. |

---

## Quick Start Workflow

Data flows strictly in one direction—**Configuration -> Operational Events -> Dynamic Calculation Engines -> Management Dashboard**—so you can maintain multi-store control in four steps:

### Step 1: Configure Master Parameters, Stores & SKU Unit Costs (`Parameters`)

During one-time setup, enter your central warehouse and retail store IDs, custom shrinkage (*merma*) categories, product models/colors/sizes (forming standardized `Model-Color-Size` SKU keys), standard unit costs, and safety-stock thresholds. Whenever you launch a new SKU or open a new store, simply append it to the master tables.

### Step 2: Log or Paste Operational Events (`Event Input Tables`)

Paste raw POS sales exports (e.g., Shopify, Square, Lightspeed, or legacy POS CSVs) and record daily warehouse activity into the five structured event tables:

1. **Bulk Receiving Log** (inbound boxes/cartons and pieces per box)
2. **Production & SKU Breakdown** (sorting bulk lots into sellable `Style-Color-Size` SKUs)
3. **Shrinkage & Waste (*Merma*)** (categorized production defects, transit damage, or loss)
4. **Warehouse-to-Store Transfers** (outbound shipments moving stock to branches)
5. **POS Sales & Fulfillment** (actual unit sales by store and SKU)

### Step 3: Review Dynamic Stock Balances, Matrix & Executive KPIs (`Calculation Engines` & `Dashboard`)

With Excel calculation set to **Automatic**, inspect the calculated layers:

* **Warehouse Inventory Array Engine & Retail Store Matrix Engine:** Verify live SKU balances across the central warehouse and every active branch.
* **Management Dashboard:** Review automated KPI cards, safety-stock and inventory health flags, fast-moving vs. slow-moving sell-through rankings, categorized shrinkage loss, and total financial valuation / COGS.

### Step 4: Act on Rebalancing or Reordering & Archive Locally

Use the cross-store view to transfer slow-moving units from overstocked branches to high-demand stores before sending cash to suppliers for new POs, and save dated local copies of the workbook to maintain an auditable operational archive.

> **Browser Demo vs. Full Excel Scope:** You can test a simplified version of Steps 2–3 with sample data in the [Interactive Browser Trial Experience](https://hyvoid.github.io/Multi-Store-Inventory-Ledger/). Maintaining your own master SKU/store directory, pasting ongoing POS and warehouse logs, expanding the multi-store matrix dynamically, and archiving offline operational history require the [Excel Workbook (`.xlsx`)](https://www.theseusworkshop.com/l/zllojx?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=multistore-retail-maquila-inventory).

---

## The Business Logic & Methodology

### The Industry Logic Behind Event-Driven Retail & Maquila Ledgers (and 4 Costly Blind Spots)

> **Core Principle:** Inventory accuracy cannot be maintained by typing new numbers over yesterday's stock counts. Reliable stock control requires recording every physical movement as an **immutable operational event** so warehouse balances, store inventories, shrinkage, and COGS reconcile mathematically from the same transaction history.

Growing retail and apparel businesses repeatedly encounter four costly blind spots when managing stock in conventional overwrite spreadsheets:

#### 1. The "Cell Overwrite" Blind Spot (Erasing Audit History)

* **What happens in practice:** Staff update a stock sheet by typing `8` over yesterday's `12` whenever a physical shelf count disagrees with the spreadsheet.
* **Why the common approach fails:** Overwriting balances destroys the movement trail—making it impossible to tell whether the missing 4 units were sold, transferred to another store, damaged in transit, or stolen.
* **The consequence:** Phantom inventory persists cycle after cycle, and managers lose trust in spreadsheet numbers.
* **How this workbook addresses it:** Every physical event (receiving, breakdown, transfer, sale, waste) is appended as its own timestamped row, and balances are computed dynamically via `SUMIFS()` from the event ledger.

#### 2. The "Multi-Store Replenishment" Blind Spot (Wasted Working Capital)

* **What happens in practice:** *Illustrative example:* A buyer checks the central warehouse tab, sees `SKU MD-01` has only **18 units left**, and immediately places a 500-unit supplier reorder.
* **Why the common approach fails:** Evaluating central warehouse stock in isolation ignores units already sitting on branch shelves. In this illustrative case, 60 units were transferred out yesterday and **42 units remain unsold across retail stores**—meaning company-wide inventory is actually **60 units** ($18 + 42 = 60$).
* **The consequence:** Cash gets locked into redundant supplier POs and excess storage while overstocked branches sit untouched.
* **How this workbook addresses it:** The **Retail Store Matrix Engine** consolidates central warehouse and branch balances side by side so managers spot inter-store transfer opportunities before committing new purchasing cash.

#### 3. The "Silent Bulk-to-SKU Breakdown Loss" Blind Spot (*Merma* Erosion)

* **What happens in practice:** *Illustrative example:* An apparel or maquila operation receives **10 master cartons** expected to yield **1,000 retail units**. During unpacking and sorting by size and color, **35 units** are found defective or short-shipped, and staff simply type `965` into the finished-goods sheet.
* **Why the common approach fails:** Recording only net usable output hides the $3.5\%$ receiving/production shortfall instead of reconciling bulk input against individual SKU output.
* **The consequence:** Unclaimed supplier credits and recurring factory defects silently inflate effective COGS and erode net margin.
* **How this workbook addresses it:** Separating **Bulk Receiving** (`Box Qty` $\times$ `Pieces per Box`), **Production & SKU Breakdown**, and **Shrinkage & Waste (*Merma*)** exposes breakdown variances explicitly for supplier claims and quality control.

#### 4. The "Shrinkage Disguised as Sales" Blind Spot (Flawed Reordering)

* **What happens in practice:** *Illustrative example:* Twenty units are crushed in transit or lost to store theft, and a physical count adjusts the stock balance downward by 20 units.
* **Why the common approach fails:** In a balance-overwrite spreadsheet, any unexplained drop in inventory looks identical to customer depletion.
* **The consequence:** Planners mistake high-shrinkage items for fast-moving bestsellers and spend purchasing capital restocking high-loss SKUs.
* **How this workbook addresses it:** Separating **POS Sales & Fulfillment** from categorized **Shrinkage & Waste (*Merma*)** ensures replenishment triggers reflect genuine customer velocity rather than theft or damage.

### Why Understanding Event-Driven Inventory Is Easy — But Applying It Yourself Breaks Down

Conceptually, $\text{Ending Stock} = \text{Production/Receipts} - \text{Transfers} - \text{Waste} - \text{Sales}$ is simple arithmetic. Maintaining that logic across multiple retail branches and `Style-Color-Size` matrices inside a homemade spreadsheet breaks down because six operational variables constantly interact:

| Interacting Factor | What Goes Wrong in a DIY Spreadsheet / Manual Process | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Adding New Retail Branches** | Opening Store #4 or a seasonal pop-up forces duplicating worksheet tabs and manually editing cross-sheet `SUM` formulas, introducing `#REF!` breaks. | Uses `UNIQUE()`, `FILTER()`, and `TRANSPOSE()` to expand the **Retail Store Matrix Engine** automatically whenever a new store ID is added in `Parameters`. |
| **Style-Color-Size SKU Consistency** | Typing inconsistent product names (`Red-M` vs. `RED_Med`) splits one physical item across multiple rows and breaks lookup totals. | Generates standardized primary SKU keys (`Model & "-" & Color & "-" & Size`) and enforces foreign-key validation against `Parameters` / Master Data. |
| **Reconciling Bulk Cartons vs. Unit SKUs** | Mixing carton counts and individual retail units in the same ledger creates severe quantity distortions during maquila unpacking. | Separates **Bulk Receiving** (`Box Qty` $\times$ `Pieces per Box`) from **Production & SKU Breakdown** before units flow into warehouse availability. |
| **Separating Shrinkage from Sales Velocity** | Lumping damaged or stolen units into manual inventory adjustments inflates apparent sell-through rates and skews reorder alerts. | Logs waste in its own categorized event table (`Shrinkage & Waste (Merma)`) so sales velocity and loss valuation stay cleanly separated. |
| **Negative Stock & Typo Prevention** | Entering negative sales quantities or unregistered store/waste codes silently reverses stock math or drops records from `SUMIFS` summaries. | Restricts transfer and sales quantities to positive integers and enforces master-table validation on SKUs, Store IDs, and Waste Types. |
| **Linking Live Physical Stock to COGS Valuation** | Keeping standard unit costs in a separate finance sheet causes month-end valuation delays whenever stock balances move. | Binds standard unit costs dynamically via `XLOOKUP()` to live transaction and balance engines to output real-time inventory value and COGS. |

### Everyday DIY Spreadsheets vs. This Workbook

An organized operator can track a single small storeroom in a basic spreadsheet. Once bulk maquila breakdown, multiple retail branches, and shrinkage auditing enter the picture, the practical differences become clear:

| Real-World Challenge | Common DIY / Manual Stock Spreadsheet | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Tracking Stock History & Variances** | Overwriting cell balances erases movement history and turns cycle-count discrepancies into guesswork. | Preserves every receiving, breakdown, transfer, sale, and waste entry as an auditable event row driving calculated balances. |
| **Scaling Across Retail Locations** | Adding a new branch means duplicating tabs and manually repairing cross-sheet summary links. | Expands the multi-store SKU matrix dynamically from `Parameters` using native modern Excel array functions. |
| **Evaluating Multi-Store Reorder Needs** | Buyers reorder from central warehouse balances alone while excess units sit unsold in other branches. | Displays central warehouse stock alongside branch-by-branch shelf counts to surface transfer opportunities before external POs. |
| **Valuation, Shrinkage & Routine Reporting** | Reconciling POS CSVs, waste tallies, and unit-cost sheets takes hours of manual cleanup at month-end. | Connects operational event tables directly to COGS valuation, shrinkage tracking, and the Management Dashboard—while leaving physical counts, supplier claims, and purchasing approvals under your team's control. |

---

## Who Uses It & Supported Scenarios

### Intended Users

* **Retail Store Managers & Multi-Branch Operators:** Monitor shelf counts across branches in one matrix and rebalance slow-moving stock between stores before ordering more inventory.
* **Apparel, Footwear & Maquila Production Planners:** Track bulk receiving (cartons, lots, rolls) through sorting and assembly into individual `Style-Color-Size` sellable SKUs while capturing breakdown waste (*merma*).
* **Warehouse Supervisors:** Replace ad-hoc clipboard tallies with a structured operational log tracking inbound receipts, outbound transfers, cycle-count variances, and categorized damage/loss.
* **eCommerce & POS Operations Analysts:** Paste CSV sales exports from Shopify, Square, Lightspeed, or legacy POS systems into standardized event tables for ongoing KPI and sell-through tracking.
* **Small Business Owners:** Gain structured visibility over multi-store stock routing, inventory asset value, and COGS inside Microsoft Excel without adopting heavyweight ERP software.

### Supported Scenarios

* **Multi-Store Expansion (1 to 10+ Locations):** Scaling beyond a single storeroom without multiplying fragile store-specific worksheet tabs.
* **Garment, Footwear & Maquila Bulk Unpacking:** Reconciling bulk inbound shipments and contract-manufacturing sorting yields against retail SKU sales.
* **Peak-Season Inventory Monitoring:** Tracking fast-moving winners, low-stock alerts, and branch transfer options quickly during high-volume promotional periods.
* **Continuous Shrinkage (*Merma*) Control:** Tracking production defects, transit damage, and store loss by root cause alongside their dollar impact.

### Scope Boundaries & Limitations

This workbook is an **offline event-driven inventory ledger, multi-store matrix, and COGS decision-support workbook** in Microsoft Excel. Out of the box, it is **not** intended as:

* A live enterprise database or Warehouse Management System (WMS) supporting real-time hardware barcode-gun API locking or concurrent multi-terminal POS checkout syncing.
* A statutory general ledger (GL), tax accounting suite, or FIFO/LIFO lot-level serial-number valuation sub-ledger (valuation uses standard unit costs maintained in the SKU master table).
* A live API connector to Shopify, Square, or Lightspeed (POS sales and warehouse logs are entered or pasted periodically into the event tables).
* **Excel Version Requirement:** Uses modern Excel dynamic-array functions (`XLOOKUP()`, `UNIQUE()`, `FILTER()`, `TRANSPOSE()`, `SUMIFS()`). Requires **Microsoft 365** or **Excel 2021+ / Excel 2024** (desktop or Excel for the Web); Excel 2016, Excel 2019, and earlier versions without dynamic-array support are not compatible.

---

## Technical Details

<details>
<summary><strong>For technical reviewers, Excel practitioners, and supply chain analysts</strong></summary>

### Ledger Data Architecture

The workbook enforces strict separation between master configuration, operational event inputs, dynamic calculation engines, and management reporting. Data flows strictly in one direction: **Configuration -> Business Events -> Inventory Engines -> Dashboard**.

```text
Parameters & Product Master Data
        │
        ▼
──────────────────────────────────────
Operational Event Data Ingestion
──────────────────────────────────────
  • Bulk Receiving Log
  • Production & SKU Breakdown
  • Shrinkage & Waste (Merma)
  • Warehouse-to-Store Transfers
  • POS Sales & Fulfillment
        │
        ▼
──────────────────────────────────────
Dynamic Calculation Engines
──────────────────────────────────────
  • Warehouse Inventory Array Engine
  • Retail Store Matrix Engine
        │
        ▼
──────────────────────────────────────
Management Dashboard UI
──────────────────────────────────────
  • Automated KPI Cards
  • Safety Stock & Inventory Health
  • Omnichannel Sales Performance
  • Financial Valuation & COGS
```

### Browser Trial Architecture vs. Excel Workbook

The GitHub Pages trial (`https://hyvoid.github.io/Multi-Store-Inventory-Ledger/`) provides a client-side interactive demonstration of the event-driven inventory ledger and multi-store KPI view on sample records. It does not replicate the full Excel workbook's master-data tables, dynamic `UNIQUE`/`FILTER`/`TRANSPOSE` store matrix expansion, ongoing POS CSV ingestion, or permanent offline `.xlsx` archiving.

### Formula Reference (Excel Engine)

* **Standardized SKU Generation:** `Model & "-" & Color & "-" & Size` (generates consistent unique primary keys across apparel/retail matrices)
* **Standard Cost Binding:** `XLOOKUP()` (links standard unit cost from the master table directly to transactions and balances)
* **Bulk Receiving Estimation:** `Box Qty * Pieces per Box` (establishes expected unit yield prior to maquila sorting and breakdown)
* **Dynamic SKU & Store Lists:** `UNIQUE()` and `FILTER()` (expands tracking matrices automatically whenever new products or store locations are added in `Parameters`)
* **Multi-Store Cross-Tabulation:** `TRANSPOSE()` (pivots active retail store locations dynamically across columns against active SKUs)
* **Event-Driven Balance Aggregation:** `SUMIFS()` (reconstructs stock balances dynamically across specific location/SKU intersections from `Production/Receipts - Transfers - Waste - Sales`)

### Input Validation & Data Integrity Rules

* **Foreign Key Enforcement:** SKUs, Store IDs, and Waste/Shrinkage Types entered in operational event logs must match registered entries in `Parameters` / Master Data to prevent silent typo-driven reconciliation errors.
* **Quantity & Data Type Controls:** Transfer and POS Sales quantities are restricted to positive integers to prevent inverted sign logic and unintended negative stock math.
* **Dynamic-Array Spill Hygiene:** Keep calculated output ranges in the Warehouse Inventory Array Engine and Retail Store Matrix Engine clear of manual edits so dynamic arrays expand without `#SPILL!` errors.

### Software Compatibility Note

Because the workbook relies on modern Excel dynamic-array functions (`XLOOKUP`, `UNIQUE`, `FILTER`, `TRANSPOSE`, `SUMIFS`), **Microsoft 365** or **Excel 2021+ / Excel 2024** (desktop or Excel for the Web) is required. Legacy versions without dynamic-array support (Excel 2016, Excel 2019, and earlier) are not compatible. No VBA macros or external add-ins are required.

</details>

---

## Questions, Feedback & Ongoing Product Updates

This product is maintained and improved through practical use and user feedback. If you use the tool, you can ask questions, suggest improvements, report issues, or follow product updates through the links below:

* **Questions & workflow fit:** [Ask about bulk receiving and unit conversion, SKU master mapping, store transfers, POS sales, warehouse balances, shrinkage/merma, cycle-count variances, COGS valuation, or replenishment alerts](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
* **Ideas & improvements:** [Suggest additional movement types, production conversion rules, shrinkage categories, location-level controls, or inventory reports](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas)
* **Report a bug or technical issue:** [Open the Multi-Store-Inventory-Ledger issue form](https://github.com/HyVoid/Multi-Store-Inventory-Ledger/issues/new?template=bug-report.yml) *(include the smallest reproducible example, Excel version, affected worksheet and input field, expected vs. actual result, and specify whether the issue occurred in the browser demo or Excel workbook)*
* **Product updates & changelog:** [Follow product updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)

*Privacy & data handling reminder: Share synthetic or adequately de-identified examples only. Do not publish customer receipts, customer identities, employee details, private store addresses, supplier account information, confidential product costs, or raw production exports in public GitHub issues or discussions. Use synthetic SKU codes, store IDs, quantities, and unit costs. For browser-based tools, do not infer data storage, transmission, or retention behavior from the user interface alone—use synthetic data whenever uncertain.*

---

## About Theseus Workshop

**Practical Tools for Clearer Business Decisions.**

Theseus Workshop turns recurring operational and industry logic into editable, unlocked Excel workbooks and operational guides. We build focused spreadsheet systems for teams and independent operators who need traceable calculations in familiar tools.

- **Get this workbook:** [View Multi-Store Retail Inventory Control Tool in the Workshop](https://www.theseusworkshop.com/l/zllojx?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=multistore-retail-maquila-inventory)
- **Explore all nine domains on GitHub:** [Business Decision Toolbox](https://github.com/HyVoid/business-decision-toolbox)
- **Publisher standards and background:** [About Theseus Workshop](https://github.com/HyVoid/HyVoid)

### Companion Tools

If your multi-store retail or maquila workflow connects to cross-node stock audits, reorder-point forecasting, multi-warehouse order allocation, or SKU assortment diagnostics, these adjacent tools cover related inventory decisions:

* [**multi-node-inventory-reconciliation-abandonded**](https://github.com/HyVoid/multi-node-inventory-reconciliation-abandonded) — Reconciles inventory records across multiple operating nodes to pinpoint why locations disagree on stock positions.
* [**inventory-planning-reorder-point-excel**](https://github.com/HyVoid/inventory-planning-reorder-point-excel) — Forecasts replenishment needs by combining demand trends, lead-time risk, MOQ purchasing recommendations, and working-capital exposure.
* [**inventory-allocation-fulfillment-excel**](https://github.com/HyVoid/inventory-allocation-fulfillment-excel) — Reconciles physical stock, order reservations, in-transit containers, and open POs across multiple locations to evaluate OTIF delivery feasibility and net procurement needs.
* [**Retail-SKU-Concentration-Assortment-Diagnostic-Console**](https://github.com/HyVoid/Retail-SKU-Concentration-Assortment-Diagnostic-Console) — Identifies SKU concentration risk and assortment efficiency across retail product catalogs.
* [**Cross-Border-DTC-Inventory-Governance-Console**](https://github.com/HyVoid/Cross-Border-DTC-Inventory-Governance-Console) — Reconstructs true purchasing demand by isolating pre-order obligations and expected returns from raw sales data.

---

## License

The files in this repository are licensed under the **Apache License 2.0**.

See the [LICENSE](LICENSE) file for the complete license terms. You are free to use, modify, and distribute repository materials covered by this license in accordance with its terms. If packaged Excel deliverables downloaded via external store listings specify additional or separate terms, refer to the license documentation included with that package.

---

## Keep Thinking with Theseus Workshop

Every repository in Theseus Workshop documents the logic behind a recurring operational decision. Pick up where it helps most:

1. **Put this method to work:** [View Multi-Store Retail Inventory Control Tool in the Workshop](https://www.theseusworkshop.com/l/zllojx?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=multistore-retail-maquila-inventory) to inspect workbook previews and download the editable Excel workbook.
2. **Read the logic behind the numbers:** [Explore the Journal](https://blog.theseusworkshop.com/) for operational guides on calculation rules, assumptions, and decision trade-offs.
3. **Look through other operational domains:** [Browse the Workshop](https://theseusworkshop.com/) to inspect editable workbooks and free starter sheets across nine domains. Buying is optional.
4. **Follow for the long term:** [Subscribe by email](https://theseusworkshop.com/subscribe) or follow the [RSS feed](https://blog.theseusworkshop.com/feed.xml) for quiet notes on new operational guides, free starter sheets, and domain workbooks.

---

**Theseus Workshop**  
*Stay Curious. Choose Thoughtfully. Deliver Reliably.*

Build the judgment everyday work rarely teaches.  
**Keep thinking with Theseus Workshop.**
