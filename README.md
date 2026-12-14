# Rental Property Management Excel Template & Automated Vacancy Tracker

<img width="1264" height="790" alt="Rental Property Management Excel Template and Vacancy Tracker Dashboard Preview" src="https://github.com/user-attachments/assets/3d318752-9155-4d6b-968c-9da46dd8de87" />

![License: Apache-2.0](https://img.shields.io/badge/License-Apache%202.0-blue.svg)
![Platform](https://img.shields.io/badge/Format-Excel%20.xlsx%20%7C%20Browser%20Workflow%20Demo-success)
![Category](https://img.shields.io/badge/Tool-Rental%20Operations%20%26%20Vacancy%20Intelligence-orange)

A structured **Rental Property Management Excel Template** and automated vacancy tracking workbook designed for independent landlords, residential property managers, short-term rental operators, and real estate asset managers. Built around a single-source-of-truth booking ledger and modern Excel dynamic arrays, the workbook automatically derives live unit statuses (*Occupied, Reserved, Checkout Soon, Check-in Soon, Vacant*), surfaces upcoming tenant turnovers, lists available inventory, and estimates daily vacancy cost leakage—without manual formula copying or recurring Property Management Software (PMS) subscriptions.

> **Try the workflow:** [Open the interactive workflow demo](https://hyvoid.github.io/rental-property-management-excel-template/) — Explore a representative rental status, turnover alert, and vacancy-tracking flow in your browser. This GitHub Pages experience demonstrates the problem-solving process; it is a limited trial walkthrough and does not include the full analysis capabilities, offline workbook structure, or reusable data tables of the Excel file.
>
> **Use the Excel workbook:** [Get the Rental Property Management Excel Workbook (`.xlsx`)](https://www.theseusworkshop.com/l/gnhizz?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=rental-property-vacancy) — Download the standalone Microsoft Excel workbook for complete offline portfolio tracking, dynamic unit expansion, and recurring operational reporting.

---

## Browser Demo vs. Excel Workbook at a Glance

This repository covers one rental operations product delivered as a standalone **Microsoft Excel (`.xlsx`) workbook**, paired with a **GitHub Pages Browser Demo** that lets you preview how the decision workflow operates before adopting the spreadsheet. The browser demo illustrates the core status-derivation concept on a guided scenario; the Excel workbook provides the full 5-sheet architecture, dynamic array engine, data validation rules, and local portfolio storage.

| Capability / Component | Browser Demo (GitHub Pages) | Excel Workbook (`.xlsx`) |
|---|:---:|:---:|
| **Best For** | Previewing the status-derivation and vacancy workflow in a browser | Running recurring, offline rental operations and portfolio vacancy tracking |
| **Role in Product System** | Interactive workflow trial experience (not a full web edition) | Full standalone analysis and operations workbook |
| **Offline Use & Local Data Control** | Browser-based preview (use synthetic data only; see privacy notice) | Runs locally in Microsoft Excel 365 or Excel 2021+ with full offline file control |
| **Save & Reuse Portfolio Records** | Limited to trial exploration | Save, copy, and reuse across fiscal periods, acquisitions, and portfolio audits |
| **Property Master & Global Parameters (`04_Parameters`)** | Representative sample configuration | Full editable master table, anchor date, occupancy target, currency, and alert thresholds |
| **Single-Source Reservation Ledger (`01_Booking_Master`)** | Sample booking rows for walkthrough | Structured Excel table accepting pasted/imported bookings with built-in Data Validation |
| **Automated Unit Status Engine (`02_Unit_Status_Engine`)** | Simplified web demonstration logic | Dynamic array engine (`LET`, `MAP`, `LAMBDA`, `COUNTIFS`, `MINIFS`, `XLOOKUP`) |
| **Executive KPI & Turnover Dashboard (`00_Dashboard`)** | Illustrative KPI and alert view | Complete KPI summary, occupancy vs. target tracking, turnover alerts, and vacancy cost rollup |
| **Auto-Filtered Vacancy List (`03_Vacancy_List`)** | Basic preview of available units | Live `FILTER()` output isolating available and soon-to-be-available units automatically |
| **Scaling to New Units & Historical Data** | Bounded demonstration scope | Automatic expansion via Excel Tables and dynamic arrays—no formula drag-down required |
| **Access & Terms** | Free public trial link on GitHub Pages | Standalone `.xlsx` download via [Theseus Workshop Product Page](https://www.theseusworkshop.com/l/gnhizz?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=rental-property-vacancy) (see page for current terms) |

---

## What It Helps You Track

The Excel workbook turns raw reservation rows into structured operational intelligence, connecting daily leasing, turnover, and asset-review questions directly to automated calculations:

| User Question / Operational Pain Point | What the Workbook Handles | Result or Decision Supported |
|---|---|---|
| **Which units are actually occupied, reserved, or vacant right now?** | Cross-references `01_Booking_Master` against `04_Parameters` using the active Anchor Date in `02_Unit_Status_Engine`. | Standardizes every door into live operational states (*Occupied, Reserved, Checkout Soon, Check-in Soon, Vacant*) in one unified view. |
| **Which units need cleaning or make-ready dispatch before the next move-in?** | Compares upcoming check-out and check-in dates against your configurable Turnover Alert Window. | Surfaces upcoming turnovers days in advance so cleaning, inspection, and maintenance teams can be scheduled proactively. |
| **Where are unbooked calendar gaps quietly costing us rent?** | Detects unreserved units and calendar openings between confirmed bookings via the status engine and `03_Vacancy_List`. | Gives leasing agents a live, verified list of units ready to market, discount, or re-price across rental channels. |
| **How much gross revenue is vacancy costing per day?** | Multiplies unoccupied unit status against each property's target rental rate from the Property Master. | Quantifies **Estimated Daily Vacancy Cost** so managers prioritize marketing and turnaround speed on higher-rent units first. |
| **Are leasing, cleaning, and ownership working off different versions of the rent roll?** | Enforces a single-source-of-truth booking ledger feeding all downstream dashboards and reports. | Eliminates manual multi-sheet cross-referencing, duplicate status columns, and weekly reporting lag. |
| **Will adding new properties break existing dashboards and formulas?** | Uses Structured Excel Tables and modern dynamic arrays across all calculation and output tabs. | Lets you add new units to the Property Master once while the status engine, dashboard, and vacancy list expand automatically. |

---

## Quick Start Workflow

Move from raw booking exports to live occupancy and turnover visibility in four sequential steps inside the Excel workbook:

### Step 1: Configure Portfolio Parameters & Property Master (`04_Parameters`)
Establish your operational baseline on the **Parameters** worksheet:
- Set the **Anchor Date** (operational reporting date, such as today's date or a future simulation date).
- Define your **Turnover Alert Window** (for example, flagging check-outs or check-ins occurring within 3 days).
- Enter your **Target Portfolio Occupancy Rate (%)** and reporting currency.
- Populate your **Property Master List** with unique Property IDs, unit details, and target rental rates for vacancy cost estimation.

### Step 2: Enter or Import Reservation Records (`01_Booking_Master`)
Record or paste your reservation rows into the structured **Booking Master** table. The ledger structure accepts standardized exports from:
- Cloud PMS platforms (such as Guesty, Buildium, AppFolio, Hostaway, or Lodgify).
- Short-term rental channels and OTAs (such as Airbnb, VRBO, Expedia, or Booking.com).
- Accounting exports or legacy Excel rent rolls.

Built-in validation checks help catch invalid Property IDs, duplicate Booking IDs, inverted check-in/check-out dates, and unrecognized booking statuses before they distort downstream outputs.

### Step 3: Review Automated KPIs & Turnover Alerts (`00_Dashboard`)
Open the **Dashboard** worksheet to audit portfolio performance without touching a single formula:
- Compare **Current Occupancy Rate (%)** against your portfolio target.
- Review live counts of **Occupied, Vacant, Reserved, Check-in Soon, and Checkout Soon** units.
- Inspect flagged upcoming check-outs and check-ins within your alert threshold to coordinate cleaning and inspection dispatch.
- Review **Estimated Daily Vacancy Cost** to spot immediate revenue leakage.

### Step 4: Act on Verified Availability (`03_Vacancy_List`)
Use the automatically generated **Vacancy List** as your operational handoff sheet:
- Share verified available and soon-to-be-available units with leasing staff without manually filtering the master ledger.
- Trigger marketing listings, dynamic pricing adjustments, or pre-departure make-ready preparation as soon as a booking changes.
- Update only `01_Booking_Master` (and `04_Parameters` when adding doors) during ongoing daily operations; every downstream report recalculates deterministically.

> **Note on the Browser Demo vs. Excel Workbook:** You can preview the core status-classification and dashboard response using sample data in the [GitHub Pages workflow demo](https://hyvoid.github.io/rental-property-management-excel-template/). Importing your own multi-channel booking ledgers, expanding the Property Master with dynamic arrays, enforcing Excel Data Validation, and saving recurring offline portfolio records require the downloadable **Excel Workbook (`.xlsx`)**.

---

## The Business Logic & Methodology

Traditional rental spreadsheets treat unit status as a manually typed label. A unit only becomes "Vacant" or "Make-Ready" when someone remembers to overwrite a cell on a rent roll. That administrative lag creates a structural gap between physical unit reality and the data used by leasing and operations teams.

This workbook replaces reactive manual labeling with **deterministic status derivation** built on three operational mechanisms:

1. **Deterministic Date Mapping:** The workbook evaluates every unit's confirmed reservation intervals against a centralized Anchor Date (`04_Parameters`). Live unit status is mathematically computed from booking records rather than manually edited.
2. **Exception-Based Turnover Alerts:** Instead of scanning dozens or hundreds of rows daily, operators see only the units crossing defined check-out or check-in lead-time thresholds.
3. **Opportunity Cost Quantification:** Unoccupied unit states are paired with unit-level target rent rates to translate empty days into visible daily revenue leakage.

### The Industry Logic Behind Rental Occupancy & Vacancy Tracking (and 3 Costly Blind Spots)

> **Operational Principle:** Portfolio occupancy percentage is a lagging summary; actionable leasing and turnover decisions depend on real-time unit state transitions derived directly from the reservation ledger.

Even experienced property managers regularly run into three structural blind spots when relying on static rent rolls or weekly summaries:

#### 1. The "Healthy Occupancy" Mirage (Lagging Vacancy Detection)
- **What happens in practice:** A weekly operations report shows an illustrative **85% occupancy rate**, and leadership assumes the portfolio is healthy. Meanwhile, several units became vacant earlier in the week due to early departures or last-minute cancellations.
- **Why the common approach fails:** Aggregate occupancy percentages smooth over sudden unit-level availability, and weekly reporting delays visibility until the next review cycle.
- **The consequence:** Units sit unmarketed for days while the high-level KPI still looks acceptable.
- **How this workbook addresses it:** Updating a reservation in `01_Booking_Master` immediately recalculates `02_Unit_Status_Engine` and refreshes `03_Vacancy_List`, exposing newly available units the moment booking dates or statuses change.

#### 2. Post-Checkout Turnover Planning (Reactive Make-Ready Dispatch)
- **What happens in practice:** Cleaning crews and inspectors are notified only after a tenant hands back keys or completes check-out.
- **Why the common approach fails:** Static rent rolls treat check-out as a past event to record rather than an upcoming operational milestone to prepare for.
- **The consequence:** Every avoidable day spent scheduling cleaners or waiting for inspection delays the next move-in and compresses net operating income.
- **How this workbook addresses it:** The status engine continuously compares upcoming check-out dates against the configured Alert Threshold in `04_Parameters`, automatically classifying properties as **Checkout Soon** so preparation and pre-marketing begin before departure.

#### 3. Fixed-Range Portfolio Drift (Silent Scaling Breakage)
- **What happens in practice:** A homegrown Excel tracker works well for 15 units, but after acquiring 5 more doors, new properties fail to appear on the dashboard or vacancy count.
- **Why the common approach fails:** Conventional spreadsheets depend on fixed cell ranges (`A2:A16`) and copied helper formulas across separate tabs.
- **The consequence:** Reports quietly omit newly added assets, causing managers to lose trust in spreadsheet numbers and revert to manual headcounts.
- **How this workbook addresses it:** The workbook uses Structured Tables and modern Excel dynamic arrays (`LET`, `MAP`, `LAMBDA`, `FILTER`), so adding a new row in the Property Master automatically expands the status engine, dashboard aggregations, and vacancy list.

---

### Why Understanding Deterministic Occupancy Tracking Is Easy — But Applying It Yourself Breaks Down

In theory, checking whether a rental unit is occupied sounds simple: compare today's date against a check-in and check-out date. In recurring property operations, however, six interacting factors quickly break ad-hoc formulas:

| Interacting Factor | What Goes Wrong in a DIY Spreadsheet / Manual Process | How This Workbook Handles It |
|---|---|---|
| **Multi-State Status Transitions** | Simple `IF` formulas only distinguish Occupied vs. Vacant and miss upcoming turnovers or future confirmed stays. | `02_Unit_Status_Engine` evaluates booking overlap, status, Anchor Date, and alert windows to classify units into five clear states (*Occupied, Reserved, Checkout Soon, Check-in Soon, Vacant*). |
| **Cancellations & Early Departures** | Cancelled rows or shortened stays remain counted unless manually deleted or filtered out of every tab. | `COUNTIFS` and `MINIFS` logic filters strictly by valid booking statuses from `01_Booking_Master`, updating all outputs immediately when a reservation changes. |
| **Parameterized Alert Windows** | Hard-coded lead times (e.g., `+3` buried in dozens of cells) become inconsistent when teams change turnover buffers. | Alert thresholds, Anchor Date, occupancy target, and currency are centralized in `04_Parameters` and flow into every downstream calculation. |
| **Multi-Department Version Drift** | Leasing, cleaning, and ownership maintain separate copies of the availability sheet that fall out of sync within hours. | Enforces strict separation between editable inputs (`01_Booking_Master`, `04_Parameters`) and read-only generated views (`00_Dashboard`, `03_Vacancy_List`). |
| **Unit-Level Daily Vacancy Cost** | Flat portfolio averages hide which specific vacant units are driving the largest cash-flow loss. | Links each vacant unit back to its unit-specific target rate in the Property Master to estimate daily vacancy cost accurately. |
| **Portfolio Expansion & Data Hygiene** | Adding new units or mistyping a Property ID breaks lookups and produces silent `#N/A` or dropped-row errors. | Dynamic arrays automatically absorb new Property Master rows, while Data Validation rules block invalid Property IDs, duplicate Booking IDs, and invalid date ranges. |

---

### Everyday DIY Spreadsheets vs. This Workbook

Manual spreadsheets can work for a handful of units with infrequent turnover. Once bookings, channels, and team handoffs grow, keeping manual sheets synchronized becomes the bottleneck. Here is a practical comparison of what changes—and what stays under your control:

| Real-World Challenge | Common DIY / Manual Approach | How This Workbook Handles It |
|---|---|---|
| **Determining Live Unit Status** | Manually updating status columns after reviewing calendars, emails, or lease folders. | Automatically derives *Occupied, Reserved, Checkout Soon, Check-in Soon,* and *Vacant* from reservation dates in `01_Booking_Master` (you still control keeping booking rows current). |
| **Coordinating Make-Ready & Turnovers** | Discovering check-outs late or sending static turnover lists via text or email. | Continuously flags upcoming check-outs and check-ins inside your chosen day threshold on `00_Dashboard`. |
| **Sharing Available Inventory with Leasing** | Filtering a master sheet by hand and emailing snapshots that quickly go stale. | Auto-generates a read-only `03_Vacancy_List` using `FILTER()` so available and approaching-availability units stay aligned with the booking ledger. |
| **Diagnosing Occupancy Performance** | Looking at a single top-level occupancy percentage that masks localized vacancy spikes. | Connects portfolio KPIs directly to unit-level statuses and estimated daily vacancy cost for faster prioritization. |
| **Onboarding New Doors / Acquisitions** | Inserting rows, dragging formulas down across tabs, and repairing broken chart or pivot ranges. | Add one row to the Property Master in `04_Parameters`; dynamic arrays automatically extend calculations across the engine, dashboard, and vacancy list. |

---

## Who Uses This Workbook & Supported Scenarios

### Intended Users & Workflows

1. **Residential Property Managers (Multi-Family & Furnished Rentals)**
   - **Operational Context:** Managing 10 to 200+ residential apartments or furnished units where lease expirations, upcoming turnovers, and vacant unit turnarounds must be reviewed consistently without enterprise PMS overhead.
   - **Primary Outputs Used:** Live occupancy vs. target KPIs, automated vacancy list, and pre-departure turnover alerts.

2. **Short-Term Rental & Vacation Rental Operators (STR / Airbnb / VRBO)**
   - **Operational Context:** Coordinating frequent guest check-ins, cleaning dispatches, and maintenance windows across multiple OTA booking channels from one consolidated reservation export.
   - **Primary Outputs Used:** Upcoming check-out/check-in alert windows and immediate visibility into unbooked calendar gaps for pricing or promotion decisions.

3. **Leasing Coordinators & Make-Ready Teams**
   - **Operational Context:** Ensuring leasing teams market only verified available units while cleaning and inspection teams focus first on units nearing confirmed check-in dates.
   - **Primary Outputs Used:** Auto-filtered `03_Vacancy_List` and unit-level status classifications.

4. **Independent Landlords & Boutique Real Estate Asset Managers**
   - **Operational Context:** Running recurring portfolio reviews across single-family rentals (SFR) or small multi-unit holdings to quantify vacancy drag and identify underperforming units.
   - **Primary Outputs Used:** Executive occupancy summary and estimated daily vacancy cost leakage.

### Scope Boundaries & Supported vs. Out-of-Scope Uses

- **Well-Supported:** Periodic or daily offline operations tracking in **Microsoft Excel 365 or Excel 2021+**, single-source reservation tracking across residential, furnished, or short-term units, forward-date occupancy simulation via the Anchor Date, and standardized team reporting.
- **Out of Scope (Not Replaced by This Workbook):** Real-time API channel synchronization with OTAs, automated guest messaging, online rent collection, trust accounting, or legal lease execution. Booking updates are entered or pasted into `01_Booking_Master` by the operator.
- **Excel Compatibility Note:** Dynamic array formulas (`LET`, `MAP`, `LAMBDA`, `FILTER`, `XLOOKUP`) require **Microsoft Excel 365** or **Excel 2021 and later**. Older desktop versions of Excel that do not support dynamic arrays are not supported.

---

## Technical Details

<details>
<summary>Expand for workbook architecture, data flow, formula reference, validation rules, and browser demo scope</summary>

### Workbook Architecture

The Excel workbook follows a strict **single-source-of-truth** architecture. Reservation records are entered once, business logic is calculated centrally, and every output references the same calculation layer.

```text
Booking Records
        │
        ▼
01_Booking_Master
(Data Input)
        │
        ▼
02_Unit_Status_Engine
(Status Calculation Engine)
        │
 ┌──────┴────────┐
 ▼               ▼
03_Vacancy_List  00_Dashboard
(Output)         (Executive View)
        ▲
        │
04_Parameters
(Global Configuration)
```

| Worksheet | Primary Role | Editable | Purpose |
|---|---|:---:|---|
| `00_Dashboard` | Executive reporting | No | Portfolio KPIs, occupancy vs. target, turnover alerts, and estimated daily vacancy cost |
| `01_Booking_Master` | Reservation input | Yes | Single operational source of truth for all bookings |
| `02_Unit_Status_Engine` | Calculation engine | No | Deterministically derives live unit status from booking records and parameters |
| `03_Vacancy_List` | Operational output | No | Automatically filtered list of available and approaching-availability units |
| `04_Parameters` | Configuration | Yes | Global assumptions (Anchor Date, occupancy target, alert window, currency) and Property Master |

### Data Flow

```text
Property Master (04_Parameters)
        │
        ▼
Booking Records (01_Booking_Master)
        │
        ▼
Status Engine (02_Unit_Status_Engine)
        │
        ├────────► Dashboard (00_Dashboard)
        │
        └────────► Vacancy List (03_Vacancy_List)
```

Only two worksheets require routine maintenance (`04_Parameters` and `01_Booking_Master`). All downstream status evaluations, KPI rollups, and vacancy reports update automatically.

### Design Principles

- **One source of truth:** Reservation data is never duplicated across tabs, preventing conflicting departmental reports.
- **Parameter-driven calculations:** Anchor Date, occupancy targets, alert windows, currency, and unit master data live centrally in `04_Parameters` rather than being hard-coded inside formulas.
- **Dynamic array architecture:** Calculations expand automatically as bookings grow, properties are added, or historical records accumulate—no manual formula drag-down required.
- **Separation of responsibilities:** Input (`01_Booking_Master`, `04_Parameters`) → Business Logic (`02_Unit_Status_Engine`) → Decision Output (`00_Dashboard`, `03_Vacancy_List`), reducing accidental overwrites and simplifying auditing.

### Illustrative Example Scenario

Consider a furnished rental operator managing **32 apartments**. On Monday morning, three reservation changes occur:
- **Unit 204** checks out two days earlier than expected.
- **Unit 108** receives a confirmed reservation beginning next week.
- **Unit 312** has its upcoming reservation cancelled.

Updating only those three rows in `01_Booking_Master` immediately triggers deterministic recalculation:
- **Unit 204** shifts to **Vacant** and surfaces in `03_Vacancy_List`.
- **Unit 108** shifts to **Check-in Soon** (when within the configured alert window) and appears in operational alerts.
- **Unit 312** returns to **Vacant** and recalculates portfolio daily vacancy cost on `00_Dashboard`.

Instead of waiting for a weekly status meeting, leasing, cleaning, and management immediately see the same updated operational picture.

### Formula Reference

#### `01_Booking_Master`
- **Purpose:** Stores the single source of truth for every reservation.
- **Key Mechanisms:** Structured Excel Tables (auto-expanding), Data Validation (blocks invalid Property IDs and booking statuses), `XLOOKUP` (retrieves related property attributes), `COUNTIFS` (evaluates active reservations), and `MINIFS` (identifies upcoming check-ins and check-outs).
- **Operational Rule:** Primary worksheet edited during daily operations.

#### `02_Unit_Status_Engine`
- **Purpose:** Transforms raw booking intervals into standardized operational states.
- **Logic Flow:** Booking Dates → Compare Against Anchor Date → Evaluate Reservation Status & Alert Threshold → Return `Occupied`, `Reserved`, `Checkout Soon`, `Check-in Soon`, or `Vacant`.
- **Core Functions:** `LET()`, `MAP()`, `LAMBDA()`, `COUNTIFS()`, `MINIFS()`, `XLOOKUP()`.

#### `00_Dashboard`
- **Purpose:** Aggregates unit-level states into executive KPIs without duplicating booking logic.
- **Core Outputs:** Occupancy Rate, Vacancy Rate, Reserved Units, Upcoming Check-outs, Upcoming Check-ins, and Estimated Daily Vacancy Cost.

#### `03_Vacancy_List`
- **Purpose:** Generates an actionable availability report with zero manual filtering.
- **Core Functions:** `FILTER()`, `XLOOKUP()`, and dynamic array spill ranges showing only units currently available or approaching availability according to operational rules.

### Validation Rules

| Field | Validation Rule | Error Behavior |
|---|---|---|
| Property ID | Must exist in Property Master | Prevents invalid lookup references |
| Booking ID | Unique value required | Flags or rejects duplicate reservation entries |
| Check-in Date | Required | Incomplete booking excluded from active state logic |
| Check-out Date | Must be later than Check-in Date | Flags invalid reservation interval |
| Booking Status | Must match predefined status list | Excluded from status calculation until corrected |
| Rental Amount | Numeric value only | Excluded from financial rollups if invalid |
| Alert Threshold | Positive integer | Operational alerts disabled if invalid |
| Anchor Date | Valid Excel date | Status engine cannot classify properties without a valid date |
| Property Master | Unique Property IDs | Prevents duplicate asset records |
| Vacancy Output | Read-only generated spill range | Manual edits would cause spill errors or be overwritten |

### Operational Assumptions & Reproducibility

- Reservation history is maintained in a single structured booking table (`01_Booking_Master`).
- Property IDs remain unique across the workbook, and each booking maps to exactly one property.
- All dashboard KPIs and vacancy lists derive exclusively from `02_Unit_Status_Engine`.
- Identical booking inputs and parameters always produce identical outputs, enabling clean operational reviews, historical snapshots, and future occupancy simulations by adjusting only the Anchor Date.

### Browser Demo Scope Note

The GitHub Pages trial (`https://hyvoid.github.io/rental-property-management-excel-template/`) is a lightweight browser demonstration intended to illustrate how booking dates, parameters, and status alerts connect. It intentionally omits the full Excel workbook's 5-sheet dynamic array architecture, Excel Data Validation rules, local file persistence, and unlimited offline portfolio management.

</details>

---

## Questions, Feedback & Ongoing Product Updates

This tool is maintained and improved through practical use and operator feedback. If you use the workbook or explore the workflow demo, you can ask questions, suggest improvements, report issues, or follow updates through the links below:

- **Questions & workflow fit:** [Open a discussion](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
- **Ideas & improvements:** [Share an idea](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas)
- **Report a bug or calculation issue:** [Open the product issue form](https://github.com/HyVoid/rental-property-management-excel-template/issues/new?template=bug-report.yml) — Use the **Report a bug** issue form and include the workbook version, affected workflow area, expected vs. actual result, and reproducible steps.
- **Product updates & changelog:** [Follow product updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)

### Privacy & Data Handling Notice

_Please share synthetic or thoroughly de-identified examples only. Do not publish raw workbooks, PMS exports, credentials, tenant or guest names, contact details, residential addresses, access codes, lease documents, booking references, payment information, or private reservation history in public GitHub issues or discussions. Use synthetic Property IDs and Booking IDs._

_For the GitHub Pages browser demo, do not infer data storage, transmission, or retention behavior from the user interface alone. Review the current implementation before entering any non-synthetic data; when uncertain, test with synthetic data only._

---

## About Theseus Workshop

**Practical industry frameworks, simplified into everyday Excel tools.**

Theseus Workshop turns established business and operational logic into practical, lightweight decision tools. Our focus is to make useful analysis accessible through familiar spreadsheets, with clear workflows and without unnecessary software complexity.

- **Get this tool:** [Theseus Workshop Product Page](https://www.theseusworkshop.com/l/gnhizz?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=rental-property-vacancy)
- **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)

### Companion Tools

If you manage residential properties, rental portfolios, or field turnover teams, these adjacent toolkits follow the same single-source-of-truth Excel design philosophy:

- **[homeowner-management-excel-template](https://github.com/HyVoid/homeowner-management-excel-template)** — Calculate the true total cost of residential property ownership by integrating mortgage, utilities, maintenance, and capital improvements.
- **[hoa-budget-accounting-spreadsheet](https://github.com/HyVoid/hoa-budget-accounting-spreadsheet)** — Categorize community association transactions and generate budget variance reports for HOA financial management.
- **[crew-scheduling-excel-template](https://github.com/HyVoid/crew-scheduling-excel-template)** — Forecast maintenance or operations crew demand and staffing gaps across a 12-month horizon when schedules shift and overlap.

---

## License

The documentation, repository assets, and browser demo source files in this repository are licensed under the **Apache License 2.0**. You are free to use, modify, and distribute those repository files in accordance with the Apache License 2.0 (see the `LICENSE` file included in this repository).

The downloadable standalone **Excel Workbook (`.xlsx`)** distributed through the [Theseus Workshop Product Page](https://www.theseusworkshop.com/l/gnhizz?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=rental-property-vacancy) is governed by the license and access terms specified on its product page.

---

## Stay Connected with Theseus Workshop

This workbook is part of a wider collection of practical tools for recurring business decisions. **Theseus Workshop** turns established business and industry logic into straightforward Excel tools that everyday operators can use—without unnecessary software complexity.

If you would like to hear about new tools, practical workflow ideas, and updates from our work, you are welcome to follow along *(completely optional)*:

1. **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)
2. **Read the Journal:** [learn the magic here](https://blog.theseusworkshop.com/)
3. **subscribe to our latest updates:** [let's see what's cool next](https://theseusworkshop.com/subscribe)

Thank you again for being part of **Theseus Workshop**. We hope this workbook makes your rental operations and vacancy tracking clearer, smoother, and more rewarding.
