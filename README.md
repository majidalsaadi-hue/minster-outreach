# Ministry of Investment — Investor Relations CRM

A professional, single-user web application for the Relationship Manager at the
Minister of Investment of Saudi Arabia. Consolidates investor data, tracks
action items and meetings, monitors the opportunity pipeline, and auto-generates
executive reports for the Minister's office.

---

## Quick Start

### 1. Install dependencies

```bash
pip install -r requirements.txt
```

### 2. Launch the tool

```bash
streamlit run app.py
```

The app opens automatically at `http://localhost:8501` in your browser.

---

## How to use the tool

### Upload updated data

1. Click **"Upload Updated Excel"** in the left sidebar
2. Select your `.xlsx` file
3. The tool validates the schema and loads all data immediately
4. A confirmation banner shows: investor count, meeting count, opportunity count, action item count

The tool accepts **two file formats**:
- **New format** (recommended): 5-sheet workbook — see *Excel Template* below
- **Legacy format**: the original per-investor Action Item Tracker sheets (e.g. `Action Items GA`, `Action Items Blackrock`) — automatically converted

### Navigate the tool

Use the left sidebar to switch between sections:

| Section | Purpose |
|---------|---------|
| **Dashboard** | Executive overview with KPI cards, alerts, pipeline charts |
| **Investors** | Full investor master list with drill-down profiles |
| **Meetings** | Meeting log — add and view all meetings |
| **Opportunities** | Investment opportunity pipeline |
| **Action Items** | Consolidated action item tracker across all investors |
| **RM Tasks** | Personal task list for the Relationship Manager |
| **Export & Reports** | Generate PowerPoint, PDF, and Excel exports |

### Switch language

Click **"العربية"** (Arabic) or **"English"** in the sidebar to toggle the interface.
Arabic layout switches to RTL automatically.

---

## How to generate and export reports

Go to **Export & Reports** in the sidebar:

### PowerPoint Report
- Mirrors the Executive Account Management Dashboard format
- Includes: title slide, executive KPI summary, pipeline overview, meeting outcomes,
  opportunities dashboard, sector/geography breakdown, per-investor slides, alerts slide
- Named: `MoI_Investor_Status_YYYY-MM-DD.pptx`
- Available in English or Arabic

### PDF Executive Summary
- Clean single-document for Minister briefing
- Includes: KPI banner, investor portfolio, active opportunities, overdue actions
- Named: `MoI_Executive_Summary_YYYY-MM-DD.pdf`
- Available in English or Arabic

### Excel Status Export
- Full data export: all 5 sheets formatted for archiving and review
- Named: `MoI_Status_Export_YYYY-MM-DD.xlsx`

### Excel Template Download
- Enhanced 5-sheet blank template with:
  - All dropdown validations (sectors, countries, tiers, statuses, etc.)
  - Pre-filled sample rows based on real investor data (GA, BlackRock, Barclays, Brookfield)
  - Frozen headers and colour-coded sheets
- Named: `MoI_CRM_Template_YYYY-MM-DD.xlsx`

---

## Excel Template Structure

The enhanced template contains 5 sheets:

| Sheet | Purpose |
|-------|---------|
| **Investor Master** | One row per investor — the spine of the system |
| **Meeting Log** | One row per meeting — replaces buried meeting tracking |
| **Opportunity Pipeline** | One row per investment opportunity |
| **Action Items** | Consolidated action items across all investors |
| **RM Tasks** | Personal task list for the RM |
| *(Reference Lists)* | Hidden sheet powering all dropdowns |

### Key fields added vs. legacy format

- Investor tier (Tier 1 Strategic / Tier 2 High Potential / Tier 3 General)
- Investment journey stage (6-stage gate: Qualification → Aftercare)
- Estimated investment value + actual commitment (SAR)
- Escalation flag (per investor, meeting, and action)
- Confidence level on opportunities
- Global IDs (INV-001, MTG-001, OPP-001, ACT-001) linking all sheets
- Controlled dropdowns replacing free-text fields

---

## How to add/manage tasks

1. Go to **RM Tasks** in the sidebar
2. Click **"Add Task"**
3. Fill in: title, linked investor, priority, due date, notes
4. Tasks appear in the **Pending Tasks** tab
5. Click ✅ next to any task to mark it complete
6. The **Dashboard** Strategic Alerts panel shows overdue and due-soon tasks

---

## Project structure

```
minster-outreach/
├── app.py                    # Main Streamlit application
├── requirements.txt          # Python dependencies
├── README.md                 # This file
├── config/
│   ├── settings.py           # MISA branding, constants, dropdown lists
│   └── translations.py       # All UI text in Arabic and English (168 keys)
├── data/
│   └── schema.py             # Expected Excel schema for validation
├── modules/
│   ├── data_loader.py        # Excel upload, legacy conversion, validation
│   ├── dashboard.py          # All dashboard panels and charts
│   ├── investors.py          # Investor master list and profile drill-down
│   ├── meetings.py           # Meeting log
│   ├── opportunities.py      # Opportunity pipeline
│   ├── actions.py            # Action items (consolidated)
│   └── tasks.py              # RM task management
├── exports/
│   ├── pptx_generator.py     # PowerPoint auto-generation
│   ├── pdf_generator.py      # PDF executive summary (reportlab)
│   └── excel_exporter.py     # Excel export + template generator
└── assets/
    └── styles.css            # MISA branding, RTL support, component styling
```

---

## Architectural decisions

**Tech stack: Python + Streamlit**
Chosen for single-user local deployment with zero infrastructure. No server, database, or
network required. Launches with one command. All state lives in the browser session.

**Excel as the data source**
The Excel file remains the master — the tool reads from it on upload and never writes back.
This preserves the existing AM workflow while adding a professional interface on top.

**Legacy format support**
The data loader auto-detects and converts the original `Action Items <Company>` per-sheet
format into the 5-sheet structure on upload, ensuring backward compatibility.

**Plotly for charts**
Selected for interactive, publication-quality charts that work natively in Streamlit.
All charts use the MISA brand colour palette.

**python-pptx + reportlab for exports**
Fully offline generation — no cloud APIs. The PPTX mirrors the Executive Account
Management Dashboard structure with per-investor slides. The PDF uses reportlab's
platypus layout engine for clean, paginated output.

**168-key translation dictionary**
All user-facing strings are in `config/translations.py`. Adding a new language requires
only adding a new key to each entry — no code changes.

---

## Branding colours

| Token | Hex | Use |
|-------|-----|-----|
| MISA Green | `#1B5C3F` | Primary — headers, buttons, charts |
| MISA Gold | `#C9974A` | Accent — Tier 1, highlights, export buttons |
| MISA Dark Green | `#0F3D2A` | Sidebar, gradient backgrounds |
| Off White | `#F7F7F2` | Page background, alternating table rows |

---

## Dependencies

| Package | Version | Purpose |
|---------|---------|---------|
| streamlit | ≥1.35 | Web UI framework |
| pandas | ≥2.0 | Data processing |
| plotly | ≥5.18 | Interactive charts |
| openpyxl | ≥3.1 | Excel read/write |
| python-pptx | ≥0.6.23 | PowerPoint generation |
| reportlab | ≥4.0 | PDF generation |
| xlrd | ≥2.0 | Legacy .xls support |

---

## 🌍 Growing Investment from Targeted Countries (تنمية الاستثمارات من الدول المستهدفة)

A dedicated page for the initiative to attract investment from the 118 countries whose FDI
stock in the Kingdom is below SAR 1 billion. Open it from **🌍 Targeted Countries** in the sidebar.

### Loading the initiative data

Upload any of these from the sidebar uploader. Each upload **merges** into what is already in
the app: new rows are added, existing rows are updated, nothing is deleted, and each file is
loaded once per upload.

| Workbook | Recognised by sheet | Loads |
|---|---|---|
| Master Target Tracker | `Master list` (+ `Countries`, `6-month plan`) | the 118 countries and their phases, all targets, government / support / multiplier entities, and the travel phases (trips) |
| Daily tracking workbook (per country or region, downloaded as Excel) | `المتابعة اليومية` (+ `مجالس الأعمال`, `الجهات الحكومية والداعمة` or `المضاعفون والجهات`) | target status, contact, opportunity and next step; council chairs and secretaries; government entities |
| Business councils list | `قائمة المجالس` | every Saudi business council, its chair, counterpart and rating |
| Follow-up and travel-readiness workbook | `المستهدفات` (+ `المؤشرات الرقمية`, `السجل الأسبوعي`) and one sheet per country titled «بيان جاهزية السفر» | the weekly milestones, the KPIs week by week, the weekly log, and a readiness statement for each country |
| Government follow-up file (tasks) | `المتابعة اليومية` together with `قوائم الشركات` | task status, last follow-up, result and next step by task ID; rows without an ID become new tasks; company lists marked as received close their task |

### Home page and daily workflow

The initiative opens on **Home**. It follows the ten approved steps of the methodology:

- **Where am I**: pick a country to see the ten steps, each one marked done, in progress or not started from the data, with the reason and the next action. A step can be set by hand when the data does not show it, and released again.
- **Record a meeting**: upload the minutes or a transcript, or enter the points by hand. Approving the draft adds the meeting and its tasks.
- **Today's follow-up**: every open task with its follow-up type, owner, status, last follow-up, result and next step. Download the team's follow-up file, let the team update it, and upload it again: tasks are matched by task ID.
- **Outputs**: the government follow-up file, the daily companies file, the weekly workbook, the Master Tracker and the council deck, each from one button.

The other pages are grouped into four sections: entities and opportunities, follow-up, outputs, settings.

### Weekly follow-up and travel readiness

- **📈 Weekly follow-up**: the milestones on the three tracks (founding and launch, first trip, next trips), with status, owner, what each one is waiting on, and the due date. Weeks are counted from 1 December 2026. "Close the week into the log" keeps a copy of every milestone's state for that week. KPIs are entered once a week as cumulative values.
- **🧳 Travel readiness**: one statement per country, started from a 36-item template. Each item is due a set number of days before the travel date, so changing the date moves every deadline. Readiness = «نعم» ÷ (items − «لا ينطبق»): 90% and above is ready, 70–89% nearly ready. An item linked to a milestone takes its status from the follow-up (complete = yes); the others are entered by hand.
- Both export to one Excel workbook that the sidebar uploader reads back, so the team can update the file outside the app and upload it again.
- **Decks**: the Minister update and the internal deck now end with follow-up and readiness slides. Save the latest approved Minister deck under Settings → Base decks to get that deck unchanged, with those slides added before its closing slide. Base decks stay on this computer.
- Tests: `python -m pytest tests`.

Each target keeps two separate fields: **source** (where it first came from; it does not change when another party names the same target) and **recommended by** (who recommended meeting it, for example the Federation of Chambers, a ministry sector or an authority). Both are columns in the Master Tracker and the daily file.

Load the Master Target Tracker first, so Arabic country names in the daily workbooks match.
Status values typed in the daily workbooks update the targets; values typed in the app are
kept when the Master Target Tracker is loaded again.

### The five tabs

| Tab | What it does |
|---|---|
| Countries & phases | KPIs, countries by phase and importance, and a country profile (council, targets, government entities, meetings) |
| Targets & follow-up | Filter by phase, country, priority and status; edit status, contact, opportunity, next step and RM in the table; add a target |
| Trips | Edit each phase's status, lead and dates; trip readiness checklist; priority targets and linked meetings |
| Meetings | Log a meeting by type — government, internal, stakeholders, company / investor, business council or financing partner — with decisions, next steps, owner and due date; linking it to a target marks the target as met; open and overdue follow-ups |
| Reports | Export all initiative tables to Excel; a Word brief for a trip or country; a Word update for the Minister for any period |

The initiative tables are saved with the rest of the CRM data (`~/.misa_crm/crm_data.xlsx`,
sheets starting with `GI `).

### Consolidated Master Tracker and classification
- Uploading the consolidated **Master Tracker** (sheet «الماستر») adds and updates targets and government/support entities. Nothing already in the system is removed, and follow-up fields typed in the app are kept.
- Every target and entity gets **ضمن/خارج القائمة** (inside or outside the 118-country list) and **نوع الجهة**: شركة، شركة عائلية، صندوق سيادي، صندوق خاص، مكتب عائلي، بنك، جهة تمويل تنموية، جهة حكومية، غرفة أو مجلس أو جمعية. The type is worked out by rules (`modules/initiative/classify.py`). The type source says which ones need checking, and a type set to «تم التحقق» is never overwritten by a later upload.
- The **🏢 CRM investors** tab places the investors already in the CRM's Investor Master inside or outside the list, types them, and adds the chosen ones to the initiative targets. The Investor Master itself is not changed.

### Entity cards, opportunities, minutes and tasks
- **🗂️ Entity cards:** the user picks a country, then a group (government, companies, investors and funds, family offices, financiers, councils and chambers), then a sector for private entities, then an entity to open its card. The card shows:
  - the last meeting, the last update, open and overdue items, and contacts;
  - the linked opportunities, each with its closing stage (عُرضت ← أبدى اهتماماً ← زيارة أو دراسة ← عرض أو شروط مبدئية ← اتفاقية أو مذكرة ← إغلاق / لم تناسبه) and whether it fits;
  - challenges and premium-residency status;
  - the liaison officer, for government entities;
  - for financiers: the opportunities they would finance with amount and share, and the companies they manage or that are interested;
  - meetings with their minutes, and tasks.
- **Briefing file:** a Word briefing for any card. It is built from the system data, or with Claude, which adds the profile, talking points, questions and asks.
- **💼 Opportunities:** upload Excel, PowerPoint, Word, PDF or an image. Claude extracts the city, value in USD, type, source, sector and investor incentives, offtaker and returns. The user reviews the result and saves it as a card, which can be linked to entities and downloaded as PowerPoint slides on the MISA master.
- **🤝 Meetings and tasks:** upload a meeting document in any format to get minutes on the approved «وقائع» template (`templates/waqai_template.docx`). Approving the minutes logs the meeting on the entity card, turns the actions into tasks and keeps a permanent copy. The task tracker shows open and overdue tasks across all entities.
- **⚙️ Settings:** the Claude API key. It is read from the key typed in the app, from `ANTHROPIC_API_KEY`, or from `~/.misa_crm/settings.json`. Uploaded and generated files are kept in `~/.misa_crm/files/`.

### Investor journey, decks and exports
- **Investor journey (رحلة المستثمر)** is used on every card, link and report: تعريف المستثمر ← معرفة الاهتمام ← عرض الفرصة ← الاهتمام بالفرصة ← توقيع مذكرة حسن النوايا وإبداء الرغبات ← الحوافز ← إغلاق الفرصة. «يوجد تحديات» is a flag shown alongside the stage, not a stage of its own. Stages saved under the earlier names are moved onto the journey automatically.
- **📊 Decks (PowerPoint, editable):**
  - *Minister update:* overview indicators and the journey funnel, then one slide per country, then one per investor.
  - *External, by country:* built on the saved external base deck, with the country slides regenerated (summary, opportunities and maturity, next steps and asks, priority companies). Files about the country can be uploaded, and Claude writes the content from them.
  - *Internal:* the saved internal deck with the latest status slides added.
- **Exports:** the Master Tracker and the daily tracker for any country, built from the system data in the approved layout. Both can be uploaded again after editing.
- **Add entities from any file** (business card, list, company deck, image) on the entity cards tab.
- Base decks are kept on the user's computer (`~/.misa_crm/files/templates`), never in the repository.



## Coordination: who does what, today's attention list, conflicts, and list intake

`modules/initiative/smart.py` reads the tables and tells the home page what to show. It holds no data.

- **Who does what.** Every task has a carrying entity (agency, authority, federation, council, counterpart or the
  initiative team). It is suggested from the owner field and the wording of the task, and a value chosen on the board
  is saved in `Owner Entity`. The board counts open, late and stale tasks per entity. The field travels in the
  follow-up file (column «الجهة المنفذة») and in the Master Tracker.
- **What needs attention today.** A short list at the top of the home page, most pressing first: entities without a
  compliance opinion, late tasks per carrying entity, tasks due within three days, trips ahead with gaps, decisions
  waiting, and stale tasks.
- **Conflicts.** Records that contradict each other: a travel date that differs between the readiness statement and
  the trips table, a stored target count that differs from the table, the same entity twice, a meeting status with no
  recorded meeting, top priority on a listed entity, an excluded country that is worked on, and task dates or links
  that do not hold.
- **Special files.** A country outside the phases can be marked «ملف خاص» (`Special File` in the countries table).
  It keeps its targets, tasks and compliance alert, and stays out of the phase indicators.
- **List intake.** A company list (Excel, CSV or pasted text) becomes targets with their source and recommender, opens
  the standard tasks once on their carrying entities, and gives two outputs: the daily workbook with a compliance
  sheet and the opportunity fields the sector fills in, and one card per company. The cards are built on a deck you
  upload at that moment (the slide whose title starts with «بطاقة شركة»); the deck is not stored in the repository.

Tests: `tests/test_smart.py` (synthetic data only).

## Files library

The home page has a sixth tab, **📚 مكتبة الملفات**. It lists every document kept on this computer under `~/.misa_crm/files`:
minutes, country decks, company cards, initiative decks and follow-up workbooks, grouped by section and country, with search and download.
Minutes show the meeting they belong to.

- **Add a package:** upload one `.zip`; its files are placed in their folders (`meetings/minutes`, `countries/<Country>`, `entities`, `initiative`).
  A file that is already there with the same content is skipped; a changed file is kept beside the old one. Entries that point outside the files folder are refused.
- **Add single files:** choose the initiative, the minutes folder, the entities folder or a country, then upload.
- Files stay on this computer. Nothing in the library is written to the repository.

## The final list in the daily file

The daily companies file now has three company sheets with the same columns:

- **القائمة النهائية**: every target that has a value in «موصى به من» and is not already in the Kingdom. This is the working list for the next stage:
  link the opportunity and name the relationship manager here.
- **المتابعة اليومية**: all other targets.

- **قائمة في المملكة**: companies that already have a presence in the Kingdom («لديها مقر بالسعودية؟» = نعم).
  They stay out of the final list, because no outreach is needed.

All sections are read on upload, so an edit in any of them reaches the system. A file without them still loads as before.
The Master Tracker carries the same fact in «الحضور في المملكة».
