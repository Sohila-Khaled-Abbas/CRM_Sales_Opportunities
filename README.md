# CRM Sales Opportunities: B2B Sales Pipeline Analysis

![Power BI](https://img.shields.io/badge/Power%20BI-Desktop-F2C811?logo=powerbi&logoColor=black)
![Format](https://img.shields.io/badge/format-PBIP%20%2B%20TMDL-1f6feb)
![Source](https://img.shields.io/badge/source-Microsoft%20Access-A4373A?logo=microsoftaccess&logoColor=white)
![Pages](https://img.shields.io/badge/report-4%20pages%20%7C%203840%C3%972160-2ea043)

A four-page Power BI report that takes a B2B sales pipeline from a **Microsoft Access database** to a decision surface a sales manager can use: where the pipeline is stuck, how fast deals move, who is closing, and which accounts and products actually win.

The starting point is the part most portfolio projects skip. The source is a real Access database (`CRM_Sales_Pipeline.accdb`), not a tidy CSV: Power Query opens it, navigates its tables, cleans them and shapes them into a star schema. Everything downstream, the model, the 19 DAX measures, the four 4K pages, is built on top of that pipeline and stored as readable text in a Power BI Project (`.pbip`) with TMDL for the model and PBIR for the report, so the whole build is version-controlled with Git.

<!-- Optional: drop screenshots into docs/images/ and uncomment.
![Pipeline Command](docs/images/pipeline-command.png)
![Sales Org Velocity](docs/images/sales-org-velocity.png)
-->

## Contents

- [CRM Sales Opportunities: B2B Sales Pipeline Analysis](#crm-sales-opportunities-b2b-sales-pipeline-analysis)
  - [Contents](#contents)
  - [What this project is](#what-this-project-is)
  - [Business questions](#business-questions)
  - [How the data gets in](#how-the-data-gets-in)
  - [Data model](#data-model)
  - [Report pages](#report-pages)
  - [Measures and the custom cards](#measures-and-the-custom-cards)
  - [Repository structure](#repository-structure)
  - [Getting started](#getting-started)
  - [Version control workflow](#version-control-workflow)
  - [Source data](#source-data)
  - [Known limitations](#known-limitations)
  - [What I would build next](#what-i-would-build-next)
  - [Attribution](#attribution)

## What this project is

A sales pipeline is easy to report badly. One "total pipeline value" number hides the fact that most of the value sits in deals that will never close, and a win rate calculated over every row hides the difference between a rep who closes small deals fast and one who sits on large deals for months.

This report was built to answer those questions properly, on the full opportunity history of a (fictional) computer hardware company. It does four things:

1. **Gets the data out of Access properly.** One parameter holds the database path. Every query reads from it, so the model is not tied to a hardcoded location in five separate places, and the cleaning lives in Power Query where it is visible and reviewable rather than buried in a database view.
2. **Models the pipeline as a star schema** so every metric can be sliced by account, product, sales team and date without ambiguity.
3. **Separates the two questions people confuse**: how much pipeline exists, and how much of it converts. Open pipeline value, win rate and cycle time are defined as separate measures with explicit denominators.
4. **Presents it on a designed 4K canvas**, with KPI cards built as HTML/CSS rendered from DAX rather than dropped in as default visuals.

The model, the M code, the DAX and the page design are my own work.

## Business questions

The report is organised around four questions a sales manager asks in order:

| # | Question | Where it is answered |
|---|----------|----------------------|
| 1 | How healthy is the pipeline right now, and where is the value concentrated? | Pipeline Command |
| 2 | How fast do deals move, and who converts them? | Sales Org Velocity |
| 3 | Which accounts and which products win, and at what price? | Account & SKU Intel |
| 4 | What should I look at first? | Home |

## How the data gets in

This is the core of the build, and it runs in Power Query, not in the report.

**One parameter, no scattered paths.** `pAccessPath` holds the path to `database\CRM_Sales_Pipeline.accdb`. Every table query starts from that parameter, so moving the database, or opening the project on another machine, means changing one value instead of editing five queries. The parameter is defined in `expressions.tmdl` and is editable in Desktop under `Transform data > Manage Parameters`.

**The connection.** Each query calls the Access connector with navigation properties turned off:

```m
// One connector call per table, all driven by the same parameter
Access.Database( pAccessPath, [CreateNavigationProperties = false] )
```

`CreateNavigationProperties = false` stops Power Query from adding a navigation column for every relationship in the database. The tables come back flat, the column list stays predictable, and there are no hidden navigation steps for a later refresh to trip over. Each query then navigates to its own table (`accounts`, `products`, `sales_pipeline`, `sales_teams`) and drops the navigation columns the connector returns.

**The cleaning each table gets.** The source has the usual hand-maintained-database problems: stray whitespace, inconsistent capitalisation, three misspelled categories, and dates stored with a time component. All of it is fixed in M, before the model sees it:

| Query | What the M code does |
|-------|----------------------|
| `accounts` | Trims text columns and proper-cases `sector`. Fixes three data entry errors: `Technolgy` to `Technology`, `Philipines` to `Philippines`, `dambase` to `Dambase`. Fills a blank `subsidiary_of` with `Independent`. Adds a **Parent Account** rollup and an **Account Structure** classification (`Parent Company`, `Subsidiary`, `Standalone`). Sets the key on `account`. |
| `products` | Trims text and sets the key on `product`. |
| `sales_teams` | Trims text and sets the key on `sales_agent`. Builds a **Sales Org Hierarchy**: `regional_office` > `manager` > `sales_agent`. |
| `sales_pipeline` | Fixes `GTXPro` to `GTX Pro` and `dambase` to `Dambase`. Strips the time component so `engage_date` and `close_date` are dates, not timestamps. Sets the key on `opportunity_id`. |
| `Dim_Date` | Built in M from the fact table's two date columns, snapped to whole calendar years so the date table covers every date the fact table can reference. Columns: `Year`, `Quarter Number`, `Quarter`, `Month Number`, `Month`, `Year-Month`, `Year-Month Sort`, `Day of Week`, `Day of Week Number`. Sort-by columns are set so months and quarters sort chronologically instead of alphabetically. |

Two things follow from doing the work here:

- **The DAX stays simple.** Because sector names, product names and the account hierarchy are already clean, measures do not need defensive `SWITCH` logic or spelling workarounds.
- **The cleaning is reviewable.** It is M code in `.tmdl` files, so a change to a spelling fix or a new derived column shows up as a readable diff in Git, not as a click buried in a `.pbix`.

## Data model

A star schema: one fact table at the grain of a single sales opportunity, four dimensions around it.

```mermaid
erDiagram
    Dim_Accounts    ||--o{ Fact_SalesPipeline : "account"
    Dim_Products    ||--o{ Fact_SalesPipeline : "product"
    Dim_SalesTeams  ||--o{ Fact_SalesPipeline : "sales_agent"
    Dim_Date        ||--o{ Fact_SalesPipeline : "engage_date / close_date"

    Fact_SalesPipeline {
        string  opportunity_id PK
        string  account FK
        string  product FK
        string  sales_agent FK
        string  deal_stage
        date    engage_date FK
        date    close_date
        decimal close_value
    }

    Dim_Accounts {
        string  account PK
        string  sector
        int     year_established
        decimal revenue
        int     employees
        string  office_location
        string  subsidiary_of
        string  parent_account
        string  account_structure
    }

    Dim_Products {
        string  product PK
        string  series
        decimal sales_price
    }

    Dim_SalesTeams {
        string  sales_agent PK
        string  manager
        string  regional_office
    }

    Dim_Date {
        date    Date PK
        int     Year
        int     Quarter
        int     Month
        string  MonthName
    }
```

| Table | Type | Grain | Key | Notes |
|-------|------|-------|-----|-------|
| `Fact_SalesPipeline` | Fact | One row per sales opportunity | `opportunity_id` | Deal stage, engage date, close date, close value |
| `Dim_Accounts` | Dimension | One row per customer account | `account` | Sector, revenue, employees, office location, parent account and account structure |
| `Dim_Products` | Dimension | One row per product | `product` | Product series and list price |
| `Dim_SalesTeams` | Dimension | One row per sales agent | `sales_agent` | Manager, regional office, sales org hierarchy |
| `Dim_Date` | Dimension | One row per calendar date | `Date` | Built in M from the fact table's date range, covers engage date and close date |

Design decisions worth knowing:

- **One fact, four dimensions, no snowflaking.** Accounts, products and sales teams each sit in a single flat dimension, so a slice never has to walk a chain of lookup tables to reach the fact.
- **Two dates, one dimension.** The active relationship from `Dim_Date` follows the engage date; measures that need to look at close date switch the relationship with `USERELATIONSHIP` instead of carrying a second, near-duplicate date table.
- **`close_value` is only meaningful on closed deals.** Open opportunities carry no value in that column, which is why open pipeline value and won revenue are separate measures rather than one sum.
- **Hierarchies are modelled, not improvised.** The sales org hierarchy and the account structure classification come from Power Query, so drill-down behaviour is the same on every page.

## Report pages

Four pages, each on a **3840 x 2160** canvas (4K, 16:9), designed for a large-format display and a fixed layout rather than a phone screen. The theme is a single JSON file in `theme/`, applied to all four pages.

| Page | Purpose | What is on it |
|------|---------|---------------|
| **Home** | Landing page and summary | Headline KPIs, a short read on the current quarter, navigation into the three analysis pages |
| **Pipeline Command** | Pipeline health | Open pipeline value and deal counts by stage, value by product and by sales agent, conversion from stage to stage |
| **Sales Org Velocity** | Speed and conversion | Cycle time from engage date to close date, win rate by team, manager and agent, quarter-over-quarter trend |
| **Account & SKU Intel** | Customer and product detail | Revenue and win rate by account and by sector, product series performance, account-level drill-down |

The canvas is deliberately not responsive. It is a presentation surface, sized for a 4K screen or a projector.

## Measures and the custom cards

The model holds **19 DAX measures**, in four groups:

| Group | What it covers |
|-------|----------------|
| Volume | Opportunity counts, open deals, deals by stage |
| Value | Open pipeline value, won revenue, average deal size |
| Conversion | Win rate, stage-to-stage conversion, with explicit denominators |
| Velocity | Days to close, cycle time by team, period-over-period change |

A handful of measures return **HTML and CSS as strings** and are rendered as cards on the page instead of using native visuals. That is what gives the report its typography and layout, but it has a real cost: each card is a long DAX string with its own inline CSS, so a change to the shared look means editing several measures, and the diffs in Git are noisy. See [Known limitations](#known-limitations).

## Repository structure

```
CRM Sales Opportunities/
├── data/
│   ├── accounts.csv
│   ├── products.csv
│   ├── sales_pipeline.csv
│   ├── sales_teams.csv
│   └── data_dictionary.csv
├── database/
│   └── CRM_Sales_Pipeline.accdb          # the source database
├── report/
│   ├── CRM Sales Opportunities_Report.pbip
│   ├── CRM Sales Opportunities_Report.Report/
│   │   ├── definition.pbir                # which semantic model the report uses
│   │   ├── definition/
│   │   │   ├── report.json                # theme, registered images
│   │   │   ├── version.json
│   │   │   └── pages/                     # one folder per page, one visual.json per visual
│   │   ├── StaticResources/               # images and theme files
│   │   └── .pbi/                          # local settings and cache (not committed)
│   └── CRM Sales Opportunities_Report.SemanticModel/
│       ├── definition.pbism               # model format version
│       ├── definition/
│       │   ├── model.tmdl                 # model-level settings
│       │   ├── database.tmdl
│       │   ├── relationships.tmdl
│       │   ├── expressions.tmdl           # pAccessPath and the Access connection
│       │   ├── functions.tmdl
│       │   ├── tables/                    # one .tmdl per table, plus the measures table
│       │   └── cultures/en-US.tmdl
│       ├── diagramLayout.json             # model diagram layout
│       └── .pbi/                          # cache.abf and local settings (not committed)
├── theme/
│   ├── CRM_4K_SaaS_theme.json
│   └── icons/
│       ├── favicon.svg
│       ├── geometric-mark.svg
│       └── wordmark.svg
├── .gitignore
└── README.md
```

Power BI Desktop creates the `.Report` and `.SemanticModel` folders next to the `.pbip`, and the `.pbi` subfolders inside them hold machine-local state. The `.pbip` file is the entry point; `definition.pbir` opens the same report if you point Desktop at it directly.

The theme JSON and the icon set sit outside the report folder on purpose: design assets stay readable and diffable without digging into `report/`, and the icons can be swapped without touching project files.

## Getting started

**Prerequisites**

- Power BI Desktop, current version
- The Power BI Project preview features enabled: `File > Options and settings > Options > Preview features`, then tick the PBIP save option with **TMDL** for the model and **PBIR** for the report
- A copy of the Access database (see below)
- Git, and optionally VS Code with the TMDL extension for reading `.tmdl` files

**Open the project**

Clone the repository (the green **Code** button gives you the URL), then open:

```
report/CRM Sales Opportunities_Report.pbip
```

The project ships without `.pbi/cache.abf`, the local copy of the model data. Desktop opens the full model with no rows loaded, so **click Refresh once** after opening.

**Point it at your copy of the database**

The database ships with the repository at `database/CRM_Sales_Pipeline.accdb`, so a clone can refresh without hunting for data. One step:

1. In Power BI Desktop: `Transform data > Manage Parameters > pAccessPath`, and set it to the full path of that file on your machine, for example `D:\...\CRM Sales Opportunities\database\CRM_Sales_Pipeline.accdb`.

Reading an `.accdb` needs the Microsoft Access Database Engine (ACE) provider installed on the machine. Power BI Desktop ships with a working provider; if the connector cannot be found, install the 64-bit ACE redistributable from Microsoft.

Refresh. Every query reads the path from that one parameter.

## Version control workflow

This is the reason the project is a `.pbip` and not a `.pbix`. A `.pbix` is a single binary blob: change one colour and Git records that "a file changed", with no way to review it and no way to merge two people's work. A PBIP folder is text, so a change to one measure shows up as a diff of one `.tmdl` file.

**The loop**

1. Open the `.pbip` in Power BI Desktop and make the change.
2. Save. The files in the folder change, not a blob.
3. In VS Code, review the diff. `Source Control` lists exactly which `.tmdl`, `.json` and `visual.json` files moved.
4. Commit with a message that says what changed, and push.

```bash
git add .
git commit -m "Win rate: exclude deals still open from the denominator"
git push
```

**First push**

```bash
git add .
git commit -m "Initial commit: CRM Sales Opportunities report"
git branch -M main
git remote add origin https://github.com/Sohila-Khaled-Abbas/CRM_Sales_Opportunities.git
git push -u origin main
```

**Housekeeping that saves trouble later**

- **Line endings.** Power BI Desktop writes CRLF. Tell Git to normalise them, or every save looks like the whole file changed:

  ```bash
  git config --global core.autocrlf true
  ```

- **Hand-edited files** (TMDL or JSON edited outside Desktop) must be saved as UTF-8 **without BOM**, or Desktop will refuse to apply them.
- **What not to commit**: `.pbi/cache.abf`, `.pbi/localSettings.json`, `.pbi/unappliedChanges.json`, any `.pbix`. All handled by the `.gitignore` in this repo. The `.accdb` is tracked on purpose, because it is the source the project demonstrates.
- **Rolling back** one file to an earlier commit:

  ```bash
  git checkout <commit-sha> -- "report/CRM Sales Opportunities_Report.SemanticModel/definition/tables/<table>.tmdl"
  ```

- **Branches** work normally. Create one per experiment, because a TMDL merge conflict is readable and fixable, while a `.pbix` conflict is not.

## Source data

The model reads from `database/CRM_Sales_Pipeline.accdb`. The same records are also in `data/` as CSV, exported from the database and kept in the repo so the schema and sample values are visible without opening Access. Nothing in the model reads those CSVs.

| File | Grain | Key fields |
|------|-------|------------|
| `sales_pipeline.csv` | One row per opportunity | `opportunity_id`, `sales_agent`, `product`, `account`, `deal_stage`, `engage_date`, `close_date`, `close_value` |
| `accounts.csv` | One row per customer account | `account`, `sector`, `year_established`, `revenue`, `employees`, `office_location`, `subsidiary_of` |
| `products.csv` | One row per product | `product`, `series`, `sales_price` |
| `sales_teams.csv` | One row per sales agent | `sales_agent`, `manager`, `regional_office` |
| `data_dictionary.csv` | Field definitions | `Table`, `Field`, `Description` |

`data_dictionary.csv` is the authoritative field list. `deal_stage` runs from prospecting through engaging and won or lost; `close_value` is only populated for closed deals.

## Known limitations

These are the things I would fix before calling this production-grade.

1. **The database is a binary in the repo.** `CRM_Sales_Pipeline.accdb` is committed on purpose, because the Access pipeline is the thing being demonstrated and a clone should refresh without extra steps. The cost is that Git stores every version of a binary whole: it has no reviewable diff and it grows the history each time it changes. Editing the data and committing repeatedly is the pattern to avoid. If the file ever starts changing often, Git LFS is the right home for it.
2. **The parameter holds an absolute path.** The current value of `pAccessPath` is my machine's path, so it is visible in `expressions.tmdl`. It has to be changed once after cloning.
3. **Fixed 4K canvas.** The layout is designed at 3840 x 2160. On a 1080p laptop the type is small, and it does not reflow for mobile. A second, smaller layout or a responsive theme would be the fix.
4. **HTML cards are long DAX strings.** Several measures build HTML and CSS by concatenation. They look good, but the CSS is repeated per measure and they diff badly in Git. A shared CSS measure, or moving to a proper custom visual, would cut that maintenance cost.
5. **No test layer.** There is no data quality check or measure regression test. A handful of assertions on row counts, key uniqueness and stage values would catch a broken refresh before the numbers reach a page.
6. **Desktop only.** Nothing here is published to the Power BI service, so there is no scheduled refresh, no row-level security and no sharing model. An Access source also needs an on-premises data gateway before it can be scheduled in the service.
7. **The data is synthetic.** Every account, product and sales agent is fictional. The report demonstrates method and design, not conclusions about a real market.
8. **Preview features required.** PBIP with TMDL and PBIR needs a current Power BI Desktop with those preview features on. Older builds cannot open the project.

## What I would build next

- Pull the shared card CSS into one measure so the look is defined once.
- Add a small data quality page or a Power Query validation step on the fact table.
- Publish to a Fabric workspace through an on-premises data gateway and wire Git integration, so the repo becomes the source of truth for a deployed report.

## Attribution

**Data.** CRM Sales Opportunities dataset, published by [Maven Analytics](https://mavenanalytics.io/data-playground/crm-sales-opportunities) as a free playground dataset and listed there as public domain, originally sourced from data.world. It describes a fictional computer hardware company; no real company, customer or employee data is included in this repository. The Access database in `database/` is a local copy of those records.

**Work.** The Power Query implementation, the semantic model, the DAX, the report design and the page layout are my own. The dataset is not.

---

Built by **Sohila Abbas** ([@Sohila-Khaled-Abbas](https://github.com/Sohila-Khaled-Abbas)). Questions or feedback: open an issue on this repository.