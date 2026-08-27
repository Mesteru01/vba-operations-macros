## Overview
The **PKT Template Generator** is an automated VBA data pipeline that ingests SAP order exports (`ZQME001orders.xlsx`), splits itemized connector descriptions into discrete article numbers, enriches records with real-time stock levels via an internal REST API, and exports formatted Excel templates.

## Core Capabilities

* **Order Filtering & String Expansion:** Filters SAP orders by authorized User IDs, identifies target prefixes (`PMO`, `PMM`, `PMK`, `PMV`), and splits underscore-delimited connector descriptions into individual article rows.
* **REST API Stock Integration:** Connects directly to internal supply chain services (`WinHttp.WinHttpRequest.5.1`) to pull live stock inventory per article number, utilizing in-memory caching (`Scripting.Dictionary`) to avoid redundant HTTP requests.
* **Lightweight RegEx JSON Parsing:** Extracts plant codes, revision levels, and quantities directly from JSON API payloads using `VBScript.RegExp` without external library dependencies.
* **Business Logic & Plant Prioritization:** Automatically filters out restricted locations, ranks available inventory by plant priority, and highlights unrecognized plant locations.
* **Automated Audit Logging:** Captures non-conforming or unauthorized order requests containing connector keywords into a dedicated exception log.

## Output Structure

| Output File | Key Target | Purpose & Contents |
| :--- | :--- | :--- |
| `PKTTemplatePMO.xlsx` | `PMO` | Formatted request template pre-populated with specialized shipping instructions for Plant 58 Timișoara and live stock data. |
| `PKTTemplatePMMPMKPMV.xlsx` | `PMM`, `PMK`, `PMV` | Standard material request template containing article numbers, quantities, user references, and available stock. |
| `PKTneincarcate.xlsx` | Non-authorized IDs | Exception log preserving raw source rows for orders containing target keywords submitted by unapproved user accounts. |

## Pipeline Workflow

1. **Initialization:** Validates the presence of `ZQME001orders.xlsx`, initializes memory buffers, and constructs three target workbooks.
2. **Row Processing:** Evaluates user accounts, cleans cell strings, and expands multi-part article descriptions into row items.
3. **Stock Enrichment:** Sends GET requests to the stock endpoint, parses JSON payloads, aggregates quantities by revision/plant, and formats cell text based on availability.
4. **Layout & Formatting:** Auto-fits columns, sets header text wrapping, freezes header panes, and applies custom color coding (red text for zero stock, bold headers, italicized warnings).
5. **File Export:** Replaces existing files in the local workspace folder and returns execution status metrics via UI popup.

## Prerequisites & Usage

1. **Environment:** Microsoft Excel on Windows (requires native support for `WinHttp` and `VBScript.RegExp`).
2. **Directory Requirements:** Save the macro-enabled workbook containing this code in the same root directory as the source file `ZQME001orders.xlsx`.
3. **Execution:** Run `GeneratePKTTemplate`. Real-time processing progress will display in the Excel Status Bar.
