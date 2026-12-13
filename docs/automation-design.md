# Q60393 automated quoting system: design proposal

13 Dec 2026 · Tony · Live version: https://claude.ai/artifact/YFLwYp2hQNug1akHtVgBoF

## Summary

The proposal is a VS Code app, built with Claude, that turns a folder of drawings and supplier quotes into a filled copy of Tony's quote template, with every number traceable to its source and every guess flagged for review. It runs as six stages: ingest, extract, match quotes, take off welds and hours, cost, and write to the template. Each stage writes a plain data file that Tony can check and correct before the next stage runs.

On Q60393 the hand-run version produced material $4,735 across Pan, Reive Beam and Mounts, 121.6 m of weld, and 57.5 h of assembly. The goal is to get the same answers in minutes, with Tony's time spent only on the flagged items.

Three things stay with Tony by design: confirming weld assumptions where drawings have no symbols, resolving quote mismatches, and finished-product freight. Rates and rules live in one config file in the repo, so changing a labour rate or a weld rule never needs a code change.

## What Q60393 taught us

Each manual step worked, but each needed a different kind of judgment, and that decides how far it can be automated.

| Step done by hand | How it worked | What needed Tony | Automation outlook |
| --- | --- | --- | --- |
| BOM extraction | `pdftotext -layout` on SolidWorks PDFs, regex per BOM row (36 pan items, 744.4 kg) | Nothing for text PDFs; the GA OF-VF063801 is image-only | High for SolidWorks PDFs; scanned sheets need vision and a check |
| Quote matching | Supplier mark = detail drawing + BOM item (OF-VFX10102-1 is pan item 1) | Thickness, size and qty differences; items not quoted | High for matching; flags need a person |
| Cost split | Each line to a Cost Item; supplier freight to the most expensive part | None once the rule was stated | Full |
| Weld meterage | Joint list per part, lengths from DXF outlines (true 1:1 mm), x sides x joints x qty | Sides and edges for every joint without a symbol (only the drive beam had symbols) | Medium: rules cover most joints, the rest is review |
| Assembly hours | Weight bands per piece; set-up by started tonne; clean, pack and load by started tonne plus 2 min per item | Band thresholds; which piece is the base | High once rules are fixed |

The main lesson is that rules Tony gave in chat ("longer edges welded both sides", "freight on the most expensive part") are the real asset. The system should store them as config, not bury them in scripts.

## Pipeline stages

The pipeline has six stages, and each one reads the files of the stage before and writes its own, so any stage can be re-run alone after a correction.

```mermaid
flowchart LR
  IN[/"Job folder: drawings, DXFs, supplier quotes"/] --> S1["1 Ingest<br/>job.json"]
  S1 --> S2["2 Extract<br/>bom.csv, geometry.json"]
  S2 --> G1{"Gate 1<br/>drawings"}
  G1 --> S3["3 Match quotes<br/>quote_lines.csv, flags.csv"]
  S3 --> G2{"Gate 2<br/>quotes"}
  G2 --> S4["4 Take-offs<br/>welds.csv, hours.csv"]
  S4 --> G3{"Gate 3<br/>take-offs"}
  G3 --> S5["5 Cost<br/>costing.csv"]
  S5 --> S6["6 Write<br/>filled .xlsm + report"]
  R[("rules.yaml: rates, weld and hours rules,<br/>Cost Items, template map")] -.-> S4
  R -.-> S5
```

Tony reviews at the three gates (diamonds); everything else runs on its own.

| # | Stage | Inputs | Output file | What it does |
| --- | --- | --- | --- | --- |
| 1 | Ingest | Job folder: drawing PDFs, DXFs, supplier quote PDFs, GA | `job.json` | Lists every file, reads the title block (drawing no, rev, title), classifies each as GA, assembly, detail, flat pattern or quote, and builds the drawing tree from "referenced drawing" lists |
| 2 | Extract | PDFs and DXFs | `bom.csv`, `geometry.json` | Pulls BOM rows (item, qty, description, material, unit kg), notes such as "QTY FOR TWO" or "6mm CFW UNO", weld symbols, and part outlines from DXF |
| 3 | Match quotes | Quote PDFs, `bom.csv` | `quote_lines.csv`, `flags.csv` | Reads each quote line, matches by mark (drawing-item), then compares thickness, size, qty and grade with the BOM |
| 4 | Take-offs | `bom.csv`, `geometry.json`, rules | `welds.csv`, `hours.csv` | Builds the joint list and weld metres; applies weight and length bands for assembly hours |
| 5 | Cost | All of the above, rates | `costing.csv` | Assigns every line to a Cost Item, puts supplier freight on the most expensive part, applies mark-up and rates |
| 6 | Write | `costing.csv`, template | Filled quote workbook, review report | Writes the Materials and Workshop Fabrication blocks of "1. Project Pricing" and checks "2. Pricing Summary" totals |

CSV keeps every stage readable in Excel and diffable in git. Each row carries its source (file, page, line) and a confidence of Confirmed, Measured, Assumed or Guess, the same scale the weld workbook used.

## Where human review stays

The app stops at three review gates, and nothing reaches the template until every red flag at a gate is cleared or accepted.

1. **After extract: drawing check.** Tony confirms the drawing tree, the Cost Item for each assembly, and any BOM read from a scanned sheet.
2. **After quote matching: quote check.** Tony clears each mismatch (drawn 26 mm, quoted 25 mm), prices unquoted items, and decides on scope items such as springs and motors. Each decision is saved against the mark, so a re-quote from the same supplier reuses it.
3. **After take-offs: weld and hours check.** The app shows each joint with its assumed sides and edges, sorted by metres so the big ones come first. Tony confirms or edits; a confirmed answer can be saved as a new rule.

Two things are never automated: finished-product freight in the Transport block, and the final sign-off before the quote goes out. The review screen in VS Code is a table per gate with Accept, Edit and Make-rule buttons, and every change is logged with Tony's name and date.

## Rules and rates

All rules and rates live in one YAML file per shop (`config/rules.yaml`) plus an optional override file per job, both in the repo. Changing a rate is a one-line edit, and git shows who changed what and when.

```yaml
rates:
  labour_sell_per_hour: null   # Tony to set; cost = sell x 0.8 per template
  welding_sell_per_hour: null
  weld_deposition_m_per_hour: {6: null, 8: null}
freight:
  supplier_freight_to: most_expensive_part
  finished_product: manual
weld:
  default_sides: 2               # double fillet everywhere unless drawn otherwise
  default_size_from_note: true   # e.g. note 2: 6mm CFW UNO
  long_edges_both_sides: true
  drawing_note_wins: true        # "weld inside only" beats defaults
assembly:
  piece_minutes:
    - {max_kg: 25, min: 25, long_adder_over_m: 3, adder_min: 10}
    - {max_kg: 200, min: 60}
    - {max_kg: null, min: 90}
  setup_hours_per_started_tonne: 1
  clean_pack_hours_per_started_tonne: 1   # same tonnage logic as set-up
  clean_pack_per_item_min: 2              # added on top, per piece (BOM qty)
  base_piece_minutes: 0
cost_items:
  OF-VFX1009*: Pan
  OF-VFX1010*: Pan
  OF-VFX20019: Reive Beam
  OF-VFX30029: Mounts
  OF-VFX30030: Mounts
```

Rules are checked in order: a drawing symbol or note, then a saved per-part answer, then a shop default. The take-off output records which one applied, so Tony can see whether a number came from the drawing or from a default. Saved per-part answers (pan item 24 = 2 long edges, item 25 = 4 edges) are kept by drawing number, so a repeat feeder reuses them.

## Output into the quote template

The app writes a new copy of Tony's .xlsm for each job and never edits the master. The copy keeps its macros, conditional formatting and data validation, which rules out saving with openpyxl (it strips them, as we found on Q60393).

Two safe ways to write it, in order of preference:

1. **Excel itself, driven by a script** (xlwings on Windows or Mac). Excel opens the template, the script makes room in each block, fills cells, and Excel saves. Everything in the workbook survives. Needs Excel on the machine running the app.
2. **A paste-ready sheet** (what we did on Q60393). The app writes a separate workbook whose columns B to N match the Materials block, and Tony pastes across. Works anywhere, one manual step. The sheet states how many rows each block needs, so Tony adds lines first.

Where each output lands:

| Template area | Filled from | Notes |
| --- | --- | --- |
| Materials block, cols B-N (Cost Item to Quote Validity) | `costing.csv` material lines | One row per quote line; blue = from quote, yellow = needs input |
| Workshop Fabrication block (G hours, H minutes, I sell rate) | `hours.csv`, `welds.csv` | J cost stays the template formula (K x 0.8) |
| Transport block | Not filled | Finished-product freight stays manual |
| "2. Pricing Summary" | Read back only | App checks its SUMIFs match its own totals per Cost Item and reports any gap |

The Materials block in the master has only seven data rows (5 to 11), then the "Add Mat line" row and the Workshop Fabrication header at row 13; Q60393 alone has more quote lines than that. So before filling, the app adds rows inside each block until there is room for every line, using the template's own "Add Mat line" and "Add Fab Line" action or inserting rows inside the block the same way. That keeps the row formulas, validation and the "2. Pricing Summary" SUMIF ranges growing with the block. Because blocks then move down, the cell map (`config/template_map.yaml`) finds each block by its header text ("Materials", "Workshop Fabrication", "Coatings") and names only columns, never fixed rows. The review report goes beside the workbook and lists every flag, assumption and override for the job.

## Weaknesses we hit and how the design handles them

Every weakness from Q60393 becomes either a flag at a review gate or a rule in config; none is silently guessed.

| Weakness on Q60393 | Example | How the system handles it |
| --- | --- | --- |
| Missing weld symbols | Only the drive beam had symbols; the pan relied on note 2 (6mm CFW, full pen butt UNO) | Note-based default + shop rules; every joint not drawn is marked Assumed and listed first at gate 3, biggest metres first |
| Scanned or image-only GA | OF-VF063801 was printed to PDF with no text layer; its 12-item BOM and bolt list could only be read by eye | Render the page and read it with Claude vision; mark the BOM Guess until Tony ticks it; ask the drawing office for a native PDF as standard |
| Quote size mismatches | Item 1 drawn 26 mm, quoted 25 mm; item 9 drawn 976, quoted 972; item 31 quoted +50 mm marked "+50gr" | Compare thickness, size and qty per mark; known supplier allowances ("+50gr") become a tolerance rule so they stop flagging |
| Grade differences | Quote HA250 vs drawing G250 AS3678 | An equivalence table in config; anything not listed flags |
| Items not quoted | Pan items 28 hollow bar, 35 M20 nuts, 36 R20 bar | Red flag with "price needed"; optional stock price list for small items |
| Bought length vs used length | 80NB pipe bought 2000 mm for 240 mm of rings | Flag offcut over a threshold; Tony decides whether the whole cost stays on the part |
| Referenced drawings not supplied | Hanger OF-VFX30031, liners OF-VFX90054, springs, URAS motors | Drawing tree shows them as missing; Tony marks each as free-issue, out of scope or to be quoted |
| BOM quantity conventions | Mount BOMs say "QTY FOR TWO" | Note is read and the multiplier recorded; shown at gate 1 |
| No DXF for some sheets | No DXF for 10099/10100 assembly sheets | Lengths from detail-sheet DXFs or BOM sizes; the source column says which |
| DXF has no structure | All on layer 0, views not in blocks | Group lines and arcs by shared endpoints to get each outline, as on Q60393; match outlines to BOM sizes |
| Quote validity | Inter-Steel had no validity date; Benton valid to 17/12/2026 | Shown on the review report; a missing date flags |

## Phased build plan

The build runs in five phases, and Q60393 is the test case for every one: each phase is done only when it reproduces the Q60393 numbers Tony has checked.

```mermaid
flowchart TB
  P0["Phase 0: Foundation<br/>Repo layout, rules.yaml, template_map.yaml<br/>Port extract, build, weld and assembly scripts into stages 1-6"] -->|"Gate: re-run of Q60393 matches $4,735, 121.6 m, 57.5 h"| P1
  P1["Phase 1: Extract and match<br/>Title block and BOM reader for SolidWorks PDFs<br/>Quote readers for Inter-Steel and Benton<br/>Mismatch flags; gate 1 and 2 review tables"] -->|"Gate: two past jobs extract and match with no hand edits"| P2
  P2["Phase 2: Take-offs<br/>Weld rules: drawing, then part, then default<br/>DXF outline grouping for weld lengths<br/>Assembly hours from weight and length bands"] -->|"Gate: welds and hours within Tony's agreed margin"| P3
  P3["Phase 3: Template and app<br/>VS Code panel with the three review gates<br/>Fill the .xlsm via Excel or a paste-ready sheet<br/>Labour and weld rates added to rules.yaml"] -->|"Gate: Tony quotes a live job end to end in the app"| P4
  P4["Phase 4: Scans and learning<br/>Claude vision for image-only GAs and scans<br/>Make-rule button turns answers into rules<br/>Compare quoted with actual hours after each job"]
```

Phases 0 to 2 can run as command-line steps in VS Code before any user interface exists, so Tony gets value early. Each phase's gate is shown at the right; the app is ready for live quotes at phase 3.

## Open questions for Tony

- [ ] Labour, welding and set-up rates, and weld deposition rate per fillet size (needed for phase 3).
- [ ] Does the app machine have Excel, so it can write straight into the .xlsm, or is the paste-ready sheet fine?
- [ ] How did the Q60393 numbers compare with the "old fashioned way"? The gaps decide which rules to tune first.
- [ ] Which suppliers quote regularly? Each one needs a quote-line reader, and their usual allowances (like "+50gr") become tolerance rules.
- [ ] Can the drawing office always issue native SolidWorks PDFs and DXFs, including the GA and assembly sheets?
- [ ] Which past jobs, with their final quotes, can we use as test cases?
