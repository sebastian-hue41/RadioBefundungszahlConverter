# RadioBefundungszahlConverter

Generates a **Facharzt-Auswertung** xlsx report for Radiology by cross-referencing a per-physician examination statistics file against a procedure-to-section mapping file, with optional colour-coded target comparison.

Available as a **CLI tool** and as an **iii web worker** (both on this branch, `main`), and as a **local desktop app**
for Windows, macOS and Linux (branch `local`, see below).

### Local desktop app (Windows, macOS, Linux)

There is also a version for your own computer: you start one program, your browser opens a page, you choose the
statistics file and the maps and download the Excel. No command line, nothing is sent anywhere. It lives on the branch
[`local`](https://github.com/sebastian-hue41/RadioBefundungszahlConverter/tree/local) and is built for each system with PyInstaller.

**Step-by-step installation guide:** [local_app/README.md on the branch `local`](https://github.com/sebastian-hue41/RadioBefundungszahlConverter/blob/local/local_app/README.md#1-install-and-start-it)

Contributor: [Sumpf4140](https://github.com/Sumpf4140)

---

## Table of contents

1. [What it does](#what-it-does)
2. [How it works](#how-it-works)
3. [Package structure](#package-structure)
4. [CLI usage](#cli-usage)
5. [Web integration (iii)](#web-integration-iii)
   - [What is iii?](#what-is-iii)
   - [Prerequisites](#prerequisites-web)
   - [Running the worker](#running-the-worker)
   - [HTTP API](#http-api)
   - [Calling the API](#calling-the-api)
6. [Input file requirements](#input-file-requirements)
7. [Server side file requirements](#server-side-file-requirements)
8. [Reference amounts and colour coding](#reference-amounts-and-colour-coding)
9. [Error handling](#error-handling)
10. [Security](#security)

---

## What it does

Given one user-supplied input file and two confidential server-side files:

| File | Source | Content |
|---|---|---|
| `statistics.xlsx` | Uploaded by user | Raw examination log exported from the RIS — one row per individual Leistung, grouped by patient visit (IND1/IND2 indices) |
| `map.xlsx` | Server-side only | Lookup table mapping every procedure code (`Leist0`) to one or more radiology sections — confidential, never uploaded by clients |
| `reference_amount.xlsx` | Server-side only | Required examination counts per section — adds a colour-coded **Benötigt** column to the output; confidential, never uploaded by clients |

The tool produces a single output xlsx with:
- **Rows** — radiology sections from the map (e.g. MRT, US gesamt, Mamma gesamt)
- **Columns** — one per year found in the data, plus a **Gesamt** total and (if reference data is present) a **Benötigt** target column
- **Cells** — count of examinations that belong to that section in that year
- **Colour coding** on the Gesamt cell showing how close the physician is to reaching the required amount
- Procedures not found in the map are appended as extra rows so nothing is silently lost
- A footer section notes any count discrepancies, merged map duplicates, and warnings

The output xlsx is built **entirely in memory** — no files are written to disk on the server.

---

## How it works

### The two input files

**statistics.xlsx** is the raw export from your RIS. Each row is one billed procedure (Leistung). A single patient visit can produce multiple rows.

**map.xlsx** is a lookup table you maintain. It maps every procedure short code to one or more radiology sections and specifies how many times it counts there.

### The four key columns

| Column | Role |
|---|---|
| **Leist-Kurz** | Short procedure code — the key used to look up the section assignment in the map |
| **DokDatum** | Date of the examination visit — used to assign each procedure to a year |
| **IND1** | Patient/visit identifier — one value per patient visit |
| **IND2** | Position of this procedure within the visit (1, 2, 3 …) |

### Date carry-forward

The RIS only writes `DokDatum` on the **first row of each visit** (IND2 = 1). All subsequent rows in the same visit leave it blank. The loader carries the last seen date forward automatically, so every procedure from the same visit is counted in the same year. A new visit (another `IND1`) whose first row has no `DokDatum` does not inherit the date of the visit before it: its rows are skipped with a warning and show up in the count check.

### How IND2 computes the expected total

Rather than counting rows (which can be skipped for bad dates or missing codes), the tool derives an independent expected total from the IND2 sequence alone.

Walk the IND2 values in order. Whenever the next value is **≤ the current value** — or the list ends — the current row is the last in its group, and its IND2 value is exactly the group's size. Sum those values.

```
IND2 sequence:  1  2  3 │ 1  2 │ 1
                         ↑     ↑     ← group boundaries (next ≤ current or end)
Group sizes:       3       2     1   →  total = 6
```

After loading, the number of successfully processed rows is compared against this total. Any discrepancy means rows were silently dropped (bad date, missing Leist-Kurz) and is flagged in the output footer.

### Map lookup and section counting

For each loaded examination, the tool looks up its `Leist-Kurz` in the map:

- **Found** — for every section in the map entry where the weight `val ≥ 1`, add `val` to that section's counter for that year. A weight of `2` means one procedure counts twice — used for multi-region scans that are billed separately for each body region.
- **Not found** — the procedure is appended as its own row using its human-readable `Leistung` name, so nothing is silently lost. It is counted under its own code. If that name is also the name of a section, of a reference row or of another missing code, the code is added to the row name (for example `Drainage (RXXDR)`), so its count never ends up in another row.

### End-to-end summary

```
statistics.xlsx
  ├─ IND2 sequence  ──────────────────────────→  expected total (cross-check)
  ├─ DokDatum  ──→  carry-forward  ──────────→  year per row
  └─ Leist-Kurz  ─────────────────────┐
                                       ↓
map.xlsx:  Leist-Kurz → {section: weight, …}
                                       ↓
                        counts[section][year] += weight
                                       ↓
                        output.xlsx: section rows × year columns
```

---

## Package structure

```
core/
  input_handler.py   Security validation + data loading (statistics, map, reference)
  logic.py           Pure processing: matching, aggregation, count verification
  output_handler.py  Styled xlsx generation (in-memory and disk variants)

cli/
  main.py            CLI entry point (argparse) — uses core/, writes to disk

web/
  worker.py          iii HTTP worker — uses core/, streams xlsx back to client

requirements.txt      CLI dependencies (openpyxl), exact versions
requirements-web.txt  Web worker dependencies (openpyxl + iii-sdk), exact versions
requirements-dev.txt  Test dependencies (pytest + openpyxl), exact versions
```

The `core/` layer has no I/O and no side effects. Both the CLI and the web worker call the same functions — the only difference is how files arrive (paths vs. in-memory bytes) and how the result leaves (saved to disk vs. streamed over HTTP).

---

## CLI usage

```bash
pip install -r requirements.txt
python -m cli.main <statistics.xlsx> <map.xlsx> [options]
```

### Options

| Flag | Default | Description |
|---|---|---|
| `--output DIR` | `.` (current directory) | Directory where the output file is saved |
| `--include-underscore` | off | Include `_`-prefixed section columns from the map |
| `--reference FILE` | `reference_amount.xlsx` (auto-detected in CWD) | Path to the reference file with required amounts per section |
| `--overwrite` | off | Replace an existing output file of the same name. Without it, the existing file is kept and the new one is saved as `<name>_2.xlsx`, `<name>_3.xlsx`, … (the same staff member evaluated with another map gets the same name) |

The file name is built from the Mitarbeiter and Befunddatum of the statistics; very long values are shortened so the name stays within the limits of the file system.

### Examples

```bash
# Basic — auto-detects reference_amount.xlsx in the current directory
python -m cli.main 2024_Statistik_DR_EXAMPLE.xlsx mapped_leistungen.xlsx

# Save to a specific folder
python -m cli.main 2024_Statistik_DR_EXAMPLE.xlsx mapped_leistungen.xlsx --output ./reports

# Specify a custom reference file
python -m cli.main 2024_Statistik_DR_EXAMPLE.xlsx mapped_leistungen.xlsx --reference targets_2024.xlsx
```

---

## Web integration (iii)

### What is iii?

[iii](https://github.com/iii-hq) is a lightweight backend infrastructure platform. You register Python functions as **workers** that connect to a central **iii engine** over WebSocket. The engine exposes the workers as HTTP endpoints and handles routing, load-balancing, and streaming — the worker code never opens a port itself.

```
Browser / API client
        │  POST /convert (multipart)
        ▼
  iii engine  ──WebSocket──►  web/worker.py
        │                          │
        │◄──── xlsx bytes ─────────┘
        ▼
  HTTP response (application/vnd.openxmlformats...)
```

The worker receives the raw HTTP request (headers + body) as structured objects and writes the response back through the same WebSocket connection. The engine handles TLS, keep-alive, and buffering.

### Prerequisites (web)

```bash
pip install -r requirements-web.txt
```

All versions are pinned (`==`) so a fresh install behaves like the tested one. `iii-sdk` is pinned to 0.11.3, the release the worker was written against: `web/worker.py` needs `from iii import http`, which exists up to 0.19.7 and is gone from 0.20.0. If your engine requires a newer SDK, change the pin and re-check the worker.

You also need a running iii engine. Follow the [iii setup guide](https://github.com/iii-hq) to start one, or point `III_ENGINE_URL` at an existing instance.

### Running the worker

```bash
# From the project root:
python -m web.worker
```

Environment variables:

| Variable | Default | Description |
|---|---|---|
| `III_ENGINE_URL` | `ws://localhost:49134` | WebSocket URL of the iii engine |
| `WORKER_NAME` | `befundungszahl-converter` | Display name shown in the iii console |
| `MAP_FILE` | `map.xlsx` | Path to the server-side map file |
| `REFERENCE_FILE` | `reference_amount.xlsx` | Path to the server-side reference amounts file |
| `INCLUDE_UNDERSCORE_COLUMNS` | `false` | Set to `true` to include `_`-prefixed section columns from the map |

The worker registers itself with the engine on startup and logs a ready message:

```
INFO web.worker: Connecting to iii engine at ws://localhost:49134 ...
INFO web.worker: Worker 'befundungszahl-converter' ready — POST /convert
```

Once the worker is registered, the engine exposes the endpoint at:

```
POST http://<engine-host>/convert
```

### HTTP API

#### `POST /convert`

Upload the statistics file as `multipart/form-data`. The map is loaded server-side — clients never supply it. The server processes everything in memory and returns the output xlsx as a binary download — nothing is written to disk.

**Request fields:**

| Field | Type | Required | Description |
|---|---|---|---|
| `statistics` | file (`.xlsx`) | Yes | MitarbeiterStatistik export from the RIS |

**Responses:**

| Status | Content-Type | Description |
|---|---|---|
| `200` | `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet` | Output xlsx file as a binary stream |
| `400` | `application/json` | Bad request — missing required field or wrong content type |
| `413` | `application/json` | Upload too large (> 50 MB for the statistics file, > 60 MB total body) |
| `422` | `application/json` | Validation failure — file is malformed, malicious, or structurally invalid |
| `500` | `application/json` | Unexpected server error |
| `503` | `application/json` | Processing timed out (> 60 s) |

All responses include `X-Content-Type-Options: nosniff` and `Cache-Control: no-store`.

Error responses have the shape:
```json
{ "error": "human-readable description" }
```

### Calling the API

#### curl

```bash
curl -X POST http://localhost:<engine-port>/convert \
  -F "statistics=@2024_Statistik_DR_EXAMPLE.xlsx" \
  --output Auswertung.xlsx
```

#### Python (requests)

```python
import requests

with open("2024_Statistik_DR_EXAMPLE.xlsx", "rb") as stats:
    response = requests.post(
        "http://localhost:<engine-port>/convert",
        files={
            "statistics": ("statistics.xlsx", stats, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
        },
    )
    response.raise_for_status()
    with open("Auswertung.xlsx", "wb") as out:
        out.write(response.content)
```

---

## Input file requirements

### statistics.xlsx

Exported from the RIS (e.g. ORBIS MitarbeiterStatistik). Expected structure:

- **G6** — label `Befunddatum`, **H6** — date range string
- **G7** — label `Mitarbeiter`, **H7** — employee code
- **L8** — total Befunddokumente count (displayed for reference only)
- **Row 10** — column headers including `DokDatum`, `Leistung`, `Leist-Kurz`, `IND1`, `IND2`
- **Rows 11+** — one row per individual Leistung; rows belonging to the same patient visit share the same `IND1` value and have sequential `IND2` values (1, 2, 3 …); only the first row in each group carries a `DokDatum`

The tool counts total Leistungen using an IND2-based group-end algorithm: when the next IND2 value is ≤ the current, the current row ends its group and its IND2 value is the group size.

---

## Server side file requirements

These files are **confidential** and reside on the server. Clients never upload or interact with them directly. Administrators configure their paths via environment variables.

### map.xlsx (Leistungen Map)

A mapping table. Expected structure:

- **B1** — must be `Leist0` (procedure code column)
- **F1** — must be `DL Gefäße` (first section column)
- **Column B** — procedure short codes matching `Leist-Kurz` in the statistics file
- **Columns F onwards** — section names; a cell value of `1` means the procedure belongs to that section, `2` that it counts twice there, an empty cell or `0` that it does not count there
- Every section column needs a name of its own; a name used for two columns refuses the map
- A section cell must be empty or a whole number (`0`, `1`, `2`, …; `1.0` and the text `"1"` are read as `1`). Anything else (`1.5`, `-1`, `x`, a date) refuses the map with a message that names the cells, because such a value would otherwise be counted wrongly without a word

Duplicate procedure codes are resolved automatically: if both entries have section assignments, values are merged by taking the maximum per column. A warning is written to the output noting which codes were affected.

Configured via the `MAP_FILE` environment variable (default: `map.xlsx`).

### reference_amount.xlsx

Required examination counts per section. Controls the **Benötigt** column and colour-coded output. Expected structure:

| Column A | Column B | Column C |
|---|---|---|
| Leistungsbereich | Benötigt | Includiert (optional) |
| MRT | 3000 | |
| Interventionen | | Vask. Intervention; non-vask Intervention |
| … | … | … |

- **Column A** — section name (must match a section column in the map)
- **Column B** — required count (positive integer); rows with an empty Benötigt cell are tracked for ordering but receive no target
- **Column C** — optional semicolon-separated list of component sections for a **combination row**: a virtual row that aggregates multiple map sections; the individual component sections are not removed from the output

Configured via the `REFERENCE_FILE` environment variable (default: `reference_amount.xlsx`). The reference file is optional, so processing continues without it, but nothing is dropped silently: if the file is absent, rejected or only partly usable, the reason is listed on the result sheet under **Hinweis: Probleme mit der Referenzdatei** (and logged, and printed as `WARNING (reference)` by the CLI). `load_reference_data` returns these reasons as `problems`, one German sentence each. They never contain a path or the content of a cell; at most 20 are listed, the rest is counted. The one case that stays quiet is the CLI without `--reference` and without a `reference_amount.xlsx` in the current directory.

---

## Reference amounts and colour coding

When reference data is present (loaded server-side from `reference_amount.xlsx`), the output includes a **Benötigt** column and conditional colour coding on the **Gesamt** cell. See [Server side file requirements](#server-side-file-requirements) for the file format.

### Colour coding

When reference data is present, the **Gesamt** cell for each section is colour-coded using Excel **conditional formatting** — the colour updates live when the user edits a Benötigt value directly in the output file, without needing to regenerate it.

| Colour | Meaning |
|---|---|
| Green | ≥ 100 % of required — target met |
| Yellow | ≥ 80 % — close to target |
| Orange | ≥ 50 % — halfway |
| Red | < 50 % — well below target |

---

## Error handling

| Situation | Behaviour |
|---|---|
| H6 / H7 / L8 missing | Generic output filename + note in output file; processing continues |
| `Leist-Kurz` column missing | Fatal error — file is not a valid statistics export |
| `B1 ≠ Leist0` | Fatal error — map file is invalid |
| `F1 ≠ DL Gefäße` | Structured error (recoverable — admin can supply a corrected map) |
| Procedure not found in map | Appended as its own row in output (the code is added to the row name if the name is already taken); processing continues |
| Duplicate map entries, conflicting | Merged by max-per-column; noted in output footer |
| Duplicate map entries, identical | Silently deduplicated |
| Two map section columns with the same name | Fatal error — map file is invalid |
| Map section cell that is not empty or a whole number ≥ 0 | Fatal error — map file is invalid; the message names the cells |
| Formula injection in a code, a map cell or a map section name | Fatal error — file rejected as potentially malicious |
| `Leistung` text of the statistics that looks like a formula | The text is not used (the code stands in for it); warning in the output; processing continues |
| Output file of the same name already exists (CLI) | Kept; the new file gets `_2`, `_3`, … (`--overwrite` replaces it) |
| XML entity (DTD) declaration or non-UTF-8 XML in a file | Fatal error — file rejected as potentially malicious |
| Damaged or malformed content inside a file (cut-off XML, missing part) | Fatal error with a clear message — 422 on the web, an `ERROR` line on the CLI |
| The result would contain a formula or a link | Fatal error — nothing is delivered or written (500 on the web) |
| VBA macros in file | Fatal error — file rejected |
| File > 50 MB | Fatal error (CLI) / 413 response (web) — applies to the statistics upload |
| Rows with unparseable dates | Skipped with a per-row warning; noted in output |
| Count mismatch (processed ≠ expected) | Non-fatal; noted in output footer |
| Reference file not found, unreadable or fails the security check | Benötigt column omitted; processing continues; the reason is on the result sheet, in the log and (CLI) on stderr |
| Individual reference row unusable (negative or non-numeric amount, amount > 1 000 000, formula-like or missing section name) | That row skipped; rest of reference data used; the row is listed on the result sheet. An amount of 0 means "no required amount" and is not reported |
| Reference file without any usable amount | Benötigt column omitted; noted on the result sheet |
| Section has no reference entry | Gesamt cell uncoloured; Benötigt cell left blank |
| Request body > 60 MB | 413 — from `Content-Length` before reading; without that header, as soon as the body read so far passes the limit |
| A request takes > 60 s | 503 response; worker continues serving other requests |

---

## Security

All user-uploaded files are treated as potentially malicious. Server-side files (map, reference) are validated on load with the same checks:

- File extension is validated (`.xlsx` only)
- The zip container is inspected — corrupt or disguised files are rejected
- Zip path-traversal entries (e.g. `../../etc/passwd`) are rejected
- Zip bombs are detected: per-entry compression ratio > 50:1 or total uncompressed size > 200 MB
- VBA macro presence causes immediate rejection
- Every entry of the zip is scanned for XML entity / DTD declarations (`<!DOCTYPE`, `<!ENTITY`, …, also in UTF-16 form), and XML parts must be UTF-8. Otherwise the parser would resolve entities, and a file could inject text into the evaluation or exhaust memory. The scan runs after the zip bomb checks, so nothing is unpacked from an archive that failed them
- File size is capped at 50 MB per file; the HTTP body is capped at 60 MB, checked from `Content-Length` and again while the body is read
- The loaders read only the columns they use. A sheet can declare thousands of columns, and the reader pads every missing row to that width, so a tiny file with one far-away cell used to keep the loader busy for about 15 seconds
- Damaged or malformed content inside a file is reported as a validation error, not as an internal error
- Every code and map cell is checked for formula injection characters (`=`, `+`, `-`, `@`, `|`, …); so are the map's section names (column headers), which become the row labels of the output. A `Leistung` text of the statistics that starts with one of them is not used (the code stands in for it), so one odd text does not refuse the whole file
- Messages quote at most 60 characters of a cell value; the web worker returns at most 500 characters of an error message
- The finished workbook is checked once more before it is delivered or written: it must hold no formula and no link
- Reference amounts are bounds-checked (must be positive integers ≤ 1 000 000)
- Map files are limited to 500 section columns to prevent memory exhaustion
- All HTTP responses include `X-Content-Type-Options: nosniff` and `Cache-Control: no-store`
- Each request has a 60 second budget. Parsing and building the result run in a background thread, at most two at a time, so the worker keeps answering other requests and sends the 503 on time. A conversion that has started cannot be stopped; it is bounded by the size limits above (50 MB per file, 200 MB unpacked, 500 000 rows, 500 section columns) and its result is dropped
- The download name is sent as plain ASCII plus the exact UTF-8 name (RFC 6266), so umlauts in a staff name survive
