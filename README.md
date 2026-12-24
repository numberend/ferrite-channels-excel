# Ferrite Channels Excel Automation

An Excel-based workbench (`ferrite-channels.xlsm`) designed to streamline managing amateur radio channels, zones, and repeater metadata for **Ferrite Console**, with seamless **CHIRP CSV import**, intelligent **CALLSIGN-based merging**, **COMMENTS inspection/splitting**, and **UTF-8 JSON export** featuring binary record payload generation.

---

## Table of Contents

- [Features](#features)
- [Workbook Structure](#workbook-structure)
- [Ferrite Ribbon Interface](#ferrite-ribbon-interface)
- [Workflow Guide](#workflow-guide)
  - [1. Import CHIRP CSV](#1-import-chirp-csv)
  - [2. Split Comments](#2-split-comments)
  - [3. Export to `channels.json`](#3-export-to-channelsjson)
  - [4. Developer Mode (Sheet Protection)](#4-developer-mode-sheet-protection)
- [Technical Notes](#technical-notes)
- [Requirements](#requirements)
- [Author & Credits](#author--credits)
- [License](#license)

---

## Features

- **Custom `Ferrite` Ribbon Tab**: Dedicated one-click controls for importing, exporting, splitting comments, and toggling workbook protection.
- **CHIRP CSV Import & Smart Merge**:
  - **Overwrite Mode**: Clears existing data rows (starting at row 4) and imports fresh records, automatically linking `NAME` (`A`) to `CALLSIGN` (`V`) via `=V{row}`.
  - **Append / Merge Mode**: Matches incoming records by `CALLSIGN` (`V`). Existing rows are updated in place **without overwriting manual or formula-based `NAME` values** in column `A`.
- **Automatic Data Sanitization**:
  - Converts invalid characters (`\`, `[`, `]`) to `/` and truncates channel names to Ferrite's 16-character ASCII limit.
  - Normalizes CHIRP modes (`AUTO`, `DTM`, blank) safely without dropping records.
  - Calculates repeater shift offsets accurately in 100 Hz signed 32-bit little-endian units (`Round(shiftMhz * 100000, 0)`).
- **Traceable Comments Workbench**: Copies `CALLSIGN` (`V`) to column `A` and `COMMENTS` (`W`) to column `B` in the `Comments` sheet, then launches Excel's **Text to Columns** wizard on column `B` so every split field stays linked to its repeater callsign.
- **Ferrite Console JSON Export**: Outputs a UTF-8 (no BOM) `channels.json` file containing both structured `fields` metadata and verified 41-byte binary hex `record` payloads.
- **Built-in Developer Mode Toggle**: Locks reserved header blocks (`Channels!A1:W3`, `Zones!A1:B2`) and hides/locks `Enums` during normal use, while allowing instant unlock via the Ribbon toggle button.

---

## Workbook Structure

| Sheet | Data Start Row | Description |
| :--- | :---: | :--- |
| **`Channels`** | **Row 4** | Main channel table (`A:U` radio data, `V`: `CALLSIGN`, `W`: `COMMENTS`). Rows `1–3` are reserved headers. |
| **`Zones`** | **Row 3** | Zone definitions (`A`: `NAME`, `B`: `DEFINITION`). Rows `1–2` are reserved headers. |
| **`Enums`** | Row 2 | Lookup tables for `Mode`, `Power`, `Step`, `Squelch`, `End Tone`, and `Tail Elimination` *(VeryHidden when protected)*. |
| **`Comments`** | Row 2 | Staging area used by **Split Comments** (`A`: `CALLSIGN`, `B`: `COMMENTS`). |

![Channels Sheet Layout](images/01-channels-sheet.png)
*Figure 1: `Channels` worksheet layout showing reserved header rows (1–3), `A` (`NAME`), `V` (`CALLSIGN`), and `W` (`COMMENTS`).*

![Zones Sheet Layout](images/02-zones-sheet.png)
*Figure 2: `Zones` worksheet layout with data starting at row 3.*

---

## Ferrite Ribbon Interface

Once opened in Microsoft Excel with macros enabled, a dedicated **`Ferrite`** tab appears on the Ribbon with three logical groups:

- **Channels**: `Import CHIRP` · `Export Channels`
- **Comments**: `Split Comments`
- **Developer**: `Developer Mode` (toggle button: pressed = unlocked, unpressed = protected)

![Ferrite Ribbon Tab](images/03-ferrite-ribbon.png)
*Figure 3: The custom `Ferrite` Ribbon tab with all automation controls.*

---

## Workflow Guide

### 1. Export CHIRP CSV (from Source)

1. Open your repeater directory or source tool (for example, **BG Repeaters Admin**), apply any region/mode filters you need, and click **EXPORT CHIRP CSV**.
2. Save the downloaded `.csv` file locally and open/verify it in **CHIRP** if needed (confirming `Location`, `Name`, `Frequency`, `Duplex`, `Offset`, `Tone`, `rToneFreq`, `cToneFreq`, `Mode`, and `Comment` columns).
3. Once your source `.csv` is ready, switch to Excel → **Ferrite** tab → **Import CHIRP** to load it into the `Channels` sheet:
   - **Yes (Overwrite):** Clears `Channels` from row 4 onward, writes `CALLSIGN` to `V` and `COMMENTS` to `W`, and sets `A{row}` to `=V{row}`.
   - **No (Merge / Append):** Matches existing rows by `CALLSIGN` (`V`) to update them in place while preserving custom or formula-linked names in `A`; new entries are appended.

| Source Export (BG Repeaters Admin) | CHIRP CSV View |
| :---: | :---: |
| ![BG Repeaters Export CHIRP CSV](images/04-import-input.png) | ![CHIRP CSV Channels](images/05-import-output.png) |

*Figure 4: Exporting a CHIRP-compatible CSV from the source directory and reviewing the resulting channels before importing into the `Channels` sheet.*

---

### 2. Split Comments

1. Click **`Ferrite` → `Split Comments`**.
2. Confirm the prompt to clear the `Comments` sheet and copy `V:W` from `Channels`.
3. Excel copies `CALLSIGN` into column **`A`**, `COMMENTS` into column **`B`**, selects **`B2:B{last}`**, and opens the **Text to Columns** wizard.
4. Split by comma, semicolon, or your preferred delimiter—column **`A` (`CALLSIGN`)** remains intact for traceability.

![Split Comments Staging Sheet](images/06-split-comments.png)
*Figure 5: `Comments` sheet ready for Text to Columns with `CALLSIGN` preserved in column `A`.*

---

### 3. Export to `channels.json`

1. Verify all `Zones`, `Rx MHz`, `Shift`, `Tones`, and `Enums` dropdown values.
2. Click **`Ferrite` → `Export Channels`**.
3. Save the generated `channels.json` file (UTF-8 without BOM).
4. Load the file directly into **Ferrite Console**.

![Ferrite Export and Console Verification](images/07-export-console.png)
*Figure 6: Exported `channels.json` loaded into Ferrite Console with calculated TX frequencies and repeater shifts.*

---

### 4. Developer Mode (Sheet Protection)

Use the **`Developer Mode`** toggle on the `Ferrite` tab to switch safely between production and maintenance states:

- **Unpressed (Protected Mode)**:
  - `Channels` rows `1–3` (`A1:W3`) locked.
  - `Zones` rows `1–2` (`A1:B2`) locked.
  - `Enums` sheet locked and set to `xlSheetVeryHidden`.
- **Pressed (Developer Mode)**:
  - All workbook and worksheet protections removed.
  - `Enums` sheet becomes visible for editing.

---

## Technical Notes

- **Repeater Shift Encoding**: `shiftUnits = Round(shiftMhz * 100000#, 0)` encoded as a signed 32-bit little-endian integer at byte offset `30..33` inside the 41-byte channel record hex string.
- **Name Sanitization**: Allows `A-Z`, `a-z`, `0-9`, space, and `-./_#+&()'!'`. Replaces `\`, `[`, `]` with `/` and limits length to `16` characters.
- **Encoding**: Input CSV and output JSON files are handled as **UTF-8 without BOM** via `ADODB.Stream`.
- **Security Note**: Remember to replace the default `FERRITE_PWD` constant inside `Module1` if distributing in a shared environment.

---

## Requirements

- **Microsoft Excel** (Windows desktop edition with VBA & `ADODB.Stream` support; tested with Excel 2016 / 2019 / 365).
- Macros enabled (`.xlsm` format).
- **Ferrite Console** for loading the exported `channels.json`.

---

## Author & Credits

- **Author**: **Celal ATES** — [LinkedIn](https://www.linkedin.com/in/celal-ates/)
- **Co-Author**: **Gemini** *(AI engineering partner)*

---

## License

This project is provided **"as is"** without warranty of any kind. Please retain the author and co-author attribution headers when redistributing or modifying the workbook or VBA modules.
