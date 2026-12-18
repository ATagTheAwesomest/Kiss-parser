# Output Workbook Tabs

The BOM workbook `<project> - Job <job> - <TLs> BOM.xlsx` has these tabs, in this order. Tabs marked "when present" only exist in some runs. Yellow cells are meant to be edited; the rest are formulas or data.

| # | Tab | Purpose |
| --- | --- | --- |
| 1 | Statistics | Dashboard of live formulas |
| 2 | Settings | Job-wide values used by labels and work orders |
| 3 | Master BOM | Every part of every kept assembly |
| 4 | Sequence Notes | Due date, paint and explanation per TL + sequence folder |
| 5 | Assembly Exceptions | Per-assembly overrides (when exceptions exist) |
| 6 | Plates & Sheets (PL-SHT-BPL) | Plate takeoff for nesting |
| 7 | Profiles (W-HSS-L) | Structural profile takeoff |
| 8 | Hardware & Fasteners | Hardware takeoff |
| 9 | Shop Assemblies | One block per assembly |
| 10 | Labor & Weld Operations | Labor records (usually empty) |
| 11 | Folder Labels | One label per TL + sequence |
| 12 | TL Labels | One label per transmittal |
| 13 | TERRA Work Order | One letter page per TL + sequence |
| 14+ | QPR tabs (when present) | Inspection sheets |
| last | Update Log (when present) | What the last update changed |

## Statistics

![Statistics](images/bom-statistics.png)

A dashboard built only from formulas on the other tabs, so it changes when you edit them. Blocks, left to right and top to bottom:

| Block | What it shows |
| --- | --- |
| Header row | Project name, `customer job / our job`, transmittals, time generated |
| Master BOM metrics and totals | Line items, piece count, assembly weight (lbs and tons), distinct assemblies, part marks, shapes, grades, TLs, source files, average and maximum quantities and weights |
| Workbook sheet rollup and cross-audit | Line items, total qty and average per tab; `Variance vs Master BOM` should read `-` (zero) |
| Material category takeoff and shares | Plate / Profile / Hardware totals |
| Transmittal (TL #) sequencing and totals | Line items, quantity and assembly weight per TL |
| Originating KSS source files | Rows, quantity and assemblies per `.kss` file |
| Steel grade and specification distribution | Counts by grade (A572-50, A36...) |
| Hardware and fastener shape / type | NUT, WASHER, BOLT, ROD, ANCHOR counts |
| Shop labor and weld operations | HOLE, WELD, CUT, COPE, OTHER counts (zero when the file has no `L` lines) |
| Assembly density and sample totals | A sample assembly and its totals |
| Estimating and production ratios | Average weight per part, plate/profile/hardware percentages, operations per assembly and per ton |
| Schedule, sequence and material mix | Headlines (folders, REV folders, next due date, days to next due, overdue, due soon, folders with no date, assemblies with exceptions, exception ASSMs not in this run), sequence summary, TL/sequence detail, plate vs profile by TL |
| **Folder schedule** | One row per TL / sequence with an **editable due date** (yellow-brown cells), days left, and a status: `OVERDUE`, `DUE SOON` (within the warn days on Settings), `ON TRACK` |

**Weight rule.** The Statistics weights use the **assembly weight** columns of the Master BOM (`Asm Wt Ea` / `Asm Wt Total`), never the piece weight. Those columns repeat on every part row of an assembly, so each row's weight is split across the rows of its TL + assembly and every assembly is counted once. (Soundwall CSV mode has no assembly weights and falls back to piece weight.)

## Settings

![Settings](images/bom-settings.png)

Change the yellow cells; labels, work orders and Statistics follow.

| Setting | Used on |
| --- | --- |
| Project title (label line 2) | Folder Labels, Statistics |
| Customer job # | Folder Labels, work order, Statistics |
| Our job # | Folder Labels (line 1), work order `ATF JOB / WO #` |
| Issued prefix (`IS:`) | Folder Labels (printed before the initials) |
| Initials (who made the folders) | Folder Labels (line 2, right) |
| Project managers (PM box) | Work order |
| Issued to shop date | Work order |
| Due date text when a sequence has none | Work order (default `3 WKS AFTER MATERIAL ARRIVES`) |
| Default paint / notes (none listed for the sequence) | Work order NOTES column (default `-`) |
| CWI required | Work order (default `N/A`) |
| Flag a due date as DUE SOON within (days) | Statistics schedule (default 7) |

## Master BOM

![Master BOM, first columns](images/bom-master-left.png)

One row per part of every kept assembly. A row turns **amber** in the TL #, Assembly and Transmittal cells when its assembly is a REV (a `TLR` column) or already appears on an earlier transmittal. It is a live rule, so it follows edits to the table. Columns A to R:

| Column | Meaning |
| --- | --- |
| TL # | Transmittal the part is placed under. A REV assembly shows its TLR |
| Assembly | Assembly number (first 4 digits = sequence) |
| Drawing | From the `A` line of the KSS (drawing/ABM number) |
| MainMark | Mark of the assembly's main part |
| PartMark | Part mark. Blank marks in the KSS (loose hardware) become `<SHAPE>-<description>` or `<SHAPE>-<size>` |
| Qty | Quantity of that part in the assembly |
| Category | `Plate`, `Profile` or `Hardware` (see below) |
| Shape / Size / Length / Grade / Description | As in the KSS. **Length is not converted**: it is the KSS value (millimetres in Tekla exports) |
| Unit Wt (lbs) / Total Wt (lbs) | Unit weight and `Qty x Unit Wt` (a live formula) |
| Status | Starts `PENDING`; edit it to track progress. Update mode carries it over |
| SourceFile | The `.kss` the row came from |
| Sequence, Transmittal | First 4 digits, and the TL |

![Master BOM, last columns](images/bom-master-right.png)

Columns S to AE:

| Column | Meaning |
| --- | --- |
| Rev | `REV` on rows of a revised assembly |
| Revises | The TL(s) it replaces |
| Due Date | From Sequence Notes, or the exception's date |
| Paint / Notes | From Sequence Notes, or the exception's paint |
| Asm Qty, Asm Wt Ea (lbs), Asm Wt Total (lbs) | Assembly quantity and weights, repeated on every row of the assembly |
| Asm Length, Asm Description | The assembly's main part |
| Part Wt Ea / Total (calc) | Calculated piece weights |
| Explanation | From Sequence Notes / exception |
| Exception | `EXCEPTION` on rows of exception assemblies (columns AD, AE appear only when the run has exceptions) |

**Category rules** (checked in this order): *Hardware* if the shape is `HS, MB, AB, WA, WS, NUT, WASHER, BOLT`, or the description contains NUT, WASHER, BOLT, ANCHOR, ROD, STUD, FIELD or SHOP, or the mark starts with nut/washer/bolt/anchor, or the size contains NUT, WASHER or HEAVY_HEX. *Plate* if the shape is `PL, SHT, BPL, PLATE, SHEET, CP, AR, UM, T1`. Otherwise *Profile*. The description match is a substring match, so a plate whose description contains FIELD or SHOP is classed as Hardware.

**Check the weights.** By default the unit weight is the last numeric field on the KSS line, which on files with no weight is a cost code or 0.0. Run with `-StandardWeight` to use fields 14/15. Spot-check weights either way.

## Sequence Notes

![Sequence Notes](images/bom-sequence-notes.png)

One row per **folder** (TL + sequence). It is the live source for the Master BOM, labels and work orders: edit it here and they follow.

| Column | Meaning |
| --- | --- |
| Key | TL and sequence joined by a bar, for example `TL1001\|5101`; used by lookups |
| Transmittal, Sequence | The folder |
| Rev, Revises | `REV` and the TLs it replaces |
| Due Date (yellow) | Editable |
| Paint / Notes (yellow) | Editable |
| Label Notes | Text printed on the folder label, for example `GREY PAINT - 1 ASSM NO PAINT` |
| Label Due | `DUE <date>` as printed |
| Explanation (yellow) | Editable |
| Exception ASSMs, Exception Paint | Count of exception assemblies in the folder and the paint of the first one (appear when exceptions exist) |
| Label Paint | The label's paint line including the exception note |

## Assembly Exceptions

![Assembly Exceptions](images/bom-assembly-exceptions.png)

One row per exception ASSM that is in the run, with the transmittal it is placed on (a REV'd assembly shows `TLR####`), the default (from Sequence Notes), the yellow **Override** columns (editable here too) and the effective values. ASSMs on the Required Assm Exceptions tab that are not in the run are listed at the bottom as `Not in this run: <reason>` (its TL's `.kss` was not ticked, the filter left it out, or it is not on Sheet1) and also reported in yellow on screen.

## Plates & Sheets (PL-SHT-BPL)

![Plates](images/bom-plates.png)

One row per plate mark (per TL in Separate mode): TL #, Shape, PartMark, Thickness - Part (decimal thickness then mark; used for the DXF folders), Total Qty, Size, Length, Grade, Description, Unit and Total weight, SourceFile and **Used In Assemblies**. Plate thickness is the text before the first `X` of the size: a decimal (`0.375`), a fraction (`3/8`), a mixed number (`1-1/2`) or a gauge (`10GA`). Anything unparseable becomes thickness 0 (a folder named `0`).

## Profiles (W-HSS-L)

![Profiles](images/bom-profiles.png)

Same idea for profiles: TL #, Shape, PartMark, Total Qty, Size, Length, Grade, Description, weights, SourceFile, Used In Assemblies.

## Hardware & Fasteners

![Hardware](images/bom-hardware.png)

TL #, Fastener / Item Mark, Type / Shape, Size / Spec, Grade, Total Qty, Location / Notes, Description, weights, SourceFile, Used In Assemblies, and a Total row. Prints `No Hardware Data Found` when empty.

## Shop Assemblies

![Shop Assemblies](images/bom-shop-assemblies.png)

One block per assembly: a header (`ASSEMBLY`, `DRAWING`, `TOTAL PARTS`, `TL #`, `KSS FILES`), then its parts (TL #, PartMark, Qty, Category, Shape, Size, Length, Grade, Description). If the same assembly is defined differently in different files, the header says `VARIANCE` instead of `KSS FILES MATCH ACROSS FILES`; check which file is right. The `TL #` line of an assembly that was revised lists every transmittal and ends `(REV TLR....)`, and its banner turns amber.

## Labor & Weld Operations

![Labor](images/bom-labor.png)

Aggregates the `L` lines (holes, welds, cuts, copes) of the KSS. Most Tekla exports have none, so the tab says `No Labor Record Data Found in KSS Input`.

## Folder Labels, TL Labels, TERRA Work Order, QPR tabs

These are print layouts. They are explained, with screenshots, in [Labels, Work Orders and QPR](Labels-Work-Orders-and-QPR).

## Update Log

![Update Log](images/bom-update-log.png)

Only in workbooks made by [Update Mode](Update-Mode). One row per change since the previous workbook: `NEW assembly`, `FOLDER NEW`, and so on, with the folder, assembly and detail.

