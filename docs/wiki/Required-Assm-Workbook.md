# Required Assm Workbook

The Required Assm workbook (`<job> REQUIRED ASSM.xlsx`) lists which assemblies are wanted, per transmittal, plus the paint, explanation and due date for each sequence. When you pick it, it **limits the run to those assemblies** and drives revision handling, folder labels, work orders and exceptions.

Make a blank one with main menu option `3` ([Main Menu](Main-Menu)). The file name must contain `REQUIRED ASSM`; KISS finds it by that name. It needs Microsoft 365 Excel.

The workbook has seven tabs. You type on three of them (**Sheet1**, **TL Notes**, **Exceptions**). The other four are formulas that show your data in other shapes. (The template's own headings abbreviate the detailer's company name; in these screenshots that word is replaced with `SUPPLIER`.)

## Tab 1: Sheet1 (what to enter)

![Blank Sheet1](images/ra-blank-sheet1.png)

A table with one column per transmittal. It holds **350** TLs. Unused columns have an **orange** header called `Column1`, `Column2`...

**To add a TL:**

1. Click an unused orange header and replace `Column#` with the TL name.
   - Normal TL: `TL1001`.
   - Revision: `TLR1003` (a `TLR` name means the assemblies replace the same assemblies from earlier TLs).
2. Paste that TL's assembly numbers underneath, one per cell, starting on the row of the `... Numbers` label (it ends with an arrow). Numbers are full assembly numbers such as `51011000`. The first 4 digits are the **sequence** (`5101`); a leading `R` on a number is ignored.
3. When the header and at least one number are filled, the column turns **teal** and the TL appears on every other tab and in KISS.

![Filled Sheet1](images/ra-sheet1.png)

Rules:

- Leave unused `Column#` headers alone. Do not type a dash in the data cells.
- Only headers named like `TL####` or `TLR####` are used. Other columns and columns with no numbers are ignored.
- Paint, explanation and due date are **not** entered here any more. They go by sequence on `TL Notes`. (Older workbooks may have `Paint / TL Details` and `Due Date` rows above the header; KISS uses them only as a fallback when `TL Notes` has nothing for a sequence.)
- Assemblies must exist in the `.kss` files to produce BOM rows. Ones the workbook lists but no `.kss` holds are reported in red.

### No orange `Column#` header left?

Workbooks made before December 2026 hold only **20** TLs. Once all 20 headers are named there is nothing left to type into, and KISS says `The Required Assm workbook has no free TL column left on Sheet1`. Do not copy columns around by hand. Close the workbook and run the upgrade script that sits next to `Parse-KSS.ps1`:

```
powershell -ExecutionPolicy Bypass -File Upgrade-RequiredAssm.ps1 -Path "C:\...\12345 REQUIRED ASSM.xlsx"
```

It widens Sheet1 to 350 TL columns (the new ones are orange like the rest), adds the **Revision Train** tab if the workbook does not have it, leaves your data, TL Notes and Exceptions alone, and puts a copy of the file as it was into an `_old versions` folder next to it. Run it again any time; a workbook that is already up to date is left unchanged. New blank workbooks (menu `3`) already have 350 columns and the Revision Train tab.

KISS picks up the newest `... REQUIRED ASSM.xlsx` in the job folder but ignores anything inside a folder called `_old versions`. Keep one current `<job> REQUIRED ASSM.xlsx` per job and move retired copies there.

## Tab 2: Table1 Transposed (read only)

![Table1 Transposed](images/ra-table1-transposed.png)

The same data turned sideways: one row per TL, the assembly numbers running across. Use it to eyeball what you pasted. Nothing to type.

## Tab 3: Sequences in Each TL (read only)

![Sequences in Each TL](images/ra-sequences-in-each-tl.png)

For each TL, the distinct four-digit sequences it contains. `TLR1003` holds sequence 5101 again, because it revises assemblies of that sequence.

## Tab 4: Sequences by TL (read only)

![Sequences by TL](images/ra-sequences-by-tl.png)

A count grid: how many assemblies of each sequence are in each TL. The orange row shows the number of distinct sequences per TL. Check it against the transmittal letter.

## Tab 5: Revision Train (read only)

Every assembly number that appears on Sheet1, one row each, and the TLs it was issued on, in TL column order. An `R` prefix on a number is ignored, so `R51011000` in `TLR1003` matches `51011000` in `TL1001`.

| Column | Meaning |
| --- | --- |
| Assembly | The assembly number |
| Times issued | How many TL columns hold it |
| Revisions | Times issued minus one |
| Latest TL | The last TL column that holds it |
| Revision train | The chain, for example `TL263 > TLR297 > TL309` |
| Original, Rev 1, Rev 2... | The TL of each issue |

Rows issued more than once are **amber**: that assembly was revised. Use it to see what a new `TLR` really replaces before you build. It is built by formula from Sheet1, so it follows whatever you type there.

## Tab 6: TL Notes (type here)

![TL Notes](images/ra-tl-notes.png)

"Sequence Details Register". The **left** table lists every sequence found on Sheet1 by itself (sequence, paint/details, explanation, due date, count of assembly numbers, which TLs contain it, and a `Complete` / `Needs details` status). Do not type there.

The **yellow table on the right** is where you type, one row per sequence:

| Column | What to enter | What it feeds |
| --- | --- | --- |
| Sequence | The 4-digit sequence, for example `5101` | Key for the row |
| Paint / Details | Coating text: `GREY PAINT`, `NO PAINT`, `GALVANIZED` | Folder label line 3, work order NOTES, Master BOM `Paint / Notes`, QPR header |
| Explanation | Free text: `Columns, first release` | Master BOM `Explanation`, Sequence Notes |
| Due Date | A real date (`12/12/26`) or text | Folder label `DUE`, work order date due, Statistics schedule |

Dates typed as real dates print as `M/d/yy`. Text prints as typed. A blank due date prints `DUE    /    /` on the label so you can write it in. The first non-blank value per sequence is used. The `Status` column turns `Complete` when paint, explanation and due date are all filled.

## Tab 7: Exceptions (type here)

![Exceptions](images/ra-exceptions.png)

Use this only for individual assemblies whose paint, explanation or due date differ from the default of their sequence. Paste **only those ASSM numbers** into the first column. The columns to the right fill in themselves:

| Column | Filled by | Meaning |
| --- | --- | --- |
| ASSM Number | you | The assembly |
| Matched TL(s) | formula | TLs on Sheet1 that hold it (`Not found` if none) |
| Sequence | formula | First 4 digits |
| Default Paint / Details, Explanation, Due Date | formula | The sequence's values from TL Notes |
| **Override Paint / Details, Override Explanation, Override Due Date** | **you (yellow)** | Type only what differs. A blank override keeps the default |
| Effective ... | formula | Override if set, else the default |
| Status | formula | `Exception set`, or `ASSM not found` |

KISS reads only the `ASSM Number` column and the three yellow Override columns. An ASSM with no override is ignored. If the same ASSM is listed twice, the last row wins (yellow warning).

An exception changes **how an assembly is treated** (paint, explanation, due date), **not which folder it is in**. Quantities, sequences, REV placement, weights and the filtered `.kss` are unaffected. See where it shows up in [Labels, Work Orders and QPR](Labels-Work-Orders-and-QPR) and [Output Workbook Tabs](Output-Workbook-Tabs).

## How KISS uses the workbook, step by step

1. Each TL column becomes one line of the assembly list (`TL1001 51011000 51011001 ...`). Only TLs whose `.kss` was ticked are used.
2. A REV column (`TLR1003`) is added last with the `R` prefix. Its assemblies replace the same assemblies from earlier TLs; their rows carry the TLR as their transmittal.
3. A selected TL missing from the workbook triggers a yellow warning. If another workbook TL holds most of that file's assemblies, KISS says so (usually a typo in the TL name on Sheet1).
4. TL Notes and Exceptions are read; they feed Master BOM, Sequence Notes, Assembly Exceptions, work orders and labels.

## Tips

- Keep the file in the job folder next to the `.kss` files.
- Repeated assemblies on Sheet1 (the same number in a later TL) are shaded amber in the data cells too.
- Add the new TL to the workbook **before** running Update mode.
- Do not delete the formula areas (the blue/teal tables). Type only in the orange header cells, the Sheet1 data cells, the yellow TL Notes table and the Exceptions yellow/ASSM cells.

