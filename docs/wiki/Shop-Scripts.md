# Shop Scripts

After a build, KISS writes two Windows batch scripts next to the workbook (only if the run has plates). **One pair covers the whole run**, however many TLs you parsed. Each asks which transmittals / sequences you are nesting **now**, so you can parse everything once and nest a few TLs at a time.

| Script | Does |
| --- | --- |
| `Sort-PlatesByThickness - <TLs>.bat` | Moves each selected plate's `<partmark>.dxf` into a folder named for its thickness |
| `Type-Plates - <TLs>.bat` | Types each selected plate's quantity or grade into ProNest |

Keep both beside the job files. They find the DXFs relative to themselves: in a `dxf\` subfolder if it exists, otherwise in the script's own folder.

(Older runs produced separate `Type-Quantities - ...bat` and `Type-Grades - ...bat`. `Type-Plates` replaced both: you now pick Q or G inside it.)

## The selection screen (both scripts)

![Sort script, choose what you are nesting](images/11-sort-select.png)

The list has one row per **TL + sequence** with the number of plate marks and total plate quantity. The key is transmittal plus sequence; the sequence is the first 4 characters of the assembly; a REV assembly counts under its own TLR.

How to answer:

| You type | Result |
| --- | --- |
| `1 3` or `1,3` | List numbers |
| `TL1001` | Every sequence of that TL |
| `5101` | That sequence in every TL |
| `2-5` | List numbers 2 to 5 of the current view |
| `TL1001-TL1004` or `TL1001-1004` | A range of transmittal numbers, in any view |
| `A` | Everything |
| mix | For example `2-5 TL1002 5101` |

`G` switches the list between **by sequence + TL** and **by TL** (one row per TL; a number picks all its sequences). Long lists page 25 rows at a time: Enter for the next page, `S` to skip paging. Your last answer is remembered in `Shop-Selection - <TLs>.txt`; press **Enter** to reuse it, which is handy for the second script.

After you answer, KISS shows how many plate marks and how much quantity you selected and how many are `Left alone`.

A plate mark is **in** the selection if it occurs in at least one selected key. Its quantity is the sum over the **selected keys only**: a mark with 50 in TL1001 and 100 in TL1002 counts 50 if only TL1001 is selected, 100 for TL1002, 150 for both. Marks in no selected key are skipped.

If one mark has different sizes or grades in different transmittals, the generator warns and uses the first for thickness and grade.

## The preview

![Preview before running](images/12-sort-preview.png)

Check it against your other documents before continuing. It shows the first 5 plates (A-Z), the last 5 and the 5 highest quantities: mark, thickness, quantity and grade (the Sort script shows `<mark>.dxf` and whether the file was **found**). **Enter** continues; **R** picks again.

## Sort-PlatesByThickness

![Sort result](images/13-sort-result.png)

After the preview it runs: each selected DXF is moved into a folder named by the decimal thickness (`0.375`, `0.5`, `0.75`), printed as `[SUCCESS] 101p10.dxf -> 0.375`. The summary reports files moved, missing / not found, and marks left alone (not in this selection). Only the selected plates are moved; everything else stays where it is. Press a key to close.

Make sure the DXF files are in place first. A mark with no DXF is reported as missing, not an error.

## Type-Plates

After the same selection and preview, a second menu appears:

![Type-Plates menu](images/15-type-menu.png)

| Key | Meaning |
| --- | --- |
| `Q` | Type **quantities** |
| `G` | Type **grades** |
| `X` | Exit |

The screen before it (preview):

![Type-Plates preview](images/14-type-preview.png)

To type:

1. In ProNest (or the target program) open the plate list and **click the first cell** of the column you will fill (the quantity column for Q, the grade column for G).
2. In the script window press any key at `WARNING: Position your cursor on the first quantity cell NOW.`
3. A **5 second countdown** runs. Do not touch the keyboard or mouse after this point.
4. For each selected plate, in **A-Z order by part mark**, the script types the quantity (or grade) into the active window and presses Down. Each line prints `[TYPING] Part 101bp1 -> Qty 6` with where the number came from (`TL1001/5101:3 TL1002/5201:3`).
5. When it finishes the Q / G / X menu returns so you can type the other value (click the first cell of the other column first).

Notes:

- The rows you type line up with the DXFs you imported into ProNest only because plates that belong only to TLs you did not pick are skipped. Import only the DXFs of the selected TLs.
- The typing is timing-based (SendKeys with fixed delays) and goes into **whatever window has focus**. If you click away, it types elsewhere. Stop it by closing the script window.
- Grades are typed using the grade text of each selected plate.

