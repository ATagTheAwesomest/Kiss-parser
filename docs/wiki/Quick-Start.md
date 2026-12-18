# Quick Start

One complete run, from files to finished paperwork. Each step links to the page with full detail.

## Before you start

1. Put the job's `.kss` files in the `jobs` folder. **The transmittal comes from the file name**, so each name must contain `TL` and the number, for example `99001 - TL1001.kss`.
2. Put the job's Required Assm workbook in the same folder. Its name must contain `REQUIRED ASSM`, for example `99001 REQUIRED ASSM.xlsx`. No workbook yet? Make one with menu option `3` (see [Required Assm Workbook](Required-Assm-Workbook)).
3. Close any copy of the workbook you are about to rebuild.

## The run

1. Double-click **`Start-KISS.bat`**. The main menu appears ([Main Menu](Main-Menu)).

   ![Main menu](images/01-main-menu.png)

2. Press **Enter** (option 1, Build the job paperwork).
3. Tick the `.kss` files for this run: Up/Down to move, **Space** to tick, **A** for all, **Enter** to confirm.
4. Press **Enter** to take the newest Required Assm workbook, **Enter** to accept the job number, type your **initials**, **Enter**. KISS reads the workbook; it limits the run to the assemblies listed on `Sheet1`.
5. If asked about duplicate parts across files, press **Enter** (Merge).
6. QPR question: **N** unless quality control needs inspection sheets (then **Y**; Enter gives one sheet per TL plus sequence, **T** gives one per TL).
7. Wait one to three minutes. Excel runs hidden; do not touch it.
8. On the **Done** screen note the files created. Say **Y** to open the folder.
9. Open the BOM workbook. Check the **Statistics**, **Sequence Notes** and **Settings** tabs. Fix any yellow cell (due dates, paint, explanations).
10. Print `Folder Labels`, `TL Labels` and `TERRA Work Order`; print the QPR tabs if you made them ([Labels, Work Orders and QPR](Labels-Work-Orders-and-QPR)).
11. For nesting, run `Sort-PlatesByThickness - ...bat` then `Type-Plates - ...bat` ([Shop Scripts](Shop-Scripts)).

When a new TL or revision arrives later, use menu **U** instead of starting again ([Update Mode](Update-Mode)).

## The usual keys

| Key | Where | Meaning |
| --- | --- | --- |
| Enter | any prompt | Take the answer shown as `(default)` |
| Up / Down, Space | file picker | Move, tick or untick |
| A / N | file picker | Tick all / none |
| Esc | file picker | Cancel |
| Y / N | yes-no prompts | Yes / No |
| M / S | duplicates | Merge / Separate |
| S / T | QPR | One sheet per TL + sequence (default) / per TL only |

