# Main Menu

When KISS starts it first runs a short **computer check**: it confirms Windows PowerShell 5.1 or newer, shows the script permission in force (it never changes it), unblocks its own script files if Windows marked them as downloaded, writes and deletes a tiny test file to prove it can save in the folder, and starts Excel once to prove it works. Green `[OK]` lines mean pass. A red `[X]` line says what to fix, and KISS stops until you fix it. Then the menu appears.

![Main menu](images/01-main-menu.png)

The line near the bottom (`Folder: ...`) is the folder KISS is working in. Everything KISS makes is saved there. Press the letter or number and **Enter**. Just **Enter** means `1`.

| Key | Option | What it does | Use it when |
| --- | --- | --- | --- |
| `1` | Build the job paperwork | Reads the `.kss` files and builds the BOM workbook, folder labels, work orders, QPR sheets, filtered `.kss` and shop scripts. See [Build the Job Paperwork](Build-the-Job-Paperwork) | A new job, or rebuilding a job from scratch |
| `U` | Update a job already built | Same as 1 plus a comparison with the job's existing BOM workbook; keeps your hand edits. See [Update Mode](Update-Mode) | A TL or revision arrived for a job that already has a BOM workbook |
| `2` | Soundwall post schedule | Turns a post-schedule CSV into a KSS file, then the same workbook. See [Soundwall CSV](Soundwall-CSV) | A soundwall job that comes as a CSV, not a `.kss` |
| `3` | New blank Required Assm workbook | Writes an empty `<job> REQUIRED ASSM.xlsx` to fill in (350 TL columns and the Revision Train tab). See [Required Assm Workbook](Required-Assm-Workbook) | Starting a new job, before you have a workbook |
| `H` | Getting started guide | Opens `docs\GETTING-STARTED.md` | You want the short guide |
| `Q` | Quit | Closes KISS | Done |

An unknown key shows a reminder under the menu (`'X' is not on the list. Pick 1, 2, 3, U, H or Q.`) and asks again.

## Starting from the command line

Normally you use `Start-KISS.bat`. By hand: open PowerShell in the job folder and run

```
powershell -ExecutionPolicy Bypass -File <KISS folder>\tools\Parse-KSS.ps1
```

Two optional switches exist. Most people never use them.

| Switch | Effect |
| --- | --- |
| `-TransmittalInFinish` | Old behaviour: write the TL over Finish/coating (D field 10) in the filtered `.kss` instead of the cost-code slot (D field 13). Only for reproducing old output |
| `-StandardWeight` | Read part weight from KISS fields 14 (gross) or 15 (net) instead of the last numeric field on the line |

## Option 3 in detail: new blank Required Assm workbook

![New blank workbook prompt](images/02-new-blank-workbook.png)

1. Choose `3`.
2. Type the **job number** that will start the file name (your own job number, for example `99001`). Press Enter alone to name it `TEMPLATE REQUIRED ASSM.xlsx` and rename it later.
3. KISS writes the file in the working folder. **It never overwrites an existing file.**
4. KISS prints how to fill it in and asks `Open it in Excel now? [Y]es / [N]o (default: Yes)`.
5. Press Enter to return to the menu.

The workbook is stored inside `Parse-KSS.ps1`, so Excel is only needed to fill it in, not to write it. It needs Microsoft 365 Excel because its tabs use LET, LAMBDA, BYCOL and FILTER formulas.

