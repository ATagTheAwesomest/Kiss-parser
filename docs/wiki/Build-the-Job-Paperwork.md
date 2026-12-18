# Build the Job Paperwork (menu option 1)

This page follows one run screen by screen. Press **Enter** to take the answer shown as `(default)`.

## Screen 1: select the KSS files

![Select KSS files, nothing ticked](images/03-select-files-empty.png)

KISS lists every `.kss` in the working folder. Each line shows the file name and, after the arrow, the **TL (transmittal) it detected from the file name**. KISS hides its own outputs (names containing `- Filtered Assemblies` or `(Generated)`).

| Key | Action |
| --- | --- |
| Up / Down | Move the highlight |
| Space | Tick or untick the file |
| A | Tick all |
| N | Tick none |
| Enter | Confirm |
| Esc | Cancel |

![All files ticked](images/04-select-files-all.png)

**How the TL is found.** KISS looks in the file name for `TL` followed by digits (`TL1001`, `TL 12`, `TL_012` and `TL-12` all become `TL` plus the digits). If none is found KISS asks: `No TL found in '<file>'. Enter TL (e.g. TL012 or 12), or press Enter to leave blank`. Rename files carefully; the TL is **not** read from inside the file.

If the terminal cannot do the arrow-key picker, KISS falls back to a numbered list: type numbers separated by commas (`1,3`) or `A` for all.

After you confirm, KISS reads the files. The first file's `H` header line gives the project name and job number. If a later file's header differs, a yellow warning is shown and the first file's values are kept. A line shows the total detail records parsed and the transmittals found.

## Screen 2: the Required Assm workbook

![Required Assm workbook picker](images/05-required-assm-pick.png)

KISS searches the working folder, its `jobs` subfolder, the folders of your `.kss` files, the KISS `jobs` folder, Downloads, Desktop and Documents for `*REQUIRED ASSM*.xlsx` and lists up to nine, newest first. The last column shows where each file is (`.` means the working folder).

| Answer | Meaning |
| --- | --- |
| a number | Use that workbook (default is `1`, the newest) |
| `B` | Open a file-picker window |
| `0` | Skip: no workbook (then you get the assembly-list question below) |

**The workbook you pick is the filter for the whole run.** See [Required Assm Workbook](Required-Assm-Workbook).

Next two questions:

| Prompt | What to enter |
| --- | --- |
| `Our job number (default: ...)` | Your own job number. It is printed on labels (line 1) and the work order (`ATF JOB / WO #`). The default is the leading digits of the Required Assm file name |
| `Initials of who is making the folders (Enter to leave blank)` | Printed on the folder labels as `IS: <initials>`. Left blank the label shows `IS:` for you to write in |

## Screen 3: the assembly filter

![Assembly filter and duplicate parts](images/06-filter-and-duplicates.png)

With a workbook there is **nothing to answer**. KISS reads `Sheet1` and keeps only the assemblies listed there, for the TLs you ticked.

- One line per TL: the number of assemblies. A `TLR####` column is a **REV** (revision): it replaces the same assemblies from earlier TLs. The line says so.
- `Assembly whitelist active: N detail records across M assemblies kept from K available` tells you how many assemblies in the `.kss` files were kept.
- A yellow warning appears for a ticked TL that is not in the workbook (none of its assemblies are kept), and the count of assemblies in the `.kss` files that are not in the workbook (left out) is shown. Assemblies the workbook lists that no `.kss` holds are listed too. A TL in the workbook with no `.kss` file at all is still included: its assemblies are found by number in the ticked files, and any with no `.kss` data are listed in red and left out.
- If no ticked TL is in the workbook, KISS says so and falls back to the manual question below.

### Without a workbook (you chose 0, or soundwall mode)

`Limit the run to a specific assembly list? [Y]es / [N]o (default: No)`

- **No**: every assembly in the ticked files is used.
- **Yes**: `Paste the list, or type @path.txt to load a file (Enter = use what is on the clipboard)`.

List syntax (separate with commas, semicolons, pipes, spaces or new lines, so a column copied from Excel works):

| Write | Meaning |
| --- | --- |
| `51011000` | Keep this assembly |
| `TL1002 51011000 51011001` | A TL token tags the assemblies that follow with that TL (overrides the TL from the file name) |
| `R51011000` | `R` prefix marks a **REV**: replaces older TL versions of this assembly |
| `51011000---4` | Wanted quantity 4: part quantities are scaled by wanted qty divided by the quantity of the main-part row |
| `1_TL1003` | Number prefix sets manual TL ordering (used when Separate mode removes duplicates) |

Matching ignores upper/lower case. Names not found are logged as ignored; if nothing matches, the run stops. If your list contains `R` marks, KISS asks `Apply REV overrides? [Y]es (default) / [N]o`. A workbook's REV columns always apply, with no question. An assembly name that genuinely starts with the letter R would be read as a REV marker.

## Screen 4: duplicate parts across TLs

Only appears when more than one file is ticked. It shows how many assemblies and part marks occur in more than one file.

| Answer | Result |
| --- | --- |
| `M` Merge (default) | One row per part, quantities added together. Use for purchasing and the full BOM |
| `S` Separate | One row per part per TL. Use to compare TLs and track revisions |

Merge warns when the same part mark has a different shape, size, grade or length in different files, and uses the first row's data. In Update mode with a previous record, KISS says `Same choice as the last build` and does not ask.

## While it builds

KISS prints each step: the REV override result, the validation of the filtered `.kss`, the Exceptions summary, then `Building Tab 1: Master BOM...` and so on through the tabs. The filtered `.kss` is checked by an integrity test (see [KSS File Reference](KSS-File-Reference)); a failure deletes the file and stops the run.

## Screen 5: Quality Process Report

![Build progress and QPR prompt](images/07-build-progress-qpr-prompt.png)

`Generate Quality Process Report (QPR)? [Y]es / [N]o (default: No)`. Say Yes only if quality control needs shop-floor inspection sheets.

![QPR options](images/08-qpr-options.png)

| Prompt | Meaning |
| --- | --- |
| QPR job name | Prefix used in sheet names. Default is your job number. Sheets are named `{job} - {TL}` (or `{job} - {TL} - {sequence}`) and the `Job:` box on each sheet shows the same text. Excel cuts sheet names at 31 characters; the Job: box shows the full text |
| `Organize sheets by [S] TL then sequence (default) or [T]L only?` | `S` (Enter): one sheet per TL plus sequence (one per folder), in TL number order (TL12 before TL118). `T`: one sheet per transmittal |

Yes adds the QPR sheets as tabs at the end of the BOM workbook **and** saves a separate QPR workbook.

## Folder labels, TL labels and work orders

KISS builds these automatically when a Required Assm workbook is in use. The log lines show each label, for example `Label: 99001 - TL1001 - 5101 | GREY PAINT | 12/12/26`. See [Labels, Work Orders and QPR](Labels-Work-Orders-and-QPR).

## Shop scripts and the Done screen

![Finished build with plate summary](images/09-build-finish-and-scripts.png)

KISS lists plates per transmittal and sequence (`TL1001 seq 5101  6 plate mark(s)  qty 11`) and writes one pair of scripts for the whole run. If the run contains no plates, no scripts are written.

![Done screen](images/10-done-screen.png)

The Done screen lists everything saved. `Open the folder now? [Y]es (default) / [N]o`.

## File naming

- BOM workbook: `<Project> - Job <Job> - <TL1>_<TL2>... BOM.xlsx`. If the old file is locked, a timestamp is appended. With many TLs the name is shortened to `<first>-<last> (n TLs)`.
- Filtered `.kss`: `... - Filtered Assemblies.kss`, rebuilt from the kept data, sorted by assembly. If an assembly is in several files only the first selected file's version is used.
- Old outputs are not cleaned up; dated copies stay in the folder.

## Next

Open the BOM workbook and review it: [Output Workbook Tabs](Output-Workbook-Tabs).

