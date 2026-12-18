# Update Mode (menu option U)

Use it when a **TL or a revision arrives for a job that already has a BOM workbook**. It is a normal build plus a comparison with the old workbook, so folder labels, work orders, QPR, Exceptions, Statistics and the shop scripts are all rebuilt from the merged values. Your hand edits to due dates, paint, explanations, exceptions and settings are kept unless the new data also changed them.

## Before you start

1. Add the new TL to the job's **Required Assm** workbook (a revision is a `TLR####` column) and fill its sequence on **TL Notes**. See [Required Assm Workbook](Required-Assm-Workbook).
2. Copy the new `.kss` (if the TL came with one) into the job folder. A TL may arrive **without** a `.kss`: then nothing more is needed, its assemblies are found by number in the files already ticked.
3. Close the old workbook in Excel.

## Step by step

### 1. Pick the previous workbook

![Previous BOM workbook picker](images/16-update-pick-previous.png)

KISS lists the `... BOM.xlsx` files nearby, newest first. Enter takes the newest; `B` browses; `0` cancels and runs a normal build. KISS reads the old Master BOM, Settings, Sequence Notes, Assembly Exceptions and the Statistics schedule through a hidden Excel. **The old file is never edited.** If the new workbook gets the same name, the old one is renamed `... (before update <date-time>).xlsx`.

Each workbook KISS builds has a small hidden `<workbook>.kiss-state` file next to it. It records which `.kss` files were used (with a fingerprint of each), the Merge/Separate answer, the QPR answers, and what the Required Assm said for every editable value at that moment. That lets an update tell **your** edits from changes in the Required Assm. A workbook built before this existed has no record; the first update then asks about every value that differs.

### 2. Tick the files

![Select files with tags](images/17-update-select-files.png)

The `.kss` files the old workbook used are ticked, with a tag: `[same as before]`, `[NEW]` or `[CHANGED]` (same name, different content). New and changed files are ticked for you. Press Enter.

### 3. The usual questions

KISS asks for the Required Assm workbook, job number and initials as in [Build the Job Paperwork](Build-the-Job-Paperwork). It reuses the Merge/Separate answer from the last build and the REV rules apply as before.

### 4. Read "What changed since the previous workbook"

![What changed](images/18-update-what-changed.png)

KISS compares assembly by assembly against the old Master BOM and shows:

| Section | Meaning |
| --- | --- |
| KISS files | `same as before`, `NEW`, `CHANGED` per file |
| Assemblies: N before, M now | Totals, then new transmittals and new assemblies with their folder and part count |
| Moved assemblies | Assemblies moved to another TL (a REV) |
| Changed assemblies | Part quantity, size, length or grade changes, parts added or removed |
| Dropped | Assemblies removed from the Required Assm |
| No `.kss` data | Assemblies still required but with no data (their file was not ticked), and ones new in the Required Assm that no ticked `.kss` holds |
| **Folders (TL / sequence) that need new or reprinted paperwork** | `NEW`, `CHANGED` or `GONE`: tells you which labels and work orders to make, reprint or pull |
| Values you can edit | Counts: updated from the new data (you had not edited them), your edits kept, and those needing your decision |

The comparison is also saved as `Update Report - <job> <date-time>.txt`.

### 5. Hand edits that need a decision

Checked values: the Settings tab, Sequence Notes (Due Date, Paint / Notes, Explanation), Assembly Exceptions (the three Override columns, including an override typed there for an ASSM the Exceptions tab does not list) and the Statistics schedule due dates. For each value:

| Situation | Result |
| --- | --- |
| Nobody edited it; the Required Assm changed it | New value used |
| You edited it; the Required Assm did not change it | Your edit kept |
| Both changed | KISS asks |

Without the record, any value that differs is asked (an empty old cell just takes the new value). The Issued-to-shop date is always asked. For conflicts KISS asks `Which for these N? [K]eep / [U]se new / [R]eview`: `K` keeps yours (default), `U` uses the new values, `R` decides one by one (`[K]eep (default) / [U]se new`).

### 6. Build

`Build the updated workbook now? [Y]es (default) / [N]o, stop here`. **N** stops with nothing changed. Yes builds, then asks the QPR question (default `Yes, as last time` if the last build had QPR).

### 7. Finish

![Update finish](images/19-update-finish.png)

The Done screen adds the **Update report**. The new workbook has an `Update Log` tab ([Output Workbook Tabs](Output-Workbook-Tabs)).

## What carries over, and what does not

- The Master BOM `Status` text you set is carried over for parts that did not change. A part that did change gets `REVISED (was <status>)`.
- Edits typed anywhere else in the old workbook (Master BOM columns, plates, Shop Assemblies) are **not** carried over. The old file is kept for reference.

Also see [Troubleshooting and Known Issues](Troubleshooting-and-Known-Issues).

