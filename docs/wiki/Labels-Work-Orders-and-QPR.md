# Labels, Work Orders and QPR

These four tabs are print layouts inside the BOM workbook. They follow the **Sequence Notes** and **Settings** tabs, so fix a due date or paint there and every layout updates. They need a Required Assm workbook (not available in soundwall mode).

## Folder Labels

![Folder Labels](images/bom-folder-labels.png)

One label for each folder, that is each **TL + sequence**, sorted by TL number then sequence. Only transmittals matching a ticked `.kss` get a label (`TL1001.kss` matches `TLR1001`); skipped ones are reported in yellow.

| Line | Content |
| --- | --- |
| 1 (big) | `<our job> - <TL> - <sequence>`, for example `99001 - TL1001 - 5101`. On a REV (`TLR1003`) only the `R` is italic |
| 2 (small) | Left: project name and customer job (`SAMPLE PROJECT - 00-000`, the KSS header). Right: `IS: <initials>` |
| 3 | Left: the sequence's `Paint / Details` from TL Notes. On a REV label it starts `REVISES TL1001` (several: `REVISES TL1001, TL1002`): the transmittals holding any of the same assembly numbers in that sequence. Right (big): `DUE <date>`, or `DUE    /    /` to fill in by hand |

Where exceptions exist, line 3 appends a note: `GREY PAINT - 1 ASSM NO PAINT`. The folder is not split; the work order shows which assemblies differ.

**Printing.** Each label is 3.5 in x 1.125 in (Dymo address label, for example size 30252) with margins 0, one label per page and a border on every cell. Choose the Dymo as the printer with that label size, then print the tab. Text shrinks to fit. If a label clips or spills onto an extra page, check the paper size in the Dymo driver: Excel cannot create custom paper sizes.

## TL Labels

![TL Labels](images/bom-tl-labels.png)

One label per **transmittal**, same print setup. Row 1: the transmittal, big and centred. Row 2: its sequences, side by side (a 12-column grid, so 1 to 6 sequences share the width). Row 3: each sequence's `DUE <date>`. A REV label shows an italic `R` and a small `REVISES TL1001` at the right of row 1. Our job number and the customer job are not on this tab.

## TERRA Work Order

![Work order, first sequence](images/bom-work-order.png)

One letter-size page per **TL + sequence**. Header: company block and logo (set in the script), then boxes:

| Box | Source |
| --- | --- |
| PM | Settings: project managers |
| ATF JOB / WO # | `<our job> / <sequence>` |
| ISSUED TO SHOP DATE | Settings |
| DATE DUE | That sequence's due date, or the Settings default text |
| CWI REQ'D | Settings |
| DWGS APPROVED, DATE COMPLETED, QC DATE | Blank, to fill by hand |
| CUSTOMER JOB# / SEQUENCE / NOTES-REMARKS | Customer job, sequence, TL |

Item table: ITEM, Qty, PART # (the assembly), DESCRIPTION, REMARK, LENGTH (feet-inches, 1/16 in), W# EA., TOTAL W#, NOTES (paint from TL Notes, else NO PAINT / the Settings default), and a Total weight line.

![Work order with an exception](images/bom-work-order-exception.png)

An **exception assembly** shows its own paint in NOTES, plus ` - <explanation>` if it has one and ` - DUE <date>` when its date differs from the work order's. Above, assembly `51021002` carries its own due date.

Print setup is Letter-size pages, one page per work order. If page setup fails (for example no printer is installed) KISS says so in yellow and the tab is still built.

## QPR (Quality Process Report) tabs

Made only if you answered Yes to the QPR question. See the questions in [Build the Job Paperwork](Build-the-Job-Paperwork).

![QPR sheet](images/bom-qpr-sheet.png)

One inspection sheet per TL + sequence (the default) or per TL, in TL number order. The header carries the title, `Job:` (the sheet name text), `Inspector:` and `Date:` boxes. On sequence sheets the line under the title shows the due date and paint (read live from Sequence Notes). Then a table: QTY, PART #, ITEM DESCRIPTION and ten slanted activity columns that the shop initials as each activity is done:

`Material size`, `Cut length`, `Hole size`, `Layout`, `Fit-up`, `Weld size`, `Welder I.D. stamp`, `Part number stamp`, `Surface prep.`, `Coating`.

The footer says `**INITIALS ARE TO BE PLACED IN EACH BOX TO IDENTIFY THE CORRESPONDING ACTIVITY**` and has Inspector / Date and Production Manager / Date signature lines. In the master workbook the Job: box follows `Set_CustomerJob` on Settings (when the job name was left at the default). The same sheets are also saved as `... QPR <date-time>.xlsx`.

