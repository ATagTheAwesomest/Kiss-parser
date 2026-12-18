# SOP Checklist: new job through to nesting

Print this page for the shop. Details for each step are in the linked pages.

**Job:** ______  **TLs:** ______  **Done by:** ______  **Date:** ______

## A. Prepare

- [ ] Detailer's `.kss` files copied into the `jobs` folder, each name containing `TL` and the number.
- [ ] Required Assm workbook for this job in the same folder (`<job> REQUIRED ASSM.xlsx`). If not, make one: main menu `3`. ([Required Assm Workbook](Required-Assm-Workbook))
- [ ] Sheet1: one column per TL, header typed (`TL1001`, revision `TLR1003`), assembly numbers pasted.
- [ ] TL Notes: every sequence has Paint / Details, Explanation, Due Date; Status says `Complete`.
- [ ] Exceptions: only assemblies that differ from their sequence; Status shows `Exception set`, none say `ASSM not found`.
- [ ] Old BOM workbook for this job (if any) is closed in Excel.

## B. Build

- [ ] Double-click `Start-KISS.bat`; computer check is all green. ([Main Menu](Main-Menu))
- [ ] Option `1`. Tick the TL files. Pick the workbook, our job number, initials. ([Build the Job Paperwork](Build-the-Job-Paperwork))
- [ ] Duplicates: Merge. QPR: Yes only if QC asked for it.
- [ ] Done screen reached; no red lines in the log; note the file names.

## C. Check the workbook

- [ ] Statistics: TL list correct; `Variance vs Master BOM` shows `-`. ([Output Workbook Tabs](Output-Workbook-Tabs))
- [ ] Master BOM: a few assemblies agree with the detailer's drawings; weights sensible.
- [ ] Sequence Notes: due dates and paint correct for every folder.
- [ ] Settings: customer job, our job, initials, PMs, issued date correct.
- [ ] No yellow warnings about missing TLs or assemblies left unexplained.

## D. Print

- [ ] Folder Labels (Dymo, 3.5 x 1.125 in) and TL Labels. ([Labels, Work Orders and QPR](Labels-Work-Orders-and-QPR))
- [ ] TERRA Work Order, one page per folder.
- [ ] QPR sheets if made.

## E. Nest

- [ ] Import only the selected TLs' DXFs into the `dxf` folder next to the scripts.
- [ ] Run `Sort-PlatesByThickness`: selection and preview checked, **Missing = 0**. ([Shop Scripts](Shop-Scripts))
- [ ] Run `Type-Plates`, option `Q`: first quantity cell clicked, hands off during the countdown and typing.
- [ ] Run `Type-Plates`, option `G`: same for grades.
- [ ] Spot-check three plates in ProNest against the preview.

## F. When a TL or revision arrives

- [ ] Add the TL (revision `TLR####`) to the Required Assm workbook and fill TL Notes.
- [ ] Main menu `U`; read "What changed"; note folders that are NEW / CHANGED / GONE. ([Update Mode](Update-Mode))
- [ ] Print or pull labels and work orders for those folders only.
- [ ] Re-run the nesting scripts for the new selection only.

