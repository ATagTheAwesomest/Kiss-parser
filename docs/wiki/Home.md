# KISS manual

KISS turns the `.kss` files that detailers export from Tekla (and similar software) into the shop's working paperwork: the BOM workbook, folder labels, work orders, quality reports and the ProNest helper scripts.

All screenshots in this manual use made-up data (a project called `SAMPLE PROJECT`, job `99001`, transmittals `TL1001` to `TL1004`). Nothing in them comes from a real customer job.

## Where to start

| If you want to... | Read |
| --- | --- |
| Run KISS for the first time, start to finish | [Quick Start](Quick-Start) |
| Know what every main menu option does | [Main Menu](Main-Menu) |
| See every question KISS asks while building a job | [Build the Job Paperwork](Build-the-Job-Paperwork) |
| Fill in the Required Assm workbook (Sheet1, TL Notes, Exceptions) | [Required Assm Workbook](Required-Assm-Workbook) |
| Understand every tab of the finished BOM workbook | [Output Workbook Tabs](Output-Workbook-Tabs) |
| Print folder labels, work orders and QPR sheets | [Labels, Work Orders and QPR](Labels-Work-Orders-and-QPR) |
| Sort DXFs and type quantities or grades into ProNest | [Shop Scripts](Shop-Scripts) |
| Handle a new TL or a revision on a job already built | [Update Mode](Update-Mode) |
| Turn a soundwall post schedule into a job | [Soundwall CSV](Soundwall-CSV) |
| Use the smaller helper tools | [Other Tools](Other-Tools) |
| Look up the KSS file format | [KSS File Reference](KSS-File-Reference) |
| Fix a problem | [Troubleshooting and Known Issues](Troubleshooting-and-Known-Issues) |
| Print a one-page procedure for the shop | [SOP Checklist](SOP-Checklist) |

## What you need

- A Windows PC with Windows PowerShell 5.1 (built into Windows).
- The Microsoft Excel desktop app (Microsoft 365), installed and signed in. KISS builds every workbook by driving Excel. Excel on the web does not work.
- The job's `.kss` files, and ideally the job's `... REQUIRED ASSM.xlsx` workbook.

Nothing else is installed. KISS checks the PC every time it starts.

## What KISS makes

| Output | Purpose |
| --- | --- |
| `<project> - Job <job> - <TLs> BOM.xlsx` | The master workbook: Statistics, Settings, Master BOM, Sequence Notes, Assembly Exceptions, Plates, Profiles, Hardware, Shop Assemblies, Labor, Folder Labels, TL Labels, TERRA Work Order, QPR tabs, Update Log |
| `... - Filtered Assemblies.kss` | A cleaned `.kss` of only the assemblies kept, to import back into Tekla |
| `... QPR <date-time>.xlsx` | The quality reports as their own workbook (only if you asked for them) |
| `Sort-PlatesByThickness - <TLs>.bat` | Moves plate DXFs into thickness folders |
| `Type-Plates - <TLs>.bat` | Types plate quantities or grades into ProNest |
| `Update Report - <job> <date-time>.txt` | Written by Update mode: what changed since the last build |

## Folder layout

| Item | What it is |
| --- | --- |
| `Start-KISS.bat` | Double-click to run. Opens in the `jobs` folder next to it, or drag a job folder onto it |
| `tools\Parse-KSS.ps1` | The KISS engine (one file) |
| `tools\verify-whitelist.ps1` | Tests an assembly list on its own |
| `docs\` | Technical notes: PARSING, GETTING-STARTED, KISS-STANDARD |
| `jobs\` | Local only, never uploaded. Put each job's `.kss`, workbooks and generated files here |

