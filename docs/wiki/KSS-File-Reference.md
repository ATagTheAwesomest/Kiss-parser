# KSS File Reference

A `.kss` file (KISS, the "Keep It Simple Steel" standard) is plain text, one record per line, comma separated. The first field is the record type. This page lists what KISS reads. The full field-by-field standard is in the repository at `docs/KISS-STANDARD.md`, and the parsing rules in `docs/PARSING.md`.

```
KISS,1.1,TeklaStructures
H,00-000,SAMPLE PROJECT,SAMPLE CLIENT,10/30/26,13:34:08,F,
*
D,51011000,,51011000,51011000,1,HSS,6X6X3/8,A500C,4699,3-1,COLUMN(TS-C),,8-22,,192.16,2.86
A,510101-01
S,5101,1,5101
D,51011000,,51011000,101bp1,1,PL,3/4x11,A572-50,279.4,3-1,,,23,,11.67,0.16
```

## Records KISS uses

| Type | Meaning | Fields used (0-based, after splitting on commas) |
| --- | --- | --- |
| `KISS` | File banner | Ignored |
| `H` | Header | 1 = job number, 2 = project name |
| `*` | Separator / comment | Skipped |
| `D` | Detail: one part inside an assembly | See below |
| `A` | Assembly drawing number, attached to the most recent `D` | 1 = drawing |
| `L` | Labor line (holes, welds, cuts, copes) for the most recent `D` | 1 = type, 2 = qty, 3 = size 1, 4 = size 2, 5 = notes |
| `S` | Sequence | Written by KISS; checked on re-read |
| `W`, `M` | Per-drawing and per-assembly extras (Tekla v1.1) | Ignored |

## D record fields

| Index | Field | Notes |
| --- | --- | --- |
| 1 | Assembly (standard: Drawing no) | First 4 digits = the **sequence** |
| 3 | MainMark | Mark of the assembly's main part |
| 4 | PartMark | Blank on loose hardware; KISS builds a mark from shape and description or size |
| 5 | Qty | Must be an integer, or the line is silently skipped |
| 6 | Shape | `PL`, `HSS`, `W`, `HS`... (upper-cased) |
| 7 | Size | Plates are `thickness X width`; HSS `6X6X3/8` |
| 8 | Grade | `A572-50`, `A36`... |
| 9 | Length | Millimetres in Tekla exports; **not converted** |
| 10 | Finish / coating | Kept as received in filtered files |
| 11 | Description (standard: Notes) | `SHEAR_PLATE`, `COLUMN(TS-C)`... |
| 13 | Cost code | KISS writes the transmittal here in the filtered `.kss` |
| 14 / 15 | Gross / net weight | Read only with `-StandardWeight` |

A `D` line needs at least 10 comma-separated fields. There is **no quote handling**: a comma inside text shifts every later column (KISS's own generated files replace commas in descriptions with `;`).

## The filtered `.kss` and its integrity check

After building, KISS re-reads the filtered file with `Test-KissAssemblyIntegrity`: every `D` block must have 12 or more fields and a numeric quantity; each assembly must end with a matching `S` line; the `S` quantity must match the main-part quantity; and only `KISS`, `H`, `D`, `S`, `A`, `*` and `END` record types are allowed. A failed check deletes the file and stops the run.

By default the filtered file keeps Finish exactly as received and writes the transmittal into the cost-code slot (field 13), replacing the detailer's cost code.

