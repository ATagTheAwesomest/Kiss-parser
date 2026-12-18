# Troubleshooting and Known Issues

## Messages and what to do

| What you see | Cause | Fix |
| --- | --- | --- |
| Red `[X]` on the computer check | Excel missing or never opened | Install Microsoft 365 Excel, open and sign in once, close it, run KISS again |
| `Something went wrong and the run stopped.` with a line number | An unexpected error | Take a screenshot of the window and send it to whoever maintains KISS. Your `.kss` files are never changed |
| A workbook name is locked | The old BOM is open in Excel | Close it and run again, or let KISS save a copy with a timestamp |
| Excel keeps running hidden | KISS was killed mid-run | End the Excel process that has no window in Task Manager, only that one |
| `No TL found in '<file>'` | The file name has no `TL####` | Type the TL when asked, or rename the file |
| Assemblies in red: no `.kss` data | The workbook lists them but no ticked file holds them | Tick the file that holds them, or drop them from the workbook |
| `TL ... is not in the Required Assm workbook` (yellow) | Typo in the TL name on Sheet1, or the TL was never added | Fix Sheet1 |
| `The Required Assm workbook has no free TL column left on Sheet1` (yellow) | An older workbook with all 20 TL columns used | Close it and run `Upgrade-RequiredAssm.ps1` ([Required Assm Workbook](Required-Assm-Workbook)) |
| `The Required Assm workbook has no 'Revision Train' tab` (yellow) | A workbook made before the tab existed | Same upgrade script |
| `Call was rejected by callee` | Excel was still loading a OneDrive file or recalculating | KISS now waits and retries for up to two minutes by itself; if it still stops, let OneDrive finish syncing and run again |
| A label clips or prints on two pages | Wrong paper size in the Dymo driver | Select the 3.5 x 1.125 in address label size |
| Typing script types in the wrong place | Focus moved off the ProNest cell | Close the script window, click the first cell, run again |
| Weights look far too small | KISS read a cost code as the weight (files with no weights) | Run with `-StandardWeight`, and spot-check |

## Updating KISS

Each time `Parse-KSS.ps1` starts it checks GitHub for a newer version (a few bytes, 5 second limit; nothing to install, no git needed). If there is one it asks `Update now? [Y]es (default) / [N]o`. Yes downloads the new script, checks it, keeps the old one in an `_old versions` folder next to it, replaces it (and `Upgrade-RequiredAssm.ps1`), then asks you to start KISS again. No internet, or any problem: KISS just carries on. To switch the check off, set the environment variable `KISS_NO_UPDATE=1`.

## Long file names

Up to five transmittals are spelled out in output names (`TL12_TL17_TL27`). With more than five the name is the first TL and the last number: `TL202-594`. This applies to the BOM workbook, the filtered `.kss` and the shop scripts, so names stay short enough for Windows.

## Things that fail quietly (check them)

- A `D` line with a non-integer quantity or fewer than 10 fields is skipped without a warning.
- Commas inside text shift the columns of that line.
- Length is the KSS value, not converted.
- Merge mode hides conflicts: the same part mark with different sizes across TLs uses the first row's data; KISS only warns.
- `---N` quantity scaling needs a main-part row; otherwise a yellow message is shown and quantities stay unscaled.
- The typing macro is timing-based; do not touch the keyboard while it runs.
- Output is written to the folder KISS ran in and old outputs are not cleaned up, so the folder collects dated copies.

## Known issues in the script as documented here (December 2026)

Found while writing this manual, using the script as it stood in the working folder. They are listed so you do not lose time; the maintainer has been told.

1. **Update mode (menu U) does not start the comparison.** The script resets its own update flag straight after reading your menu choice, so U behaves like option 1 (a normal build with no previous-workbook question). The Update Mode screenshots in this manual were made with that one line removed in a throwaway demo copy.
2. **Update mode cannot read the previous workbook** even once item 1 is bypassed: reading the old Master BOM fails with `Array does not have that many dimensions` and KISS falls back to a normal build. The screenshots used a demo copy with that function corrected.
3. **Soundwall CSV mode (option 2) stops at the integrity check.** The generated `... (Generated).kss` starts with a `* GENERATED FROM ...` comment line, which the check rejects as an unsupported record type. The run ends with `Something went wrong`.

Options 1 and 3, the shop scripts, labels, work orders and QPR work as described.

