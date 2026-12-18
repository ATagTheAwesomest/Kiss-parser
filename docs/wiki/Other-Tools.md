# Other Tools

Everything a normal run needs is in `Parse-KSS.ps1`. These smaller tools sit in `tools\`.

## verify-whitelist.ps1

A self-test for the assembly-list code. It contains copies of the list parser and the whitelist filter used by KISS and runs them against a small built-in sample (assemblies `A100`, `A200`, `A300` with the list `A100, A300, Z999`). It prints `PASS: whitelist keeps A100 and A300 and flags Z999`, or stops with an error naming what was wrong. It does not read your job files and builds nothing. Run it after changing the list code: `powershell -ExecutionPolicy Bypass -File tools\verify-whitelist.ps1`. The list syntax itself is described in [Build the Job Paperwork](Build-the-Job-Paperwork).

## build_valid_filtered_kiss.py

A standalone Python script that builds a filtered KSS from every `.kss` in a folder, keeping only the assemblies listed in an `assemblies.txt` file in that folder. Usage: `python build_valid_filtered_kiss.py [job folder]` (defaults to the current folder). It needs Python 3 and no extra packages. It is a historical helper: KISS's own filtered `.kss` (driven by the Required Assm workbook) replaces it for normal work, and it contains a hard-coded project name and job number in its header, so check the output header before using it.

## piece_mark_entry.py

A small Python desktop helper (PySide6 + PyAutoGUI) that automates repetitive "Production/Shipping Entry" typing: you record the screen positions of the Piece Mark box, Quantity box and Add button once (saved to `entry_config.json`, see `entry_config.example.json`), paste or load a list of piece marks, then press Start. It clicks the Piece Mark box, types the value, clicks the Quantity box, types the quantity, clicks Add, and repeats. It waits 3 seconds before each run so you can click back onto the target window; PyAutoGUI's fail-safe is on, so **drag the mouse to a screen corner to abort**. Install its packages with `pip install -r tools\requirements.txt` (`pyautogui`, `PySide6`, `pynput`). It is separate from KISS and not needed for a normal run.

## assemblies.txt

An example assembly list for the Python helper above (a TL name followed by its assembly numbers, tab separated; an `R` prefix marks a revision). KISS's main run does not use it; the Required Assm workbook replaces it. It is ignored by git like other job data.

