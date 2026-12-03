# CLAUDE.md

A small utility that renames CRM ID folders to `<CRM ID> - <email>`, using a two-column Excel mapping (A = folder name, B = email). It can rename in place or copy the folders, under their new names, into a separate output folder. User-facing docs are in README.md.

## Files

- `rename_folders.py` is the core and the command line. `run()` does the work and returns a `Result`. No folder paths are hardcoded; `SEPARATOR` is a constant at the top.
- `rename_gui.py` is a tkinter window over `run()`. It runs the work on a background thread and passes results back through a queue. `Folder Renamer.bat` launches it.
- `logs\` holds one CSV per run: a first line recording the folder(s), then `old_name,new_name` rows. Do not delete the `applied` logs: they are the only record for undoing a run. Logs never overwrite each other (a same-second run gets a `_2` suffix).

## Running

- Dependency: `openpyxl` (`python -m pip install openpyxl`). tkinter ships with Python.
- Preview (read-only): `python rename_folders.py <xlsx> --root <folder> [--out <output folder>]`
- Apply: add `--apply`. With `--out`, folders are copied and the originals are untouched.

## Rules for working on this

- The target folders are real legal evidence, stored in OneDrive. Never run with `--apply` unless the user asks for it in that session. Run a preview first and show the user the results.
- To test changes, use preview mode or dummy folders in a scratch directory, never the real evidence folders. When testing from Python, point `rename_folders.LOG_DIR` at the scratch directory so test logs don't land in `logs\`.
- In the GUI, Apply must stay disabled until a preview has run on exactly the current inputs.
- CRM IDs are 19 digits. They must be handled as strings throughout. Excel cells holding them as numbers have already lost precision, so the script flags those (`cell_to_text` returns `numeric=True`) instead of guessing. Never "fix" this by rounding or by fuzzy matching against folder names.
- Rename only when the folder name exactly matches column A. Keep skipping rows with duplicate IDs, missing values, emails containing Windows-invalid characters (`<>:"/\|?*`), and new names that already exist.
- Every run must keep writing its log, including runs that stop part-way.
