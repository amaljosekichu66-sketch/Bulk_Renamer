# Folder Renamer

Bulk-renames CRM ID folders so that each name ends with the client's email address.

```
1234567890123456789   →   1234567890123456789 - xyzabc@gmail.com
```

## Setup (one time)

Requires Python 3 and the `openpyxl` library:

```
python -m pip install openpyxl
```

## Prepare the Excel file

| Column A (CRM ID / current folder name) | Column B (email) |
|---|---|
| 1234567890123456789 | xyzabc@gmail.com |

- The first sheet is used. A header row is fine; it is skipped automatically.
- **Format column A as Text before pasting the IDs.** If the IDs are stored as numbers, Excel keeps only about 15 digits, so the end of every 19-digit CRM ID gets changed (for example `...456789` becomes `...456768`). Reformatting afterwards does not bring the lost digits back, so paste the IDs again from the original source.

## Use the window (easiest)

Double-click **`Folder Renamer.bat`**, or run `python rename_gui.py`.

1. **Excel file:** the mapping file.
2. **Source folder:** the folder that contains the CRM ID folders.
3. Choose a mode:
   - **Copy renamed folders into an output folder** (default). The originals are left untouched. Create the output folder first, then pick it.
   - **Rename folders in place.** This changes the source folder itself.
4. Click **Preview**. Nothing is changed. Check the three tabs: what will be renamed, skipped rows with reasons, and folders with no Excel entry.
5. Click **Apply** and confirm. Apply only works after a preview of exactly the current choices, so changing any field means previewing again.

## Use the command line

Always preview first. A preview reads the folders but changes nothing:

```
python rename_folders.py "C:\path\to\mapping.xlsx" --root "C:\path\to\folders"
```

Then rename in place:

```
python rename_folders.py "C:\path\to\mapping.xlsx" --root "C:\path\to\folders" --apply
```

Or copy into a separate output folder instead (the originals are untouched):

```
python rename_folders.py "C:\path\to\mapping.xlsx" --root "C:\path\to\folders" --out "C:\path\to\output" --apply
```

## What the results show

- **Renamed / would rename:** each folder and its new name.
- **Skipped rows:** each row that was not renamed, with the reason:
  - missing ID or email
  - the same ID appears twice in the Excel file
  - no folder has that name (this includes IDs Excel changed by storing them as numbers)
  - the email contains a character Windows doesn't allow in folder names
  - a folder with the new name already exists (in the output folder, when copying)
- **Folders with no Excel entry:** folders the Excel file doesn't mention, which keep their current names.

Running again on the same Excel file is safe. Folders that were already renamed show up as "folder not found", and folders already copied show up as "target folder already exists". Either way they are left alone.

## Logs and undoing a rename

Every run writes a CSV file to `logs\`, named `rename_log_preview_<timestamp>.csv` or `rename_log_applied_<timestamp>.csv`. The first line records which folder was renamed (or copied from and to), followed by `old_name,new_name` for each folder. The window's **Open logs folder** button opens it.

To undo an in-place run, rename each folder from `new_name` back to `old_name` using the matching `applied` log. To undo a copy, delete the copies from the output folder.

To use a different separator than `" - "`, change `SEPARATOR` near the top of `rename_folders.py`.
