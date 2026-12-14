# PDF Classifier

Watches a staging folder for PDFs, reads their text, and files them into
`Change Orders`, `Release of Liability`, or `Other Files` with consistent names
(`<Customer>_<Job#>_Change Order.pdf`). Windows only.

## Setup

```
pip install -r requirements.txt
copy settings.example.json settings.local.json   # then edit the paths
```

`settings.local.json` is ignored by git. Any option can also be passed on the
command line, which overrides the file.

## Usage

```
python main.py                  # preview only: logs what would happen
python main.py --apply          # move and rename files
python main.py --watch --apply  # keep scanning every 30 seconds
```

Add `--release-to-cloud` for OneDrive-synced folders to free local copies after
moves. Logs and recovery records are written to `%LOCALAPPDATA%\pdf-classifier`
(change with `--runtime-dir`).

To run at logon, create a Task Scheduler task that starts `pythonw.exe` with
`main.py --watch --apply` and the script folder as its working directory.

## Safety

- Files are copied, verified by SHA-256, and only then removed from staging.
- Existing files are never overwritten; name collisions get a `_2` suffix.
- Documents missing details stay in staging and are logged for review.
