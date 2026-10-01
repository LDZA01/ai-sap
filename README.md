# SAP Task Console

Python web app for reading Excel files and creating SAP BOM data through SAP GUI Scripting.

## Task queue

The web UI has separate **Characteristic Update (MM02)** and **SAP BOM Upload (CS01)** tabs.
Both use one shared FIFO queue on the Windows SAP desktop. Tasks of the same format can be
added repeatedly while another task is running. Each task has its own files, progress,
stop request and result download.

- **Add to queue** validates the files and starts automatically when the queue is available.
- **Pause queue** lets the current task finish and holds subsequent tasks.
- **Stop task** finishes the current material (MM02) or entire BOM group (CS01), saves partial
  results and proceeds to the next task. Cancelling a waiting task never touches SAP.
- Classification errors use the existing MM02 recovery behavior. Failed reset or a fatal
  SAP error stops the task and pauses the queue. Check SAP and the result before resuming.
- Refreshing or closing the browser does not stop the worker. After an unexpected server
  interruption, running tasks are marked interrupted; they are never replayed automatically.
  Pending tasks and results remain available, and the queue pauses for review.

Run **one web worker** on the SAP desktop. An OS file lock also prevents a second server
process from starting another queue against the same data directory. Avoid development
reload while a SAP task is active. SAP access runs on one dedicated thread with COM
initialization; existing GUI selectors and material/BOM entry steps are unchanged.

### Storage

`data/tasks.sqlite3` stores indexed task metadata and at most **200 latest row outcomes per
task**, with one record per row. Excel workbooks and raw logs are stored separately under
`data/tasks/<task_id>/`; they are not copied into SQLite. Full results remain in the output
Excel file. Cards load history in pages and row details on demand.

SQLite uses WAL, short transactions, foreign keys, incremental vacuum and a WAL checkpoint
threshold. Deleting a finished task removes only that task's directory and database records,
checkpoints the WAL and reclaims a small batch of free pages. Download any files you need
before deleting a task. Completed results are not deleted automatically; storage grows with
retained tasks, and the UI provides deletion to reclaim space. No database server or new
runtime package is required.

Queue results always stay inside the task directory even if the BOM config specifies custom
output/log folders. Standalone runners retain their configured output locations.

### Verification

```powershell
python -m unittest discover -s tests -v
```

Tests use temporary workbooks, SQLite and simulated SAP. They do not connect to live SAP.

## Run

```powershell
pip install -r requirements.txt
uvicorn app.main:app --host 127.0.0.1 --port 8000 --workers 1
```

Open:

```text
http://localhost:8000
```

## Files

- `examples/SAP_Configure_Template.xlsx` contains SAP, email, and runtime parameters.
- `examples/BOM_Data_Template.xlsx` contains one row per BOM component.
- `outputs/` contains processed Excel files.
- `logs/` contains run logs and optional SAP screenshots.
- `data/` contains the queue database and files for tasks created through the web UI.

## SAP Notes

The real SAP run uses SAP GUI Scripting through `pywin32`, so it must run on a Windows machine with SAP GUI installed and scripting enabled.

`Runtime.dry_run` defaults to `Y` in the template. Change it to `N` only when you are ready to create BOMs in SAP.

`Runtime.send_email` defaults to `N`. Change it to `Y` after configuring Microsoft 365 SMTP credentials.

The `CS01` field IDs are in `app/cs01_runner.py`. SAP screens can differ by company configuration, so adjust `FIELD_IDS` after testing against the real SAP screen if needed.

After filling the `CS01` initial screen, SAP warning messages are written to `Output_Message` with `Output_Status = WARNING`, and that BOM group is skipped without saving.
