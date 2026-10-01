# SAP Task Console

Python web app for reading Excel files and creating SAP BOM data through SAP GUI Scripting.

## Task queue

The web UI has separate **Characteristic Update (MM02)** and **SAP BOM Upload (CS01)** tabs.
Both use one shared FIFO queue on the Windows SAP desktop. Tasks of the same format can be
added repeatedly while another task is running. Each task has its own files, progress,
stop request and result download.

Both tabs show one full-width task card per row, grouped into **Running**, **Queued** and
**Finished** sections with counts. Running includes tasks that are stopping; queued tasks
keep FIFO order and show their position in the shared MM02/BOM queue. Finished includes
completed, stopped, cancelled, failed and interrupted tasks, with newer task numbers first.
Completed tasks with row errors use an amber status so they are easy to distinguish from
fully successful tasks. History counts refer to the cards currently loaded; older finished
tasks remain accessible through **Load more** in the Finished section. Cards keep their
expanded row details as they move between sections during live updates.

- **Validate files** must succeed before **Add to queue** becomes available in either tab.
  Changing a file or format requires validation again. MM02 validation reads the entire
  workbook and fills Row Limit with the detected number of data rows. You can then edit the
  limit and enqueue immediately without validating again; a blank limit runs all rows.
  After enqueueing succeeds,
  all controls reset (including file uploads and row limit), and the next task must be
  validated again. Failed uploads keep the selected inputs for correction and revalidation.
  The server also validates the uploaded files before accepting them into the queue.
- **Add to queue** starts automatically when the queue is available.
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
Each web process starts its own queue service, so additional Uvicorn workers are rejected
by the lock. `--workers 1` refers to the web server process count, not the number of tasks
you can enqueue; it is explicit even though one worker is normally Uvicorn's default.

### Storage

`data/tasks.sqlite3` stores indexed task metadata and **all row outcomes until the task is
deleted**, with one record per row. Repeated status updates replace that row's record rather
than creating duplicates. Excel workbooks and raw logs are stored separately under
`data/tasks/<task_id>/`; they are not copied into SQLite. Full results remain in the output
Excel file. Cards load history in pages and row details on demand, up to 200 records per
page. Row navigation uses indexed row-number cursors; this page size does not limit storage.
Existing databases are used without a migration. Older outcomes already pruned by the
previous version remain available only in the output Excel files.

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

### VM access and WebSocket troubleshooting

To access the Windows VM from another machine, start the server from this checkout:

```powershell
python -m uvicorn app.main:app --host 0.0.0.0 --port 8000 --workers 1
```

Open `http://<VM-IP>:8000/`. The current dashboard connects to `/ws/tasks`.
Repeated `WebSocket /ws/mm02/status 403` messages indicate a client requesting the
old dashboard endpoint, which does not exist in the task queue app. Deploy `app/`,
`templates/` and `static/` from the same revision, then restart the web server when
no SAP task is active. Close old browser tabs and reopen `/` with a hard refresh
(`Ctrl+F5`). Check browser Network tools: the WebSocket URL should end in `/ws/tasks`
and the handshake should return `101 Switching Protocols`.

The dashboard HTML uses `Cache-Control: no-store`, and CSS/JavaScript URLs include
content versions so a new deployment loads its matching assets. Tabs already open
before deployment still need refreshing. If `/ws/tasks` itself fails behind a
reverse proxy, check that the proxy forwards WebSocket upgrades. The dashboard also
polls task status every three seconds while its WebSocket is disconnected.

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
