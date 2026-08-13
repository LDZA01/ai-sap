# SAP BOM Upload

Python web app for reading Excel files and creating SAP BOM data through SAP GUI Scripting.

## Run

```powershell
pip install -r requirements.txt
uvicorn app.main:app --reload --host 127.0.0.1 --port 8000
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

## SAP Notes

The real SAP run uses SAP GUI Scripting through `pywin32`, so it must run on a Windows machine with SAP GUI installed and scripting enabled.

`Runtime.dry_run` defaults to `Y` in the template. Change it to `N` only when you are ready to create BOMs in SAP.

`Runtime.send_email` defaults to `N`. Change it to `Y` after configuring Microsoft 365 SMTP credentials.

The `CS01` field IDs are in `app/cs01_runner.py`. SAP screens can differ by company configuration, so adjust `FIELD_IDS` after testing against the real SAP screen if needed.

After filling the `CS01` initial screen, SAP warning messages are written to `Output_Message` with `Output_Status = WARNING`, and that BOM group is skipped without saving.
