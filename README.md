# SAP Task Console

Python web app for reading Excel files and creating SAP BOM data through SAP GUI Scripting.

## Task queue

The web UI has separate **Characteristic Update (MM02 / ME12)** and **SAP BOM Upload (CS01)** tabs.
The first tab uses `#updates` in the URL; existing `#mm02` links open that tab and
automatically change to `#updates`. The BOM tab uses `#bom`.
Both use one shared FIFO queue on the Windows SAP desktop. Tasks of the same format can be
added repeatedly while another task is running. Each task has its own files, progress,
stop request and result download.

Both tabs show one full-width task card per row, grouped into **Running**, **Queued** and
**Finished** sections with counts. Running includes tasks that are stopping; queued tasks
keep FIFO order and show their position in the shared MM02/ME12/BOM queue. Finished includes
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
  ME12 finishes the current Info Record row before stopping.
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

### Download input templates

Each visible Update Format has a **Download Template** button that follows the selected
format: Paper Y/N, Vendor, Edgeband Vendor, Country/Region Key, Melamine Color, HPL Color code,
Info Record - Tolerance, Info Record - Flag and Min-Max Stock. The BOM tab provides its own data template.
The existing BOM Config Template remains available separately.

The Characteristic Update tab also offers a shared **Download Config Template** for all
its MM02/ME12/ME15 dropdown formats (`/api/templates/logon_config`). Its active sheet contains
the existing two-column logon parameters: SAP_LOGON_PATH, CONNECTION_NAME, CLIENT, USER,
PASSWORD and LANGUAGE. Defaults follow the supplied config-info-record workbook (QAS,
client 240, language TH); USER and PASSWORD are always empty and highlighted for entry.
Only public defaults are built into the generator; no uploaded credentials or local
config files are used when serving this download. Fill both credentials before validation.

Downloads contain an empty **Data** worksheet and a **คำแนะนำ** worksheet with required
values, optional values, examples and usage instructions. Examples are never placed in
the data worksheet. Keep Data active when saving/uploading, because the readers use the
active worksheet. Identifier columns use Text formatting (including the first 200 blank
entry rows); this is formatting assistance, not a 200-row limit. Paste Values to retain
the destination formatting and preserve leading zeros. Status/output columns are left blank.
An organization's automatic encryption/IRM protection may still prevent reading a saved file.

`GET /api/templates/{format_name}` creates a workbook in memory and keeps a bounded
per-format cache. It does not store downloads in SQLite or task directories and adds no
dependencies. Template headers reuse the existing readers' column definitions; the UI
column hint and download guidance use the same template metadata. Hidden Raw Paper
formats remain hidden, and the existing upload validation, queue and SAP steps are unchanged.

### HPL Color code (MM02)

Select **HPL Color code** in Characteristic Update. The Excel columns are `Item`
(Material), `HPL Color code` (the full SAP code), and `Status` (leave blank for new rows).
Download its template using the existing button; it includes the same Data/instructions
layout, Text formatting and colour conventions as the other characteristic templates.
It uses the shared SAP Logon Config, validation, Row Limit, queue, stop and result downloads.

The standard MM02/Classification sequence is unchanged. Locate the exact characteristic
description **HPL Color code** (case and extra whitespace ignored), checking the current
viewport first, then scanning from the top as needed. Both `ctxtRCTMS-MNAME` and
`txtRCTMS-MNAME` layouts are supported. Focus the editable value on that matched row,
recheck its name, open value help, Find the Excel code and select an exact match from
the visible results' `RCTMS-ATWRT` code column (or `RCTMS-MWERT` on other layouts).
A matching description or code prefix.
alone is insufficient. An unreadable/missing code, missing characteristic, blank input,
pending value-help dialog or SAP error stops that row before Save and uses the existing
MM02 error/reset handling. No fallback to a fixed characteristic row or direct text entry.

Vendor's existing name lookup is extracted into the shared lookup setter, retaining
its blank handling and value-help selection. The stricter result check is enabled only
for HPL Color code; Country/Region, Paper, Melamine, Edgeband and Raw Paper setters are
unchanged. The name scan continues beyond a viewport previously checked at the start.

### Info Record - Tolerance (ME12)

Select **Info Record - Tolerance** in the first tab's Update Format dropdown. This uses
the same SAP Logon Config Excel, mandatory validation, editable Row Limit, FIFO queue,
task cards, stop/cancel, row history and downloads as the other row-based updates.
It runs a separate ME12 reader, runner and process; it never enters MM02 Classification.
Existing SQLite databases and task history work without a schema migration or new package.

The active worksheet must contain these seven headers in its first ten rows:

| Excel header | SAP field / purpose |
| --- | --- |
| `Info Rec.` | `EINA-INFNR` (lookup) |
| `Material` | `EINA-MATNR` (lookup) |
| `Supplier` | `EINA-LIFNR` (lookup) |
| `POrg` | `EINE-EKORG` (lookup) |
| `Plnt` | `EINE-WERKS` (lookup; value may be blank) |
| `New Overdel. Tol.` | `EINE-UEBTO` (new overdelivery tolerance) |
| `New Underdel. Tol.` | `EINE-UNTTO` (new underdelivery tolerance) |

An optional **`Tax Code`** column can be added in any position. Non-empty values are
written to `EINE-MWSKZ` before Save. Blank cells, or an absent column in an older workbook,
leave the current SAP Tax Code unchanged. Codes use the existing identifier conversion,
preserving text and simple zero-padded numeric formats. Duplicate Tax Code headers are rejected.

Info Rec., Material, Supplier, POrg and both new tolerances are required on every non-empty data row.
The `Plnt` header is still required, but its value may be blank. A blank Excel cell is sent
to SAP as an empty string, explicitly clearing Plant on each row instead of retaining a
previous value. Rows with and without Plant can be mixed in the same workbook.
Tolerance values must be finite non-negative numbers: `0` is written to SAP; a blank
does not mean zero. Numeric Excel percentage cells and text such as `5%` are converted to
SAP percentage points (`5`). Validation reports malformed input with its Excel row number.
Identifiers stored as text keep leading zeros; numeric integer identifiers do not gain
`.0`, and simple zero-padded number formats are preserved when read.

`Status` is optional in the input. The result copy appends it after the existing columns
when absent, without overwriting any input columns, including Tax Code. Existing `Success` rows are
skipped; other rows are processed individually without grouping repeated Materials or
Info Records (POrg/Plnt may differ). Output files use the `_me12_result.xlsx` suffix.

The SAP sequence follows the supplied `ME12.vbs`: enter ME12, fill Supplier, Material,
POrg, Plnt and Info Record, Enter, press toolbar button 7, fill underdelivery then
overdelivery, fill Tax Code when provided, and save with `sendVKey(11)`.
During lookup, follow `ME12_rec_morecase.vbs`: the status-bar warnings **Material ...
flagged for deletion** and **Supplier ... blocked** permit an additional Enter before
opening Purchasing Data. The message must be type `W` and refer to the current row's
Material/Supplier (numeric leading zeros are ignored). Each known warning can be
acknowledged once, at most two extra Enter keys if both occur on one row. A repeated
warning is accepted as stale status text only when Purchasing Data is available and enabled.
Other warnings, SAP error/abort messages and unexpected popups are not acknowledged;
they use the existing row-error/reset flow. Rows without these warnings keep the original
single-Enter lookup and delay. This change applies only to ME12, not ME15 or MM02.
All three values are located by technical name and input type: `EINE-UNTTO` / `GuiTextField`,
`EINE-UEBTO` / `GuiTextField`, and `EINE-MWSKZ` / `GuiCTextField`. Exactly one editable
input must be found for each value being written; labels are excluded by their type.
Tax Code is read back after entry. A lookup/editability/value mismatch causes a row error
before Save; there is no fallback to a screen position.

When Tax Code is supplied, follow `ME12_Info_rec.vbs`: focus Tax Code and press Enter
to validate it. The known tax-calculation-schema warning (type `W`, message `06 388`, or
its exact recorded English text) permits one additional Enter before Save. There are
at most two Tax Code validation Enter keys and one Save per row. Actual SAP error/abort messages, unknown
notices and unexpected dialogs before Save cause a row error and the normal reset flow.
Only status `S` after Save confirms success; unresolved messages after Save still halt
the task and pause the queue. Without a Tax Code value, this additional Enter sequence
is skipped and the existing tolerance/Save flow remains in place. Both populated and
blank Plant rows use the same logic. Validation and warning message details are logged.
An ordinary row error is saved in `Status`, then processing continues after a verified
ME12 reset. Failed reset, fatal SAP connection errors or an unconfirmed save halt the
task and pause the shared queue for review. Recovery cancels dialogs rather than
confirming an unknown popup. Excel and logs are saved in the task's existing directory.

### Info Record - Flag (ME15)

Select **Info Record - Flag** in the Characteristic Update dropdown. It shares the
existing logon config, mandatory file validation, editable Row Limit, FIFO queue,
task cards, stop/cancel, row results and downloads. Download its data template from
`/api/templates/info_record_flag`. Existing input workbooks remain supported.

The ME15-only controls choose **Set flag** (`on`), **Clear flag** (`off`), or **Leave
unchanged** (`keep`) independently for Complete info record and Purch. org. data.
Both default to `on`, preserving the previous behaviour. At least one action must be
`on` or `off`; `keep`/`keep` is rejected by the UI and API. Options can be changed after
file validation without rereading the workbooks, and reset to `on`/`on` after enqueue.
Other dropdowns do not display or apply these options.

Each queued task stores its own options, which are displayed on its card and restored
after a restart. On startup, SQLite automatically adds `flag_complete` and
`flag_purchasing_org` to the tasks table with default `on`; existing tasks, history and
artifacts are retained. Schema version 3 also adds a short `info_record` field per
result row. ME15 details display Info Rec. instead of Material; other formats retain
their Material column. Older ME15 identifiers are recovered from the task's stored
source workbook when its details are opened, without rerunning SAP. If the input is
missing or unreadable, an em dash is displayed instead. No additional dependencies
are required.

- `Info Rec.` and `POrg` headers and values are required on every data row.
- `Material`, `Supplier` and `Plnt` may be empty or their columns omitted. Each available
  SAP lookup input is explicitly cleared when its Excel value is blank, so a previous
  row or SAP default is not reused. A supplied value requires its corresponding SAP input.
- Before each lookup, ME15 clears the old Info Record first and then all available
  search inputs, fills this row's values, and reads them back before Enter. A mismatch
  becomes a row error before lookup; the actual search values are recorded in the log.
- `Status` is optional and is appended to the result if absent. A Success row is skipped
  only when its recorded requested actions match this task and recorded actual states
  are consistent. Changing either action reruns the row, and Error rows are retried.
  Legacy Success rows without action metadata are skipped only for default `on`/`on`.
  Identifier conversion preserves text/leading zeros and avoids `.0` for integer codes.
  Repeated Info Records or Materials are processed as separate rows; no grouping occurs.

The dedicated ME15 runner follows `me15.vbs`: reset to ME15; fill Supplier, Material,
POrg, optional Plant, and Info Record; focus Info Record and Enter; apply the selected actions to available deletion
flags `EINA-LOEKZ` (**Complete info record**) and `EINE-LOEKZ` (**Purch. org. data**).
Find them by technical name and `GuiCheckBox` type inside `wnd[0]/usr`, so layouts with
one or both flags are supported without relying on their positions. Read back each available
flag before pressing toolbar Save (`wnd[0]/tbar[0]/btn[11]`): `on` must be selected, `off`
must be cleared, and `keep` is never assigned. Missing flags are recorded as `not available`.
No flags, duplicate matches or a requested change to a non-editable flag cause a row error
before Save. Focus the last editable flag with a requested action when available.
If only KEEP flags are available, mark the row Skipped without saving. Actions are per task,
not per input row. Lookup, warning handling and the Save command otherwise retain their sequence.

Four result columns are appended/reused in ME15 output only: `Requested Complete Flag`,
`Requested Purch Org Flag`, `Actual Complete Flag`, and `Actual Purch Org Flag`.
Requested values are `on`/`off`/`keep`; actual values are `on`/`off`/`not available`.
Successful rows record read-back states only after SAP confirms Save with status `S`.
Skipped rows can record the untouched states without saving; use Status to distinguish these.
Keep Status and the four result columns when reuploading; do not edit their values manually.
If lookup inputs are changed manually, clear that row's Status to force processing.

ME15 lookup also acknowledges the same two known warnings as ME12: **Material ...
flagged for deletion** and **Supplier ... blocked**. A type `W` message must match the
current row's Material/Supplier, using the existing ME12 matcher. If an optional code
is blank in Excel, ME15 reads the code resolved by SAP only after checking that the
screen's Info Record and POrg match this row. Resolved codes are used only to recognise
the warning, without changing the input or the next row. Each warning permits
one extra Enter, with at most two extra Enter keys if both occur. A stale acknowledged
warning is accepted only when at least one actual ME15 flag control exists. Requested
state/editability checks then run before Save. Unknown warnings, error/abort statuses, unexpected dialogs and warnings
that remain unresolved use the existing row-error/reset flow. Normal lookup has no extra
Enter or delay. The Save command and ME12/MM02 runners are unchanged.

The existing Info Record process loop is reused with an explicit format selection;
existing callers default to ME12 tolerance with the same reader, runner, status writer
and save flow. Every ME15 row exception (including unknown warnings, unconfirmed saves
and COM errors) records Error, then attempts a verified reset to the ME15 initial
screen. A successful reset allows the next row to run without replaying or saving
the failed row again. For example, `You have not entered a planned delivery time`
after Save no longer halts the task if reset succeeds. Success still requires SAP
status `S` with no pending popup; an unconfirmed save remains Error and its actual
flag-result fields remain blank. Check SAP before rerunning such a row because its
save outcome is unknown. A failed reset (including a disconnected SAP session)
halts the task and pauses the queue. Login failures and failures persisting results
also stop processing. ME12/MM02/BOM error policies are unchanged.
Results use `_me15_result.xlsx`.

### Sales Pricing — ZPDA Customer / Material (VK11)

Select **ZPDA – Customer / Material** and download its template.
Only the `ZPDA` sheet is read: `/nVK11` at B2, `ZPDA` at B3,
Customer No. at B4 is required. Agent at B5 in old templates is ignored;
new templates omit Agent.
Row 10 contains `Material`, `Amount`, `Valid From`, `Valid To`; data starts
at row 11. Codes should be text. Formulas and Excel errors are rejected;
macros are never executed. Amount 5 means a 5% discount: enter a nonnegative
number, and SAP supplies the minus sign and percentage calculation defaults.

The runner selects the exact `Customer/Material` radio label, fills
Customer, validates table pages, then saves once after checking all
retained material/date keys, amounts, `%` units, calculation type A and headers.
Missing materials are reported individually and removed in place; remaining
rows continue without restarting entry. Other validation errors block the
unsaved batch. Duplicate material keys must use separate tasks, including
nonoverlapping dates, because QAS locks the key within one entry session.
Known overlap dialogs use the existing authorised confirmation; uncertain
Save outcomes require review and are never automatically replayed.
Results download as `zpda_result.xlsx`; unchanged Success rows are skipped,
Error rows can retry, and changing Customer invalidates the fingerprint.
Old Success fingerprints from Customer/Agent/Material require review because
the selected access key has changed.

Verification: ZPDA tests cover input validation, templates, API/queue, 60-row
sorted paging, missing-material recovery, Stop, readback checks, Save dialogs,
result reupload and source preservation. Earlier QAS checks used the former
Customer/Agent/Material combination; the Customer/Material change has not yet
been tested live or saved to SAP.

### Sales Pricing — ZPDI Price Group / Customer Group (VK11)

Select **ZPDI – Price Grp / Cust.Group / Prd.Type / Prd.Cat / Emission / Color.Grp**.
The runner selects the exact SAP radio label
`Price Grp/Cust.Group/Prd.Type/Prd.Cat/Emission/Color.Grp`, independent of position.
No Customer/Reference header, price-basis inputs or Material is used.

Use the **ZPDI** sheet only. B2 is `/nVK11`, B3 is `ZPDI`; row 10 contains headers,
and details start at row 11. Required columns: `Price_G`, `Cust_G`, `Pro_Type`,
`Pro_Cat`, `Emission`, `Color_G`, `Amount`, `Valid_From`, `Valid_To`.
All six key fields are required; codes preserve leading zeros. Amount is a finite
discount magnitude >= 0: **30 means a 30% discount**, not THB and not Excel's
percentage formatting. Do not enter a minus sign. QAS applies the discount sign
automatically (`30.000-`), unit `%` and Calculation Type `A`. The runner follows
the supplied macro and does not force currency, price basis or Calculation Type.
After Enter it verifies the negative discount, `%` and `A` before Save; mismatches
stop the unsaved batch. Formulas/errors are rejected; use Paste Values.

Download Template includes the Data and guidance sheets. Blank rows are skipped;
invalid/partial rows are reported. The complete six-field key plus dates is
checked after SAP sorting and paging. Overlapping input periods are rejected.
Repeated keys with separate periods must also use separate tasks: QAS locks a
key already being processed within a batch. Shared final Save, recognised overlap
replacement, Stop and review/reupload policies apply. Result files are
`zpdi_result.xlsx` and task details display Pricing Key. Existing format mappings
and fingerprints remain compatible.

Verification covers template/API, invalid cells, six-key/date corruption,
leading-zero codes, real-workbook roundtrip, 60-row simulated sorting/paging,
Stop/error/Save guards and amount/sign/unit/Calculation Type mismatch checks.
An isolated QAS session entered and read back all 20 original rows and 30 reversed
unique combinations over multiple pages (15 visible rows). Stop, oversized Price
Group and repeated-key locking were also checked. Save was prohibited; unsaved
data was discarded, the test session closed and the original file hash unchanged.
The live Save/overlap path is covered by simulated SAP tests, not actual writes.

### Sales Pricing — ZPL1 Product / Category keys (VK11)

Select **ZPL1 – Prd.Type / Prd.Cat / Emission / Thickness / W.(FT) / L.(FT) / Col.Grp**.
The internal format is `zpl1_mfb`; SAP condition type is ZPL1. The exact radio label
is `Prd.Type/Prd.Cat/Emission/Thickness/W.(FT)/L.(FT)/Col.Grp`.
This combination has no Customer/Ref or Special fields.

Use the `ZPL1` sheet only, with `/nVK11` in B2, `ZPL1` in B3, headers on row 10
and data starting on row 11. Required columns are `PROD_TYPE`, `PROD_CAT`,
`EMISSION`, `THICKNESS`, `WIDTH_FT`, `LENGTH_FT`, `COLORGRP`, `AMOUNT`,
`Valid_From`, `Valid_To`. All seven key fields are required. Width and Length are
positive numbers, Amount is >= 0, and the price basis is fixed at **THB / 1 PC**
as in the supplied complete macro. Formulas/errors are rejected; use Paste Values.
The incomplete `UpPriceList` macro's disabled loop and numeric radio position
are not used. Download Template generates the same input layout.

Input overlaps are rejected per all seven key fields. Repeated keys with separate
validity periods must also be split into separate tasks: QAS locks a key already
being processed in the batch. The provided source has conflicting pairs 34/42 and
39/43 with different prices and identical keys/dates; it is rejected as supplied.
Choose the intended price and remove the conflicting row before uploading.
No source rows are automatically replaced or silently deduplicated.

The shared runner handles paging, sorting/key-date verification, Stop, final
single Save and result reupload. Only this new format resolves the currency
column as either `ctxtKONP-KONWA[11,row]` or `txtKONP-KONWA[11,row]`, both seen
in QAS. Outputs are `zpl1_mfb_result.xlsx` and task details display MFB Key.
Existing formats keep their mappings and fingerprint formats.

Verification includes input validation, API/template, duplicate prices,
leading-zero codes, 60-row simulated sorting/paging, currency variants, key/date
corruption, Stop, save-confirmation guards, process output and result reupload.
In an isolated QAS session, 31 nonconflicting source rows and their reversed order
were entered and read back. Stop, oversized Color Group and repeated-key locking
were also checked. No Save commands were issued; the original workbook hash
remained unchanged, unsaved data was discarded and the test session closed.

### Sales Pricing — ZPL3 Material (VK11)

Select **ZPL3 – Material** and download its template. Internal format
`zpl3_material` uses SAP condition ZPL3 and selects the exact radio label
`Material`, with no Customer, Reference or Agent header. This is separate
from both existing ZPL3 HPL/MFB formats.

The `ZPL3-material` sheet has headers on row 1 and data from row 2. Excel copy
suffixes such as `ZPL3-material (2)` are accepted when there is exactly one
matching sheet. Required columns are Material, Amount, Valid From and Valid To;
Unit (or Currency), Per and UoM default to THB / 1 / PC when blank. Conflicting
units or calculation types are rejected. Legacy Status, Description and row
numbers are ignored; only Upload Status/Message/Fingerprint hold run results.
Nonblank proc.stat/scale are rejected because this script does not upload them.
Formulas/errors are rejected; use Paste Values. Encrypted/IRM/OLE inputs still
require an ordinary readable XLSX, for example by pasting permitted values into
the downloaded template; this feature does not change global file protection
handling or modify the source workbook.

The shared runner fills all retained rows across table pages, verifies material,
dates, amount, THB / 1 PC and calculation C, then saves once. Missing materials
are removed in place with individual errors; other validation failures stop the
unsaved batch. Duplicate material keys must be split into separate tasks even
for nonoverlapping dates, matching the QAS key lock. Existing overlap confirmation,
Stop, review for uncertain Save results, Success skipping and Error retry apply.
The output is `zpl3_material_result.xlsx`.

Tests cover reader validation, original header positions, compact templates,
100 unsorted rows over multiple pages, missing materials, result reupload,
Stop, overlap/unknown dialogs, API and queue integration. Isolated QAS checks
passed all 83 supplied records, reversed order, an inserted nonexistent material,
Stop and the repeated-key lock. Live checks issued zero Save commands and discarded
all entries; actual business persistence was tested only with simulated SAP.

### Sales Pricing — ZPL3 MFB Customer / Reference keys (VK11)

Select **ZPL3 – Cust / Your Ref. / Prd.Type / Prd.Cat / Emis / Thick / W. / L. / Col.Grp / SPC**.
Its internal format is `zpl3_mfb`; the SAP condition type remains **ZPL3**.
The exact radio label is
`Cust/Your Ref./Prd.Type/Prd.Cat/Emis/Thick/W./L./Col.Grp/SPC`.

Only **`adjust MFB`** is consumed. New download templates start at column A,
with Customer at B1 and Ref at B2. Original F:X files with headers at F1:G2
remain supported. Customer and Ref are required and
are explicitly written and read back in SAP. Headers are on row 3, data starts
at row 4. F:L contains SAP Product Type, Product Category, Emission, Thickness,
Width, Length and Color Group; P is optional Special. Q is Amount; R/S/T use
THB / 1 / PC (or blank defaults). U accepts C/blank. W/X contain validity dates.
The template uses these same cells and accepts SAP codes directly, without lookup
formulas. Customer/Ref and codes preserve leading zeros.

Saved formula results, result reupload and final batch Save reuse the HPL pricing
flow. Recalculate and Save formula-based inputs in Excel before uploading.
The original MFB workbook has trailing VLOOKUP error scaffolding: rows are skipped
only when helper A:D, price Q and Special P are blank and F:I contain blanks or unresolved
lookup formulas. A helper input, Special, an entered price or a resolved key prevents that
skip; invalid/partial records are then reported normally. Other tabs are not
used to evaluate formulas. The original workbook is never changed.

Keys include all eight MFB fields (including blank/nonblank Special). Duplicate
keys are rejected before queueing, including nonoverlapping periods: QAS returns
"Condition record with same key is already being processed" within a batch.
Use separate tasks for separate periods of one key. Outputs download as
`zpl3_mfb_result.xlsx` and cards show MFB Key. Existing pricing formats, their
fingerprints and their key combinations retain their behavior.

Verification covers the original nine populated rows, cached formulas and
unfilled scaffolding, Special, header readback, eight-field key corruption,
multi-page sorting, Stop, errors, result reupload and API/template integration.
An isolated QAS session verified the original nine rows and 27 reversed rows with
unique composite keys. Repeated-key locking was reproduced and is now checked
before queueing. Stop and oversized Special were also checked. No live Save was
issued; unsaved inputs were discarded, the test session closed, and the source
hash stayed unchanged. Save/unknown-dialog handling uses simulated SAP tests.

### Sales Pricing — ZPL3 HPL keys (VK11)

Select **ZPL3 – HPL-Cust / Your Ref. / Prd.Type / Plate / Thick / W / L / ColGrp / SPC**.
The runner selects the exact radio label
`HPL-Cust/Your Ref./Prd.Type/Plate/Thick/W/L/ColGrp/SPC`.
The input sheet is **`adjust HPL` only**: headers on row 3, data from row 4.
New templates start at column A with adjacent columns, Customer at B1 and
Ref at B2 (both required). Original F:X files use Customer at G1 and Ref at
G2; their A:D helper area is ignored. Existing compact templates must have
Customer/Ref added or be replaced with a fresh download.

Inputs are Product Type (F), Plate (H), Thickness (I), Width (J), Length (K),
Color Group (L), Amount (Q), Valid From (W), Valid To (X). Codes preserve leading
zeros. R/S/T accept THB / 1 / PC or blanks (the same defaults as the macro).
Calculation Type in U accepts C or blank. PF Grade (G in original files) is
part of this SAP screen and defaults to 0 when blank; Special (P in original
files) is now supported and may be blank. The compact template names both
columns and accepts SAP codes directly without lookup/helper sheets.

For the original formula-based workbook, recalculate and save in Excel before
uploading. The reader uses saved formula results on `adjust HPL`; it never runs
macros or evaluates lookup sheets. Missing formula results or Excel errors are
rejected. Cached results can be stale if the workbook was not recalculated.
Results export the consumed formula cells as values in `zpl3_result.xlsx` so
reupload does not depend on formula caches. The original workbook is not edited.

ZPL3 uses its own field mapping, including PF Grade at SAP column 1, Special
at 10, Amount at 11 and dates at 17/18. It verifies all eight HPL key fields
and dates before the shared final Save. ZPL1 retains its original combination
and mapping. Validity overlaps are checked per complete HPL key. Stop,
recognised overlap replacement, reupload and review handling follow the existing
pricing process. Old Success fingerprints require review because the access
key changed; PF Grade and Special are included in the new fingerprint.

The new field mapping was inspected in an isolated QAS session without entering
or saving data rows. Existing test fixtures were updated for Customer/Ref,
PF Grade and Special. Tests and live data-entry validation have not been run
for this combination change; previous live checks used the former combination.

### Sales Pricing — ZPL1 HPL Price List (VK11)

Select **ZPL1 – HPL-Prd.Type / Plate / Thickness / Width(Ft) / Length(Ft) / ColorGrp** and download its template, or upload the original
`.xlsm` layout. The `ZPL1` sheet has `/nVK11` at B2, `ZPL1` at B3, headers on row 10
and data starting at row 11. These header values are validated as metadata;
workbook macros and arbitrary transaction commands are never executed.

Required columns: `Product Type`, `HPL Plate`, `HPL Thickness`, `HPL Width (Ft.)`,
`HPL Length (Ft.)`, `HPL Color Grp`, `Condition Amount`, `Condition currency`,
`Valid From`, `Valid To`. Width/length must be positive numbers; amount is >= 0.
The runner writes a fixed price basis of **1 PC**, matching the supplied macro.
Blank rows are skipped; dates and overlapping periods are checked per complete
six-field HPL key. Codes have surrounding whitespace (including NBSP) trimmed.

The exact key combination is
`HPL-Prd.Type/Plate/Thickness/Width(Ft)/Length(Ft)/ColorGrp`.
The shared VK11 runner fills across actual visible table pages, validates all six
key fields and dates after SAP sorting, and issues one final Save. It does not use
either macro's numeric radio position or Save-every-30-rows logic. Recognised
overlap dialogs follow the existing replacement policy; unknown errors stop the
unsaved batch. Output is `zpl1_result.xlsx`, with HPL keys shown in task results.
Reupload/review rules are the same as other pricing formats. ZP02 and ZPD6
fingerprints retain their existing formats.

### Sales Pricing — ZPD6 Customer / Reference (VK11)

Select **ZPD6 – Customer / Reference** in the Sales Pricing tab. Download its template
or upload the original `.xlsm` workbook (macros are never executed):

- Sheet `ZPD6 - Cust - Ref`: Customer label in A1, Customer code in B1.
- Headers on row 3; details start at row 4.
- Required values: `Ref.`, `amount`, `valid from`, `valid to`.
- Optional: `Proc. Stat` (blank retains SAP default), `unit` (blank or `%`).
- Amount `5` means **5%**, not Excel percentage formatting. Reference is per row;
  no Material or header Reference is required. Overlapping periods for the same
  Reference within one file are rejected before queueing.

The shared VK11 runner selects the exact **Customer/Your Reference** radio label,
fills Customer once, and enters References and percentages across table pages.
It verifies Reference/date keys after SAP sorting, then issues one final Save.
The existing recognised overlap-confirmation policy, Stop behavior and review
guards apply. Other SAP errors stop the unsaved batch; they are not treated as
missing Materials. Results display Reference and download as `zpd6_result.xlsx`.
Unchanged successful rows are skipped on reupload; changed successes or uncertain
results require SAP review. ZP02 input layout and fingerprints remain compatible.

### Sales Pricing — ZP02 Export Price (VK11)

Open the **Sales Pricing** tab (`#pricing`). Pricing Format lists three ZP02 key combinations:

- **Customer / Your Reference / Material** is available with the existing template and runner.
- **Customer / Incoterms / Dest. zone / Material** is preview only (เตรียมรองรับ).
- **Cust.group / Incoterms / Dest. zone / Material** is preview only (เตรียมรองรับ).

The selected SAP combination's full name appears below the form. Preview choices disable
data upload, row limit, data-template download, validation and enqueue until their input
layouts and SAP steps are supplied. The shared Config Template remains available.
The backend continues to accept only the existing `zp02` format; preview values cannot run.

This uses the existing shared SAP FIFO worker, logon config, validation-before-enqueue,
editable row limit, stop/cancel, task cards, row pagination, downloads and deletion.
Repeated ZP02 tasks are supported. Other SAP runners and their error policies are unchanged.

Input accepts `.xlsx` or `.xlsm` only for this module. Macros are never executed.
Use sheet `ZP02_Upload`, with Customer in B1, Reference in B2 (labels A1/A2),
headers on row 3 and data from row 4. The reader uses the named sheet even if another
sheet is active. Required input columns are `Material`, `Amount`, `Currency`, `Per`,
`UoM`, `Valid From`, `Valid To`; their order is read by name. Codes retain leading zeros.
Amount must be finite and >= 0 (zero price is allowed); Per must be a positive integer.
Dates accept native Excel dates, DD.MM.YYYY or YYYY-MM-DD. End date cannot precede
start date. Input fields must contain values, not formulas or Excel errors (use Paste
Values); this avoids stale formula caches in uploaded/results workbooks.
Duplicate/overlapping validity periods for the same Material in one file
are rejected before enqueue. Other supplied SAP-layout columns are not written to SAP.
Customer and Reference apply to the whole file; use another task for a different pair.

Download `/api/templates/zp02` for a blank `.xlsx` with the same layout and a guide.
The Config Template is shared with MM02/ME12/ME15. Upload results use separate
`Upload Status`, `Upload Message`, `Upload Fingerprint` columns; the original `Status`
column is not interpreted as a processing result. Output is `.xlsx` with VBA removed.
Keep the result columns when reuploading. An unchanged Success row is skipped using
a fingerprint of Customer, Reference and all seven SAP input values. A changed Success,
an interrupted Processing row or a Review Required row is not automatically recreated:
it stays Review Required and counts as an error. Review SAP before deliberately clearing
Upload Status to retry. Ordinary Error rows can be retried; untouched pending rows remain blank.

The runner follows VK11.vbs's field IDs, but selects the exact radio label
`Customer/Your Reference/Material` rather than accepting a default. It resets VK11,
sets ZP02 and selects that combination once per task. It fills Customer/Reference once
and writes **all pending materials within Row Limit before pressing Save once**.
Success/review rows from a prior result are handled before preparing the new batch.
When the fast-entry viewport is full, Enter validates its entries (without saving),
then the runner scrolls the table and reacquires it. It uses the actual scroll offset
and visible row count, checks material read-back, and refuses to overwrite a nonempty
target row or write to an unreachable row. It does not exit/reopen VK11 between entries.
SAP may sort the whole table by Material after Enter. Read-back therefore compares
Material/validity-period counts independently of Excel order; the final check scans every retained row
across all pages before Save and rejects missing, unexpected or duplicated materials.
After the last entry is validated, the runner sends one Save. Success requires status S
with no pending popup. During preparation the card message displays the entry count;
Success becomes final only after the shared Save outcome. If Enter returns SAP error
`VK 056` (Material does not exist), the runner reads the Material from the SAP message
parameter and locates that Material and its exact validity periods in the current viewport.
It clears row selection locally, selects only the matched unsaved rows, verifies selection,
persists their Error on the web and in the result workbook, and presses **Delete Row**
(`wnd[0]/usr/btnFCODE_ENTF`). It then handles the next validation result in the same table.
SAP can retain the old viewport while another invalid row is reported; each next selection
is matched against the remaining input keys before deletion. There is no transaction reset
or replay of valid rows. Later input rows with the same missing Material are reported as
Error without entering them again. Deleting invalid rows compacts the table, so the next
entry is appended after the retained row count. The final check verifies every retained
Material/validity key before Save. Unverifiable keys/selection, a failed delete or unexpected
dialog stops the unsaved batch. All valid rows still share one final Save; an all-invalid
task sends no Save. After Save, the exact
dialog title `Errors as a Result of Overlapping Validity Periods` is automatically
confirmed using `wnd[1]/tbar[0]/btn[5]` from the later `vk11_2.vbs` recording,
as authorised by the user. Save itself uses `wnd[0].sendVKey(11)` from that recording.
This permits replacing existing condition records/validity periods with the uploaded
data. Each confirmation is logged with the task's condition keys. The confirmation
limit scales to at most three per pending material, supporting repeated overlap
dialogs in one multi-material Save. No second Save is sent. Other dialog titles and unknown
warnings are not accepted automatically; unrecorded cases need a reviewed rule before
they can be acknowledged. Other pre-save errors cancel the unsaved batch: remaining rows
are marked Error with `Batch not saved` and the cause, and a verified reset discards
the entries. Any error after Save was attempted marks remaining rows Review Required and pauses
the queue because the code cannot confirm which records persisted. It never claims
individual success from a failed batch or replays the create. Fatal SAP loss, failed
reset or result-persistence failure also stops processing.

Stop is checked between entries and immediately before the final Save. A stop before
Save resets/discards the prepared entries and marks the pending batch `Not Saved`
(counted as skipped and eligible for another run). It does not save partial work on
Stop. If Save has started, it finishes confirmation and records the outcome first.
Rows already rejected as missing Material retain their original Error through Stop or
an uncertain Save of the remaining rows. An interrupted Processing row still requires
SAP review before retrying.

SQLite schema version 4 adds the `pricing` task kind. On an existing database, startup
creates `data/tasks.sqlite3.pre-pricing.bak` once, then transactionally rebuilds the
tasks CHECK constraint while preserving task IDs, flags, history, indexes, row foreign
keys and queue settings. It checks foreign keys before committing; migration failure
rolls back. New databases allow pricing directly and do not need a migration backup.
No new package or external service is required. Restart the single-worker application
after updating; deployment must include all changed Python, template and JS files.

### Min-Max Stock (MM02)

Select **Min-Max Stock** in the Characteristic Update dropdown. Use the same SAP Logon
Config Excel as the existing updates. The active data sheet must contain `Material`,
`Plant`, `Min`, and `Max` headers in its first ten rows, matching the supplied Min Max Stock workbook.
All four values are required on each non-empty row. Min and Max accept finite,
non-negative numeric quantities, including zero; blanks are not treated as zero.
Material identifiers use the existing identifier normalization, preserving text and
simple zero-padded integer formats. Plant uses the same identifier normalization.
Repeated Materials, including the same Material at different Plants, are processed as separate rows.
Missing or blank Plant values fail file validation; no default Plant is substituted.

The runner follows `edit_min_max_stock.vbs` in this order:

1. Start `/nMM02`, fill Material and press Enter.
2. Press SAP's **Deselect All** (`wnd[1]/tbar[0]/btn[19]`), then find the exact **MRP 1**
   view name (ignoring case and extra whitespace). Select its row selector and verify
   selection before pressing **Continue** (`wnd[1]/tbar[0]/btn[0]`). Search stops as soon
   as MRP 1 is found; scroll only when needed, using the actual position and a fresh table
   reference. No fixed wait is added. Missing or unverifiable MRP 1 causes a row error.
   The selection log records the absolute row, rows scanned and elapsed seconds.
   View text is read through the recorded `txtMSICHTAUSW-DYTXT[0,row]` control ID;
   this popup rejects `GetCell` with SAP error 613 on the observed system.
3. Fill Plant from the current Excel row and continue using the recorded Plant field.
4. Fill **Min first** in the recorded `txtMARC-MINBE` field.
5. Fill **Max second** in the recorded `txtMARC-MABST` field, focus Max and save with `sendVKey(11)`.

Save is confirmed only when SAP reports status `S` and returns to the editable Material
entry screen, with no pending dialog or material-data tab strip. A green status icon on
MRP 1 alone is not counted as Success. For the specific notice **"Reorder point considered
only with reorder point or time-phased planning"**, the runner permits one additional
Save only while the same MRP 1 screen and both editable Min/Max fields remain present.
It rechecks the screen before that second Save and never re-enters the quantities.
There are at most two Save commands per row. Other notices, pending dialogs, an uncertain
save or the same notice after the second Save halt the task and pause the queue. Explicit
SAP errors retain the existing row-error/reset behavior. Each Save result is logged with
its attempt, message type, message class/number and text. Save completion waits up to five
seconds for a ready screen instead of treating status `S` alone as completion.

The complete field paths are in `app/mm02_min_max_stock_runner.py`. This separate runner
uses the named stock view and recorded fields, independently of the Classification runners.
The form lists the required Plant column; the live progress message and stage logs identify each row's Plant.

Validation, automatic Row Limit fill, editable run limit, FIFO queue, live task cards,
stop/cancel, row history and result/log downloads use the existing workflow. The result
copy adds `Status` after existing columns if absent; the four source columns are preserved.
Each row outcome is saved to Excel and reported to the existing queue. Input rows marked
`Success` are skipped. Output workbooks use the `_min_max_stock_result.xlsx` suffix.

An ordinary row error continues to the next row after a verified MM02 reset. A fatal SAP
error, failed reset, pending dialog after Save or missing save confirmation halts the task
and pauses the queue. Stop requests finish the current Material before stopping, preserving
partial results. SQLite schema, existing readers/runners and dependencies are unchanged.

### Incoming Invoice (MIRO)

Open **Incoming Invoice (MIRO)** in the same SAP Task Console as the other tasks.
In the global **SAP Config** menu, manage SAP Profiles shared by MIRO and
PP Loading Date. Existing Profile records and IDs remain in place, so saved
MIRO Jobs continue to use the same profiles. In **MIRO Config**, save the Input and Destination folders and the
Teams Workflows Webhook. A stored SAP password belongs to the Windows account
running the Worker. Keep the OneDrive Input folder available on that PC.

Select the profile, **Simulate** or **Post**, and the invoice limit, then add the
task to the shared queue. A queued task uses the input version it saw on submit.
Each run keeps its own `snapshot.xlsx` and `STOInvoice.xlsx` in the Destination
folder. A completed Post removes the matching input after saving the selected
outcomes and closing its SAP session. Simulate retains the input. The task card
and Teams use the same download path. The Teams link uses the console address
used to add the task or save the scheduled job. Set `SAP_CONSOLE_PUBLIC_ORIGIN`
if recipients use a different address to reach the console.

Open the central **Jobs** menu and choose a program. For MIRO, save the days and
time (Bangkok time), profile, mode, and invoice limit, then enable the job. These
jobs retain their existing MIRO schedule records and behavior.

For PP Loading Date, save PPLoadingDate Config first, including the Source Folder,
Webapp username/password, and SAP Profile. Then set the job name, days, and Bangkok
time in **Jobs → PP Loading Date**. At each scheduled occurrence, the Worker scans
the Source Folder and adds every stable `.xlsx` file that has not already been
queued, ordered by Date modified from oldest to newest. Each file becomes a task
in the same shared FIFO queue. If files or settings are unavailable, the Worker
retries for up to 15 minutes; after that the occurrence is marked missed and waits
for the next scheduled day. A completed file follows the existing PP workflow and
moves to the configured Success Folder only after the SAP and Webapp steps are
confirmed.

Keep SAP Task Console and its Windows Worker running for scheduled jobs to run.
The central job list shows the next run and latest outcome. Disabling a job stops
future admissions; tasks already in the queue can still be cancelled from their
cards.

Before switching live MIRO work from the standalone Test console, stop that
Worker and import its posting history into the new console while its queue is
stopped. The import retains both confirmed and uncertain Post attempts:

```powershell
python -m app.miro 'D:\ChatGPT\RPA\SAP\.local-qas-open\data\tasks.sqlite3'
```

### PPLoadingDate — Webapp import, SAP update, and result workbook

The **PP Loading Date** tab lists all `.xlsx` files in its configured Source
Folder, ordered by file modification time from oldest to newest. It adds one task
per file to the shared queue. The Worker records the file version, copies a
verified snapshot into that task's `inputs/` folder, imports the snapshot into
the BI Service Webapp, waits for the import
confirmation, and downloads the workbook. It opens each production order in SAP
transaction CO02, checks the order and both dates, updates the existing `status`
and `rpa` columns, and saves the order. Only the two known UiPath save
confirmations (Scheduling and Cost Calculation) are accepted; a different or
unconfirmed SAP screen stops the job. The UiPath skip condition for a production
start date later than the finish date is retained and recorded as `SKIP`.

The local review workbook is `outputs/pploadingdate_result.xlsx`. It adds the
requested `Massage` column after Column F for each row's `ERROR` or `SKIP`
reason. Two upload workbooks are prepared with the original template columns
and without the review-only `Massage` column. The file at
`outputs/zpppn002/PPLOAD.xlsx` contains only rows with both `status=Y`
and `rpa=Y`; rows marked Error, Skip, or otherwise unconfirmed are removed.
The file at `outputs/webapp-upload/<Planning name>.xlsx` retains all rows and
their Y/N outcomes so BI Service can receive the complete row statuses. SAP
transaction `ZPPPN002` receives only the success-only file at `P_INFILE`. The
Worker copies it to `data/temp/PP<task token>/PPLOAD.xlsx` under the project
folder before SAP and checks that this SAP path is no longer than 100 characters.
The task keeps the audit copy under `outputs/zpppn002/PPLOAD.xlsx`. The all-row
workbook remains named after the selected Planning option and is imported back
into that option.
If no rows pass, the Worker skips `ZPPPN002` and returns the Y/N statuses to
BI Service. The Worker moves the unchanged source file into the configured
`success` folder only after the applicable SAP and Webapp steps are confirmed.
If either system's result is uncertain, the Source file stays in place and the
task is halted for review.

Completed runs, including row-level errors or skips that were returned to the
Webapp, can be sent to Teams using the Webhook saved in PPLoadingDate Config.
The Webhook is stored separately from MIRO's; each Teams card includes a
protected link to the local review workbook. Failed or uncertain runs are not
sent automatically.

Before importing, the Worker matches the original source filename prefix to the
same-named Planning option in the Webapp (`MDF 1`, `PB 2`, `แผนผลิต MDF`, or
`Planning_MFC`). The backup file is stored internally as `source.xlsx`, so the
Worker retains the original filename for this mapping. If no option matches, the
task stops before Upload rather than using the currently selected plan. The short
`PPLOAD.xlsx` filename used by ZPPPN002 is independent of the source and Planning
filenames.

PPLoadingDate Config stores the Webapp username, folder paths, and selected
SAP Profile from the global SAP Config menu. This workflow requires an
unchanged profile with its password stored in Windows Credential Manager. The
Webapp password is stored in Windows Credential Manager. The Teams Workflow
Webhook is protected for the Worker account, can be replaced or cleared in this
form, and completed results can be resent from their task card. Saving a Webhook
also makes older completed result files available for manual resend. Chrome automation uses Selenium;
Selenium Manager can find and cache a matching driver, or `SE_CHROMEDRIVER` can
point to a locally managed ChromeDriver on restricted networks.

To test this feature checkout, start its existing `run_web_app.bat`. If the
checkout has a `.venv`, the Batch uses that Python environment; otherwise it uses
the Python available on `PATH`. It installs the listed dependencies if required,
then starts the app on port 7000 with this checkout's own `data/` folder.

### Storage

`data/tasks.sqlite3` stores indexed task metadata and **all row outcomes until the task is
deleted**, with one record per row. Repeated status updates replace that row's record rather
than creating duplicates. Excel workbooks and raw logs are stored separately under
`data/tasks/<task_id>/`; they are not copied into SQLite. Full results remain in the output
Excel file. Cards load history in pages and row details on demand, up to 200 records per
page. Row navigation uses indexed row-number cursors; this page size does not limit storage.
Existing databases are upgraded in place to include MIRO, preserving queue order,
existing task IDs, and row history. Older outcomes already pruned by a previous
version remain available in the output Excel files.

SQLite uses WAL, short transactions, foreign keys, incremental vacuum and a WAL checkpoint
threshold. Deleting a finished task removes only that task's directory and database records,
checkpoints the WAL and reclaims a small batch of free pages. Download any files you need
before deleting a task. Completed results are not deleted automatically; storage grows with
retained tasks, and the UI provides deletion to reclaim space. No database server is required.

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
