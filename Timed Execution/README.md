# Historical Garmin-to-REDCap pipeline — September 28, 2026

This package contains a sanitized archival derivative of the investigator-supplied historical timing script (`timing3.py`). It is intended to document the implementation used for the primary operational evaluation, not to replace the later production release.

## Files

- `timing3_2026-09-28_sanitized.py`: historical Python source, with limited changes for public sharing.
- `VALIDATION.txt`: source hashes and results of static and isolated synthetic-helper checks.

## Changes made for public sharing

1. Removed optional medical-record-number column lookup and payload insertion.
2. Replaced the hard-coded REDCap endpoint with the `REDCAP_API_URL` environment variable. Upload mode requires an authorized endpoint to be configured.
3. Generalized the institution-specific mounted-drive message; the file staging implementation was not changed.
4. Added an archival notice. No assignment-window safeguards or other subsequent algorithm changes were backported.

Study-specific routing labels, schema field names, measurement transformations, authentication logic, date rules, and timing instrumentation are retained. The identifier omission and configurable endpoint mean that this is not a byte-identical copy of the executed source, and payload size and timing need not reproduce exactly.

## Historical configuration

The September 28 run manifest documents `garminconnect` 0.3.10, full-sweep processing, stored-token-only authentication, zero fresh credential logins, disabled intentional inter-call pacing, enabled retry backoff, and enabled REDCap upload/workbook writeback. The script default enables pacing; the historical evaluation used the equivalent of `--pacing false` (not the default). The historical ACCS retrieval window extended through postoperative day 120 or the current date, whichever came first. STEP uses 10 most recent preoperative dates with any wearable measurement and actual postoperative days 1–90. Missing measurements remain blank and returned numeric zeros are retained.

The elapsed-time interval starts after input selection, preflight, local staging, and RUN confirmation. It includes stored-token restoration, retrieval, transformation, database import, readback, project-specific output generation, and enabled workbook status updates. Final combined reporting and optional post-run file synchronization are outside the interval. Initial token establishment and routine weekly timing were not formally evaluated.

Dependencies named in the historical source: Python 3, pandas, requests, openpyxl, garminconnect (historical run version 0.3.10), and optionally xlwings with Excel for workbook writeback. Exact historical versions of Python and the other packages were not established here. This archive does not supply tokens, research workbooks, live endpoints, or participant-level data.

## Important limitations

This historical version predates the October 7 assignment-window safeguards. It must not be used to infer correct participant attribution or to overwrite live study records. The source supports historical reproducibility and inspection; it is not a deployment recommendation. Use only an authorized, isolated test environment if further testing is needed. No live execution or independent security audit was performed during preparation. The supplied pasted source was not independently authenticated against the exact file executed in September.

The code can generate outputs with study identifiers, dates, device details and local paths. Do not include those outputs, workbooks, authentication token files, or raw manifests in a public deposit. Review this source and its sharing permissions before public release. No new license is assigned by this archive; the investigator should select an appropriate license consistent with institutional and third-party obligations.

## Suggested archive description

Sanitized historical implementation for the September 28, 2026 operational evaluation of the combined Garmin-to-REDCap pipeline. Later device-assignment and monitoring-window safeguards are intentionally absent. The archived derivative omits institution-specific medical-record-number handling and uses a configurable REDCap endpoint. Static and isolated synthetic checks were performed; no live execution was undertaken.
