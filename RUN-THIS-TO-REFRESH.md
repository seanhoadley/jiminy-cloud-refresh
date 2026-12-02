# Jiminy dev refresh — runbook for any teammate

Anyone with (a) Claude Code desktop, (b) **edit** access to the dev Artifact, and
(c) their own Google Drive connector can run this. Paste everything below the
line into a Claude Code chat and send it.

---

Refresh the DEV build of the "Jiminy" Disney+ EMEA dashboard (Social/YouTube/PMax/Display/Native/CTV/topline) from three live Google Sheets, and publish it to the dev Claude Artifact - but ONLY if the refresh is clean. Caution beats freshness: when in doubt, do nothing and report why.

Step 0: Download the three refresh scripts (public repo, no auth needed):
`curl -sL -o refresh_from_smartly_sheet.py https://raw.githubusercontent.com/seanhoadley/jiminy-cloud-refresh/main/refresh_from_smartly_sheet.py`
`curl -sL -o refresh_looker_topline.py https://raw.githubusercontent.com/seanhoadley/jiminy-cloud-refresh/main/refresh_looker_topline.py`
`curl -sL -o refresh_ctv_sheet.py https://raw.githubusercontent.com/seanhoadley/jiminy-cloud-refresh/main/refresh_ctv_sheet.py`
These are proven, already-tested scripts - do not modify them. All three need only openpyxl (pip install openpyxl if missing - on Windows that's usually `python -m pip install openpyxl`, on Mac/Linux `pip3 install openpyxl`). Each script's own module docstring explains its merge/truncation-guard logic in full.

Note on the `python3` commands below: use whichever of `python3` / `python` / `py` actually works on this machine (Windows typically only has `python`, not `python3` - if a command fails with "not recognized" or "not found", just retry it with `python` instead).

IDs/URLs (use these literally):
- Google Drive file 1 ("Smartly Reports"): fileId `1E4ffXxnLHMnp6186X2xXfNR2WgNXySnd0K1fdCITq5o`
- Google Drive file 2 ("Looker Report Jiminy.csv"): fileId `1E-IhrpyjESis7P6VVFSYdc4oXlqhcoIl3tivzXYciUc`
- Google Drive file 3 ("CTV Jiminy.csv"): fileId `1kM6D2hLUocjZ2M4C7R3HAuTpOH9izwXHG0bGzwnHphY`
- Dev Artifact URL (read AND publish target, must stay the same link): `https://claude.ai/artifact/2QmqFXciYnBQg3LKiLXhhD`

Steps:

1. Download all three Sheets via the Google Drive connector's `download_file_content` tool (load it via ToolSearch if needed), once per fileId above, with `exportMimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"` (NOT `read_file_content` - that only returns a truncated preview). Save each to a local .xlsx file.

2. Read the current live dashboard: call the Artifact tool with `action: "read"` and `url: "https://claude.ai/artifact/2QmqFXciYnBQg3LKiLXhhD"`. Use the local saved-file path it names as the `--dashboard` argument below.

3. Run refresh_from_smartly_sheet.py as a dry run first, read its output carefully:
   `python3 refresh_from_smartly_sheet.py "<smartly-xlsx-path>" --dashboard "<dashboard-path>" --dry-run`
   Treat it as an ANOMALY - stop, don't run for real - if output has a line starting `ERROR:`, `SHRANK - investigate`, or `WARNING: gap(s) in the week sequence`. `TRUNCATION GUARD FIRED` is normal, not an anomaly.
   If clean, run it for real (drop `--dry-run`) and confirm it ends "Verification passed. Dashboard updated."

4. Run refresh_looker_topline.py the same way (dry run first, same rules, then for real if clean) against the same dashboard path - independent of step 3's outcome:
   `python3 refresh_looker_topline.py "<looker-xlsx-path>" --dashboard "<dashboard-path>" --dry-run`

5. Run refresh_ctv_sheet.py the same way (dry run first, same rules, then for real if clean) against the same dashboard path - independent of steps 3/4's outcome:
   `python3 refresh_ctv_sheet.py "<ctv-xlsx-path>" --dashboard "<dashboard-path>" --dry-run`

6. If at least one of steps 3/4/5 succeeded, publish: call the Artifact tool with `file_path` = the dashboard path (now modified), `url: "https://claude.ai/artifact/2QmqFXciYnBQg3LKiLXhhD"`, `label`: "Weekly refresh YYYY-MM-DD". Don't pass `favicon` or `capabilities`.

7. Report back in 2-4 sentences: what refreshed (latest week + spend), and what was held if anything, quoting the key anomaly line.
