# Jiminy cloud refresh scripts

Two standalone Python scripts (require only `openpyxl`) that refresh the Jiminy
(Disney+ EMEA) dashboard's embedded dataset from two live Google Sheets:

- `refresh_from_smartly_sheet.py` — Social (Meta/Snapchat/TikTok), YouTube, PMax
  from the "Smartly Reports" Sheet.
- `refresh_looker_topline.py` — Display, Native, and topline all-channel spend
  from the "Looker Report Jiminy" Sheet.

Both take an `.xlsx` export of the relevant Sheet and a `--dashboard PATH` to the
dashboard's HTML file, merge the new data in with a per-week truncation guard
(each Sheet is a rolling window, not full history), verify the result, and
restore from backup automatically if verification fails.

Used by a scheduled cloud routine, which each run:
1. Downloads both Sheets via the Google Drive connector
   (`download_file_content`, exportMimeType
   `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet` —
   not `read_file_content`, which truncates large sheets).
2. Reads the live dev Artifact (`https://claude.ai/artifact/2QmqFXciYnBQg3LKiLXhhD`)
   to a local file.
3. Runs both scripts against that file in sequence (dry-run first, then for real,
   holding and reporting rather than publishing on any anomaly).
4. Publishes the result back to the same Artifact URL if both succeeded.
