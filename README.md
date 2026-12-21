# pbs-pricing

PBS ex-manufacturer prices by month since April 2007, and the Streamlit dashboard that shows them.

- `combined_df_slim.csv.gz`: the data. `data_status.json`: the latest month and row counts.
- `cloud_update.py`: adds new months from pbs.gov.au. GitHub runs it every day
  (**Actions > Update PBS pricing**). It only commits when something changed, and opens an issue if a check fails.
- `pbs_dashboard.py`: the dashboard.

**Run it now:** Actions > Update PBS pricing > Run workflow. Enter a month such as `2026-07` to re-download from then on.

**Dispensing settings.** Since July 2026 PBS lists each product once per dispensing setting, each with its own DPMQ
(AEMP is the same in all). The data keeps every row, in the `dispensing_setting` column. The dashboard shows one per
product, chosen by `SETTING_ORDER` in `pbs_dashboard.py`.

**Older scripts.** `update_all_data.py`, `update_pbs_data.py` and `export_slim_parquet.py` build the same file from the
master CSV on Google Drive. Don't push their output: the master holds November and December 2026 twice.
`cloud_update.py` still uses the download functions in `update_pbs_data.py`, so keep that file.
