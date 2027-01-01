# pbs-pricing

PBS ex-manufacturer prices by month since April 2007, the printed schedules of 1960 to March 2007, and the Streamlit dashboard that shows them.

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

**Historical schedules (1960–March 2007).** Rows with `source = historical_schedule` come from the digitised printed
schedules: one snapshot a year to 2002, then each edition from August 2003 to March 2007 (58 dates from November 1960 to March 2007, leading straight into the monthly data from April 2007),
PBS and, from 1995, the Repatriation schedule (`scheme` = PBS or RPBS; the column is blank for the monthly data).
`dpmq_dpma` is the printed dispensed price (pre-1966 £sd converted at $2 = £1, no inflation adjustment).
AEMP was not printed: from 1972 it is back-calculated from the DPMQ with the pharmacy mark-up and dispensing fee
of the day and a 10% wholesale margin (from July 2006, the 7.52% wholesale mark-up and the $40 cap on the pharmacy mark-up above $1,000) (`aemp_source = backcalculated_dpmq`); before 1972 it is left blank
(`not_printed`). Before 1970 the price lines are per manufacturer, so `brand_name` holds the manufacturers.
PBS reused some item codes, so history joins a current item only where code and drug match; old drug names
follow the current name (Frusemide → Furosemide). Rebuild with
`python historical/add_historical_schedules.py "<combined long format .xlsx>"`; it replaces the earlier
historical rows. The daily update never touches these months.
