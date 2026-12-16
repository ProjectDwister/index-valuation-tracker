# Index Composition & Weightage

The tracker has a **Stocks & Sectors** tab for every eligible index.

## Official source

Constituent weights are refreshed from the NSE Indices monthly report:

https://www.niftyindices.com/reports/monthly-reports

Report: **Indices Market Capitalisation & Weightage**

The updater searches the latest available monthly ZIP (`indices_data{Mon}{YYYY}.zip`) and parses official constituent weights. For tracked indices not covered by that ZIP, it uses the **dated constituent and sector weights behind the sector drill-down chart on the index's official NSE Indices page**. This is another NSE Indices source, with individual stock weights published on `liveindexsa.niftyindices.com`; no fund holdings or inferred weights are substituted.

The chart URL is derived from the index name on the verified official page. Its metadata must identify that same index. The updater checks unique stock symbols, one consistent effective date, freshness (no future date or snapshot older than 75 days), individual weights, sector reconciliation and totals near 100% within rounding tolerance. It parses the data without executing downloaded JavaScript. Rounded published weights are preserved without rescaling.

The **Index Constituent** CSV supplies company names on exact NSE symbol matches. CSV membership can be newer than the dated month-end weight snapshot after index changes. The weighted snapshot keeps its own dated membership; differences are recorded and shown in its notice. Large membership differences cause the new source to be rejected.

It writes one JSON file per tracked index under:

`docs/data/composition/`

Each weighted snapshot includes a readable official `source_url`, the underlying chart `data_url` where applicable, and the actual `as_of` date. The download/retrieval date is recorded separately.

If the weighted source fails validation or cannot be reached, the CSV remains a membership-only fallback. No synthetic weights are created. CSVs can list constituent names, symbols and industries without weights. In that fallback, stocks are shown without weights and the industry view uses stock counts. A CSV without an embedded effective date shows its retrieval date as such.

For indices whose official page has no downloadable constituent CSV, the official factsheet supplies a **partial** view: its top weighted companies and the published sector weights. The page explicitly labels this as partial and reports the number of stocks shown against the index's total.

Official example: [NIFTY 100 constituents](https://www.niftyindices.com/indices/equity/broad-based-indices/nifty-100).

## Dashboard

The **Stocks & Sectors** tab provides:

- constituent names and any officially published weights
- symbols where provided by NSE
- sector / industry where provided by NSE
- top-10 concentration and weight coverage where available
- Stocks / Sectors views; the latter uses stock counts when weights are absent
- constituent search

**Compare Indices** also shows **Top 10** concentration when weighted composition data is available.

## Excel

After the multi-index workbooks are generated, `composition_tracker.py` adds/replaces a **Composition** worksheet in every per-index workbook.

## Refresh order

The GitHub Action runs:

1. NIFTY 50 canonical updater
2. multi-index valuation/backtest updater
3. official composition/weightage updater
4. repository housekeeping / commit / Pages deployment

If an official download is temporarily unavailable, the composition updater keeps the most recent previously stored **official** file. Validated complete weights are not replaced by membership-only data, partial data, or an older full snapshot. A retained snapshot is labelled on the dashboard and in the workbook. The `status.json` file records source errors and the number of indices with complete weights.

