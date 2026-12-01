# Spain–Portugal Cobb–Douglas data fetcher

## Run

Requires Python 3.10 or later. No packages, API keys, or accounts required.

```bash
cd cobb_douglas
python3 fetch_pwt.py
```

Default sample: 1950–2000. This covers late authoritarian rule and subsequent years, not the full Franco or Salazar periods. Extend through 2023 if desired:

```bash
python3 fetch_pwt.py --start 1950 --end 2023 --out data_full
python3 fetch_pwt.py --labor hours --out data_hours
python3 fetch_pwt.py --labor effective-hours --out data_effective
python3 fetch_pwt.py --alpha 0.40 --out data_alpha40
```

Hours options fail with an informative error if any required observation is missing; no implicit filling or switching measures. Choose a complete sample if needed. Existing downloads are reused. Pass `--refresh` to download again. For a manual download:

```bash
python3 fetch_pwt.py --input /absolute/path/pwt110.xlsx
```

Download Excel from https://www.rug.nl/ggdc/productivity/pwt/?lang=en . Keep the workbook unchanged.

## Specific source and endpoints

The main fetcher uses **Penn World Table 11.0**, hosted by DataverseNL. The official PWT page links to this exact Excel file API endpoint:

https://dataverse.nl/api/access/datafile/554105

This is a binary XLSX response, not JSON observations. It contains both countries and all required variables. The endpoint is pinned to the release, avoiding accidental changes to newer editions. The dataset DOI is `10.34894/FABVLR`. Metadata can also be requested from:

https://dataverse.nl/api/datasets/:persistentId/?persistentId=doi:10.34894/FABVLR

The fetcher uses the verified download endpoint directly; it does not depend on the metadata endpoint. Source documentation: https://www.rug.nl/ggdc/productivity/pwt/?lang=en .

### Other sources, not connected to the main fetcher

**Banco de Portugal BPstat** has an official JSON API, documented at https://bpstat.bportugal.pt/data/docs/ . For a verified series ID, first request:

`https://bpstat.bportugal.pt/data/v1/series/?lang=EN&series_ids=SERIES_ID`

Read `domain_ids[0]` and `dataset_id` from that response, then request:

`https://bpstat.bportugal.pt/data/v1/domains/DOMAIN_ID/datasets/DATASET_ID/?lang=EN&series_ids=SERIES_ID`

The second response uses JSON-stat. Series IDs are shown in BPstat series-page URLs. Find historical national accounts at https://bpstat.bportugal.pt/conteudos/sabia-que/1778 . Specific GDP/capital/labor IDs have not been verified for this deliverable, so none are guessed. This source is useful for Portuguese robustness checks; it does not supply Spain.

**Spain's historical accounts** are available as downloadable files at https://frdelpino.es/investigacion/en_gb/economia-espanola/spanish-economy-in-historical-perspective/ . No documented public observations API was verified for this source. Use it for pre-1950 extension or national-source robustness; do not silently splice its levels into PWT.

## Variables and outputs

`rgdpna` = real GDP at constant national prices; `rnna` = real capital stock at constant national prices. Read the workbook's Legend for the release's exact monetary base-year units. Do not substitute nominal GDP, current-PPP capital, or annual investment. `emp` = persons engaged in millions; `avh` = annual hours per engaged person; `hc` = human-capital index; `labsh` = labor income share. The script exports labsh but does not estimate alpha from it.

- `data/pwt110.xlsx`: cached source workbook.
- `data/spain_portugal.csv`: inputs, annual growth contributions, and country-normalized TFP index.
- `data/coverage.csv`: each variable's availability across the source's country sample, plus missing counts within the requested years.
- `data/period_summary.csv`: arithmetic averages of annual log growth contributions by country/period, where at least one annual change exists.
- `data/manifest.json`: source URL, checksum, processing timestamp, parameters, and units.

Model: Y = A K^alpha L^(1-alpha). Alpha defaults to an **assumed**, constant 1/3. Labor defaults to employment, converted to persons. Hours uses persons × annual hours; effective-hours additionally multiplies by hc.

TFP growth = 100 × [Δln(Y) − alpha Δln(K) − (1−alpha) Δln(L)]. Contributions sum exactly to 100 × Δln(Y). These are annual log percentage changes, not exact ordinary percent changes. The first year has blank growth entries because its prior observation lies outside the selected sample. Growth is only computed between consecutive years; incomplete samples fail.

TFP index = 100 in each country's first sample year. It compares subsequent productivity growth, **not absolute productivity levels between countries**. TFP is a residual that also captures utilization, measurement error, and omitted inputs; it is not a direct measure of technology or regime quality. This is an employment/stock-based decomposition, not a replication of PWT's own capital-services-based TFP calculations.

Period labels: Spain before 1975, transition year 1975, post-regime from 1976; Portugal before 1974, transition year 1974, post-regime from 1975. Portugal's pre-1974 observations include Caetano after Salazar's departure in 1968. Post-regime does not imply instant completion of democratization. A growth observation is assigned by its ending year, so the first post-regime growth rate starts in the transition year. Alter the labels if the paper needs a different transition window. These comparisons do not identify a causal effect of democratization.

## Validation

```bash
python3 -m unittest -v test_fetch_pwt.py
```

Offline tests check a synthetic production function with known TFP growth, the accounting identity, transition labeling, missing-data failures, and XLSX reading with blank cells and worksheet relationships. The implementation session could not resolve external hostnames, so the full live download and real ESP/PRT country-year coverage remain unverified. Synthetic fixtures are not economic results.

## Citation

Feenstra, Robert C., Robert Inklaar, and Marcel P. Timmer. 2015. “The Next Generation of the Penn World Table.” American Economic Review 105 (10): 3150–3182. Cite the PWT 11.0 dataset and DOI alongside the paper, and retain the generated checksum for reproducibility.
