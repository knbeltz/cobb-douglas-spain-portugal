# Project guide

This repository contains a Penn World Table (PWT) 11.0 growth-accounting analysis for Spain and Portugal. The main entry points are `fetch_pwt.py` and `Spain_Portugal_Growth_Accounting.ipynb`.

## Setup and validation

- Use Python 3.10 or later. Keep the CLI and its unit tests compatible with the standard library. Notebook dependencies live in `requirements.txt`.
- To set up a local notebook environment, run `python3 -m venv .venv` and `.venv/bin/python -m pip install -r requirements.txt`.
- Run `python3 -m unittest -v test_fetch_pwt.py` from the repository root. The unit tests use local fixtures and run offline.
- For a CLI smoke test, run `python3 fetch_pwt.py --input data/pwt110.xlsx --out <temporary-directory>` when the cached workbook is available. Use a fresh temporary output directory so validation leaves the tracked results intact.

## Data and methodology

- Keep the CLI pinned to PWT 11.0 (DataverseNL file `554105`, DOI `10.34894/FABVLR`). Preserve the original workbook and the source, checksum, and analysis parameters recorded in the manifest.
- Preserve the CLI defaults of 1950–2000, employment in persons, and an assumed capital elasticity of 1/3 unless the task changes them. Keep the selected labor measure explicit and fail on missing required observations or gaps in the sample.
- Check that capital, labor, and residual TFP contributions sum to output log growth. Assign growth observations to periods by their ending year. Describe period comparisons as descriptive.
- Check the CLI and notebook separately before changing shared methods. Document any changes to the sample, model assumptions, units, or output schema.
- Keep `.venv/` and the cached `data/pwt110.xlsx` local. Update tracked files in `data/` or `outputs/` when the task calls for revised results.
