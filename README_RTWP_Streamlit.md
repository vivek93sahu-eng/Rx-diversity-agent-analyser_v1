# RTWP Antenna Data Processor

## Files

- `rtwp_antenna_processor.py` — processing logic and command-line interface.
- `main.py` — Streamlit user interface.
- `requirements.txt` — Python dependencies.

## Local setup

```bash
python -m venv .venv
```

Activate the environment, then run:

```bash
python -m pip install -r requirements.txt
```

## Run the processor from the command line

```bash
python rtwp_antenna_processor.py "sample input file.csv" "rtwp_output.xlsx"
```

## Launch the Streamlit UI

```bash
streamlit run main.py
```

Upload the network-element CSV report and click **Process RTWP data**. The app
will create an Excel workbook for download.

## Processing behaviour

1. Accepts sectioned CSV rows with different widths, padding shorter rows such
   as single-cell section titles to the widest row.
2. Finds the `RTWP (dBm)` section and reads only its rows.
3. Ignores the other report sections, including VSWR, RSSI and ETP.
4. Excludes carriers that have PHYANT rows but no ANT1..ANT4 rows.
5. Applies the supplied single-module, dual-module and partial-port mapping rules.
6. Leaves invalid or missing measurement values blank.
7. Calculates diversity as max(valid branches) - min(valid branches). If all
   branches are blank at a timestamp, diversity is written as `0` to match the
   reference workbook convention.

For deployment on Streamlit Community Cloud, place all three application files
in the same GitHub repository and select `main.py` as the app entry point.
