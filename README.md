# Rating Matrix Generator

A Streamlit app that builds an Excel sheet of **subjects × rows** filled with
Low / Average / High ratings (e.g. `2: Moderate (Medium)`) that look like real,
human responses.

## Features

- **Table size** — set the number of rows and the number of columns.
- **Column names** — columns are named prefix + number (`C1`, `C2`, …) by default.
  Optionally enter custom names (e.g. subject names), one per line.
- **Counts per level** — set the **max** rows that give **Low** and the **max** that
  give **Average**; **High is the remaining rows**, counted automatically. Example:
  out of 100 rows, max Low 7 and max Average 38 gives High 55 or more. Each column
  takes a random count up to the max; *Spread below max* (sidebar, default 20%)
  sets how far below (0% = exactly the max). Defaults can be overridden per column.
- **Human-like randomness**
  - Each column gets its own random counts inside its min–max ranges.
  - Each row behaves like one person who tends to rate generously or strictly
    (adjustable *Person consistency*).
  - Fake-looking rows are reshuffled: all-same answers, long runs of one answer,
    repeating cycles (`2,3,1,2,3,1…`) and duplicate rows. Swaps stay inside a
    column, so each subject's mix never changes.
  - Seed `0` gives new data every run; any other seed repeats the same data.
- **Excel export**
  - `Data` sheet: cells coloured by level, styled header, frozen header row and first column.
  - `Summary` sheet: counts, %, allowed range and mean per column, plus an `ALL` row.
- Editable level labels and colours.

## Run locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Deploy

Push this repo to GitHub and deploy it free on
[Streamlit Community Cloud](https://streamlit.io/cloud) with `app.py` as the main file.
