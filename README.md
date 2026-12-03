# Questionnaire Review App (Streamlit) - A Proto-type

A lightweight **Streamlit** web app for running a **A Project-process questionnaire review**. Participants log in with their email, review the questions assigned to their group, see how the whole group responded (as a bar chart), optionally revise their own answers, and submit. Completed responses are saved back to a single Excel workbook.

Built for a multi-round Delphi survey where items are retained or rephrased between rounds and participants are asked whether they want to keep or change their earlier response.

---

## Features

- 🔐 **Email-based login** — participants load their own row from the dataset by entering their email.
- 🧩 **Group-aware questions** — each participant sees only the questions mapped to their group (e.g. A / B / C), driven entirely by `config.yaml`.
- 🔢 **Compact question grid** — a numbered box for every question in the group; click any box to jump to that question.
- 📊 **Group response summary** — for each question, a bar chart shows the group's response distribution, binned (default `1–3`, `4–6`, `7–9`), so participants can see where the group stands before deciding.
- ✏️ **Previous vs. updated values** — the original (source) answer and the current working answer are shown side by side; a question marked as **Edited** when its value changes.
- 💾 **Two-stage save** — answers are first saved to the in-session state (source data is never modified), then written to disk only when the participant clicks **Complete the survey**.
- 🏷️ **`response_changed` flag** — each participant row is automatically flagged `yes`/`no` depending on whether any answer changed.
- 📥 **Excel upsert** — completed rows are upserted into a single `responses.xlsx` (matched by email), so re-submitting updates the existing row instead of duplicating it.

---

## How it works

1. The app reads a **read-only source dataset** (`data/analysis_data_synthatic.xlsx`) and a **config** (`config.yaml`).
2. `config.yaml` defines which columns identify the participant and group, how raw group values map to logical groups, and the exact ordered list of question columns per group.
3. A participant enters their email → the app finds their row and renders their group's questions.
4. For each question, the participant sees their previous value, their updated value, a 1–9 selector to change it, and the group's distribution chart.
5. Changes are kept in session until **Complete the survey** writes the participant's row (id, name, group, answers, and `response_changed`) into `data/responses/responses.xlsx`.

---

## Project structure

```
questionaire_app_steamlit/
├── app.py                      # Streamlit application
├── config.yaml                 # Participant/group columns, group mapping, question lists, bins
├── requirements.txt            # Python dependencies
├── data/
│   ├── analysis_data_synthatic.xlsx   # Source dataset (read-only, synthetic sample)
│   └── responses/                     # Output folder — responses.xlsx is written here
└── README.md
```

---

## Getting started

### 1. Prerequisites
- Python 3.10+

### 2. Install

```bash
# (optional) create and activate a virtual environment
python -m venv .venv
# Windows
.venv\Scripts\activate
# macOS/Linux
source .venv/bin/activate

pip install -r requirements.txt
```

### 3. Run

```bash
streamlit run app.py
```

Then open the URL Streamlit prints (usually `http://localhost:8501`).

### 4. Use
1. Enter a participant email in the sidebar and click **Load**.
2. Navigate questions using the numbered grid or **Prev / Next**.
3. Adjust a value with the 1–9 selector and click **Save (session only)**.
4. On the last question, click **Complete the survey** to write results to Excel.

---

## Configuration

All survey logic lives in [`config.yaml`](config.yaml) — no code changes needed to adapt it to a new dataset.

| Key | Purpose |
| --- | --- |
| `id_column` | Column that uniquely identifies a participant (e.g. `email`). |
| `group_column` | Column holding the participant's group. |
| `group_mapping` | Maps raw dataset group values to logical group keys. |
| `questions` | Ordered list of question columns to show for each logical group. |
| `bins` | Score ranges for the summary bar chart (default `[1,3]`, `[4,6]`, `[7,9]`). |

### Environment variable overrides (optional)

Paths can be overridden without editing `app.py`:

| Variable | Default |
| --- | --- |
| `QUESTIONAIRE_CONFIG` | `./config.yaml` |
| `QUESTIONAIRE_DATA` | `./data/analysis_data_synthatic.xlsx` |
| `QUESTIONAIRE_OUTPUT` | `./data/responses` |

---

## Data notes

- The source dataset is **wide format**: one row per participant, one column per question, with answers on a numeric scale.
- The bundled `analysis_data_synthatic.xlsx` is **synthetic sample data** — safe to commit and share.
- The output file `data/responses/responses.xlsx` stores only the submitted subset of columns (id, name, group, question answers, and `response_changed`).

---

## Tech stack

- [Streamlit](https://streamlit.io/) — UI
- [pandas](https://pandas.pydata.org/) — data handling
- [Altair](https://altair-viz.github.io/) — bar charts
- [openpyxl](https://openpyxl.readthedocs.io/) / [XlsxWriter](https://xlsxwriter.readthedocs.io/) — Excel read/write
- [PyYAML](https://pyyaml.org/) — config parsing

---

## Notes & recommendations

- Add `data/responses/` output files and temporary Excel lock files (`~$*.xlsx`) to `.gitignore` so submissions and lock files aren't committed. A suggested `.gitignore`:

  ```gitignore
  # Python
  __pycache__/
  .venv/
  *.pyc

  # Excel lock files
  ~$*.xlsx

  # Collected responses
  data/responses/
  ```

- Do **not** commit real participant data — keep only synthetic/sample data in the repo.
