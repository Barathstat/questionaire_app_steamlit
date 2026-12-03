import io
import os
import time
import yaml
import pandas as pd
import numpy as np
import streamlit as st
import altair as alt  # compact chart

from pathlib import Path
# =========================
# ABSOLUTE PATHS – EDIT THESE
# =========================

# Base folder of your app
BASE_DIR = Path(__file__).resolve().parent

# 1️⃣ Config file
CONFIG_PATH = Path(
    os.getenv("QUESTIONAIRE_CONFIG", BASE_DIR / "config.yaml")
).resolve()

# 2️⃣ Data file
DATA_PATH = Path(
    os.getenv("QUESTIONAIRE_DATA", BASE_DIR / "data" / "analysis_data_synthatic.xlsx")
).resolve()

# Where to save the COMPLETED session data as Excel
OUTPUT_DIR  = Path(os.getenv("QUESTIONAIRE_OUTPUT", BASE_DIR / "data" / "responses")).resolve()
OUTPUT_STEM = "responses"   # filename stem
OUTPUT_FILE = OUTPUT_DIR / f"{OUTPUT_STEM}.xlsx"  # single file, no timestamp

# =========================
# PAGE & COMPACT STYLES
# =========================
st.set_page_config(page_title="Questionnaire Review", page_icon="🧭", layout="wide")
# st.markdown("""
# <style>
#   .block-container {padding-top: 0.6rem; padding-bottom: 0.6rem;}
#   h1, h2, h3, h4 {margin-top: 0.2rem; margin-bottom: 0.2rem;}
#   .stMarkdown, .stText {font-size: 0.95rem;}

#   /* Sidebar question grid: compact spacing + prevent wrapping inside buttons */
#   .qbtn .stButton>button {
#     padding: 0.18rem 0.45rem;
#     font-size: 0.85rem;
#     border-radius: 8px;
#     margin: 2px 0;
#     white-space: nowrap !important;
#     word-break: keep-all !important;
#     line-height: 1.1rem;
#     min-width: 44px;
#     display: inline-flex;
#     align-items: center;
#     justify-content: center;
#   }
#   .qbtn .stButton>button[disabled] {
#     opacity: 1.0 !important;
#     border: 1px solid #888 !important;
#     background: #f0f0f0 !important;
#     color: #333 !important;
#   }

#   /* Header action buttons (Next / Complete): prevent wrapping */
#   .headerbtn .stButton>button {
#     white-space: nowrap !important;
#     word-break: keep-all !important;
#     display: inline-flex;
#     align-items: center;
#     justify-content: center;
#     padding: 0.35rem 0.6rem;
#     font-size: 0.9rem;
#   }
# </style>
# """, unsafe_allow_html=True)

st.markdown("""
<style>
  .block-container {padding-top: 0.6rem; padding-bottom: 0.6rem;}
  h1, h2, h3, h4 {margin-top: 0.2rem; margin-bottom: 0.2rem;}
  .stMarkdown, .stText {font-size: 0.95rem;}

  /* 🔻 Hide Streamlit chrome (menu/header/footer) */
  #MainMenu {visibility: hidden;}
  header {visibility: hidden;}
  footer {visibility: hidden;}

  /* Sidebar question grid: compact spacing + prevent wrapping inside buttons */
  .qbtn .stButton>button {
    padding: 0.18rem 0.45rem;
    font-size: 0.85rem;
    border-radius: 8px;
    margin: 2px 0;
    white-space: nowrap !important;
    word-break: keep-all !important;
    line-height: 1.1rem;
    min-width: 44px;
    display: inline-flex;
    align-items: center;
    justify-content: center;
  }
  .qbtn .stButton>button[disabled] {
    opacity: 1.0 !important;
    border: 1px solid #888 !important;
    background: #f0f0f0 !important;
    color: #333 !important;
  }

  /* Header action buttons (Next / Complete): prevent wrapping */
  .headerbtn .stButton>button {
    white-space: nowrap !important;
    word-break: keep-all !important;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    padding: 0.35rem 0.6rem;
    font-size: 0.9rem;
  }

  /* 🔻 Hide Altair/Vega-Lite actions toolbar */
  .vega-actions {display: none !important;}
</style>
""", unsafe_allow_html=True)


# =========================
# OPTIONAL WELCOME POPUP
# =========================
_dialog = getattr(st, "dialog", None) or getattr(st, "experimental_dialog", None)
WELCOME_MD = """
**Dear Sir/Madam**

As part of the second round of the Delphi process, we are seeking your further input to help reach a consensus on the revised questionnaire. Based on the feedback received in the first round, 41 questions have been rephrased.

In this round, you will be asked to review the items that were either retained or modified, and indicate whether you would like to change your earlier response or keep it the same. To support your decision, a graphical summary of the responses from other participants is also provided alongside your own.

Thank you.
"""
if "show_welcome_popup" not in st.session_state:
    st.session_state["show_welcome_popup"] = True
def _dismiss():
    st.session_state["show_welcome_popup"] = False
    st.rerun()
if st.session_state["show_welcome_popup"]:
    if _dialog:
        @_dialog("Welcome")
        def _welcome_dialog():
            st.markdown(WELCOME_MD)
            if st.button("Continue"):
                _dismiss()
        _welcome_dialog()
    else:
        st.markdown(WELCOME_MD)
        if st.button("Continue"):
            _dismiss()

# =========================
# CONSTANTS
# =========================
RESPONSE_CHANGED_COL = "response_changed"   # yes/no only
SCALE_MIN, SCALE_MAX = 1, 9                 # 1–9 circle scale
SCALE_OPTIONS = list(range(SCALE_MIN, SCALE_MAX + 1))

# =========================
# Helpers
# =========================
def upsert_completed_row_to_excel(
    row: pd.Series,
    id_col: str,
    subset_cols: list[str],
    out_path: str | Path,
    sheet_name: str = "data"
) -> str:
    """
    Upsert a single participant's row into a single Excel (no timestamps).
    If file exists: replace row where id_col matches; else append.
    Only writes the subset of columns you pass (e.g., id/name/group/questions/flag).
    """
    os.makedirs(Path(out_path).parent, exist_ok=True)

    # Build the new row frame with just the desired columns (missing cols -> NaN)
    # Coerce to DataFrame to align with existing file columns
    new_row = pd.DataFrame([{c: row.get(c, np.nan) for c in subset_cols}])

    if os.path.exists(out_path):
        try:
            existing = pd.read_excel(out_path, sheet_name=sheet_name)
        except Exception:
            # If file is unreadable, fall back to writing a fresh file
            existing = pd.DataFrame(columns=subset_cols)
    else:
        existing = pd.DataFrame(columns=subset_cols)

    # Ensure all needed columns are present in existing (in case of schema drift)
    for c in subset_cols:
        if c not in existing.columns:
            existing[c] = np.nan
    # Reorder columns consistently
    existing = existing[subset_cols]

    # Normalize keys to compare (string lowercase compare is common for emails)
    def _norm(x):
        return str(x).strip().lower()

    if id_col in existing.columns:
        mask = existing[id_col].astype(str).map(_norm) == _norm(row.get(id_col, ""))
        if mask.any():
            # Replace row
            existing.loc[mask, :] = new_row.values
        else:
            # Append new
            existing = pd.concat([existing, new_row], ignore_index=True)
    else:
        # If somehow id_col missing, just append
        existing = pd.concat([existing, new_row], ignore_index=True)

    # Write back the single master file
    with pd.ExcelWriter(out_path, engine="xlsxwriter") as writer:
        existing.to_excel(writer, index=False, sheet_name=sheet_name)

    return str(out_path)


def load_config_from_disk(path: str) -> dict:
    if not os.path.exists(path):
        st.error(f"`config.yaml` not found at:\n{path}")
        st.stop()
    try:
        with open(path, "r", encoding="utf-8") as f:
            cfg = yaml.safe_load(f)
        if not isinstance(cfg, dict):
            st.error("`config.yaml` parsed but is not a dictionary. Check indentation/colons.")
            st.stop()
        required = ["id_column", "group_column", "group_mapping", "questions"]
        missing = [k for k in required if k not in cfg]
        if missing:
            st.error(f"Missing keys in config.yaml: {missing}")
            st.stop()
        return cfg
    except Exception as e:
        st.error(f"Failed to read config.yaml: {e}")
        st.stop()

def load_data_from_disk(path: str) -> pd.DataFrame:
    if not os.path.exists(path):
        st.error(f"Data file not found at:\n{path}")
        st.stop()
    try:
        df = pd.read_excel(path)  # openpyxl backend
    except Exception as e:
        st.error(f"Could not read Excel: {e}")
        st.stop()
    return df

def ensure_columns(df: pd.DataFrame, id_col: str, group_col: str) -> pd.DataFrame:
    for col in (id_col, group_col):
        if col not in df.columns:
            st.error(f"Missing required column in data: '{col}'. Check config.yaml or data file.")
            st.stop()
    if RESPONSE_CHANGED_COL not in df.columns:
        df[RESPONSE_CHANGED_COL] = "no"
    return df

def get_group_key(raw_group_value: str, group_mapping: dict, questions_cfg: dict) -> str | None:
    val = str(raw_group_value).strip()
    for key, values in (group_mapping or {}).items():
        if any(val == str(v).strip() for v in values):
            return key
    if val in (questions_cfg or {}):
        return val
    return None

def compute_bins(series: pd.Series, bins_cfg):
    s = pd.to_numeric(series, errors="coerce")
    if not bins_cfg:
        bins_cfg = [[1,3],[4,6],[7,9]]
    labels = [f"{low}–{high}" for (low, high) in bins_cfg]
    left_edge = float(min(low for (low, _) in bins_cfg)) - 0.0001
    boundaries = [left_edge]
    for (_, high) in bins_cfg:
        boundaries.append(float(high) + 0.0001)
    cat = pd.cut(s, bins=boundaries, labels=labels, include_lowest=False, right=True)
    counts = cat.value_counts().reindex(labels).fillna(0).astype(int)
    return counts, labels

def changed_questions_for_participant(original_row: pd.Series, current_row: pd.Series, question_cols: list) -> set:
    changed = set()
    for q in question_cols:
        ov = pd.to_numeric(original_row.get(q), errors="coerce")
        cv = pd.to_numeric(current_row.get(q), errors="coerce")
        if pd.isna(ov) and pd.isna(cv):
            continue
        if ov != cv:
            changed.add(q)
    return changed

# def save_session_df_to_excel(df: pd.DataFrame, out_dir: str, stem: str = "responses") -> str:
#     """Write the in-session edited DataFrame to a timestamped Excel file."""
#     os.makedirs(out_dir, exist_ok=True)
#     ts = time.strftime("%Y-%m-%d_%H-%M-%S")
#     out_path = os.path.join(out_dir, f"{stem}_{ts}.xlsx")
#     with pd.ExcelWriter(out_path, engine="xlsxwriter") as writer:
#         df.to_excel(writer, index=False, sheet_name="data")
#     return out_path

# =========================
# Load config & data (source is read-only)
# =========================
cfg = load_config_from_disk(CONFIG_PATH)
id_col = cfg["id_column"]                # set this to "gmail" in config.yaml
group_col = cfg["group_column"]
group_mapping = cfg.get("group_mapping", {})
questions_cfg = cfg.get("questions", {})
bins_cfg = cfg.get("bins", [[1,3],[4,6],[7,9]])

df_source = load_data_from_disk(DATA_PATH)
df_source = ensure_columns(df_source, id_col, group_col)

if "df_original" not in st.session_state:
    st.session_state["df_original"] = df_source.copy(deep=True)
if "df" not in st.session_state:
    st.session_state["df"] = df_source.copy(deep=True)

# =========================
# Sidebar – Participant login by email (gmail) + Question selector
# =========================
st.sidebar.header("🔐 Participant Login")
email_input = st.sidebar.text_input("Email (gmail)", placeholder="e.g., barathstat@gmail.com")
if st.sidebar.button("Load"):
    if not email_input:
        st.sidebar.error("Please enter your email.")
    else:
        dfx = st.session_state["df"]
        series = dfx[id_col].astype(str).str.strip().str.lower()
        entered = str(email_input).strip().lower()
        idx = dfx.index[series == entered]
        if len(idx) == 0:
            st.sidebar.error("Email not found.")
        else:
            st.session_state["active_id"] = dfx.loc[idx[0], id_col]  # keep original casing
            st.session_state["active_index"] = idx[0]
            st.session_state["q_index"] = 0
            st.session_state["survey_complete"] = False
            st.sidebar.success("Loaded!")

st.sidebar.markdown("---")

# If loaded, show compact question grid
if "active_index" in st.session_state:
    dfx = st.session_state["df"]
    row_idx = st.session_state["active_index"]
    raw_group_val = str(dfx.loc[row_idx, group_col])
    group_key = get_group_key(raw_group_val, group_mapping, questions_cfg)
    qcols = questions_cfg.get(group_key, [])
    total_q = len(qcols)
    curr_idx = st.session_state.get("q_index", 0)
    # Progress
    st.sidebar.caption(f"Question **{curr_idx+1}** of **{total_q}**")

    # Small selectable boxes for each question index
    grid_cols = 5
    rows = (total_q + grid_cols - 1) // grid_cols
    for r in range(rows):
        cns = st.sidebar.columns(grid_cols, gap="small")
        for c in range(grid_cols):
            i = r * grid_cols + c
            if i >= total_q:
                break
            label_num = f"{i+1}"
            with cns[c]:
                with st.container():
                    st.markdown('<div class="qbtn">', unsafe_allow_html=True)
                    if st.button(label_num, key=f"qpick_{i}", use_container_width=True, disabled=(i==curr_idx)):
                        st.session_state["q_index"] = i
                        st.rerun()
                    st.markdown('</div>', unsafe_allow_html=True)

# =========================
# Main
# =========================
st.title("Questionnaire")

if "active_index" not in st.session_state:
    st.info("Enter your email in the left sidebar and click **Load** to begin.")
    st.stop()

dfx = st.session_state["df"]            # working copy (edits live here)
ofx = st.session_state["df_original"]   # immutable source (for 'Previous' + chart)

row_idx = st.session_state["active_index"]
row = dfx.loc[row_idx]
uname = str(row.get('Name of the respondent', '') or '')
raw_group_val = str(row[group_col])
group_key = get_group_key(raw_group_val, group_mapping, questions_cfg)
if group_key is None:
    st.error(f"Group value '{raw_group_val}' is not mapped in config.yaml.")
    st.stop()

question_cols = questions_cfg.get(group_key, [])
if not question_cols:
    st.warning(f"No question columns listed for group '{group_key}' in config.yaml.")
    st.stop()

missing_q = [q for q in question_cols if q not in dfx.columns]
if missing_q:
    st.error(f"These question columns from config are missing in your data: {missing_q}")
    st.stop()

q_index = max(0, min(st.session_state.get("q_index", 0), len(question_cols)-1))
selected_q = question_cols[q_index]
st.session_state["selected_q"] = selected_q

st.caption(f"**Email:** `{st.session_state['active_id']}`  •  **Name:** `{uname}`")

# Header with Prev / Next + Edited badge + Complete (on last)
header_cols = st.columns([1, 2, 1.4], gap="small")
with header_cols[0]:
    if st.button("◀ Prev", use_container_width=True, disabled=(q_index == 0), key="btn_prev"):
        st.session_state["q_index"] = q_index - 1
        st.rerun()
with header_cols[1]:
    ov = pd.to_numeric(ofx.loc[row_idx].get(selected_q), errors="coerce")  # PREVIOUS from SOURCE
    cv = pd.to_numeric(dfx.loc[row_idx].get(selected_q), errors="coerce")  # UPDATED (working)
    edited = not ((pd.isna(ov) and pd.isna(cv)) or (ov == cv))
    badge = " <span style='background:#F59E0B;color:white;padding:2px 4px;border-radius:99px;font-size:12px;'>Edited</span>" if edited else ""
    st.markdown(
        f"<div style='text-align:center;font-weight:600;font-size:18px'>{selected_q}{badge}</div>",
        unsafe_allow_html=True
    )
with header_cols[2]:
    is_last = (q_index == len(question_cols)-1)
    bcol1, bcol2 = st.columns([1, 1], gap="small")
    with bcol1:
        st.markdown('<div class="headerbtn">', unsafe_allow_html=True)
        if st.button("Next ▶", use_container_width=True, disabled=is_last, key="btn_next"):
            st.session_state["q_index"] = q_index + 1
            st.rerun()
        st.markdown('</div>', unsafe_allow_html=True)
    with bcol2:
        if is_last:
            st.markdown('<div class="headerbtn">', unsafe_allow_html=True)
            # When pressed, write the ENTIRE in-session data to Excel in OUTPUT_DIR
            if st.button("✅ Complete the survey", type="primary", use_container_width=True, key="btn_complete"):
                # Ensure the participant's response_changed flag is accurate before save
                changed_set_all = changed_questions_for_participant(
                    ofx.loc[row_idx], dfx.loc[row_idx], question_cols
                )
                dfx.loc[row_idx, RESPONSE_CHANGED_COL] = "yes" if len(changed_set_all) > 0 else "no"

                try:
                    # Build the exact set of columns you want to store in the master file
                    # (id, optional name, group, the question columns, and the change flag)
                    subset_cols = []
                    for c in [id_col, "Name of the respondent", group_col]:
                        if c in dfx.columns and c not in subset_cols:
                            subset_cols.append(c)
                    subset_cols.extend([c for c in question_cols if c in dfx.columns])
                    if RESPONSE_CHANGED_COL in dfx.columns and RESPONSE_CHANGED_COL not in subset_cols:
                        subset_cols.append(RESPONSE_CHANGED_COL)

                    # Upsert ONLY the active participant's row into the single Excel
                    out_path = upsert_completed_row_to_excel(
                        row=dfx.loc[row_idx],
                        id_col=id_col,
                        subset_cols=subset_cols,
                        out_path=OUTPUT_FILE
                    )

                    st.session_state["survey_complete"] = True
                    st.success(f"Responses saved/updated in: {out_path}")
                except Exception as e:
                    st.error(f"Failed to save responses: {e}")
                st.rerun()
            st.markdown('</div>', unsafe_allow_html=True)

st.divider()

# Two equal columns
left, right = st.columns([1, 1], gap="large")

with left:
    st.subheader("Your Response")

    # Previous (source-only, never changes)
    prev_val_raw = ofx.loc[row_idx].get(selected_q)
    try:
        prev_val = int(prev_val_raw) if pd.notna(prev_val_raw) else None
    except Exception:
        prev_val = None
    st.write(f"Previous value: **{prev_val if prev_val is not None else '—'}**")

    # Updated (last saved working value; only changes AFTER Save)
    curr_val_raw = dfx.loc[row_idx].get(selected_q)
    try:
        saved_updated_val = int(curr_val_raw) if pd.notna(curr_val_raw) else None
    except Exception:
        saved_updated_val = None
    st.write(f"Updated value: **{saved_updated_val if saved_updated_val is not None else '—'}**")

    # Circle scale 1–9 selector (does NOT save automatically)
    default_choice = saved_updated_val or prev_val or SCALE_MIN
    default_choice = default_choice if SCALE_MIN <= default_choice <= SCALE_MAX else SCALE_MIN
    selected_choice = st.radio(
        "To Change The Response (choose 1–9)",
        options=SCALE_OPTIONS,
        index=SCALE_OPTIONS.index(int(default_choice)),
        horizontal=True
    )
    st.caption("Your value is saved only when you click **Save (session only)** below.")

    # Save button (session only; does not write to disk)
    if st.button("💾 Save (session only)", type="primary", use_container_width=True):
        dfx.loc[row_idx, selected_q] = int(selected_choice)
        changed_set = changed_questions_for_participant(ofx.loc[row_idx], dfx.loc[row_idx], question_cols)
        dfx.loc[row_idx, RESPONSE_CHANGED_COL] = "yes" if len(changed_set) > 0 else "no"
        st.success("Saved in session. (Source data not modified.)")
        st.rerun()

with right:
    st.subheader("Summary of participant responses")
    def to_logical(v):
        return get_group_key(v, group_mapping, questions_cfg) or str(v)
    mask = ofx[group_col].apply(to_logical) == group_key
    group_df_source = ofx[mask]

    counts, labels = compute_bins(group_df_source[selected_q], bins_cfg)
    df_plot = pd.DataFrame({"range": labels, "count": counts.values})
    chart = (
        alt.Chart(df_plot, height=180)
        .mark_bar()
        .encode(
            x=alt.X("range:N", title=None, axis=alt.Axis(labelAngle=0)),
            y=alt.Y("count:Q", title=None),
            tooltip=["range", "count"]
        )
    )
    st.altair_chart(chart, use_container_width=True)

st.divider()

# Completion banner at bottom (after successful disk save)
if st.session_state.get("survey_complete"):
    st.success("✅ Survey marked complete and saved. Thank you!")
