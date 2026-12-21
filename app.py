"""
Rating Matrix Excel Generator  (human-like random data)
-------------------------------------------------------
Builds an Excel sheet like:

    Row | Mathematics          | Physics               | ...
    1   | 2: Moderate (Medium) | 3: Substantial (High) | ...

Inputs
  * Number of rows (students / respondents) and number of columns (subjects)
  * Optional custom column names; the rest are prefix + number (C1, C2, ...)
  * How many rows give Low and Average (min–max count); High = remaining rows

How the data is made to look human
  * Each column gets its own Low / Average / High counts, drawn at random
    inside its min–max ranges and always adding up to the number of rows.
  * Each row (person) has a personal tendency: some rate generously,
    some strictly. "Consistency" controls how strong that tendency is.
  * Rows that look fake are repaired: all-same answers, long runs of the
    same answer, repeating cycles (2-3-1-2-3-1...), and duplicate rows.
    Repairs swap cells inside a column, so subject counts never change.

Run:  streamlit run app.py
"""

import io
import re
import zlib
from collections import Counter

import numpy as np
import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="Rating Matrix Generator", layout="wide")

LEVELS = ["Low", "Average", "High"]
RANGE_COLS = [f"{lv} {b}" for lv in LEVELS for b in ("min", "max")]


# ================================================================ core logic
def sample_counts(rng, lo, hi, n):
    """Random (low, avg, high) whole counts with lo <= c <= hi and sum == n.

    Picks uniformly from every valid combination, so no level is favoured.
    Returns None when no combination exists.
    """
    a_vals = np.arange(lo[0], hi[0] + 1)
    b_lo = np.maximum(lo[1], n - a_vals - hi[2])  # avg range left for each low count
    b_hi = np.minimum(hi[1], n - a_vals - lo[2])
    ways = np.clip(b_hi - b_lo + 1, 0, None)
    if ways.sum() == 0:
        return None
    k = rng.choice(len(a_vals), p=ways / ways.sum())
    a = int(a_vals[k])
    b = int(rng.integers(b_lo[k], b_hi[k] + 1))
    return np.array([a, b, n - a - b])


def is_fake_row(row, max_run):
    m = len(row)
    if m < 3:
        return False
    if (row == row[0]).all():
        return True
    run = 1
    for i in range(1, m):
        run = run + 1 if row[i] == row[i - 1] else 1
        if run > max_run:
            return True
    for period in (2, 3):  # 1-2-1-2..., 2-3-1-2-3-1...
        if m >= 2 * period + 2 and (row[period:] == row[:-period]).all():
            return True
    return False


def repair(M, rng, max_run, no_dup, max_iter=200_000):
    """Swap cells within columns until no fake-looking / duplicate rows remain."""
    n, m = M.shape
    if m < 2 or n < 2:
        return M, 0, 0
    seen = Counter(map(bytes, M.astype(np.int8)))

    def bad(r):
        return is_fake_row(M[r], max_run) or (
            no_dup and m >= 4 and seen[bytes(M[r].astype(np.int8))] > 1
        )

    queue = [r for r in range(n) if bad(r)]
    inq = set(queue)
    start_bad = len(queue)
    it = 0
    while queue and it < max_iter:
        it += 1
        k = rng.integers(len(queue))
        r = queue[k]
        if not bad(r):  # lazy removal: row was fixed by an earlier swap
            queue[k] = queue[-1]
            queue.pop()
            inq.discard(r)
            continue
        j = rng.integers(m)
        cand = np.flatnonzero(M[:, j] != M[r, j])
        if cand.size == 0:
            continue
        r2 = rng.choice(cand)
        for x in (r, r2):
            seen[bytes(M[x].astype(np.int8))] -= 1
        M[r, j], M[r2, j] = M[r2, j], M[r, j]
        for x in (r, r2):
            seen[bytes(M[x].astype(np.int8))] += 1
        if r2 not in inq and bad(r2):
            queue.append(r2)
            inq.add(r2)
    left = sum(1 for r in range(n) if bad(r))
    return M, start_bad, left


def generate(n_rows, subj, consistency, max_run, no_dup, seed):
    rng = np.random.default_rng(None if seed == 0 else seed)
    n, m = n_rows, len(subj)
    tendency = rng.standard_normal(n)  # + = generous rater, - = strict
    a = consistency
    M = np.empty((n, m), dtype=int)  # 0 = Low, 1 = Average, 2 = High
    for j, s in enumerate(subj.itertuples(index=False)):
        lo = np.array([s[1], s[3], s[5]], int)
        hi = np.array([s[2], s[4], s[6]], int)
        cnt = sample_counts(rng, lo, hi, n)
        score = a * tendency + np.sqrt(1 - a * a) * rng.standard_normal(n)
        order = np.argsort(score)
        col = np.empty(n, int)
        col[order[: cnt[0]]] = 0
        col[order[cnt[0] : cnt[0] + cnt[1]]] = 1
        col[order[cnt[0] + cnt[1] :]] = 2
        M[:, j] = col
    M, found, left = repair(M, rng, max_run, no_dup)
    return M, found, left


def validate(subj, n):
    errs = []
    for row in subj.itertuples(index=False):
        name, v = row[0], np.array(row[1:], float)
        lo, hi = v[0::2], v[1::2]
        if np.isnan(v).any():
            errs.append(f"**{name}**: fill every min/max.")
        elif (lo < 0).any() or (hi > n).any() or (lo > hi).any():
            errs.append(f"**{name}**: each count must be 0–{n} with min ≤ max.")
        elif lo.sum() > n or hi.sum() < n:
            errs.append(
                f"**{name}**: mins add to {lo.sum():g}, maxes to {hi.sum():g} "
                f"— need mins ≤ {n} rows ≤ maxes."
            )
    return errs


# ================================================================ Excel
def build_excel(M, subjects, labels, colours, values, subj, id_header, colour_cells):
    n, m = M.shape
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    head_font, head_fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F4E78")
    fills = [PatternFill("solid", fgColor=c.lstrip("#").upper()) for c in colours]

    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append([id_header] + subjects)
    for i in range(n):
        ws.append([i + 1] + [labels[k] for k in M[i]])
    for c in ws[1]:
        c.font, c.fill, c.alignment, c.border = head_font, head_fill, center, border
    for i, row in enumerate(ws.iter_rows(min_row=2)):
        for j, c in enumerate(row):
            c.alignment, c.border = center, border
            if j and colour_cells:
                c.fill = fills[M[i, j - 1]]
    ws.column_dimensions["A"].width = max(6, len(id_header) + 2)
    w = max(max(map(len, labels)), max(map(len, subjects))) + 2
    for j in range(2, m + 2):
        ws.column_dimensions[get_column_letter(j)].width = min(w, 40)
    ws.freeze_panes = "B2"

    # ---- Summary sheet
    ss = wb.create_sheet("Summary")
    hdr = (
        ["Subject"]
        + [f"{lv} count" for lv in LEVELS]
        + [f"{lv} %" for lv in LEVELS]
        + [f"{lv} allowed" for lv in LEVELS]
        + ["Mean"]
    )
    ss.append(hdr)
    for j, s in enumerate(subjects):
        cnt = np.bincount(M[:, j], minlength=3)
        pct = (cnt / n * 100).round(1)
        mean = round(float(np.dot(cnt, values) / n), 2)
        allowed = [f"{subj.iat[j, 1 + 2 * i]}–{subj.iat[j, 2 + 2 * i]}" for i in range(3)]
        ss.append([s, *cnt.tolist(), *pct.tolist(), *allowed, mean])
    cnt = np.bincount(M.ravel(), minlength=3)
    ss.append(
        ["ALL", *cnt.tolist(), *(cnt / cnt.sum() * 100).round(1).tolist(), "", "", "",
         round(float(np.dot(cnt, values) / cnt.sum()), 2)]
    )
    for c in ss[1]:
        c.font, c.fill, c.alignment, c.border = head_font, head_fill, center, border
    for c in ss[ss.max_row]:
        c.font = Font(bold=True)
    ss.column_dimensions["A"].width = min(max(map(len, subjects + ["Subject"])) + 2, 40)
    for j in range(2, len(hdr) + 1):
        ss.column_dimensions[get_column_letter(j)].width = 13
    ss.freeze_panes = "B2"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ================================================================ UI
st.title("📊 Rating Matrix Generator")
st.caption("Subjects × rows of Low / Average / High ratings that look like real responses.")

# ---- 1. size
st.subheader("1 · Table size")
z = st.columns(4)
with z[0]:
    n_rows = int(st.number_input("Number of rows", 1, 50_000, 43,
                                 help="Students / respondents."))
with z[1]:
    n_cols = int(st.number_input("Number of columns", 1, 500, 24,
                                 help="Subjects / items, not counting the first ID column."))
with z[2]:
    prefix = st.text_input("Column name prefix", "C",
                           help="Columns without a custom name become prefix + number: C1, C2, ...")
with z[3]:
    id_header = st.text_input("First column header", "Row")

with st.sidebar:
    st.header("Human-like randomness")
    consistency = st.slider(
        "Person consistency", 0.0, 0.9, 0.5, 0.05,
        help="0 = every cell independent. Higher = each person leans generous or strict "
        "across all subjects, like real raters.",
    )
    max_run = st.slider(
        "Max same answer in a row", 2, 15, 5,
        help="Rows with a longer run of identical answers get reshuffled.",
    )
    no_dup = st.checkbox("No duplicate rows", True)
    seed = int(st.number_input("Seed (0 = new data every time)", 0, 10**9, 0))

    st.header("Excel")
    colour_cells = st.checkbox("Colour cells by level", True)
    file_name = st.text_input("File name", "rating_matrix.xlsx")

# ---- 2. labels
st.subheader("2 · Rating labels")
lc = st.columns(3)
defaults = [("1: Slight (Low)", "#F8CBAD"), ("2: Moderate (Medium)", "#FFE699"),
            ("3: Substantial (High)", "#C6E0B4")]
labels, colours = [], []
for i, lv in enumerate(LEVELS):
    with lc[i]:
        labels.append(st.text_input(f"{lv} label", defaults[i][0]))
        colours.append(st.color_picker(f"{lv} colour", defaults[i][1]))
values = []
for i, lab in enumerate(labels):
    mnum = re.match(r"\s*(\d+(?:\.\d+)?)", lab)
    values.append(float(mnum.group(1)) if mnum else i + 1.0)

# ---- 3. default counts
st.subheader("3 · How many rows get each level (per column)")
st.caption(
    f"Out of {n_rows} rows: set how many give **Low** and how many give **Average**. "
    "**High is the remaining rows**, counted automatically. Each column picks a random "
    "count between Min and Max, so columns differ like real data. "
    "Set Min = Max for an exact count."
)
DEFAULT_SHARE = {"Low": (0.05, 0.07), "Average": (0.30, 0.38)}  # e.g. 5–7 and 30–38 of 100
ranges = {}
rc = st.columns(3)
for i, lv in enumerate(["Low", "Average"]):
    lo_p, hi_p = DEFAULT_SHARE[lv]
    d_hi = int(round(n_rows * hi_p))
    d_lo = min(int(round(n_rows * lo_p)), d_hi)
    with rc[i]:
        st.markdown(f"**{lv}** ({labels[i]})")
        a_, b_ = st.columns(2)
        r_hi = b_.number_input("Max", 0, n_rows, d_hi, key=f"rng_{lv}_max_{n_rows}")
        r_lo = a_.number_input("Min", 0, n_rows, d_lo, key=f"rng_{lv}_min_{n_rows}")
        ranges[lv] = (int(r_lo), int(r_hi))
bad = [lv for lv, (lo, hi) in ranges.items() if lo > hi]
if bad:
    st.error("Min is bigger than Max for: " + ", ".join(bad))
    st.stop()


def high_range(n, l_lo, l_hi, a_lo, a_hi):
    """High = remaining rows, so its range follows from Low and Average."""
    return max(0, n - l_hi - a_hi), n - l_lo - a_lo


h_lo, h_hi = high_range(n_rows, *ranges["Low"], *ranges["Average"])
with rc[2]:
    st.markdown(f"**High** ({labels[2]})")
    if h_hi < 0:
        st.error(f"Low Min + Average Min is more than {n_rows} rows.")
        st.stop()
    st.metric("Remaining rows (auto)", f"{h_lo}–{h_hi}" if h_lo != h_hi else f"{h_lo}")
ranges["High"] = (h_lo, h_hi)

# ---- 4. columns
st.subheader("4 · Columns")
s1, s2 = st.columns([1, 3])
with s1:
    names_txt = st.text_area(
        "Custom column names (optional, one per line)", "", height=260,
        placeholder="Mathematics\nPhysics\n...\n\nLeave empty for C1, C2, ...",
        help="Line 1 names column 1, and so on. Blank lines and missing lines "
        "use prefix + number.",
    )
    custom = [x.strip() for x in names_txt.splitlines()]
    if len([x for x in custom if x]) and len(custom) > n_cols and any(custom[n_cols:]):
        st.warning(f"More names than columns — only the first {n_cols} lines are used.")
    subjects = [
        custom[i] if i < len(custom) and custom[i] else f"{prefix}{i + 1}"
        for i in range(n_cols)
    ]
    dupes = [k for k, v in Counter(subjects).items() if v > 1]
    if dupes:
        st.error("Duplicate subject names: " + ", ".join(dupes))
        st.stop()
with s2:
    st.markdown("**Per-column counts** — starts from the defaults; edit any cell to "
                "override. High is always the remaining rows.")
    EDIT_COLS = RANGE_COLS[:4]  # Low min/max, Average min/max
    base = pd.DataFrame(
        [[s_, *ranges["Low"], *ranges["Average"]] for s_ in subjects],
        columns=["Subject"] + EDIT_COLS,
    )
    key = "subj_" + str(zlib.crc32(repr((subjects, ranges, n_rows)).encode()))
    edited = st.data_editor(
        base, key=key, hide_index=True, width="stretch", disabled=["Subject"],
        column_config={c: st.column_config.NumberColumn(min_value=0, max_value=n_rows, step=1)
                       for c in EDIT_COLS},
    )

errs = []
for r in edited.itertuples(index=False):
    v = np.array(r[1:], float)
    if np.isnan(v).any():
        errs.append(f"**{r[0]}**: fill every Min/Max.")
    elif v[0] > v[1] or v[2] > v[3]:
        errs.append(f"**{r[0]}**: Min is bigger than Max.")
    elif v[0] + v[2] > n_rows:
        errs.append(f"**{r[0]}**: Low Min + Average Min is more than {n_rows} rows.")
if errs:
    for e in errs:
        st.error(e)
    st.stop()
subj = edited.copy()
subj[EDIT_COLS] = subj[EDIT_COLS].astype(int)
hr = [high_range(n_rows, *r[1:]) for r in subj.itertuples(index=False)]
subj["High min"] = [h[0] for h in hr]
subj["High max"] = [h[1] for h in hr]
subj = subj[["Subject"] + RANGE_COLS]

# ---- 5. generate
st.subheader("5 · Generate")
settings = (n_rows, subj.to_json(), consistency, max_run, no_dup, seed)
if st.button("🎲 Generate", type="primary") or st.session_state.get("settings") != settings:
    M, found, left = generate(n_rows, subj, consistency, max_run, no_dup, seed)
    st.session_state.update(M=M, subj=subj.copy(), found=found, left=left, settings=settings)

M, gen_subj = st.session_state.M, st.session_state.subj
found, left = st.session_state.found, st.session_state.left

msg = f"Fixed {found} fake-looking / duplicate row(s)."
if left:
    st.warning(msg + f" {left} could not be fixed — loosen the limits or add subjects.")
else:
    st.success(msg + " All rows pass the checks.")

view = pd.DataFrame([[labels[k] for k in r] for r in M], columns=subjects)
view.insert(0, id_header, range(1, n_rows + 1))
lab2col = dict(zip(labels, colours))
st.markdown("**Preview** (first 50 rows)")
st.dataframe(
    view.head(50).style.map(lambda v: f"background-color:{lab2col[v]};color:#000"
                            if v in lab2col else ""),
    width="stretch", hide_index=True,
)

cnt = np.stack([np.bincount(M[:, j], minlength=3) for j in range(len(subjects))])
summary = pd.DataFrame(
    {"Subject": subjects}
    | {f"{lv} count": cnt[:, i] for i, lv in enumerate(LEVELS)}
    | {f"{lv} allowed": [f"{a}–{b}" for a, b in zip(gen_subj.iloc[:, 1 + 2 * i],
                                                   gen_subj.iloc[:, 2 + 2 * i])]
       for i, lv in enumerate(LEVELS)}
    | {f"{lv} %": (cnt[:, i] / n_rows * 100).round(1) for i, lv in enumerate(LEVELS)}
    | {"Mean": (cnt @ np.array(values) / n_rows).round(2)}
)
st.markdown("**Summary per subject**")
st.dataframe(summary, width="stretch", hide_index=True)

st.download_button(
    "⬇️ Download Excel",
    data=build_excel(M, subjects, labels, colours, values, gen_subj, id_header, colour_cells),
    file_name=file_name if file_name.lower().endswith(".xlsx") else file_name + ".xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary",
)
