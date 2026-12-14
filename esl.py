
import io
import re
import zipfile
from collections import Counter
from decimal import Decimal, InvalidOperation
from pathlib import Path

import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

st.set_page_config(page_title="ESL Bulk Mark Transfer", layout="wide")
st.title("ESL | Bulk Blackboard to RAS Mark Transfer")
st.caption("Compare by Student ID, diagnose unmatched records, and approve each change before downloading copies.")

# Fixed footer remains visible in both application workflows.
st.markdown("""
<style>
.esl-footer {
    position: fixed;
    bottom: 0;
    left: 0;
    width: 100%;
    padding: 9px 12px;
    text-align: center;
    background: #f6f8fa;
    color: #30363d;
    border-top: 1px solid #d0d7de;
    font-size: 13px;
    z-index: 999;
}
@media (prefers-color-scheme: dark) {
    .esl-footer { background: #171b22; color: #f0f3f6; border-color: #444c56; }
}
.block-container { padding-bottom: 65px; }
</style>
<div class="esl-footer">Built by Tanvir | 2026</div>
""", unsafe_allow_html=True)



def text(v):
    return "" if v is None or pd.isna(v) else str(v).strip()


def sid(v):
    s = text(v)
    m = re.fullmatch(r"#?(\d{6,12})(?:/\d+)?(?:\.0)?", s)
    return m.group(1) if m else None


def mark(v):
    s = text(v)
    if not s:
        return None
    try:
        d = Decimal(s)
        return d if d.is_finite() and Decimal(0) <= d <= Decimal(100) else None
    except (InvalidOperation, ValueError):
        return None


def module_codes(s):
    return set(re.findall(r"(?<![A-Z0-9])U\d{4,6}(?!\d)", text(s).upper()))


def assessment_number(s):
    m = re.search(r"(?:ASSESSMENT|ASS(?:#|\b)|AS)\s*[-#: ]*0*(\d{1,2})\b", text(s), re.I)
    return int(m.group(1)) if m else None


def read_bb(upload):
    raw = upload.getvalue()
    name = upload.name.lower()
    if name.endswith(".xlsx"):
        df = pd.read_excel(io.BytesIO(raw), dtype=str, engine="openpyxl")
    else:
        try:
            df = pd.read_excel(io.BytesIO(raw), dtype=str, engine="xlrd")
        except Exception:
            df = None
            for enc in ("utf-16", "utf-8-sig", "cp1252"):
                for sep in ("\t", ","):
                    try:
                        candidate = pd.read_csv(io.BytesIO(raw), sep=sep, encoding=enc, dtype=str)
                        if len(candidate.columns) > 1:
                            df = candidate
                            break
                    except Exception:
                        pass
                if df is not None:
                    break
            if df is None:
                raise ValueError("Could not read Blackboard export. Export as Excel or tab-delimited text.")
    df.columns = [str(c).strip().strip('"') for c in df.columns]
    idcol = next((c for c in df.columns if c.casefold() == "student id"), None)
    if idcol is None:
        raise ValueError("Blackboard Student ID column not found")
    excluded = {"last name", "first name", "username", "student id", "last access", "availability"}
    cols = [c for c in df.columns if c.casefold() not in excluded and
            any(t in c.casefold() for t in ("score", "total pts", "assessment"))]
    if not cols:
        raise ValueError("No assessment score columns found")
    return df, idcol, cols


def read_ras(upload):
    wb = load_workbook(io.BytesIO(upload.getvalue()))
    sheets = []
    for ws in wb:
        headers = {text(c.value).casefold(): c.column for c in ws[1] if text(c.value)}
        if "#cand key" not in headers or "mark" not in headers:
            continue
        mods, assessments = set(), set()
        for r in range(2, ws.max_row + 1):
            if "#module" in headers:
                mods.update(module_codes(ws.cell(r, headers["#module"]).value))
            if "#ass#" in headers:
                value = text(ws.cell(r, headers["#ass#"]).value).lstrip("#").strip()
                if value.isdigit():
                    assessments.add(int(value))
        sheets.append({"sheet": ws.title, "headers": headers,
                       "modules": mods, "assessments": assessments})
    if not sheets:
        raise ValueError("No worksheet with #Cand Key and Mark in row 1")
    return wb, sheets


def suggestion(bbname, col, rasname, info):
    bmods = module_codes(bbname + " " + col)
    rmods = info["modules"] or module_codes(rasname)
    if not bmods or not rmods or not (bmods & rmods):
        return "Module not verified"
    ba = assessment_number(col)
    if ba is None or ba not in info["assessments"]:
        return "Assessment not verified"
    return "Module and assessment number match; verify cohort and attempt"


def compare(df, idcol, col, ws, h, pair_id, pair_label):
    bb_ids = [sid(x) for x in df[idcol]]
    bb_count = Counter(x for x in bb_ids if x)
    bb_marks = {}
    for i, key in enumerate(bb_ids):
        if key and bb_count[key] == 1:
            bb_marks[key] = mark(df.iloc[i][col])
    ras_rows = [(r, sid(ws.cell(r, h["#cand key"]).value)) for r in range(2, ws.max_row + 1)]
    ras_count = Counter(k for _, k in ras_rows if k)
    records = []
    for r, key in ras_rows:
        if not key:
            continue
        raw = ws.cell(r, h["mark"]).value
        old, new = mark(raw), bb_marks.get(key)
        if ras_count[key] > 1:
            status = "Duplicate RAS ID"
        elif bb_count[key] > 1:
            status = "Duplicate Blackboard ID"
        elif key not in bb_marks:
            status = "Missing from Blackboard"
        elif new is None:
            status = "Blank/invalid Blackboard mark"
        elif text(raw) and old is None:
            status = "Non-numeric RAS mark"
        elif old is None:
            status = "Fill blank"
        elif old == new:
            status = "Already equal"
        else:
            status = "Mismatch: replacement requires approval"
        records.append({"Pair ID": pair_id, "Mapping": pair_label, "RAS row": r,
                        "Student ID": key, "Student name": text(ws.cell(r, h["name"]).value) if "name" in h else "",
                        "RAS mark": text(raw), "Blackboard mark": "" if new is None else str(new),
                        "Status": status, "Approve": False})
    for key, new in bb_marks.items():
        if key not in ras_count:
            records.append({"Pair ID": pair_id, "Mapping": pair_label, "RAS row": None,
                            "Student ID": key, "Student name": "", "RAS mark": "",
                            "Blackboard mark": "" if new is None else str(new),
                            "Status": "Missing from RAS", "Approve": False})
    diagnostics = {"Blackboard rows": len(df), "Valid Blackboard IDs": sum(x is not None for x in bb_ids),
                   "Unique Blackboard IDs": len(bb_count), "RAS rows with valid IDs": len([k for _, k in ras_rows if k]),
                   "Unique RAS IDs": len(ras_count), "Shared unique IDs": len(set(bb_count) & set(ras_count)),
                   "Invalid Blackboard IDs": sum(x is None for x in bb_ids),
                   "Invalid RAS IDs": sum(k is None and text(ws.cell(r, h["#cand key"]).value) != "" for r, k in ras_rows)}
    return records, diagnostics


# Independent verification workflow: never modifies either uploaded workbook.
mode = st.sidebar.radio("Choose workflow", ["Bulk mark transfer", "Verify uploaded marks"])
if mode == "Verify uploaded marks":
    st.subheader("Verify marks already uploaded to RAS")
    st.write("Upload one Blackboard export and one RAS workbook. Compare student IDs and marks without changing either file.")
    verify_bb = st.file_uploader("Blackboard source marks", type=["xls", "xlsx", "csv", "tsv"], key="verify_bb")
    verify_ras = st.file_uploader("RAS marks to check", type=["xlsx"], key="verify_ras")
    if not verify_bb or not verify_ras:
        st.info("Upload both files to begin verification.")
        st.stop()
    try:
        vdf, vidcol, vcols = read_bb(verify_bb)
        vwb, vsheets = read_ras(verify_ras)
    except Exception as exc:
        st.error(f"Cannot read file: {exc}")
        st.stop()
    sheet_index = st.selectbox("RAS worksheet", range(len(vsheets)),
                               format_func=lambda i: vsheets[i]["sheet"])
    vinfo = vsheets[sheet_index]
    suggested = [c for c in vcols if suggestion(verify_bb.name, c, verify_ras.name, vinfo).startswith("Module and assessment")]
    vcol = st.selectbox("Blackboard assessment score column", vcols,
                        index=vcols.index(suggested[0]) if len(suggested) == 1 else 0)
    st.caption("Mapping check: " + suggestion(verify_bb.name, vcol, verify_ras.name, vinfo))
    if not st.checkbox("I verified module, cohort, year, assessment, attempt and mark scale", key="verify_confirm"):
        st.info("Confirm the mapping to compare marks.")
        st.stop()
    vws = vwb[vinfo["sheet"]]
    rows, diag = compare(vdf, vidcol, vcol, vws, vinfo["headers"], "verification", vinfo["sheet"])
    if not rows:
        st.warning("No valid RAS student IDs found. Check #Cand Key values.")
        st.stop()
    verification = pd.DataFrame(rows).drop(columns=["Pair ID", "Approve"])
    # Distinguish genuinely equal marks from blanks and missing IDs.
    verification["Verification result"] = verification["Status"].map({
        "Already equal": "Correct",
        "Mismatch: replacement requires approval": "Incorrect mark",
        "Fill blank": "Missing RAS mark",
        "Blank/invalid Blackboard mark": "No valid Blackboard mark",
        "Missing from Blackboard": "Missing from Blackboard",
        "Missing from RAS": "Missing from RAS",
        "Duplicate RAS ID": "Duplicate RAS ID - review",
        "Duplicate Blackboard ID": "Duplicate Blackboard ID - review",
        "Non-numeric RAS mark": "Invalid RAS mark - review",
    }).fillna("Review")
    summary = verification["Verification result"].value_counts()
    boxes = st.columns(4)
    for box, label in zip(boxes, ["Correct", "Incorrect mark", "Missing RAS mark", "No valid Blackboard mark"]):
        box.metric(label, int(summary.get(label, 0)))
    st.write("**All verification results**")
    st.dataframe(verification, hide_index=True, use_container_width=True)
    st.write("**ID diagnostics**")
    st.dataframe(pd.DataFrame([diag]), hide_index=True, use_container_width=True)
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        verification.to_excel(writer, index=False, sheet_name="All checks")
        verification[verification["Verification result"] == "Incorrect mark"].to_excel(
            writer, index=False, sheet_name="Incorrect marks")
        verification[verification["Verification result"] != "Correct"].to_excel(
            writer, index=False, sheet_name="Exceptions")
        pd.DataFrame([diag]).to_excel(writer, index=False, sheet_name="ID diagnostics")
    st.download_button("Download verification report", output.getvalue(),
                       file_name="ESL_mark_verification.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.success("Verification complete. Neither uploaded workbook was changed.")
    st.stop()

bb_files = st.file_uploader("1. Upload Blackboard exports", type=["xls", "xlsx", "csv", "tsv"], accept_multiple_files=True)
ras_files = st.file_uploader("2. Upload RAS workbooks", type=["xlsx"], accept_multiple_files=True)
if not bb_files or not ras_files:
    st.info("Upload at least one Blackboard export and one RAS workbook.")
    st.stop()

bbs, rass = {}, {}
for i, f in enumerate(bb_files):
    try:
        bbs[i] = (f.name, *read_bb(f))
    except Exception as e:
        st.error(f"Blackboard {f.name}: {e}")
for i, f in enumerate(ras_files):
    try:
        rass[i] = (f.name, *read_ras(f))
    except Exception as e:
        st.error(f"RAS {f.name}: {e}")
if not bbs or not rass:
    st.stop()

st.subheader("3. Confirm mapping")
st.warning("Check course, cohort, year, module, assessment, attempt and 0-100 scale. A suggested match is not proof.")
options = {}
for bi, (bn, df, idcol, cols) in bbs.items():
    for ci, col in enumerate(cols):
        key = f"{bi}:{ci}"
        options[key] = (bi, col, f"{bn} | {col}")
choices = [""] + list(options)
pairs = []
used = set()
for ri, (rn, wb, sheets) in rass.items():
    for si, info in enumerate(sheets):
        wsname = info["sheet"]
        st.markdown(f"**RAS:** {rn} / {wsname} | Modules: {', '.join(sorted(info['modules'])) or 'unknown'} | Assessments: {', '.join(map(str, sorted(info['assessments']))) or 'unknown'}")
        matches = [k for k, (bi, col, _) in options.items() if suggestion(bbs[bi][0], col, rn, info).startswith("Module and assessment")]
        default = matches[0] if len(matches) == 1 else ""
        choice = st.selectbox("Blackboard score column", choices, index=choices.index(default),
                              format_func=lambda k: options[k][2] if k else "(Skip worksheet)", key=f"map_{ri}_{si}")
        if not choice:
            continue
        bi, col, _ = options[choice]
        st.caption(suggestion(bbs[bi][0], col, rn, info))
        confirmed = st.checkbox("I verified the correct cohort, year, module, assessment, attempt and mark scale",
                                key=f"confirm_{ri}_{si}_{choice}")
        if confirmed:
            if choice in used:
                st.error("A Blackboard score column has been mapped more than once. Resolve this before proceeding.")
                st.stop()
            used.add(choice)
            pairs.append((ri, si, bi, col, info))
if not pairs:
    st.info("Select and confirm at least one mapping to compare students.")
    st.stop()

records, diag_rows = [], []
for ri, si, bi, col, info in pairs:
    rn, wb, _ = rass[ri]
    bn, df, idcol, _ = bbs[bi]
    pair_id = f"{ri}:{si}:{bi}:{col}"
    label = f"{rn} / {info['sheet']} <= {bn} / {col}"
    rows, diag = compare(df, idcol, col, wb[info["sheet"]], info["headers"], pair_id, label)
    records.extend(rows)
    diag_rows.append({"Mapping": label, **diag})
report = pd.DataFrame(records)
if report.empty:
    st.warning("No valid RAS Student IDs were read. Check the #Cand Key column and worksheet header row.")
    st.dataframe(pd.DataFrame(diag_rows), hide_index=True)
    st.stop()

st.subheader("4. Matching dashboard and diagnostics")
counts = report["Status"].value_counts()
metrics = st.columns(5)
for box, (label, statuses) in zip(metrics, [
    ("Shared valid mark matches", ["Fill blank", "Already equal", "Mismatch: replacement requires approval"]),
    ("Already equal", ["Already equal"]),
    ("New marks", ["Fill blank"]),
    ("Mismatches", ["Mismatch: replacement requires approval"]),
    ("Missing IDs", ["Missing from Blackboard", "Missing from RAS"]),
]):
    box.metric(label, int(sum(counts.get(s, 0) for s in statuses)))
st.dataframe(counts.rename_axis("Status").reset_index(name="Count"), hide_index=True, use_container_width=True)
st.markdown("**Student ID diagnostics (before mark validation)**")
st.dataframe(pd.DataFrame(diag_rows), hide_index=True, use_container_width=True)
st.markdown("**First 30 comparison records**")
st.dataframe(report.drop(columns=["Pair ID", "Approve"]).head(30), hide_index=True, use_container_width=True)
with st.expander("Inspect unmatched and invalid records"):
    exceptions = report[~report["Status"].isin(["Already equal", "Fill blank", "Mismatch: replacement requires approval"])]
    st.dataframe(exceptions.drop(columns=["Pair ID", "Approve"]), hide_index=True, use_container_width=True)

eligible = report[report["Status"].isin(["Fill blank", "Mismatch: replacement requires approval"])].copy()
st.subheader("5. Approve transfers")
st.warning("No marks are preapproved. A blank Blackboard score is not zero. Existing RAS marks require explicit approval to replace.")
if eligible.empty:
    st.info("No transferable changes. Already-equal marks require no action; check diagnostics for exceptions.")
    st.stop()
reviewed = st.data_editor(eligible, hide_index=True, use_container_width=True,
                          disabled=[c for c in eligible.columns if c != "Approve"],
                          column_config={"Approve": st.column_config.CheckboxColumn("Approve")},
                          key="bulk_review")
selected = reviewed[reviewed["Approve"] == True]
st.write(f"{len(selected)} transfers approved")
if st.button("6. Prepare updated RAS workbooks and audit ZIP", type="primary", disabled=selected.empty):
    # Reopen original uploaded workbooks so repeated clicks cannot compound edits.
    output_wbs = {ri: load_workbook(io.BytesIO(ras_files[ri].getvalue())) for ri in rass}
    audit = report.copy()
    audit["Transferred"] = False
    pair_map = {f"{ri}:{si}:{bi}:{col}": (ri, info) for ri, si, bi, col, info in pairs}
    for _, row in selected.iterrows():
        ri, info = pair_map[row["Pair ID"]]
        cell = output_wbs[ri][info["sheet"]].cell(int(row["RAS row"]), info["headers"]["mark"])
        value = Decimal(row["Blackboard mark"])
        cell.value = int(value) if value == value.to_integral_value() else float(value)
        cell.fill = PatternFill(fill_type="solid", fgColor="DDF3DF")
        mask = (audit["Pair ID"] == row["Pair ID"]) & (audit["RAS row"] == row["RAS row"])
        audit.loc[mask, "Transferred"] = True
    archive = io.BytesIO()
    with zipfile.ZipFile(archive, "w", zipfile.ZIP_DEFLATED) as z:
        for ri, (name, _, _) in rass.items():
            output = io.BytesIO()
            output_wbs[ri].save(output)
            z.writestr(f"updated_{ri + 1}_{Path(name).name}", output.getvalue())
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            audit.drop(columns=["Pair ID"]).to_excel(writer, index=False, sheet_name="All student records")
            audit[audit["Transferred"]].drop(columns=["Pair ID"]).to_excel(writer, index=False, sheet_name="Approved changes")
            audit[~audit["Transferred"] & ~audit["Status"].eq("Already equal")].drop(columns=["Pair ID"]).to_excel(writer, index=False, sheet_name="Exceptions and pending")
            pd.DataFrame(diag_rows).to_excel(writer, index=False, sheet_name="ID diagnostics")
        z.writestr("mark_transfer_audit.xlsx", output.getvalue())
    st.download_button("Download updated RAS files + audit ZIP", data=archive.getvalue(),
                       file_name="ESL_bulk_mark_transfer.zip", mime="application/zip")
    st.success("Updated copies prepared. Original files were not changed.")
