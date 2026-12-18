"""
Streamlit web app for the LPM Upload Generator (SPP + NY SOD).

Run with:
    streamlit run app_lpm_upload.py
"""

import io
import os
import re
import sys
import tempfile
from pathlib import Path

import openpyxl
import streamlit as st

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import generate_lpm_upload as gen
import generate_sod_upload as sodgen
import generate_ca_quota_upload as cagen
import generate_sam_spp_upload as samgen
import ny_sod_revision_recap as recap
import check_spp_template as checker
import check_sam_template as sam_checker

# ---------------------------------------------------------------------------
# Page config
# ---------------------------------------------------------------------------
_APP_DIR = Path(__file__).resolve().parent
BUNDLED_COLLECTION = str(_APP_DIR / "LPM Salesforce and Overlay Collection Report.xlsx")
CI_LOGO = _APP_DIR / "assets" / "ci_logo.png"

st.set_page_config(
    page_title="LPM Upload Generator",
    page_icon=str(CI_LOGO) if CI_LOGO.is_file() else "📊",
    layout="wide",
)

# ---------------------------------------------------------------------------
# Shared helpers
# ---------------------------------------------------------------------------

def extract_goal_groups(xlsm_bytes):
    """Return (goal_groups, sheetnames) — unique non-blank goal groups from
    Tracking Table in order (empty if that sheet is missing), plus every sheet
    name in the workbook so callers can tell what kind of file was uploaded."""
    with tempfile.NamedTemporaryFile(suffix=".xlsm", delete=False) as f:
        f.write(xlsm_bytes)
        tmp = f.name
    try:
        wb = openpyxl.load_workbook(tmp, keep_vba=True, data_only=True, read_only=True)
        sheetnames = list(wb.sheetnames)
        if "Tracking Table" not in sheetnames:
            wb.close()
            return [], sheetnames
        ws = wb["Tracking Table"]
        col_idx = gen.resolve_tracking_table_columns(ws)["goal_group"] - 1
        groups, seen = [], set()
        for row in ws.iter_rows(min_row=2, values_only=True):
            g = str(row[col_idx]).strip() if row[col_idx] else ""
            if g and g not in seen:
                seen.add(g)
                groups.append(g)
        wb.close()
        return groups, sheetnames
    finally:
        os.unlink(tmp)


def extract_sam_goal_groups(xlsx_bytes, filename="x.xlsx"):
    """Return unique non-blank goal groups from the CR SAM 'SPP Export' sheet, in order."""
    suffix = os.path.splitext(filename)[1].lower() or ".xlsx"
    with tempfile.NamedTemporaryFile(suffix=suffix, delete=False) as f:
        f.write(xlsx_bytes)
        tmp = f.name
    try:
        wb = openpyxl.load_workbook(tmp, keep_vba=True, data_only=True, read_only=True)
        if samgen.SOURCE_SHEET_NAME not in wb.sheetnames:
            return []
        ws = wb[samgen.SOURCE_SHEET_NAME]
        groups, seen = [], set()
        for row in ws.iter_rows(min_row=2, values_only=True):
            g = str(row[0]).strip() if row[0] else ""
            if g and g not in seen:
                seen.add(g)
                groups.append(g)
        wb.close()
        return groups
    finally:
        os.unlink(tmp)


def load_sod_goal_sheet(xlsb_bytes):
    """
    Parse the GOAL SHEET once via sodgen.load_goal_sheet and return
    (records, skipped, unsold_warnings, anchor_year, anchor_month). Reused
    for both the Collection ID Mapping UI and CSV generation so the (large)
    .xlsb is only ever parsed a single time per upload.
    """
    with tempfile.NamedTemporaryFile(suffix=".xlsb", delete=False) as f:
        f.write(xlsb_bytes)
        tmp = f.name
    try:
        return sodgen.load_goal_sheet(tmp)
    finally:
        os.unlink(tmp)


def sod_divisions_from_records(records):
    """Return unique non-blank divisions from parsed GOAL SHEET records, in order."""
    divisions, seen = [], set()
    for rec in records:
        d = rec["division"]
        if d and d not in seen:
            seen.add(d)
            divisions.append(d)
    return divisions


def get_state_collections(state, source):
    """
    Return {display_name: collection_id} for the given state.
    Delegates to gen._parse_collection_sheet_raw which reads raw XML to avoid
    openpyxl float64 precision loss. Returns original-cased display names.
    source: file path string or bytes.
    """
    try:
        import zipfile, xml.etree.ElementTree as ET
        NS     = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        PKG_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

        if isinstance(source, (bytes, bytearray)):
            zf = zipfile.ZipFile(io.BytesIO(source))
        else:
            zf = zipfile.ZipFile(str(source))

        # Map rId -> sheet name
        with zf.open("xl/workbook.xml") as f:
            wb_tree = ET.parse(f)
        rid_to_name = {}
        for sh in wb_tree.findall(f".//{{{NS}}}sheet"):
            rid = sh.get(f"{{{REL_NS}}}id")
            rid_to_name[rid] = sh.get("name")

        # Map rId -> file path
        rid_to_path = {}
        if "xl/_rels/workbook.xml.rels" in zf.namelist():
            with zf.open("xl/_rels/workbook.xml.rels") as f:
                rels_tree = ET.parse(f)
            for rel in rels_tree.findall(f"{{{PKG_NS}}}Relationship"):
                target = rel.get("Target")
                path = target.lstrip("/") if target.startswith("/") else "xl/" + target
                rid_to_path[rel.get("Id")] = path

        target = "Collection ID List"
        candidate = None
        for rid, name in rid_to_name.items():
            if name == target:
                candidate = rid_to_path.get(rid)
                break

        if not candidate or candidate not in zf.namelist():
            zf.close()
            return {}

        shared_strings = []
        if "xl/sharedStrings.xml" in zf.namelist():
            with zf.open("xl/sharedStrings.xml") as f:
                ss_tree = ET.parse(f)
            for si in ss_tree.findall(f"{{{NS}}}si"):
                parts = si.findall(f".//{{{NS}}}t")
                shared_strings.append("".join(p.text or "" for p in parts))

        def cell_val(c_elem):
            t = c_elem.get("t", "n")
            if t == "inlineStr":
                is_elem = c_elem.find(f"{{{NS}}}is")
                if is_elem is None:
                    return ""
                parts = is_elem.findall(f".//{{{NS}}}t")
                return "".join(p.text or "" for p in parts)
            v = c_elem.find(f"{{{NS}}}v")
            if v is None or v.text is None:
                return ""
            if t == "s":
                idx = int(v.text)
                return shared_strings[idx] if idx < len(shared_strings) else ""
            val = v.text.strip()
            if val.endswith(".0"):
                val = val[:-2]
            return val

        result = {}
        with zf.open(candidate) as f:
            ws_tree = ET.parse(f)
        for row_elem in ws_tree.findall(f".//{{{NS}}}row"):
            if int(row_elem.get("r", 0)) < 2:
                continue
            col_vals = {}
            for c in row_elem.findall(f"{{{NS}}}c"):
                ref = c.get("r", "")
                col = "".join(ch for ch in ref if ch.isalpha()).upper()
                col_vals[col] = cell_val(c)
            row_state = col_vals.get("A", "").strip().upper()
            name      = col_vals.get("B", "").strip()
            cid       = col_vals.get("C", "").strip()
            if row_state != state.upper():
                continue
            if not name or not cid:
                continue
            if "(do not use)" in name.lower():
                continue
            result[name] = cid
        zf.close()
        return result
    except Exception:
        return {}


_CI_PREFIX_TEMPLATES = [
    "CI - {state} SPP - ",
    "CI - {state} - SPP - ",
    "CI - SPP - {state} - ",
]


def _bare_group_label(group_name, state):
    """Strip a known CI prefix from group_name, if present, to get the bare
    short label (e.g. 'CI - SPP - OK - ATLANTIC PACKAGE' -> 'ATLANTIC PACKAGE').
    Returns group_name unchanged if no known prefix matches (already-bare
    labels like 'Combo')."""
    if not group_name:
        return group_name
    lower = group_name.lower()
    for template in _CI_PREFIX_TEMPLATES:
        prefix = template.format(state=state.upper())
        if lower.startswith(prefix.lower()):
            return group_name[len(prefix):]
    return group_name


def auto_match(group_name, state, collections):
    """
    Pre-select a collection for a goal group.
    Some Goal Builders already store the full Salesforce collection name in
    the group field (e.g. 'CI - SPP - MN - ALD On Premise'); others store
    just the short label (e.g. 'Combo'). Different states also use different
    prefix conventions for their actual Salesforce collections -- state
    before SPP ('CI - OK - SPP - X') or after ('CI - SPP - OK - X') -- and
    a Goal Builder's embedded prefix doesn't always match its own state's
    collection convention (e.g. OK Goal Builders embed 'CI - SPP - OK - X'
    but OK's collections are actually named 'CI - OK - SPP - X').
    So: strip whichever prefix (if any) is already in group_name to get the
    bare label, then try the bare label as-is plus all three prefix
    conventions rebuilt from it, plus the original group_name unchanged.
    Falls back to None if no match found.
    """
    bare = _bare_group_label(group_name, state)
    candidates = [
        group_name,
        bare,
        f"CI - {state.upper()} SPP - {bare}",
        f"CI - {state.upper()} - SPP - {bare}",
        f"CI - SPP - {state.upper()} - {bare}",
    ]
    # Overlay collections: SPP files name them 'CI - SPP - OVERLAY - SC - X' but
    # LPM names them 'CI - SC - SPP - Overlay - X' (state before SPP).
    m = re.match(rf"CI\s*-\s*SPP\s*-\s*OVERLAY\s*-\s*{re.escape(state)}\s*-\s*(.+)$",
                 (group_name or "").strip(), re.IGNORECASE)
    if m:
        label = m.group(1).strip()
        candidates += [
            f"CI - {state.upper()} - SPP - Overlay - {label}",
            f"CI - {state.upper()} SPP - Overlay - {label}",
        ]
    for candidate in candidates:
        for cname in collections:
            if cname.lower() == candidate.lower():
                return cname
    return None


# ---------------------------------------------------------------------------
# Tab 1: SPP Generator
# ---------------------------------------------------------------------------

def render_howto_tab():
    st.subheader("How To Use This App")
    st.caption(
        "Every generator follows the same flow: upload the goal file, confirm the "
        "Collection IDs, generate the CSV, review the warnings, then upload the CSV to LPM."
    )

    st.markdown("### Quick start (SPP Generator)")
    st.markdown("""
1. **Run the SPP Template Checker first** (optional but recommended). Upload the Goal Builder `.xlsm` and fix anything it flags in the source file.
2. Open the **SPP Generator** tab and upload the **Goal Builder `.xlsm`** (Standardized SPP template).
3. The app reads the **Tracking Table** sheet and detects the **state** from the Goal Group text (falls back to the first word of the filename).
4. Open **Collection ID Mapping**. Each Goal Group is auto-matched to a Salesforce Collection ID. **Verify every one.** A blank `(none)` means no match was found, not that no collection exists.
5. Click **Generate CSV**.
6. Review the results: Trackers / PTGs / Skipped Rows counts and any warnings (see below).
7. Click **Download LPM Upload CSV**. If rows were skipped, also download the **Skipped Rows CSV**, fix those rows in the source file, and re-run.
8. Upload the CSV to LPM.
""")

    st.markdown("### Which tab do I use?")
    st.markdown("""
| Tab | Input file | Output |
|---|---|---|
| **SPP Generator** | SPP Goal Builder `.xlsm` (Standardized SPP template, Tracking Table sheet) | LPM upload CSV |
| **CR SAM SPP Generator** | CR SAM NextGen Goal File `.xlsx` / `.xlsm` (SPP Export sheet) | LPM upload CSV |
| **NY Uploader** | NY Monthly Quota Planner `.xlsb` (GOAL SHEET tab). NYM = Metro Quota, NYU = Upstate SPP | LPM upload CSV |
| **CA Union Quota Generator** | CA Quota Input Form `.xlsb` (every quota data tab is read; each product/brand row becomes its own Tracker) | LPM upload CSV |
| **NY SOD Revision Recap** | Two NY Monthly Quota Planner `.xlsb` files: INPUT/draft and FINAL/revised | Revision recap CSV |
| **SPP Template Checker** | SPP Goal Builder `.xlsm` | Data-entry problem report (CSV) |
| **SAM Template Checker** | CR SAM NextGen Goal File `.xlsx` / `.xlsm` | Data-entry problem report (CSV) |
""")

    st.markdown("### Collection IDs")
    st.markdown("""
- The **LPM Salesforce and Overlay Collection Report** is bundled with the app, so you normally don't need to upload anything.
- Only use the **Override Collection Report** uploader if you have a fresher `.xlsx` export and want to use it for this run.
- Auto-match is a best guess by Goal Group (or Division / tab name). Always verify before generating; if left as `(none)`, `salesforce_collection_ids` is blank in the CSV.
- If the bundled list is stale (new collections missing), it needs a refresh from a new Salesforce collections export.
""")

    st.markdown("### Reading the results")
    st.markdown("""
- **Trackers / PTGs / Skipped rows**: counts of what went into the CSV and what was left out.
- **Skipped rows**: rows that failed validation. They are **not** in the upload CSV. Fix them in the source file and re-run, or build them by hand.
- **Repeated PTG names**: the same PTG name appears twice in one Tracker, and LPM may treat them as one on import.
- **Anchor/Flex issues**: a Goal Group's Anchor/Flex combo doesn't match an allowed split.
- **Invalid POD attribute**: the row is kept in the CSV but the attribute is left blank, so it needs review.
- **Auto-corrected SPP Tiers**: miscased values (e.g. `ANCHOR`) were fixed in the CSV, but fix the source template too.
""")

    st.markdown("### Tips")
    st.markdown("""
- Uploading a different file resets the mapping and results for that tab.
- If you upload a CR SAM file on the SPP tab (or vice versa), the app tells you which tab to use.
- The checkers never block anything. They're a heads-up before you generate.
- Always spot-check the CSV (tracker names, end dates, goals, collection IDs) before uploading to LPM.
""")


def render_spp_tab():
    st.subheader("SPP LPM Upload Generator")
    st.info("📌 Designed for use with the **Standardized SPP template**.")
    st.caption(
        "Upload a Goal Builder `.xlsm` file, confirm the Collection ID mapping, "
        "and generate the LPM upload CSV. State is read from the sheet's Goal "
        "Group text (falls back to the filename if that's not found)."
    )

    goal_builder_file = st.file_uploader(
        "Goal Builder (.xlsm)",
        type=["xlsm"],
        key="spp_goal_builder_file",
    )

    collection_file = st.file_uploader(
        "Override Collection Report (.xlsx) — optional",
        type=["xlsx"],
        help="Leave blank to use the bundled collection report.",
        key="spp_collection_file",
    )

    if "spp_last_gb_name" not in st.session_state:
        st.session_state.spp_last_gb_name = None

    if goal_builder_file and goal_builder_file.name != st.session_state.spp_last_gb_name:
        st.session_state.spp_last_gb_name   = goal_builder_file.name
        st.session_state.spp_goal_groups    = None
        st.session_state.spp_manual_mapping = {}
        st.session_state.spp_result         = None

    if goal_builder_file:
        if st.session_state.get("spp_goal_groups") is None:
            with st.spinner("Reading Goal Builder…"):
                _groups, _sheets = extract_goal_groups(goal_builder_file.getvalue())
                st.session_state.spp_goal_groups = _groups
                st.session_state.spp_sheetnames  = _sheets

        goal_groups = st.session_state.spp_goal_groups
        _sheets = st.session_state.get("spp_sheetnames") or []
        if "Tracking Table" not in _sheets:
            if samgen.SOURCE_SHEET_NAME in _sheets:
                st.error(
                    f"**This looks like a CR SAM NextGen file** — it has a '{samgen.SOURCE_SHEET_NAME}' "
                    "sheet but no 'Tracking Table' sheet. Use the **CR SAM SPP Generator** tab instead."
                )
            else:
                st.error(
                    "No 'Tracking Table' sheet found in this file, so the SPP Generator can't read it. "
                    "Check that you uploaded the Standardized SPP Goal Builder."
                )
            return

        state = ""
        for group in goal_groups:
            state = gen.derive_state_from_goal_group(group)
            if state:
                break
        state_source = "sheet's Goal Group text"
        if not state:
            state = gen.derive_state_from_filename(goal_builder_file.name)
            state_source = "first word of the filename"

        if collection_file:
            coll_source = collection_file.getvalue()
            coll_source_label = f"Uploaded: {collection_file.name}"
        elif Path(BUNDLED_COLLECTION).is_file():
            coll_source = BUNDLED_COLLECTION
            coll_source_label = f"Bundled: {Path(BUNDLED_COLLECTION).name}"
        else:
            coll_source = None
            coll_source_label = "No collection report found"

        collections = get_state_collections(state, coll_source) if coll_source else {}
        st.caption(f"Collection report: {coll_source_label}")
        st.caption(f"State detected: {state} (read from the {state_source})")

        if goal_groups and collections:
            with st.expander("Collection ID Mapping", expanded=True):
                st.caption(
                    f"State: **{state}** — {len(collections)} collection(s) available. "
                    "Match each Goal Group to its Salesforce Collection ID."
                )
                st.caption(
                    "ℹ️ Collection IDs below are auto-matched by Goal Group name — "
                    "verify each one before generating. A blank **(none)** means no "
                    "match was found, not that no collection exists for that group."
                )
                options = ["(none)"] + list(collections.keys())
                manual_mapping = {}

                with st.container(height=400):
                    for group in goal_groups:
                        best = auto_match(group, state, collections)
                        default_idx = options.index(best) if best and best in options else 0
                        selected = st.selectbox(
                            group,
                            options,
                            index=default_idx,
                            key=f"spp_cmap_{group}",
                        )
                        if selected != "(none)":
                            manual_mapping[group.lower()] = collections[selected]

                st.session_state.spp_manual_mapping = manual_mapping

        elif goal_groups and not collections:
            st.info(
                f"State: **{state}** — no collections found in the collection report. "
                "`salesforce_collection_ids` will be blank."
            )

    generate_clicked = st.button(
        "Generate CSV",
        type="primary",
        disabled=(goal_builder_file is None),
        use_container_width=True,
        key="spp_generate_button",
    )

    if generate_clicked and goal_builder_file is not None:
        with st.spinner("Processing Tracking Table…"):
            try:
                with tempfile.TemporaryDirectory() as tmpdir:
                    gb_path = os.path.join(tmpdir, goal_builder_file.name)
                    with open(gb_path, "wb") as f:
                        f.write(goal_builder_file.getvalue())

                    output_path  = os.path.join(tmpdir, "lpm_upload.csv")
                    skipped_path = os.path.join(tmpdir, "lpm_skipped.csv")

                    wb_for_fiscal = openpyxl.load_workbook(gb_path, keep_vba=True, data_only=True)
                    gen.INTERNAL_FISCAL_LOOKUP = gen.load_internal_fiscal_lookup(wb_for_fiscal)
                    state_from_sheet = ""
                    if "Tracking Table" in wb_for_fiscal.sheetnames:
                        tt = wb_for_fiscal["Tracking Table"]
                        goal_group_col = gen.resolve_tracking_table_columns(tt)["goal_group"]
                        for r in range(2, tt.max_row + 1):
                            ggv = tt.cell(r, goal_group_col).value
                            if ggv:
                                state_from_sheet = gen.derive_state_from_goal_group(str(ggv))
                                if state_from_sheet:
                                    break
                    wb_for_fiscal.close()

                    state = state_from_sheet or gen.derive_state_from_filename(gb_path)
                    gen.COLLECTION_LOOKUP = st.session_state.get("spp_manual_mapping", {})
                    gen.CURRENT_STATE = state

                    fiscal_path = _APP_DIR / "Supplier Fiscal Start Month.xlsx"
                    gen.FISCAL_LOOKUP = gen.load_fiscal_lookup(str(fiscal_path)) if fiscal_path.is_file() else {}

                    records, skipped, header_row, invalid_pod_attrs, fixed_spp_tiers = gen.load_tracking_table(gb_path)
                    if not records:
                        raise ValueError("No valid records found in the Tracking Table after filtering.")

                    order, groups = gen.group_records(records)
                    total_trackers, total_ptgs = gen.generate_output(order, groups, output_path)
                    duplicate_names = gen.find_duplicate_ptg_names(order, groups)
                    anchor_flex_issues = gen.find_anchor_flex_issues(records)

                    if skipped:
                        gen.write_skipped_csv(skipped_path, skipped, header_row)

                    with open(output_path, "rb") as f:
                        output_bytes = f.read()

                    skipped_bytes = None
                    if skipped and os.path.exists(skipped_path):
                        with open(skipped_path, "rb") as f:
                            skipped_bytes = f.read()

                    collection_info = [
                        f"{group}  →  {cid}"
                        for group, cid in sorted(gen.COLLECTION_LOOKUP.items())
                    ]

                st.session_state.spp_result = {
                    "error":            None,
                    "state":            state,
                    "total_trackers":   total_trackers,
                    "total_ptgs":       total_ptgs,
                    "skipped":          skipped,
                    "duplicate_names":  duplicate_names,
                    "anchor_flex_issues": anchor_flex_issues,
                    "invalid_pod_attrs": invalid_pod_attrs,
                    "fixed_spp_tiers":  fixed_spp_tiers,
                    "output_bytes":     output_bytes,
                    "skipped_bytes":    skipped_bytes,
                    "base_name":        os.path.splitext(goal_builder_file.name)[0],
                    "collection_info":  collection_info,
                }

            except Exception as exc:
                st.session_state.spp_result = {"error": str(exc)}

    result = st.session_state.get("spp_result")

    if result:
        st.divider()

        if result.get("error"):
            st.error(f"**Error:** {result['error']}")
        else:
            if result["collection_info"]:
                with st.expander(
                    f"State: **{result['state']}** — {len(result['collection_info'])} collection ID(s) applied",
                    expanded=False,
                ):
                    for line in result["collection_info"]:
                        st.text(line)
            else:
                st.info("`salesforce_collection_ids` will be blank — no collections were mapped.")

            c1, c2, c3 = st.columns(3)
            c1.metric("Trackers", result["total_trackers"])
            c2.metric("PTGs", result["total_ptgs"])
            c3.metric("Skipped rows", len(result["skipped"]))

            if result["skipped"]:
                st.warning(f"⚠️ {len(result['skipped'])} row(s) were skipped — review before uploading.")
                with st.expander("View skipped rows"):
                    for entry in result["skipped"]:
                        goal_group = entry.get("goal_group") or ""
                        st.markdown(
                            f"**Row {entry['row_num']}** &nbsp;·&nbsp; "
                            f"`{goal_group}` &nbsp;·&nbsp; {entry['reason']}"
                        )
            else:
                st.success("✅ All rows processed — no skipped rows.")

            if result.get("duplicate_names"):
                st.warning(
                    f"⚠️ {len(result['duplicate_names'])} PTG name(s) repeat within the same Tracker — "
                    "LPM may treat them as one on import."
                )
                with st.expander("View repeated PTG names"):
                    for d in result["duplicate_names"]:
                        st.markdown(
                            f"Tracker `{d['tracker']}` · PTG `{d['ptg_name']}` · source rows: {d['row_nums']}"
                        )

            if result.get("anchor_flex_issues"):
                allowed_str = " / ".join(f"{a} Anchor / {f} Flex" for a, f in sorted(gen.ANCHOR_FLEX_ALLOWED))
                st.warning(
                    f"⚠️ {len(result['anchor_flex_issues'])} Goal Group(s) have an Anchor/Flex combo "
                    f"that doesn't match any allowed split ({allowed_str})."
                )
                with st.expander("View Anchor/Flex issues"):
                    for issue in result["anchor_flex_issues"]:
                        st.markdown(f"`{issue['goal_group']}`: {issue['anchor']} Anchor / {issue['flex']} Flex")

            if result.get("invalid_pod_attrs"):
                st.warning(
                    f"⚠️ {len(result['invalid_pod_attrs'])} row(s) have an invalid POD attribute — "
                    "kept in the CSV but left blank, needs review."
                )
                with st.expander("View invalid POD attributes"):
                    for entry in result["invalid_pod_attrs"]:
                        st.markdown(
                            f"**Row {entry['row_num']}** &nbsp;·&nbsp; "
                            f"`{entry['goal_group']}` &nbsp;·&nbsp; POD attribute: `{entry['value']}`"
                        )

            if result.get("fixed_spp_tiers"):
                st.warning(
                    f"⚠️ {len(result['fixed_spp_tiers'])} row(s) had a miscased SPP Tier (e.g. "
                    "`ANCHOR`/`FLEX` instead of `Anchor`/`Flex`) — auto-corrected in the CSV, but fix "
                    "the source template so it doesn't rely on this."
                )
                with st.expander("View auto-corrected SPP Tiers"):
                    for entry in result["fixed_spp_tiers"]:
                        st.markdown(
                            f"**Row {entry['row_num']}** &nbsp;·&nbsp; "
                            f"`{entry['goal_group']}` &nbsp;·&nbsp; `{entry['original']}` → `{entry['fixed']}`"
                        )

            st.divider()

            base = result["base_name"]
            st.download_button(
                label="⬇️  Download LPM Upload CSV",
                data=result["output_bytes"],
                file_name=f"{base}_lpm_upload.csv",
                mime="text/csv",
                use_container_width=True,
                key="spp_download_csv",
            )
            if result["skipped_bytes"]:
                st.download_button(
                    label="⬇️  Download Skipped Rows CSV",
                    data=result["skipped_bytes"],
                    file_name=f"{base}_skipped.csv",
                    mime="text/csv",
                    use_container_width=True,
                    key="spp_download_skipped",
                )


# ---------------------------------------------------------------------------
# Tab 1b: CR SAM SPP Generator
# ---------------------------------------------------------------------------

def render_sam_spp_tab():
    st.subheader("CR SAM SPP LPM Upload Generator")
    st.info("📌 Designed for use with the **CR SAM NextGen** goal file template.")
    st.caption(
        "Upload a CR SAM NextGen Goal File `.xlsx` or `.xlsm` (reads the **SPP Export** "
        "sheet — already laid out in Tracking Table column order), confirm "
        "the Collection ID mapping, and generate the LPM upload CSV. State is "
        "read from the sheet's Goal Group text (falls back to the filename "
        "if that's not found)."
    )

    sam_file = st.file_uploader(
        "CR SAM NextGen Goal File (.xlsx or .xlsm)",
        type=["xlsx", "xlsm"],
        key="sam_goal_file",
    )

    collection_file = st.file_uploader(
        "Override Collection Report (.xlsx) — optional",
        type=["xlsx"],
        help="Leave blank to use the bundled collection report.",
        key="sam_collection_file",
    )

    if "sam_last_file_name" not in st.session_state:
        st.session_state.sam_last_file_name = None

    if sam_file and sam_file.name != st.session_state.sam_last_file_name:
        st.session_state.sam_last_file_name = sam_file.name
        st.session_state.sam_goal_groups    = None
        st.session_state.sam_manual_mapping = {}
        st.session_state.sam_result         = None

    if sam_file:
        if st.session_state.get("sam_goal_groups") is None:
            with st.spinner("Reading SPP Export…"):
                st.session_state.sam_goal_groups = extract_sam_goal_groups(sam_file.getvalue(), sam_file.name)

        goal_groups = st.session_state.sam_goal_groups

        # State is read from the sheet's own Goal Group text (same source the
        # Generate step uses) — the filename alone (e.g. "MO_SAM_NextGen_...")
        # doesn't match derive_state_from_filename's expected pattern and
        # resolves to garbage, which silently zeroed out the collection list.
        state = ""
        for group in goal_groups:
            state = samgen.spp.derive_state_from_goal_group(group)
            if state:
                break
        state_source = "sheet's Goal Group text"
        if not state:
            state = gen.derive_state_from_filename(sam_file.name)
            state_source = "first word of the filename"

        if collection_file:
            coll_source = collection_file.getvalue()
            coll_source_label = f"Uploaded: {collection_file.name}"
        elif Path(BUNDLED_COLLECTION).is_file():
            coll_source = BUNDLED_COLLECTION
            coll_source_label = f"Bundled: {Path(BUNDLED_COLLECTION).name}"
        else:
            coll_source = None
            coll_source_label = "No collection report found"

        collections = get_state_collections(state, coll_source) if coll_source else {}
        st.caption(f"Collection report: {coll_source_label}")
        st.caption(f"State detected: {state} (read from the {state_source})")

        if goal_groups and collections:
            with st.expander("Collection ID Mapping", expanded=True):
                st.caption(
                    f"State: **{state}** — {len(collections)} collection(s) available. "
                    "Match each Goal Group to its Salesforce Collection ID."
                )
                st.caption(
                    "ℹ️ Collection IDs below are auto-matched by Goal Group name — "
                    "verify each one before generating. A blank **(none)** means no "
                    "match was found, not that no collection exists for that group."
                )
                options = ["(none)"] + list(collections.keys())
                manual_mapping = {}

                with st.container(height=400):
                    for group in goal_groups:
                        best = auto_match(group, state, collections)
                        default_idx = options.index(best) if best and best in options else 0
                        selected = st.selectbox(
                            group,
                            options,
                            index=default_idx,
                            key=f"sam_cmap_{group}",
                        )
                        if selected != "(none)":
                            manual_mapping[group.lower()] = collections[selected]

                st.session_state.sam_manual_mapping = manual_mapping

        elif goal_groups and not collections:
            st.info(
                f"State: **{state}** — no collections found in the collection report. "
                "`salesforce_collection_ids` will be blank."
            )

    generate_clicked = st.button(
        "Generate CSV",
        type="primary",
        disabled=(sam_file is None),
        use_container_width=True,
        key="sam_generate_button",
    )

    if generate_clicked and sam_file is not None:
        with st.spinner("Processing SPP Export…"):
            try:
                with tempfile.TemporaryDirectory() as tmpdir:
                    sam_path = os.path.join(tmpdir, sam_file.name)
                    with open(sam_path, "wb") as f:
                        f.write(sam_file.getvalue())

                    output_path  = os.path.join(tmpdir, "sam_lpm_upload.csv")
                    skipped_path = os.path.join(tmpdir, "sam_lpm_skipped.csv")

                    wb_for_fiscal = openpyxl.load_workbook(sam_path, read_only=True, data_only=True)
                    samgen.spp.INTERNAL_FISCAL_LOOKUP = samgen.spp.load_internal_fiscal_lookup(wb_for_fiscal)
                    state_from_sheet = ""
                    if samgen.SOURCE_SHEET_NAME in wb_for_fiscal.sheetnames:
                        tt = wb_for_fiscal[samgen.SOURCE_SHEET_NAME]
                        for (ggv,) in tt.iter_rows(min_row=2, max_col=1, values_only=True):
                            if ggv:
                                state_from_sheet = samgen.spp.derive_state_from_goal_group(str(ggv))
                                if state_from_sheet:
                                    break
                    wb_for_fiscal.close()

                    state = state_from_sheet or samgen.spp.derive_state_from_filename(sam_path)
                    samgen.spp.COLLECTION_LOOKUP = st.session_state.get("sam_manual_mapping", {})
                    samgen.spp.CURRENT_STATE = state

                    fiscal_path = _APP_DIR / "Supplier Fiscal Start Month.xlsx"
                    samgen.spp.FISCAL_LOOKUP = (
                        samgen.spp.load_fiscal_lookup(str(fiscal_path)) if fiscal_path.is_file() else {}
                    )

                    records, skipped, header_row, fixed_spp_tiers = samgen.load_sam_spp_export(sam_path)
                    if not records:
                        raise ValueError(f"No valid records found in the '{samgen.SOURCE_SHEET_NAME}' sheet after filtering.")

                    order, groups = samgen.spp.group_records(records)
                    total_trackers, total_ptgs = samgen.spp.generate_output(order, groups, output_path)
                    duplicate_names = samgen.spp.find_duplicate_ptg_names(order, groups)
                    anchor_flex_issues = samgen.spp.find_anchor_flex_issues(records)

                    if skipped:
                        samgen.spp.write_skipped_csv(skipped_path, skipped, header_row)

                    with open(output_path, "rb") as f:
                        output_bytes = f.read()

                    skipped_bytes = None
                    if skipped and os.path.exists(skipped_path):
                        with open(skipped_path, "rb") as f:
                            skipped_bytes = f.read()

                    collection_info = [
                        f"{group}  →  {cid}"
                        for group, cid in sorted(samgen.spp.COLLECTION_LOOKUP.items())
                    ]

                st.session_state.sam_result = {
                    "error":            None,
                    "state":            state,
                    "total_trackers":   total_trackers,
                    "total_ptgs":       total_ptgs,
                    "skipped":          skipped,
                    "duplicate_names":  duplicate_names,
                    "anchor_flex_issues": anchor_flex_issues,
                    "fixed_spp_tiers":  fixed_spp_tiers,
                    "output_bytes":     output_bytes,
                    "skipped_bytes":    skipped_bytes,
                    "base_name":        os.path.splitext(sam_file.name)[0],
                    "collection_info":  collection_info,
                }

            except Exception as exc:
                st.session_state.sam_result = {"error": str(exc)}

    result = st.session_state.get("sam_result")

    if result:
        st.divider()

        if result.get("error"):
            st.error(f"**Error:** {result['error']}")
        else:
            if result["collection_info"]:
                with st.expander(
                    f"State: **{result['state']}** — {len(result['collection_info'])} collection ID(s) applied",
                    expanded=False,
                ):
                    for line in result["collection_info"]:
                        st.text(line)
            else:
                st.info("`salesforce_collection_ids` will be blank — no collections were mapped.")

            c1, c2, c3 = st.columns(3)
            c1.metric("Trackers", result["total_trackers"])
            c2.metric("PTGs", result["total_ptgs"])
            c3.metric("Skipped rows", len(result["skipped"]))

            if result["skipped"]:
                st.warning(f"⚠️ {len(result['skipped'])} row(s) were skipped — review before uploading.")
                with st.expander("View skipped rows"):
                    for entry in result["skipped"]:
                        goal_group = (entry["raw_row"][0] or "") if entry["raw_row"] else ""
                        st.markdown(
                            f"**Row {entry['row_num']}** &nbsp;·&nbsp; "
                            f"`{goal_group}` &nbsp;·&nbsp; {entry['reason']}"
                        )
            else:
                st.success("✅ All rows processed — no skipped rows.")

            if result.get("duplicate_names"):
                st.warning(
                    f"⚠️ {len(result['duplicate_names'])} PTG name(s) repeat within the same Tracker — "
                    "LPM may treat them as one on import."
                )
                with st.expander("View repeated PTG names"):
                    for d in result["duplicate_names"]:
                        st.markdown(
                            f"Tracker `{d['tracker']}` · PTG `{d['ptg_name']}` · source rows: {d['row_nums']}"
                        )

            if result.get("anchor_flex_issues"):
                allowed_str = " / ".join(f"{a} Anchor / {f} Flex" for a, f in sorted(gen.ANCHOR_FLEX_ALLOWED))
                st.warning(
                    f"⚠️ {len(result['anchor_flex_issues'])} Goal Group(s) have an Anchor/Flex combo "
                    f"that doesn't match any allowed split ({allowed_str})."
                )
                with st.expander("View Anchor/Flex issues"):
                    for issue in result["anchor_flex_issues"]:
                        st.markdown(f"`{issue['goal_group']}`: {issue['anchor']} Anchor / {issue['flex']} Flex")

            if result.get("fixed_spp_tiers"):
                st.warning(
                    f"⚠️ {len(result['fixed_spp_tiers'])} row(s) had a miscased SPP Tier (e.g. "
                    "`ANCHOR`/`FLEX` instead of `Anchor`/`Flex`) — auto-corrected in the CSV, but fix "
                    "the source template so it doesn't rely on this."
                )
                with st.expander("View auto-corrected SPP Tiers"):
                    for entry in result["fixed_spp_tiers"]:
                        st.markdown(
                            f"**Row {entry['row_num']}** &nbsp;·&nbsp; "
                            f"`{entry['goal_group']}` &nbsp;·&nbsp; `{entry['original']}` → `{entry['fixed']}`"
                        )

            st.divider()

            base = result["base_name"]
            st.download_button(
                label="⬇️  Download LPM Upload CSV",
                data=result["output_bytes"],
                file_name=f"{base}_lpm_upload.csv",
                mime="text/csv",
                use_container_width=True,
                key="sam_download_csv",
            )
            if result["skipped_bytes"]:
                st.download_button(
                    label="⬇️  Download Skipped Rows CSV",
                    data=result["skipped_bytes"],
                    file_name=f"{base}_skipped.csv",
                    mime="text/csv",
                    use_container_width=True,
                    key="sam_download_skipped",
                )


# ---------------------------------------------------------------------------
# Tab 2: NY Uploader
# ---------------------------------------------------------------------------

def render_sod_tab():
    st.subheader("NY Uploader")
    st.caption(
        "Upload a NY Monthly Quota Planner `.xlsb` file (the GOAL SHEET tab), "
        "confirm the Collection ID mapping, and generate the LPM upload CSV. "
        "Handles both NY Metro Quota (Division starts with **NYM**) and "
        "NY Upstate SPP (Division starts with **NYU**, Anchor/Flex from "
        "Must Make) from the same file."
    )

    sod_file = st.file_uploader(
        "NY Goal Sheet (.xlsb)",
        type=["xlsb"],
        key="sod_goal_sheet_file",
    )

    collection_file = st.file_uploader(
        "Override Collection Report (.xlsx) — optional",
        type=["xlsx"],
        help="Leave blank to use the bundled collection report.",
        key="sod_collection_file",
    )

    if "sod_last_file_name" not in st.session_state:
        st.session_state.sod_last_file_name = None

    if sod_file and sod_file.name != st.session_state.sod_last_file_name:
        st.session_state.sod_last_file_name = sod_file.name
        st.session_state.sod_loaded         = None
        st.session_state.sod_manual_mapping = {}
        st.session_state.sod_result         = None

    if sod_file:
        if collection_file:
            coll_source = collection_file.getvalue()
            coll_source_label = f"Uploaded: {collection_file.name}"
        elif Path(BUNDLED_COLLECTION).is_file():
            coll_source = BUNDLED_COLLECTION
            coll_source_label = f"Bundled: {Path(BUNDLED_COLLECTION).name}"
        else:
            coll_source = None
            coll_source_label = "No collection report found"

        collections = get_state_collections("NY", coll_source) if coll_source else {}
        st.caption(f"Collection report: {coll_source_label}")

        if st.session_state.get("sod_loaded") is None:
            with st.spinner("Reading GOAL SHEET…"):
                st.session_state.sod_loaded = load_sod_goal_sheet(sod_file.getvalue())

        sod_records, sod_skipped, sod_unsold_warnings, sod_anchor_year, sod_anchor_month = st.session_state.sod_loaded
        divisions = sod_divisions_from_records(sod_records)

        if divisions and collections:
            with st.expander("Collection ID Mapping", expanded=True):
                st.caption(
                    f"State: **NY** — {len(collections)} collection(s) available. "
                    "Match each Division to its Salesforce Collection ID."
                )
                st.caption(
                    "ℹ️ Collection IDs below are auto-matched by Division name — "
                    "verify each one before generating. A blank **(none)** means no "
                    "match was found, not that no collection exists for that division."
                )
                options = ["(none)"] + list(collections.keys())
                manual_mapping = {}

                with st.container(height=400):
                    for division in divisions:
                        best = None
                        for cname in collections:
                            if cname.lower() == division.lower():
                                best = cname
                                break
                        default_idx = options.index(best) if best and best in options else 0
                        selected = st.selectbox(
                            division,
                            options,
                            index=default_idx,
                            key=f"sod_cmap_{division}",
                        )
                        if selected != "(none)":
                            manual_mapping[division.lower()] = collections[selected]

                st.session_state.sod_manual_mapping = manual_mapping

        elif divisions and not collections:
            st.info(
                "State: **NY** — no collections found in the collection report. "
                "`salesforce_collection_ids` will be blank."
            )

    generate_clicked = st.button(
        "Generate CSV",
        type="primary",
        disabled=(sod_file is None),
        use_container_width=True,
        key="sod_generate_button",
    )

    if generate_clicked and sod_file is not None:
        with st.spinner("Processing GOAL SHEET…"):
            try:
                with tempfile.TemporaryDirectory() as tmpdir:
                    output_path  = os.path.join(tmpdir, "sod_upload.csv")
                    skipped_path = os.path.join(tmpdir, "sod_skipped.csv")

                    sodgen.spp.COLLECTION_LOOKUP = st.session_state.get("sod_manual_mapping", {})

                    records, skipped, unsold_warnings, anchor_year, anchor_month = st.session_state.sod_loaded
                    if not records:
                        raise ValueError("No valid records found in the GOAL SHEET after filtering.")

                    order, groups = sodgen.group_records(records)
                    total_trackers, total_ptgs = sodgen.generate_output(order, groups, output_path, anchor_year, anchor_month)
                    duplicate_names = sodgen.find_duplicate_ptg_names(order, groups)

                    if skipped:
                        sodgen.write_skipped_csv(skipped_path, skipped)

                    with open(output_path, "rb") as f:
                        output_bytes = f.read()

                    skipped_bytes = None
                    if skipped and os.path.exists(skipped_path):
                        with open(skipped_path, "rb") as f:
                            skipped_bytes = f.read()

                    collection_info = [
                        f"{division}  →  {cid}"
                        for division, cid in sorted(sodgen.spp.COLLECTION_LOOKUP.items())
                    ]

                st.session_state.sod_result = {
                    "error":           None,
                    "anchor_year":     anchor_year,
                    "anchor_month":    anchor_month,
                    "total_trackers":  total_trackers,
                    "total_ptgs":      total_ptgs,
                    "skipped":         skipped,
                    "duplicate_names": duplicate_names,
                    "unsold_warnings": unsold_warnings,
                    "output_bytes":    output_bytes,
                    "skipped_bytes":   skipped_bytes,
                    "base_name":       os.path.splitext(sod_file.name)[0],
                    "collection_info": collection_info,
                }

            except Exception as exc:
                st.session_state.sod_result = {"error": str(exc)}

    result = st.session_state.get("sod_result")

    if result:
        st.divider()

        if result.get("error"):
            st.error(f"**Error:** {result['error']}")
        else:
            st.caption(f"Anchor: year={result['anchor_year']} month={result['anchor_month']}")

            if result.get("collection_info"):
                with st.expander(
                    f"{len(result['collection_info'])} collection ID(s) applied",
                    expanded=False,
                ):
                    for line in result["collection_info"]:
                        st.text(line)
            else:
                st.info("`salesforce_collection_ids` will be blank — no collections were mapped.")

            c1, c2, c3 = st.columns(3)
            c1.metric("Trackers", result["total_trackers"])
            c2.metric("PTGs", result["total_ptgs"])
            c3.metric("Skipped rows", len(result["skipped"]))

            if result["skipped"]:
                st.warning(f"⚠️ {len(result['skipped'])} row(s) were skipped — review before uploading.")
                with st.expander("View skipped rows"):
                    for entry in result["skipped"]:
                        st.markdown(f"**Row {entry['row_num']}** &nbsp;·&nbsp; {entry['reason']}")
            else:
                st.success("✅ All rows processed — no skipped rows.")

            if result.get("duplicate_names"):
                st.warning(
                    f"⚠️ {len(result['duplicate_names'])} Goal Name(s) repeat within the same Tracker — "
                    "LPM may treat them as one on import."
                )
                with st.expander("View repeated Goal Names"):
                    for d in result["duplicate_names"]:
                        st.markdown(
                            f"Tracker `{d['tracker']}` · Goal Name `{d['ptg_name']}` · source rows: {d['row_nums']}"
                        )

            if result.get("unsold_warnings"):
                st.warning(
                    f"⚠️ {len(result['unsold_warnings'])} row(s) had an Unsold period overlapping "
                    "Tracking Start — Unsold End was auto-corrected, verify at the source."
                )
                with st.expander("View corrected Unsold periods"):
                    for w in result["unsold_warnings"]:
                        st.markdown(f"**Row {w['row_num']}** &nbsp;·&nbsp; {w['reason']}")

            st.divider()

            base = result["base_name"]
            st.download_button(
                label="⬇️  Download SOD Upload CSV",
                data=result["output_bytes"],
                file_name=f"{base}_sod_upload.csv",
                mime="text/csv",
                use_container_width=True,
                key="sod_download_csv",
            )
            if result["skipped_bytes"]:
                st.download_button(
                    label="⬇️  Download Skipped Rows CSV",
                    data=result["skipped_bytes"],
                    file_name=f"{base}_skipped.csv",
                    mime="text/csv",
                    use_container_width=True,
                    key="sod_download_skipped",
                )


# ---------------------------------------------------------------------------
# Tab 2b: CA Union Quota Generator
# ---------------------------------------------------------------------------

def render_ca_quota_tab():
    st.subheader("CA Union Quota LPM Upload Generator")
    st.info("📌 Designed for use with the **California Quota Input Form** template.")
    st.caption(
        "Upload a filled-out CA Quota Input Form `.xlsb` file. Every tab that "
        "looks like a quota data tab (any name — \"Quota\", \"SCA Off\", "
        "\"Full Book BDM\", etc.) is read automatically. Unlike SPP/NY SOD, "
        "each product/brand row here becomes its own Tracker, since goal "
        "type, UOM, and basis flag can all vary row-by-row even on one tab."
    )

    ca_file = st.file_uploader(
        "CA Quota Input Form (.xlsb)",
        type=["xlsb"],
        key="ca_quota_file",
    )

    collection_file = st.file_uploader(
        "Override Collection Report (.xlsx) — optional",
        type=["xlsx"],
        help="Leave blank to use the bundled collection report.",
        key="ca_collection_file",
    )

    if "ca_last_file_name" not in st.session_state:
        st.session_state.ca_last_file_name = None

    if ca_file and ca_file.name != st.session_state.ca_last_file_name:
        st.session_state.ca_last_file_name = ca_file.name
        st.session_state.ca_tabs           = None
        st.session_state.ca_manual_mapping = {}
        st.session_state.ca_result         = None

    if ca_file:
        if collection_file:
            coll_source = collection_file.getvalue()
            coll_source_label = f"Uploaded: {collection_file.name}"
        elif Path(BUNDLED_COLLECTION).is_file():
            coll_source = BUNDLED_COLLECTION
            coll_source_label = f"Bundled: {Path(BUNDLED_COLLECTION).name}"
        else:
            coll_source = None
            coll_source_label = "No collection report found"

        collections = get_state_collections("CA", coll_source) if coll_source else {}
        st.caption(f"Collection report: {coll_source_label}")

        if st.session_state.get("ca_tabs") is None:
            with st.spinner("Scanning workbook for quota tabs…"):
                with tempfile.NamedTemporaryFile(suffix=".xlsb", delete=False) as f:
                    f.write(ca_file.getvalue())
                    tmp = f.name
                try:
                    st.session_state.ca_tabs = cagen.extract_goal_groups(tmp)
                finally:
                    os.unlink(tmp)

        ca_tabs = st.session_state.ca_tabs

        if ca_tabs and collections:
            with st.expander("Collection ID Mapping", expanded=True):
                st.caption(
                    f"State: **CA** — {len(collections)} collection(s) available. "
                    "Match each quota tab to its Salesforce Collection ID."
                )
                st.caption(
                    "ℹ️ Tab names (e.g. \"SCA Off\", \"Full Book BDM\") rarely match "
                    "a Salesforce collection name exactly — auto-match is a best "
                    "guess. Verify each one before generating. A blank **(none)** "
                    "means no match was found, not that no collection exists."
                )
                options = ["(none)"] + list(collections.keys())
                manual_mapping = {}

                with st.container(height=400):
                    for tab_name in ca_tabs:
                        best = gen_auto_match_ca(tab_name, collections)
                        default_idx = options.index(best) if best and best in options else 0
                        selected = st.selectbox(
                            tab_name,
                            options,
                            index=default_idx,
                            key=f"ca_cmap_{tab_name}",
                        )
                        if selected != "(none)":
                            manual_mapping[tab_name.lower()] = collections[selected]

                st.session_state.ca_manual_mapping = manual_mapping

        elif ca_tabs and not collections:
            st.info("No CA collections found in the collection report. `salesforce_collection_ids` will be blank.")
        elif ca_file and not ca_tabs:
            st.warning("⚠️ No quota data tabs were recognized in this workbook.")

    generate_clicked = st.button(
        "Generate CSV",
        type="primary",
        disabled=(ca_file is None),
        use_container_width=True,
        key="ca_generate_button",
    )

    if generate_clicked and ca_file is not None:
        with st.spinner("Processing quota tabs…"):
            try:
                with tempfile.TemporaryDirectory() as tmpdir:
                    ca_path = os.path.join(tmpdir, ca_file.name)
                    with open(ca_path, "wb") as f:
                        f.write(ca_file.getvalue())

                    output_path  = os.path.join(tmpdir, "ca_quota_upload.csv")
                    skipped_path = os.path.join(tmpdir, "ca_quota_skipped.csv")

                    cagen.spp.COLLECTION_LOOKUP = st.session_state.get("ca_manual_mapping", {})

                    records, skipped, tab_names = cagen.load_workbook(ca_path)
                    if not records:
                        raise ValueError("No valid records found in any quota tab after filtering.")

                    order, groups = cagen.group_records(records)
                    total_trackers, total_ptgs = cagen.generate_output(order, groups, output_path)
                    duplicate_names = cagen.find_duplicate_ptg_names(order, groups)

                    if skipped:
                        cagen.write_skipped_csv(skipped_path, skipped)

                    with open(output_path, "rb") as f:
                        output_bytes = f.read()

                    skipped_bytes = None
                    if skipped and os.path.exists(skipped_path):
                        with open(skipped_path, "rb") as f:
                            skipped_bytes = f.read()

                st.session_state.ca_result = {
                    "error":           None,
                    "tab_names":       tab_names,
                    "total_trackers":  total_trackers,
                    "total_ptgs":      total_ptgs,
                    "skipped":         skipped,
                    "duplicate_names": duplicate_names,
                    "output_bytes":    output_bytes,
                    "skipped_bytes":   skipped_bytes,
                    "base_name":       os.path.splitext(ca_file.name)[0],
                }

            except Exception as exc:
                st.session_state.ca_result = {"error": str(exc)}

    result = st.session_state.get("ca_result")

    if result:
        st.divider()

        if result.get("error"):
            st.error(f"**Error:** {result['error']}")
        else:
            st.caption(f"Quota tabs read: {result['tab_names']}")

            c1, c2, c3 = st.columns(3)
            c1.metric("Trackers", result["total_trackers"])
            c2.metric("PTGs", result["total_ptgs"])
            c3.metric("Skipped rows/tabs", len(result["skipped"]))

            if result["skipped"]:
                st.warning(f"⚠️ {len(result['skipped'])} row(s)/tab(s) were skipped — review before uploading.")
                with st.expander("View skipped rows"):
                    for entry in result["skipped"]:
                        st.markdown(f"**Row {entry['row_num']}** &nbsp;·&nbsp; {entry['reason']}")
            else:
                st.success("✅ All rows processed — no skipped rows.")

            if result.get("duplicate_names"):
                st.warning(
                    f"⚠️ {len(result['duplicate_names'])} goal name(s) repeat within the same tab."
                )
                with st.expander("View repeated goal names"):
                    for d in result["duplicate_names"]:
                        st.markdown(
                            f"Tab `{d['tracker']}` · Goal Name `{d['ptg_name']}` · source rows: {d['row_nums']}"
                        )

            st.divider()

            base = result["base_name"]
            st.download_button(
                label="⬇️  Download CA Quota Upload CSV",
                data=result["output_bytes"],
                file_name=f"{base}_ca_quota_upload.csv",
                mime="text/csv",
                use_container_width=True,
                key="ca_download_csv",
            )
            if result["skipped_bytes"]:
                st.download_button(
                    label="⬇️  Download Skipped Rows CSV",
                    data=result["skipped_bytes"],
                    file_name=f"{base}_skipped.csv",
                    mime="text/csv",
                    use_container_width=True,
                    key="ca_download_skipped",
                )


def gen_auto_match_ca(tab_name, collections):
    """Best-effort auto-match for a CA quota tab name against the CA
    Salesforce collection names (which use a 'CI - CA - INC - ...' prefix
    convention, unlike SPP's 'CI - SPP - <ST> - ...'). Falls back to None —
    the dropdown always lets a human pick the right one."""
    candidates = [tab_name, f"CI - CA - INC - {tab_name}"]
    for candidate in candidates:
        for cname in collections:
            if cname.lower() == candidate.lower():
                return cname
    return None


# ---------------------------------------------------------------------------
# Tab 3: NY SOD Revision Recap
# ---------------------------------------------------------------------------

def render_recap_tab():
    st.subheader("NY SOD Revision Recap")
    st.caption(
        "Upload the earlier INPUT/draft version and the later FINAL/revised version "
        "of a NY Monthly Quota Planner `.xlsb` file to see exactly what changed, "
        "was added, or was removed — no need to eyeball the green highlighting by hand. "
        "NY SOD-specific: this is keyed to the GOAL SHEET column layout and won't work "
        "against the SPP Goal Builder's Tracking Table."
    )

    col_a, col_b = st.columns(2)
    with col_a:
        input_file = st.file_uploader("INPUT / draft (.xlsb)", type=["xlsb"], key="recap_input_file")
    with col_b:
        final_file = st.file_uploader("FINAL / revised (.xlsb)", type=["xlsb"], key="recap_final_file")

    compare_clicked = st.button(
        "Compare",
        type="primary",
        disabled=(input_file is None or final_file is None),
        use_container_width=True,
        key="recap_compare_button",
    )

    if compare_clicked and input_file is not None and final_file is not None:
        with st.spinner("Comparing GOAL SHEET tabs…"):
            try:
                with tempfile.TemporaryDirectory() as tmpdir:
                    input_path = os.path.join(tmpdir, input_file.name)
                    final_path = os.path.join(tmpdir, final_file.name)
                    with open(input_path, "wb") as f:
                        f.write(input_file.getvalue())
                    with open(final_path, "wb") as f:
                        f.write(final_file.getvalue())

                    input_rows = recap.load_rows(input_path)
                    final_rows = recap.load_rows(final_path)
                    changes = recap.diff_rows(input_rows, final_rows)

                    output_path = os.path.join(tmpdir, "revision_recap.csv")
                    recap.write_recap_csv(changes, output_path)
                    with open(output_path, "rb") as f:
                        output_bytes = f.read()

                st.session_state.recap_result = {
                    "error":        None,
                    "changes":      changes,
                    "output_bytes": output_bytes,
                    "base_name":    os.path.splitext(final_file.name)[0],
                }

            except Exception as exc:
                st.session_state.recap_result = {"error": str(exc)}

    result = st.session_state.get("recap_result")

    if result:
        st.divider()

        if result.get("error"):
            st.error(f"**Error:** {result['error']}")
        else:
            changes = result["changes"]
            added    = [c for c in changes if c["Change Type"] == "Added"]
            removed  = [c for c in changes if c["Change Type"] == "Removed"]
            modified = [c for c in changes if c["Change Type"] == "Modified"]

            c1, c2, c3 = st.columns(3)
            c1.metric("Modified", len(modified))
            c2.metric("Added", len(added))
            c3.metric("Removed", len(removed))

            if changes:
                st.dataframe(changes, use_container_width=True, hide_index=True)
            else:
                st.success("✅ No differences found.")

            st.divider()

            base = result["base_name"]
            st.download_button(
                label="⬇️  Download Revision Recap CSV",
                data=result["output_bytes"],
                file_name=f"{base}_revision_recap.csv",
                mime="text/csv",
                use_container_width=True,
                key="recap_download_csv",
            )


# ---------------------------------------------------------------------------
# Tab 4: SPP Template Checker
# ---------------------------------------------------------------------------

_SEVERITY_ICON = {"warning": "⚠️", "info": "ℹ️"}


def render_checker_tab():
    st.subheader("SPP Template Checker")
    st.caption(
        "Upload a Goal Builder `.xlsm` and scan its Tracking Table for data-entry "
        "problems — missing/blank end dates, duplicated or concatenated text, "
        "Supplier/Selection mismatches, non-numeric goals, header/column changes, "
        "silent skips, and Anchor/Flex ratio imbalance. Results can be exported as a "
        "CSV report. This never generates an LPM upload CSV and never blocks anything "
        "downstream — it's a heads-up before you run the actual generator."
    )

    check_file = st.file_uploader(
        "Goal Builder (.xlsm)",
        type=["xlsm"],
        key="checker_goal_builder_file",
    )

    check_clicked = st.button(
        "Check Template",
        type="primary",
        disabled=(check_file is None),
        use_container_width=True,
        key="checker_run_button",
    )

    if check_clicked and check_file is not None:
        with st.spinner("Scanning Tracking Table…"):
            try:
                with tempfile.TemporaryDirectory() as tmpdir:
                    gb_path = os.path.join(tmpdir, check_file.name)
                    with open(gb_path, "wb") as f:
                        f.write(check_file.getvalue())
                    flags, header_issues, row_count = checker.check_tracking_table(gb_path)

                    report_path = os.path.join(tmpdir, "report.csv")
                    checker.write_report_csv(report_path, flags, header_issues, check_file.name)
                    with open(report_path, "rb") as f:
                        report_bytes = f.read()

                st.session_state.checker_result = {
                    "error": None,
                    "flags": flags,
                    "header_issues": header_issues,
                    "row_count": row_count,
                    "report_bytes": report_bytes,
                    "base_name": os.path.splitext(check_file.name)[0],
                }
            except Exception as exc:
                st.session_state.checker_result = {"error": str(exc)}

    result = st.session_state.get("checker_result")

    if result:
        st.divider()

        if result.get("error"):
            st.error(f"**Error:** {result['error']}")
        else:
            st.caption(f"Checked {result['row_count']} row(s).")

            if result["header_issues"]:
                st.error(f"🛑 {len(result['header_issues'])} header/column issue(s) — the template structure itself has changed.")
                with st.expander("View header issues", expanded=True):
                    for issue in result["header_issues"]:
                        st.markdown(f"- {issue}")

            flags = result["flags"]
            warnings = [f for f in flags if f["severity"] == "warning"]
            infos = [f for f in flags if f["severity"] == "info"]

            c1, c2 = st.columns(2)
            c1.metric("Warnings", len(warnings))
            c2.metric("Informational", len(infos))

            if result.get("report_bytes"):
                st.download_button(
                    label="⬇️  Download Report CSV",
                    data=result["report_bytes"],
                    file_name=f"{result['base_name']}_template_check.csv",
                    mime="text/csv",
                    use_container_width=True,
                    key="checker_download_report",
                )

            if not flags and not result["header_issues"]:
                st.success("✅ No issues found.")
            else:
                for f in warnings + infos:
                    where = f"Row {f['row_num']}" if f["row_num"] else "File-level"
                    icon = _SEVERITY_ICON.get(f["severity"], "")
                    st.markdown(f"{icon} **{where}** · `{f['category']}` — {f['message']}")


# ---------------------------------------------------------------------------
# Tab 5: SAM Template Checker
# ---------------------------------------------------------------------------

def render_sam_checker_tab():
    st.subheader("SAM Template Checker")
    st.caption(
        "Upload a CR SAM NextGen Goal File `.xlsx` or `.xlsm` and scan its SPP Export sheet "
        "for data-entry problems — missing/blank end dates, duplicated or "
        "concatenated text, non-numeric goals, header/column changes, "
        "unrecognized Distribution Qualifier units, silent skips, and Anchor/Flex "
        "ratio imbalance. Results can be exported as a CSV report. This never "
        "generates an LPM upload CSV and never blocks anything downstream — it's "
        "a heads-up before you run the CR SAM SPP Generator."
    )

    sam_check_file = st.file_uploader(
        "CR SAM NextGen Goal File (.xlsx or .xlsm)",
        type=["xlsx", "xlsm"],
        key="sam_checker_goal_file",
    )

    sam_check_clicked = st.button(
        "Check Template",
        type="primary",
        disabled=(sam_check_file is None),
        use_container_width=True,
        key="sam_checker_run_button",
    )

    if sam_check_clicked and sam_check_file is not None:
        with st.spinner("Scanning SPP Export…"):
            try:
                with tempfile.TemporaryDirectory() as tmpdir:
                    sam_path = os.path.join(tmpdir, sam_check_file.name)
                    with open(sam_path, "wb") as f:
                        f.write(sam_check_file.getvalue())
                    flags, header_issues, row_count = sam_checker.check_tracking_table(sam_path)

                    report_path = os.path.join(tmpdir, "report.csv")
                    sam_checker.write_report_csv(report_path, flags, header_issues, sam_check_file.name)
                    with open(report_path, "rb") as f:
                        report_bytes = f.read()

                st.session_state.sam_checker_result = {
                    "error": None,
                    "flags": flags,
                    "header_issues": header_issues,
                    "row_count": row_count,
                    "report_bytes": report_bytes,
                    "base_name": os.path.splitext(sam_check_file.name)[0],
                }
            except Exception as exc:
                st.session_state.sam_checker_result = {"error": str(exc)}

    result = st.session_state.get("sam_checker_result")

    if result:
        st.divider()

        if result.get("error"):
            st.error(f"**Error:** {result['error']}")
        else:
            st.caption(f"Checked {result['row_count']} row(s).")

            if result["header_issues"]:
                st.error(f"🛑 {len(result['header_issues'])} header/column issue(s) — the template structure itself has changed.")
                with st.expander("View header issues", expanded=True):
                    for issue in result["header_issues"]:
                        st.markdown(f"- {issue}")

            flags = result["flags"]
            warnings = [f for f in flags if f["severity"] == "warning"]
            infos = [f for f in flags if f["severity"] == "info"]

            c1, c2 = st.columns(2)
            c1.metric("Warnings", len(warnings))
            c2.metric("Informational", len(infos))

            if result.get("report_bytes"):
                st.download_button(
                    label="⬇️  Download Report CSV",
                    data=result["report_bytes"],
                    file_name=f"{result['base_name']}_template_check.csv",
                    mime="text/csv",
                    use_container_width=True,
                    key="sam_checker_download_report",
                )

            if not flags and not result["header_issues"]:
                st.success("✅ No issues found.")
            else:
                for f in warnings + infos:
                    where = f"Row {f['row_num']}" if f["row_num"] else "File-level"
                    icon = _SEVERITY_ICON.get(f["severity"], "")
                    st.markdown(f"{icon} **{where}** · `{f['category']}` — {f['message']}")


# ---------------------------------------------------------------------------
# Sidebar
# ---------------------------------------------------------------------------
with st.sidebar:
    if CI_LOGO.is_file():
        st.image(str(CI_LOGO), use_container_width=True)
    st.header("LPM Upload Generator")
    st.markdown("""
Seven tools, one app (start with the **How To** tab):
- **SPP Generator** — SPP Goal Builder `.xlsm` → LPM upload CSV
- **CR SAM SPP Generator** — CR SAM NextGen Goal File `.xlsx`/`.xlsm` (SPP Export sheet) → LPM upload CSV
- **NY Uploader** — NY Monthly Quota Planner `.xlsb` (NYM Quota + NYU SPP) → LPM upload CSV
- **CA Union Quota Generator** — CA Quota Input Form `.xlsb` → LPM upload CSV
- **NY SOD Revision Recap** — diff an INPUT vs FINAL NY SOD file
- **SPP Template Checker** — scan a Goal Builder for data-entry problems before generating
- **SAM Template Checker** — scan a CR SAM NextGen Goal File for data-entry problems before generating

The **LPM Collection Report** is bundled automatically for all generators.
""")
    st.divider()
    st.caption("LPM Upload Generator · Southern Glazer's")

# ---------------------------------------------------------------------------
# Tabs
# ---------------------------------------------------------------------------
st.title("LPM Upload Generator")

tab_howto, tab_spp, tab_sam, tab_sod, tab_ca, tab_recap, tab_checker, tab_sam_checker = st.tabs(
    ["How To", "SPP Generator", "CR SAM SPP Generator", "NY Uploader", "CA Union Quota Generator", "NY SOD Revision Recap", "SPP Template Checker", "SAM Template Checker"]
)

with tab_howto:
    render_howto_tab()

with tab_spp:
    render_spp_tab()

with tab_sam:
    render_sam_spp_tab()

with tab_sod:
    render_sod_tab()

with tab_ca:
    render_ca_quota_tab()

with tab_checker:
    render_checker_tab()

with tab_recap:
    render_recap_tab()

with tab_sam_checker:
    render_sam_checker_tab()
