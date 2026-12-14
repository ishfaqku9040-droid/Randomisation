import io
import traceback
import streamlit as st
import pandas as pd
import base64
import time
from fpdf import FPDF

# --- PAGE CONFIGURATION ---
st.set_page_config(page_title="Excel Randomiser Pro", page_icon="🎲", layout="wide")


def normalize_zone(val):
    """Normalizes zone strings for case-insensitive matching."""
    return str(val).strip().lower()


def get_unique_zones(series):
    """Returns sorted unique non-empty normalized zone keys and their display labels."""
    labels_by_key = {}
    for raw_val in series.dropna():
        cleaned = str(raw_val).strip()
        if not cleaned or cleaned.lower() == "nan":
            continue
        key = cleaned.lower()
        if key not in labels_by_key:
            labels_by_key[key] = cleaned
    return {k: labels_by_key[k] for k in sorted(labels_by_key.keys())}


def clean_dataframe_for_arrow(df):
    """
    Cleans DOB and other mixed-type object columns to prevent PyArrow / Streamlit
    conversion errors (e.g., str vs int in DOB).

    Returns:
        tuple[pd.DataFrame, list]: (cleaned_df, list_of_invalid_dob_values)
    """
    cleaned_df = df.copy()
    bad_dob_values = []

    # Find DOB column (case-insensitive match, e.g. 'DOB', 'dob', 'Dob')
    dob_col = next((c for c in cleaned_df.columns if str(c).strip().lower() == "dob"), None)

    if dob_col is not None:
        raw_dob = cleaned_df[dob_col]

        # 1. Parse valid dates with errors="coerce"
        parsed_dob = pd.to_datetime(raw_dob, errors="coerce", dayfirst=True)

        # 2. Inspect bad/unparseable values (non-null entries that failed date parsing)
        non_date_mask = parsed_dob.isna() & raw_dob.notna() & (raw_dob.astype(str).str.strip() != "")
        if non_date_mask.any():
            bad_dob_values = raw_dob[non_date_mask].astype(str).unique().tolist()

        # 3. Format valid dates as clean YYYY-MM-DD strings, and preserve raw text/empty for non-dates
        formatted_dob = parsed_dob.dt.strftime("%Y-%m-%d")
        fallback_text = raw_dob.fillna("").astype(str).str.strip()
        cleaned_df[dob_col] = formatted_dob.fillna(fallback_text).astype(str)

    # Ensure no other mixed-type object column triggers PyArrow int/str conflicts
    for col in cleaned_df.columns:
        if cleaned_df[col].dtype == "object":
            cleaned_df[col] = cleaned_df[col].fillna("").astype(str)

    return cleaned_df, bad_dob_values


def is_zone_eligible(
    emp_zone,
    ctr_zone,
    apply_constraint,
    zone_condition,
    custom_zone_map=None,
):
    """
    Checks whether an employee's zone satisfies the active zone rule:
    - If apply_constraint is True:
        - "Equal": emp_zone == ctr_zone
        - "Not Equal": emp_zone != ctr_zone
    - If apply_constraint is False:
        - Uses user-selected allowed employee zones for ctr_zone from custom_zone_map
          (if any are chosen for that centre zone; if empty, allows all employee zones).
    """
    if apply_constraint:
        if zone_condition == "Equal":
            return emp_zone == ctr_zone
        return emp_zone != ctr_zone

    if custom_zone_map:
        allowed_emp_zones = custom_zone_map.get(ctr_zone, set())
        if allowed_emp_zones:
            return emp_zone in allowed_emp_zones
    return True


# --- HELPER FUNCTIONS ---
def set_background(image_file):
    """Encodes an uploaded image to base64 and applies it as the app background."""
    encoded_string = base64.b64encode(image_file.read()).decode("utf-8")
    st.markdown(
        f"""
        <style>
        .stApp {{
            background-image: url("data:image/png;base64,{encoded_string}");
            background-size: cover;
            background-position: center;
            background-attachment: fixed;
        }}
        .block-container {{
            background-color: rgba(255, 255, 255, 0.92);
            padding: 2rem;
            border-radius: 15px;
            margin-top: 2rem;
            box-shadow: 0 4px 15px rgba(0, 0, 0, 0.2);
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )


def dataframe_to_excel(df, sheet_name="Sheet1"):
    """Converts a Pandas DataFrame into an Excel (.xlsx) byte stream."""
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name[:31])
    buffer.seek(0)
    return buffer.getvalue()


def dataframe_to_pdf(df, title):
    """Converts a Pandas DataFrame (including SNO if present) into a PDF byte stream."""
    pdf = FPDF(orientation="L", unit="mm", format="A4")
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 14)
    safe_title = str(title).encode("latin-1", "replace").decode("latin-1")
    pdf.cell(0, 10, safe_title, ln=True, align="C")
    pdf.ln(4)

    has_sno = "SNO" in df.columns
    sno_width = 16 if has_sno else 0
    other_cols = [c for c in df.columns if c != "SNO"]
    other_width = (277 - sno_width) / max(len(other_cols), 1)
    row_height = 8

    # Header Row
    pdf.set_font("Helvetica", "B", 9)
    pdf.set_fill_color(230, 230, 230)
    for col in df.columns:
        width = sno_width if col == "SNO" else other_width
        text = str(col).encode("latin-1", "replace").decode("latin-1")[:22]
        pdf.cell(width, row_height, text, border=1, fill=True, align="C")
    pdf.ln(row_height)

    # Data Rows
    pdf.set_font("Helvetica", "", 8)
    for _, row in df.iterrows():
        for col in df.columns:
            width = sno_width if col == "SNO" else other_width
            align = "C" if col == "SNO" else "L"
            max_chars = 6 if col == "SNO" else 25
            clean_text = str(row[col]).encode("latin-1", "replace").decode("latin-1")[:max_chars]
            pdf.cell(width, row_height, clean_text, border=1, align=align)
        pdf.ln(row_height)

    raw_out = pdf.output()
    if isinstance(raw_out, str):
        return raw_out.encode("latin-1", "replace")
    return bytes(raw_out)


# --- SESSION STATE INITIALIZATION ---
defaults = {
    "app_loaded": False,
    "cycle_count": 0,
    "is_frozen": False,
    "randomized_df": None,
    "unrandomized_df": None,
    "current_file_name": None,
    "allocated_df": None,
    "unallocated_rand_df": None,
}
for key, val in defaults.items():
    if key not in st.session_state:
        st.session_state[key] = val

# --- SIDEBAR: BACKGROUND UPLOADER ---
with st.sidebar:
    st.header("🎨 Customization")
    bg_image = st.file_uploader("Upload Background Image", type=["png", "jpg", "jpeg"])
    if bg_image is not None:
        set_background(bg_image)

# --- LOADING SCREEN ---
if not st.session_state.app_loaded:
    st.title("🎲 RANDOMISATION SOFTWARE DESIGNED AND DEVELOPED BY NIC GANDERBAL")
    st.write("LOADING...")

    if st.button("🚀 Launch App", width="stretch"):
        with st.spinner("Initializing workspace..."):
            progress_bar = st.progress(0)
            for percent in range(100):
                time.sleep(0.01)
                progress_bar.progress(percent + 1)
        st.session_state.app_loaded = True
        st.rerun()

# --- MAIN APPLICATION ---
else:
    st.title("🎲 Excel Row Randomiser & Manpower Allocation")

    uploaded_excel = st.file_uploader("Upload Manpower Excel File", type=["xlsx", "xls"])

    if uploaded_excel is not None:
        # Reset states if a new file is uploaded
        if st.session_state.current_file_name != uploaded_excel.name:
            st.session_state.current_file_name = uploaded_excel.name
            st.session_state.cycle_count = 0
            st.session_state.is_frozen = False
            st.session_state.randomized_df = None
            st.session_state.unrandomized_df = None
            st.session_state.allocated_df = None
            st.session_state.unallocated_rand_df = None

        try:
            raw_df = pd.read_excel(uploaded_excel)
            df, bad_dob_values = clean_dataframe_for_arrow(raw_df)

            total_records = len(df)
            base_name = uploaded_excel.name.rsplit(".", 1)[0]

            # Show warning if DOB contained non-standard/unparseable values
            if bad_dob_values:
                with st.expander("⚠️ DOB Data Inspection Warning (Non-Standard Values Found)", expanded=False):
                    st.warning(
                        "Some entries in the **DOB** column could not be parsed as standard dates and were preserved as plain text:"
                    )
                    st.write(bad_dob_values)

            # ==========================================
            # METRICS & RANDOMIZED FILE NAMES
            # ==========================================
            st.subheader("📊 File Overview & Cycle Status")
            col1, col2, col3 = st.columns(3)
            col1.metric("Total Records in Excel", total_records)
            col2.metric("Randomisation Cycle", st.session_state.cycle_count)
            col3.metric("Status", "🔒 FROZEN" if st.session_state.is_frozen else "🟢 ACTIVE")

            cycle_tag = f"Cycle{st.session_state.cycle_count}" if st.session_state.cycle_count > 0 else "Preview"
            name_variants = [
                f"{base_name}_Rand1_{cycle_tag}.pdf",
                f"{base_name}_Rand2_{cycle_tag}.pdf",
                f"{base_name}_Rand3_{cycle_tag}.pdf",
            ]
            st.info(f"**Generated Output Names:** `{'` | `'.join(name_variants)}`")

            with st.expander("Preview Original Excel Data", expanded=False):
                st.dataframe(df, width="stretch")

            st.divider()

            # ==========================================
            # INPUT COUNT, RANDOMISE & FREEZE
            # ==========================================
            st.subheader("⚙️ Randomisation Controls")
            ctrl_col1, ctrl_col2, ctrl_col3 = st.columns([2, 1, 1])

            with ctrl_col1:
                num_records = st.number_input(
                    "How many randomised records do you want?",
                    min_value=1,
                    max_value=max(total_records, 1),
                    value=min(5, total_records),
                    step=1,
                    disabled=st.session_state.is_frozen,
                )

            with ctrl_col2:
                st.write("")
                st.write("")
                if st.button(
                    "🔀 Randomiser",
                    type="primary",
                    width="stretch",
                    disabled=st.session_state.is_frozen,
                ):
                    with st.spinner("Shuffling records..."):
                        time.sleep(0.3)
                        shuffled = df.sample(frac=1).reset_index(drop=True)

                        rand_part = shuffled.iloc[:num_records].reset_index(drop=True)
                        unrand_part = shuffled.iloc[num_records:].reset_index(drop=True)

                        # Add dummy SNO column starting from 1 to both sets
                        rand_part.insert(0, "SNO", range(1, len(rand_part) + 1))
                        if len(unrand_part) > 0:
                            unrand_part.insert(0, "SNO", range(1, len(unrand_part) + 1))

                        st.session_state.randomized_df = rand_part
                        st.session_state.unrandomized_df = unrand_part
                        st.session_state.allocated_df = None
                        st.session_state.unallocated_rand_df = None
                        st.session_state.cycle_count += 1
                    st.rerun()

            with ctrl_col3:
                st.write("")
                st.write("")
                freeze_label = "🔒 Frozen" if st.session_state.is_frozen else "❄️ Freeze"
                if st.button(
                    freeze_label,
                    width="stretch",
                    disabled=st.session_state.is_frozen or st.session_state.randomized_df is None,
                ):
                    st.session_state.is_frozen = True
                    st.rerun()

            if st.session_state.is_frozen:
                st.warning("🔒 Randomisation is frozen. Further shuffling is locked for this file.")

            # ==========================================
            # DISPLAY, EXCEL & PDF DOWNLOADS (RANDOMISED)
            # ==========================================
            if st.session_state.randomized_df is not None:
                st.divider()
                res_col1, res_col2 = st.columns(2)

                with res_col1:
                    st.subheader(f"✅ Randomised Records ({len(st.session_state.randomized_df)})")
                    st.dataframe(st.session_state.randomized_df, width="stretch")

                    rand_excel = dataframe_to_excel(
                        st.session_state.randomized_df,
                        sheet_name="Randomised_Records",
                    )
                    rand_pdf = dataframe_to_pdf(
                        st.session_state.randomized_df,
                        f"Randomised Records - {uploaded_excel.name} (Cycle {st.session_state.cycle_count})",
                    )

                    dl_r1, dl_r2 = st.columns(2)
                    with dl_r1:
                        st.download_button(
                            label="📊 Download Randomised (Excel)",
                            data=rand_excel,
                            file_name=f"{base_name}_Randomised_Cycle{st.session_state.cycle_count}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            type="primary",
                            width="stretch",
                        )
                    with dl_r2:
                        st.download_button(
                            label="📥 Download Randomised (PDF)",
                            data=rand_pdf,
                            file_name=name_variants[0],
                            mime="application/pdf",
                            width="stretch",
                        )

                with res_col2:
                    st.subheader(f"📋 Unrandomised Records ({len(st.session_state.unrandomized_df)})")
                    if len(st.session_state.unrandomized_df) > 0:
                        st.dataframe(st.session_state.unrandomized_df, width="stretch")

                        unrand_excel = dataframe_to_excel(
                            st.session_state.unrandomized_df,
                            sheet_name="Unrandomised_Records",
                        )
                        unrand_pdf = dataframe_to_pdf(
                            st.session_state.unrandomized_df,
                            f"Unrandomised Records - {uploaded_excel.name} (Cycle {st.session_state.cycle_count})",
                        )

                        dl_u1, dl_u2 = st.columns(2)
                        with dl_u1:
                            st.download_button(
                                label="📊 Download Unrandomised (Excel)",
                                data=unrand_excel,
                                file_name=f"{base_name}_Unrandomised_Cycle{st.session_state.cycle_count}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                width="stretch",
                            )
                        with dl_u2:
                            st.download_button(
                                label="📥 Download Unrandomised (PDF)",
                                data=unrand_pdf,
                                file_name=f"{base_name}_Unrandomised_Cycle{st.session_state.cycle_count}.pdf",
                                mime="application/pdf",
                                width="stretch",
                            )
                    else:
                        st.info("All records were included in the randomised selection (0 remaining).")

                # =====================================================================
                # TASK 1: UPLOAD LIST OF CENTRES EXCEL FILE & ZONE CONSTRAINTS
                # =====================================================================
                st.divider()
                st.header("🏢 Centre-Wise Manpower Allocation")
                centres_file = st.file_uploader(
                    "Task 1: Upload List of Centres Excel File",
                    type=["xlsx", "xls"],
                    key="centres_uploader",
                )

                if centres_file is not None:
                    try:
                        raw_centres_df = pd.read_excel(centres_file)
                        centres_df, _ = clean_dataframe_for_arrow(raw_centres_df)

                        if centres_df.empty:
                            st.error("The uploaded centres file is empty.")
                        else:
                            manpower_cols = [
                                c for c in st.session_state.randomized_df.columns if c != "SNO"
                            ]
                            default_emp_zone = next(
                                (c for c in manpower_cols if "zone" in c.lower()),
                                manpower_cols[0],
                            )
                            default_ctr_zone = next(
                                (c for c in centres_df.columns if "zone" in c.lower()),
                                centres_df.columns[0],
                            )

                            c_col1, c_col2, c_col3 = st.columns(3)
                            with c_col1:
                                centre_col = st.selectbox(
                                    "Centre Name Column (Centres File):",
                                    options=centres_df.columns.tolist(),
                                    index=0,
                                )
                            with c_col2:
                                centre_zone_col = st.selectbox(
                                    "Centre Zone Column (Centres File):",
                                    options=centres_df.columns.tolist(),
                                    index=centres_df.columns.tolist().index(default_ctr_zone),
                                )
                            with c_col3:
                                official_zone_col = st.selectbox(
                                    "Official Zone Column (Manpower File):",
                                    options=manpower_cols,
                                    index=manpower_cols.index(default_emp_zone),
                                )

                            unique_centre_zones = get_unique_zones(centres_df[centre_zone_col])
                            unique_emp_zones = get_unique_zones(
                                st.session_state.randomized_df[official_zone_col]
                            )

                            # Constraint choice: Apply constraint or not
                            constraint_choice = st.radio(
                                "Apply Zone Constraint?",
                                options=["Yes", "No"],
                                index=0,
                                horizontal=True,
                            )
                            apply_constraint = constraint_choice == "Yes"

                            zone_condition = None
                            custom_zone_map = {}

                            if apply_constraint:
                                zone_condition = st.radio(
                                    "Select Zone Constraint Rule (Employee Zone vs. Centre Zone):",
                                    options=["Equal", "Not Equal"],
                                    index=0,
                                    horizontal=True,
                                )
                                if zone_condition == "Equal":
                                    st.caption(
                                        "Active Constraint: **Employee Zone == Centre Zone** (assign only employees whose zone matches the centre's zone)."
                                    )
                                else:
                                    st.caption(
                                        "Active Constraint: **Employee Zone != Centre Zone** (assign only employees whose zone does not match the centre's zone)."
                                    )
                            else:
                                st.markdown("#### Custom Multi-Zone Selection (Unique Zones)")
                                z_info1, z_info2 = st.columns(2)
                                with z_info1:
                                    st.info(
                                        "**Unique Centre Zones:** "
                                        + (
                                            ", ".join(unique_centre_zones.values())
                                            if unique_centre_zones
                                            else "None"
                                        )
                                    )
                                with z_info2:
                                    st.info(
                                        "**Unique Employee Zones:** "
                                        + (
                                            ", ".join(unique_emp_zones.values())
                                            if unique_emp_zones
                                            else "None"
                                        )
                                    )

                                st.caption(
                                    "Choose one or more **Employee Zones** to allow for each **Centre Zone** (leave blank to allow any employee zone for that centre zone):"
                                )

                                emp_zone_keys = list(unique_emp_zones.keys())
                                for cz_key, cz_label in unique_centre_zones.items():
                                    selected_emp_keys = st.multiselect(
                                        f"Employee Zones allowed for Centre Zone: **{cz_label}**",
                                        options=emp_zone_keys,
                                        default=emp_zone_keys,
                                        format_func=lambda k, mapping=unique_emp_zones: mapping.get(k, k),
                                        key=f"custom_zone_select_{cz_key}",
                                    )
                                    custom_zone_map[cz_key] = set(selected_emp_keys)

                            centres_records = []
                            for _, crow in centres_df.iterrows():
                                cname = str(crow[centre_col]).strip()
                                czone = normalize_zone(crow[centre_zone_col])
                                if cname and cname.lower() != "nan":
                                    centres_records.append({"name": cname, "zone": czone})

                            st.metric("Total Centres Loaded", len(centres_records))

                            with st.expander("Preview Uploaded Centres", expanded=False):
                                st.dataframe(centres_df, width="stretch")

                            # =====================================================================
                            # TASK 2: UNIFORM OR MANUAL MANPOWER ALLOCATION
                            # =====================================================================
                            st.subheader("Task 2: Select Manpower Allocation Mode")
                            available_manpower = len(st.session_state.randomized_df)
                            st.caption(
                                f"Available pool from Randomised List: **{available_manpower}** personnel"
                            )

                            alloc_mode = st.radio(
                                "Allocation Method:",
                                options=[
                                    "Uniform Allocation (Equal manpower for all centres)",
                                    "Manual Allocation (Specify count per centre)",
                                ],
                                horizontal=True,
                            )

                            allocation_plan = []

                            if alloc_mode.startswith("Uniform"):
                                default_per_centre = max(
                                    1, available_manpower // max(len(centres_records), 1)
                                )
                                uniform_count = st.number_input(
                                    "Number of manpower to allocate per centre:",
                                    min_value=1,
                                    max_value=max(available_manpower, 1),
                                    value=min(default_per_centre, max(available_manpower, 1)),
                                    step=1,
                                )
                                for c_item in centres_records:
                                    allocation_plan.append(
                                        {
                                            "name": c_item["name"],
                                            "zone": c_item["zone"],
                                            "count": uniform_count,
                                        }
                                    )

                            else:
                                st.write("Enter manpower required for each centre:")
                                grid_cols = st.columns(3)
                                for idx, c_item in enumerate(centres_records):
                                    with grid_cols[idx % 3]:
                                        c_count = st.number_input(
                                            f"{idx + 1}. {c_item['name']} ({c_item['zone'].title()})",
                                            min_value=0,
                                            max_value=available_manpower,
                                            value=0,
                                            step=1,
                                            key=f"manual_alloc_{idx}_{c_item['name']}",
                                        )
                                        allocation_plan.append(
                                            {
                                                "name": c_item["name"],
                                                "zone": c_item["zone"],
                                                "count": c_count,
                                            }
                                        )

                            total_requested = sum(item["count"] for item in allocation_plan)

                            # Status & Validation Summary
                            m1, m2, m3 = st.columns(3)
                            m1.metric("Available Randomised Pool", available_manpower)
                            m2.metric("Total Requested Manpower", total_requested)
                            m3.metric("Remaining Unassigned", available_manpower - total_requested)

                            if total_requested > available_manpower:
                                st.error(
                                    f"⚠️ Requested manpower ({total_requested}) exceeds available randomised records ({available_manpower}). Reduce allocation counts or increase randomised records above."
                                )
                            elif total_requested == 0:
                                st.info("Set at least 1 manpower count to proceed with allocation.")
                            else:
                                if st.button(
                                    "📌 Allocate Manpower to Centres",
                                    type="primary",
                                    width="stretch",
                                ):
                                    pool_df = (
                                        st.session_state.randomized_df.drop(
                                            columns=["SNO"], errors="ignore"
                                        )
                                        .copy()
                                        .reset_index(drop=True)
                                    )
                                    assigned_indices = set()
                                    allocated_rows = []
                                    shortfall_notes = []

                                    for item in allocation_plan:
                                        needed = item["count"]
                                        if needed <= 0:
                                            continue

                                        matched_row_indices = []
                                        for r_idx, r_row in pool_df.iterrows():
                                            if r_idx in assigned_indices:
                                                continue
                                            emp_zone = normalize_zone(r_row[official_zone_col])
                                            if is_zone_eligible(
                                                emp_zone=emp_zone,
                                                ctr_zone=item["zone"],
                                                apply_constraint=apply_constraint,
                                                zone_condition=zone_condition,
                                                custom_zone_map=custom_zone_map,
                                            ):
                                                matched_row_indices.append(r_idx)
                                                if len(matched_row_indices) == needed:
                                                    break

                                        if matched_row_indices:
                                            subset = pool_df.loc[matched_row_indices].copy()
                                            subset.insert(0, "Assigned_Centre", item["name"])
                                            allocated_rows.append(subset)
                                            assigned_indices.update(matched_row_indices)

                                        if len(matched_row_indices) < needed:
                                            if apply_constraint:
                                                rule_desc = f"zone {zone_condition.lower()}"
                                            else:
                                                chosen_labels = [
                                                    unique_emp_zones.get(k, k)
                                                    for k in custom_zone_map.get(item["zone"], set())
                                                ]
                                                rule_desc = (
                                                    f"selected employee zones ({', '.join(chosen_labels)})"
                                                    if chosen_labels
                                                    else "pool limits"
                                                )
                                            shortfall_notes.append(
                                                f"{item['name']} ({item['zone'].title()}): assigned {len(matched_row_indices)} of {needed} requested due to {rule_desc}."
                                            )

                                    if allocated_rows:
                                        final_allocated = pd.concat(
                                            allocated_rows, ignore_index=True
                                        )
                                        final_allocated.insert(
                                            0, "SNO", range(1, len(final_allocated) + 1)
                                        )
                                    else:
                                        final_allocated = pd.DataFrame(
                                            columns=["SNO", "Assigned_Centre"] + list(pool_df.columns)
                                        )

                                    remaining_indices = [
                                        i for i in range(len(pool_df)) if i not in assigned_indices
                                    ]
                                    remaining_pool = pool_df.loc[remaining_indices].reset_index(
                                        drop=True
                                    )
                                    if len(remaining_pool) > 0:
                                        remaining_pool.insert(
                                            0, "SNO", range(1, len(remaining_pool) + 1)
                                        )

                                    st.session_state.allocated_df = final_allocated
                                    st.session_state.unallocated_rand_df = remaining_pool
                                    st.success("✅ Manpower allocated!")

                                    for note in shortfall_notes:
                                        st.warning(f"⚠️ {note}")

                            # Display & Export Allocated Results
                            if st.session_state.allocated_df is not None:
                                st.subheader(
                                    f"📑 Centre-Wise Allocated Manpower ({len(st.session_state.allocated_df)})"
                                )
                                st.dataframe(st.session_state.allocated_df, width="stretch")

                                alloc_excel = dataframe_to_excel(
                                    st.session_state.allocated_df,
                                    sheet_name="Centre_Allocation",
                                )
                                alloc_pdf = dataframe_to_pdf(
                                    st.session_state.allocated_df,
                                    f"Centre Manpower Allocation - {base_name} (Cycle {st.session_state.cycle_count})",
                                )

                                dl_a1, dl_a2 = st.columns(2)
                                with dl_a1:
                                    st.download_button(
                                        label="📊 Download Centre Allocation (Excel)",
                                        data=alloc_excel,
                                        file_name=f"{base_name}_Centre_Allocation_Cycle{st.session_state.cycle_count}.xlsx",
                                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                        type="primary",
                                        width="stretch",
                                    )
                                with dl_a2:
                                    st.download_button(
                                        label="📥 Download Centre Allocation (PDF)",
                                        data=alloc_pdf,
                                        file_name=f"{base_name}_Centre_Allocation_Cycle{st.session_state.cycle_count}.pdf",
                                        mime="application/pdf",
                                        width="stretch",
                                    )

                                if (
                                    st.session_state.unallocated_rand_df is not None
                                    and len(st.session_state.unallocated_rand_df) > 0
                                ):
                                    with st.expander(
                                        f"Reserve / Unassigned Randomised Records ({len(st.session_state.unallocated_rand_df)})",
                                        expanded=False,
                                    ):
                                        st.dataframe(
                                            st.session_state.unallocated_rand_df,
                                            width="stretch",
                                        )

                    except Exception as ce:
                        st.error(f"Error reading Centres Excel file: {ce}")
                        with st.expander("Technical Traceback"):
                            st.code(traceback.format_exc())

        except Exception as e:
            st.error(f"Error processing Excel file: {e}")
            with st.expander("Technical Traceback"):
                st.code(traceback.format_exc())

    st.divider()
    if st.button("🔄 Reset & Return to Loading Screen"):
        for key, val in defaults.items():
            st.session_state[key] = val
        st.rerun()
