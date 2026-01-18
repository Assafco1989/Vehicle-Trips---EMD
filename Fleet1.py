import os
from datetime import datetime, date, time
from io import BytesIO

import pandas as pd
import streamlit as st
from openpyxl import Workbook, load_workbook

# =========================
# Config
# =========================
EXCEL_FILE = "Vehicle_trips.xlsx"
SHEET_NAME = "Trips"

DEFAULT_DEPARTMENT = "EMD"

# Edit these freely
DRIVERS = ["Amer", "Assaf", "Yahia", "Tariq", "Sufian", "Safwan", "Moath", "Malek", "Jaoni", "Ghaleb", "Abed", "Anas", "Majde", "Kamel", "Awad", "Iyad", "Mahmoud"]
VEHICLES = ["EMD Pickup", "Other"]

# =========================
# Excel Helpers
# =========================
HEADERS = [
    "EntryDateTime",
    "Department",
    "Driver",
    "Vehicle",
    "OtherCarType",
    "PlateNumber",
    "FromLocation",
    "ToLocations",   # stored as "To1 | To2 | To3"
    "MileageKM",
    "Notes",
]

def ensure_excel():
    if os.path.exists(EXCEL_FILE):
        return
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_NAME
    ws.append(HEADERS)
    wb.save(EXCEL_FILE)

def append_trip_row(row_dict: dict):
    ensure_excel()
    wb = load_workbook(EXCEL_FILE)
    ws = wb[SHEET_NAME] if SHEET_NAME in wb.sheetnames else wb.create_sheet(SHEET_NAME)

    # Ensure header exists
    if ws.max_row < 1:
        ws.append(HEADERS)

    ws.append([row_dict.get(h, "") for h in HEADERS])
    wb.save(EXCEL_FILE)

def load_trips_df() -> pd.DataFrame:
    ensure_excel()
    try:
        df = pd.read_excel(EXCEL_FILE, sheet_name=SHEET_NAME)
        if "EntryDateTime" in df.columns:
            df["EntryDateTime"] = pd.to_datetime(df["EntryDateTime"], errors="coerce")
        return df
    except Exception:
        return pd.DataFrame(columns=HEADERS)

def df_to_excel_bytes(df: pd.DataFrame) -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Trips")
    return output.getvalue()

# =========================
# Streamlit UI
# =========================
st.set_page_config(page_title="Vehicle Trips Tracker (EMD)", layout="wide")
st.title("Vehicle Trips Tracker — EMD")

tab_entry, tab_download = st.tabs(["Trip Entry", "Download Excel (Period)"])

# -------------------------
# TAB 1: Trip Entry (EMD fixed)
# -------------------------
with tab_entry:
    st.subheader("New Trip Entry")

    now = datetime.now()
    st.caption(f"Department: **{DEFAULT_DEPARTMENT}**  |  Auto timestamp: **{now.strftime('%Y-%m-%d %H:%M:%S')}**")

    colL, colR = st.columns([2, 1], gap="large")

    with colR:
        st.write("### Options")
        multi_trip = st.checkbox("Multi Trip (multiple destinations)", value=False)

        # Session state for number of To fields
        if "to_count" not in st.session_state:
            st.session_state.to_count = 1

        if not multi_trip:
            st.session_state.to_count = 1
        else:
            st.write("Destinations count:")
            c1, c2 = st.columns(2)
            with c1:
                if st.button("➕ Add To", use_container_width=True):
                    st.session_state.to_count = min(st.session_state.to_count + 1, 10)  # limit to 10
            with c2:
                if st.button("➖ Remove To", use_container_width=True):
                    st.session_state.to_count = max(st.session_state.to_count - 1, 2)  # keep at least 2 when multi

            st.info("You can add up to 10 To locations.")

    with colL:
        driver = st.selectbox("Driver Name", options=DRIVERS)

        vehicle = st.selectbox("Vehicle", options=VEHICLES)

        other_car_type = ""
        plate_number = ""
        if vehicle == "Other":
            a, b = st.columns(2)
            with a:
                other_car_type = st.text_input("Car Type (Other)", placeholder="e.g., Toyota Hilux")
            with b:
                plate_number = st.text_input("Plate Number", placeholder="e.g., 12-34567")

        from_loc = st.text_input("From (Location)", placeholder="e.g., Power Plant")

        # To locations (dynamic)
        to_locations = []
        for i in range(st.session_state.to_count):
            label = "To (Location)" if st.session_state.to_count == 1 else f"To [{i+1}] (Location)"
            to_val = st.text_input(label, key=f"to_{i}", placeholder="e.g., Workshop / Vendor / Amman")
            to_locations.append(to_val)

        mileage = st.number_input("Mileage (km)", min_value=0.0, step=1.0)
        notes = st.text_area("Notes (optional)", height=90)

        save = st.button("✅ Save Trip", use_container_width=True)

        if save:
            errors = []

            if not from_loc.strip():
                errors.append("From location is required.")

            # Validate To fields
            cleaned_to = [t.strip() for t in to_locations if t.strip()]
            if len(cleaned_to) == 0:
                errors.append("At least one To location is required.")

            if vehicle == "Other":
                if not other_car_type.strip():
                    errors.append("Car Type is required when Vehicle = Other.")
                if not plate_number.strip():
                    errors.append("Plate Number is required when Vehicle = Other.")

            if mileage <= 0:
                errors.append("Mileage must be greater than 0 km.")

            if errors:
                st.error("Please fix:\n- " + "\n- ".join(errors))
            else:
                row = {
                    "EntryDateTime": now.strftime("%Y-%m-%d %H:%M:%S"),
                    "Department": DEFAULT_DEPARTMENT,
                    "Driver": driver,
                    "Vehicle": vehicle,
                    "OtherCarType": other_car_type.strip(),
                    "PlateNumber": plate_number.strip(),
                    "FromLocation": from_loc.strip(),
                    "ToLocations": " | ".join(cleaned_to),  # store multi To in one column
                    "MileageKM": float(mileage),
                    "Notes": notes.strip(),
                }
                append_trip_row(row)
                st.success("Trip saved to Excel ✅")
                st.rerun()

# -------------------------
# TAB 2: Download for a period (date + time)
# -------------------------
with tab_download:
    st.subheader("Download Excel for a Certain Period (From → To)")

    df = load_trips_df()

    if df.empty:
        st.info("No trips recorded yet.")
    else:
        # Default period: today 00:00 to now
        today = date.today()
        default_from_date = today
        default_from_time = time(0, 0)
        default_to_date = today
        default_to_time = datetime.now().time().replace(second=0, microsecond=0)

        c1, c2 = st.columns(2)

        with c1:
            st.write("### From")
            from_d = st.date_input("From Date", value=default_from_date, key="from_date")
            from_t = st.time_input("From Time", value=default_from_time, key="from_time")

        with c2:
            st.write("### To")
            to_d = st.date_input("To Date", value=default_to_date, key="to_date")
            to_t = st.time_input("To Time", value=default_to_time, key="to_time")

        from_dt = datetime.combine(from_d, from_t)
        to_dt = datetime.combine(to_d, to_t)

        if to_dt < from_dt:
            st.error("To date/time must be after From date/time.")
        else:
            # Filter by datetime range
            mask = (df["EntryDateTime"] >= pd.Timestamp(from_dt)) & (df["EntryDateTime"] <= pd.Timestamp(to_dt))
            df_period = df.loc[mask].copy()

            st.write("### Preview (filtered)")
            st.dataframe(df_period.sort_values(by="EntryDateTime", ascending=False), use_container_width=True)

            # Download filtered period excel
            excel_bytes = df_to_excel_bytes(df_period)
            file_name = f"Vehicle_trips_{from_dt.strftime('%Y%m%d_%H%M')}_to_{to_dt.strftime('%Y%m%d_%H%M')}.xlsx"

            st.download_button(
                label="⬇️ Download Excel (Filtered Period)",
                data=excel_bytes,
                file_name=file_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

            # Optional: also provide full excel download
            st.divider()
            st.write("### Full file")
            try:
                with open(EXCEL_FILE, "rb") as f:
                    full_bytes = f.read()
                st.download_button(
                    label="⬇️ Download Full Excel",
                    data=full_bytes,
                    file_name="Vehicle_trips.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
            except Exception as e:
                st.error(f"Could not read full Excel file: {e}")
