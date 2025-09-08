import pandas as pd
import os
from openpyxl import load_workbook  # (not strictly needed here, but kept if you use elsewhere)
import datetime as _dt

# File paths
DATA_DIR = os.path.join(os.path.dirname(__file__), "..", "data")
PATIENTS_FILE = os.path.join(DATA_DIR, "patients_full.xlsx")
DOCTORS_FILE = os.path.join(DATA_DIR, "doctor_schedule.xlsx")
APPOINTMENTS_FILE = os.path.join(DATA_DIR, "appointments.xlsx")


# -------------------------
# 1. Patient Lookup
# -------------------------
def lookup_patient(first_name, last_name, dob):
    """
    Search patients_full.xlsx for patient by FirstName + LastName + DOB.
    Returns patient row (as dict) if found, else None.
    """
    patients = pd.read_excel(PATIENTS_FILE)

    match = patients[
        (patients["First Name"].str.lower() == first_name.lower())
        & (patients["Last Name"].str.lower() == last_name.lower())
        & (patients["Date of Birth"] == dob)
    ]

    if not match.empty:
        return match.iloc[0].to_dict()
    else:
        return None


# -------------------------
# 2. Add New Patient
# -------------------------
def add_patient(patient_data):
    """
    Append new patient details into patients_full.xlsx.
    patient_data is a dict with required fields.
    Returns new PatientID.
    """
    patients = pd.read_excel(PATIENTS_FILE)

    # Generate new PatientID
    if "PatientID" in patients.columns and not patients.empty:
        last_id = patients["PatientID"].dropna().iloc[-1]
        new_id = "P" + str(int(last_id[1:]) + 1).zfill(3)
    else:
        new_id = "P001"

    patient_data["PatientID"] = new_id

    # Append new row
    patients = pd.concat([patients, pd.DataFrame([patient_data])], ignore_index=True)
    patients.to_excel(PATIENTS_FILE, index=False)

    return new_id


# -------------------------
# 3. Find Available Slots
# -------------------------
def find_slots(doctor_name, duration=30):
    """
    Search doctor_schedule.xlsx for free slots for given doctor.
    Duration: 30 or 60 mins
    Returns list of available slots as dicts.
    """
    schedule = pd.read_excel(DOCTORS_FILE)

    free_slots = schedule[
        (schedule["DoctorName"] == doctor_name)
        & (schedule["Status"] == "Free")
    ].reset_index(drop=True)

    # NOTE: Simplified check, assumes slots are already in 30min increments
    if duration == 60:
        # Need 2 consecutive free slots on the same date
        available = []
        for i in range(len(free_slots) - 1):
            current_slot = free_slots.iloc[i]
            next_slot = free_slots.iloc[i + 1]
            if current_slot["Date"] == next_slot["Date"]:
                available.append({
                    "Doctor": doctor_name,
                    "Date": current_slot["Date"],
                    "TimeSlot": f"{current_slot['TimeSlot']} + {next_slot['TimeSlot']}"
                })
        return available
    else:
        return free_slots[["DoctorName", "Date", "TimeSlot"]].to_dict(orient="records")


# -------------------------
# 4. Book Appointment  ✅ FIXED for 60-min combined slots
# -------------------------
def book_appointment(patient_id, doctor_name, date, time_slot):
    """
    1) Update doctor_schedule.xlsx → mark slot(s) as 'Not Free'
       - 30 min: one slot
       - 60 min: two consecutive slots joined by ' + '
    2) Insert row into appointments.xlsx
    """
    # --- Update doctor schedule ---
    schedule = pd.read_excel(DOCTORS_FILE)

    if " + " in time_slot:
        # 60-minute booking: two 30-min slots joined by ' + '
        slot_a, slot_b = [s.strip() for s in time_slot.split(" + ", 1)]

        schedule.loc[
            (schedule["DoctorName"] == doctor_name)
            & (schedule["Date"] == date)
            & (schedule["TimeSlot"] == slot_a),
            "Status"
        ] = "Not Free"

        schedule.loc[
            (schedule["DoctorName"] == doctor_name)
            & (schedule["Date"] == date)
            & (schedule["TimeSlot"] == slot_b),
            "Status"
        ] = "Not Free"

        # For appointments.xlsx, store a clean merged range like "11:00-12:00"
        merged_slot_for_appt = f"{slot_a.split('-')[0]}-{slot_b.split('-')[1]}"
    else:
        # 30-minute booking: single slot
        schedule.loc[
            (schedule["DoctorName"] == doctor_name)
            & (schedule["Date"] == date)
            & (schedule["TimeSlot"] == time_slot),
            "Status"
        ] = "Not Free"
        merged_slot_for_appt = time_slot

    schedule.to_excel(DOCTORS_FILE, index=False)

    # --- Add to appointments ---
    if os.path.exists(APPOINTMENTS_FILE):
        appointments = pd.read_excel(APPOINTMENTS_FILE)
    else:
        appointments = pd.DataFrame(
            columns=["AppointmentID", "PatientID", "DoctorName", "Date", "TimeSlot", "Status"]
        )

    # Generate new AppointmentID
    if not appointments.empty:
        last_id = appointments["AppointmentID"].iloc[-1]
        new_id = "A" + str(int(last_id[1:]) + 1).zfill(3)
    else:
        new_id = "A001"

    new_appt = {
        "AppointmentID": new_id,
        "PatientID": patient_id,
        "DoctorName": doctor_name,
        "Date": date,
        "TimeSlot": merged_slot_for_appt,  # e.g., "11:00-12:00" for 60-min case
        "Status": "Confirmed"
    }

    appointments = pd.concat([appointments, pd.DataFrame([new_appt])], ignore_index=True)
    appointments.to_excel(APPOINTMENTS_FILE, index=False)

    return new_id


# -------------------------
# TEST RUN (only for dev)
# -------------------------
if __name__ == "__main__":
    # Example: lookup
    patient = lookup_patient("Priya", "Nair", "1990-01-01")
    print("Lookup:", patient)

    # Example: add new patient
    new_patient = {
        "First Name": "John",
        "Last Name": "Doe",
        "Date of Birth": "1992-05-15",
        "Gender": "Male",
        "Cell Phone": "9876543210",
        "Email Address": "johndoe@example.com"
    }
    pid = add_patient(new_patient)
    print("New PatientID:", pid)

    # Example: find slots (30 min)
    slots_30 = find_slots("Dr. Priya Nair", duration=30)
    print("30-min Slots:", slots_30[:2])

    # Example: find slots (60 min)
    slots_60 = find_slots("Dr. Priya Nair", duration=60)
    print("60-min Combined Slots:", slots_60[:2])

    # Example: book a slot (works for both 30 or 60 min string forms)
    if slots_30:
        appt_id = book_appointment(pid, slots_30[0]["DoctorName"], slots_30[0]["Date"], slots_30[0]["TimeSlot"])
        print("Booked 30-min Appointment:", appt_id)
    elif slots_60:
        appt_id = book_appointment(pid, slots_60[0]["Doctor"], slots_60[0]["Date"], slots_60[0]["TimeSlot"])
        print("Booked 60-min Appointment:", appt_id)

# ===== Step 5 helpers: confirmations, reminders, admin export =====
import datetime as _dt

def _ensure_cols(appts: pd.DataFrame, cols):
    for c in cols:
        if c not in appts.columns:
            appts[c] = ""
    return appts

def mark_confirmation_sent(appointment_id: str, form_sent: bool = True):
    """
    Mark confirmation and (optionally) intake form as sent in appointments.xlsx
    """
    appts = pd.read_excel(APPOINTMENTS_FILE)
    appts = _ensure_cols(appts, ["ConfirmationSent", "FormSent"])
    appts.loc[appts["AppointmentID"] == appointment_id, "ConfirmationSent"] = "Yes"
    if form_sent:
        appts.loc[appts["AppointmentID"] == appointment_id, "FormSent"] = "Yes"
    appts.to_excel(APPOINTMENTS_FILE, index=False)
    return True

def mark_reminder(appointment_id: str, which: str, status: str = "Sent"):
    """
    which ∈ {"Reminder1","Reminder2","Reminder3"}
    status defaults to "Sent" but can be "Delivered", "Confirmed", "Cancelled", etc.
    """
    if which not in {"Reminder1","Reminder2","Reminder3"}:
        raise ValueError("which must be Reminder1, Reminder2, or Reminder3")

    appts = pd.read_excel(APPOINTMENTS_FILE)
    appts = _ensure_cols(appts, [which])
    appts.loc[appts["AppointmentID"] == appointment_id, which] = status
    appts.to_excel(APPOINTMENTS_FILE, index=False)
    return True

def export_admin_report():
    """
    Create daily_report_YYYY-MM-DD.xlsx in data/ with:
      - Summary sheet (KPIs)
      - Appointments Detail sheet (raw table)
    """
    appts = pd.read_excel(APPOINTMENTS_FILE)
    today = _dt.date.today().isoformat()
    out_path = os.path.join(DATA_DIR, f"daily_report_{today}.xlsx")

    total = len(appts)
    confirmed = (appts["Status"] == "Confirmed").sum() if "Status" in appts.columns else 0
    cancelled = (appts["Status"] == "Cancelled").sum() if "Status" in appts.columns else 0
    attended = (appts["Status"] == "Attended").sum() if "Status" in appts.columns else 0

    summary_df = pd.DataFrame([
        {"Metric": "Total Appointments", "Value": total},
        {"Metric": "Confirmed", "Value": confirmed},
        {"Metric": "Cancelled", "Value": cancelled},
        {"Metric": "Attended", "Value": attended},
    ])

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Summary", index=False)
        appts.to_excel(writer, sheet_name="Appointments Detail", index=False)

    return out_path

def set_appointment_status(appointment_id: str, status: str, cancel_reason: str = ""):
    """
    Update Status in appointments.xlsx to one of:
      - 'Confirmed' (default)
      - 'Attended'
      - 'Cancelled' (optionally store CancellationReason)
    """
    appts = pd.read_excel(APPOINTMENTS_FILE)

    # Ensure columns exist
    if "Status" not in appts.columns:
        appts["Status"] = "Confirmed"
    if "CancellationReason" not in appts.columns:
        appts["CancellationReason"] = ""

    # Update row
    appts.loc[appts["AppointmentID"] == appointment_id, "Status"] = status
    if status == "Cancelled":
        appts.loc[appts["AppointmentID"] == appointment_id, "CancellationReason"] = cancel_reason
    else:
        appts.loc[appts["AppointmentID"] == appointment_id, "CancellationReason"] = ""

    appts.to_excel(APPOINTMENTS_FILE, index=False)
    return True

# -------------------------
# Reminder helpers (add these to booking.py)
# -------------------------
def get_appointment(appointment_id: str):
    """
    Return the appointment row as a dict, or None if not found.
    """
    if not os.path.exists(APPOINTMENTS_FILE):
        return None
    appts = pd.read_excel(APPOINTMENTS_FILE, dtype=str)
    appts.columns = [c.strip() for c in appts.columns]
    row = appts[appts["AppointmentID"] == appointment_id]
    if row.empty:
        return None
    return row.iloc[0].to_dict()


def _ensure_appointment_cols(appts: pd.DataFrame, cols):
    """
    Ensure given columns exist in the appointments DataFrame.
    """
    for c in cols:
        if c not in appts.columns:
            appts[c] = ""
    return appts


def record_reminder2_reply(appointment_id: str, reply_yes_no: str):
    """
    Record Reminder 2 reply (form completion).
    reply_yes_no: 'Yes' or 'No' (case-insensitive accepted)
    Returns True on success.
    """
    reply = "Yes" if str(reply_yes_no).strip().lower().startswith("y") else "No"
    appts = pd.read_excel(APPOINTMENTS_FILE, dtype=str)
    appts = _ensure_appointment_cols(appts, ["Reminder2", "FormCompleted"])
    appts.loc[appts["AppointmentID"] == appointment_id, "Reminder2"] = "Sent"
    appts.loc[appts["AppointmentID"] == appointment_id, "FormCompleted"] = reply
    appts.to_excel(APPOINTMENTS_FILE, index=False)
    return True


def record_reminder3_final(appointment_id: str, final_reply: str, cancel_reason: str = ""):
    """
    Record Reminder 3 final reply.
    final_reply: 'YES' or 'NO' (case-insensitive accepted)
    If YES -> set Status = 'Confirmed'.
    If NO  -> set Status = 'Cancelled' and save CancellationReason.
    Also marks Reminder3 as Sent.
    Returns the updated status string.
    """
    appts = pd.read_excel(APPOINTMENTS_FILE, dtype=str)
    appts = _ensure_appointment_cols(appts, ["Reminder3", "FinalConfirmation", "CancellationReason", "Status"])
    appts.loc[appts["AppointmentID"] == appointment_id, "Reminder3"] = "Sent"

    if str(final_reply).strip().lower().startswith("y"):
        appts.loc[appts["AppointmentID"] == appointment_id, "FinalConfirmation"] = "YES"
        appts.loc[appts["AppointmentID"] == appointment_id, "Status"] = "Confirmed"
        appts.loc[appts["AppointmentID"] == appointment_id, "CancellationReason"] = ""
        new_status = "Confirmed"
    else:
        appts.loc[appts["AppointmentID"] == appointment_id, "FinalConfirmation"] = "NO"
        appts.loc[appts["AppointmentID"] == appointment_id, "Status"] = "Cancelled"
        appts.loc[appts["AppointmentID"] == appointment_id, "CancellationReason"] = cancel_reason or ""
        new_status = "Cancelled"

    appts.to_excel(APPOINTMENTS_FILE, index=False)
    # Keep using set_appointment_status for any additional logic / side-effects
    try:
        set_appointment_status(appointment_id, new_status, cancel_reason or "")
    except Exception:
        # set_appointment_status should already have updated the same file; ignore if it errors
        pass

    return new_status


def mark_reminder_and_note(appointment_id: str, which: str, status: str = "Sent", note_key: str = "", note_val: str = ""):
    """
    Generic helper to set Reminder1/2/3 status and optionally write an extra note column.
    which: 'Reminder1'|'Reminder2'|'Reminder3'
    note_key/note_val: optional extra column to write (e.g., 'FormCompleted' -> 'Yes')
    """
    if which not in {"Reminder1", "Reminder2", "Reminder3"}:
        raise ValueError("which must be Reminder1, Reminder2, or Reminder3")
    appts = pd.read_excel(APPOINTMENTS_FILE, dtype=str)
    appts = _ensure_appointment_cols(appts, [which])
    appts.loc[appts["AppointmentID"] == appointment_id, which] = status
    if note_key:
        appts = _ensure_appointment_cols(appts, [note_key])
        appts.loc[appts["AppointmentID"] == appointment_id, note_key] = note_val
    appts.to_excel(APPOINTMENTS_FILE, index=False)
    return True
