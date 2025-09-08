# src/app.py
import os
import streamlit as st
import datetime
from booking import (
    lookup_patient,
    add_patient,
    find_slots,
    book_appointment,
    mark_confirmation_sent,
    mark_reminder,
    set_appointment_status,
    export_admin_report,
)

st.set_page_config(page_title="AI Scheduling Agent", layout="centered")

# -------------------------
# Exact patient sheet columns (use these keys only)
# -------------------------
PATIENT_COLUMNS = [
    "PatientID", "First Name", "MiddleInitial", "Last Name", "Date of Birth", "Gender",
    "HomePhone", "CellPhone", "EmailAddress", "StreetAddress", "City", "State", "ZIPCode",
    "EmergencyContactName", "Relationship", "EmergencyContactPhone", "PrimaryInsurance",
    "SecondaryInsurance", "InsuranceCompany", "MemberID", "GroupNumber", "ChiefComplaint",
    "SymptomDuration", "Symptoms", "HasAllergies", "AllergyList", "AllergyTesting",
    "AllergyTestingWhen", "SevereReaction", "CurrentMedications", "AllergyMedications",
    "MedicalHistory", "FamilyHistory"
]

DATA_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "data"))
APPOINTMENTS_FILE = os.path.join(DATA_DIR, "appointments.xlsx")

# small helper to safely rerun or stop execution
def safe_rerun():
    try:
        st.experimental_rerun()
    except Exception:
        # if experimental_rerun isn't available or errors, stop current run and let Streamlit re-execute
        st.stop()

# -------------------------
# Session initialization
# -------------------------
if "step" not in st.session_state:
    st.session_state.step = 1
if "patient_record" not in st.session_state:
    st.session_state.patient_record = {}   # temp form values
if "patient_id" not in st.session_state:
    st.session_state.patient_id = None
if "appointment_id" not in st.session_state:
    st.session_state.appointment_id = None
if "created_in_session" not in st.session_state:
    st.session_state.created_in_session = False

# -------------------------
# Helpers
# -------------------------
def dob_to_iso(d: datetime.date) -> str:
    return d.isoformat()

def validate_entry_required(first: str, last: str, dob_iso: str) -> tuple[bool, list[str]]:
    errs = []
    if not first or not first.strip():
        errs.append("First Name is required.")
    if not last or not last.strip():
        errs.append("Last Name is required.")
    if not dob_iso:
        errs.append("Date of Birth is required.")
    return (len(errs) == 0, errs)

def build_patient_payload_from_form(form: dict) -> dict:
    """
    Build a dict using exact PATIENT_COLUMNS keys.
    Only include keys from PATIENT_COLUMNS to avoid creating new columns.
    Leave PatientID absent; booking.add_patient will generate it.
    """
    payload = {k: "" for k in PATIENT_COLUMNS}
    # fill what we have (map your form field names to exact columns)
    payload["First Name"] = form.get("first_name", "").strip()
    payload["Last Name"] = form.get("last_name", "").strip()
    payload["MiddleInitial"] = form.get("middle_initial", "").strip()
    payload["Date of Birth"] = form.get("dob_iso", "").strip()
    payload["Gender"] = form.get("gender", "").strip()
    payload["HomePhone"] = form.get("home_phone", "").strip()
    payload["CellPhone"] = form.get("cell_phone", "").strip()
    payload["EmailAddress"] = form.get("email", "").strip()
    payload["StreetAddress"] = form.get("street", "").strip()
    payload["City"] = form.get("city", "").strip()
    payload["State"] = form.get("state", "").strip()
    payload["ZIPCode"] = form.get("zip_code", "").strip()
    payload["EmergencyContactName"] = form.get("ec_name", "").strip()
    payload["Relationship"] = form.get("ec_rel", "").strip()
    payload["EmergencyContactPhone"] = form.get("ec_phone", "").strip()
    payload["PrimaryInsurance"] = form.get("primary_ins", "").strip()
    payload["SecondaryInsurance"] = form.get("secondary_ins", "").strip()
    payload["InsuranceCompany"] = form.get("ins_company", "").strip()
    payload["MemberID"] = form.get("member_id", "").strip()
    payload["GroupNumber"] = form.get("group_num", "").strip()
    payload["ChiefComplaint"] = form.get("reason", "").strip()
    payload["SymptomDuration"] = form.get("duration", "").strip()
    payload["Symptoms"] = form.get("symptoms", "").strip()
    payload["HasAllergies"] = form.get("has_allergies", "").strip()
    payload["AllergyList"] = form.get("allergy_details", "").strip()
    payload["AllergyTesting"] = form.get("allergy_test", "").strip()
    payload["AllergyTestingWhen"] = form.get("allergy_test_when", "").strip()
    payload["SevereReaction"] = form.get("severe_reaction", "").strip()
    payload["CurrentMedications"] = form.get("current_meds", "").strip()
    payload["AllergyMedications"] = form.get("allergy_meds", "").strip()
    payload["MedicalHistory"] = form.get("past_conditions", "").strip()
    payload["FamilyHistory"] = form.get("family_history", "").strip()
    # PatientID left blank so add_patient() can create it
    return payload

# -------------------------
# Step 1: Greeting & Lookup
# -------------------------
if st.session_state.step == 1:
    st.title("🏥 Welcome to Smart Clinic Booking")
    st.write("Please enter your details to continue:")

    first = st.text_input("First Name *", value=st.session_state.patient_record.get("first_name",""))
    last = st.text_input("Last Name *", value=st.session_state.patient_record.get("last_name",""))
    dob_value = st.date_input(
        "Date of Birth * (MM/DD/YYYY)",
        value=st.session_state.patient_record.get("dob", datetime.date(1990,1,1)),
        min_value=datetime.date(1950, 1, 1),
        max_value=datetime.date(2025, 12, 31),
    )
    dob_iso = dob_to_iso(dob_value) if dob_value else ""

    # store interim
    st.session_state.patient_record["first_name"] = first
    st.session_state.patient_record["last_name"] = last
    st.session_state.patient_record["dob"] = dob_value
    st.session_state.patient_record["dob_iso"] = dob_iso

    if st.button("Next"):
        ok, errs = validate_entry_required(first, last, dob_iso)
        if not ok:
            for e in errs:
                st.error(e)
        else:
            # lookup by First Name + Last Name + DOB (ISO)
            found = lookup_patient(first, last, dob_iso)
            if found:
                # found returning patient - set patient_id and skip to booking
                st.session_state.patient_id = found.get("PatientID")
                st.session_state.created_in_session = False
                st.session_state.patient_record.update(found)  # preload fields (column names from excel)
                st.success(f"Welcome back {first} {last} 👋 (Returning Patient: {st.session_state.patient_id})")
                st.session_state.step = 3
                safe_rerun()
            else:
                # prepare blank form and go to registration
                st.session_state.created_in_session = True
                # ensure prefilled basic fields are set in patient_record with keys we use in the form
                st.session_state.patient_record.update({
                    "first_name": first,
                    "last_name": last,
                    "dob": dob_value,
                    "dob_iso": dob_iso
                })
                st.info("Looks like you are a new patient. Let's register you.")
                st.session_state.step = 2
                safe_rerun()
    st.stop()

# -------------------------
# Step 2: New Patient Registration
# -------------------------
if st.session_state.step == 2:
    st.title("📝 New Patient Registration")

    p = st.session_state.patient_record

    # Patient Info
    last = st.text_input("Last Name *", value=p.get("last_name",""))
    first = st.text_input("First Name *", value=p.get("first_name",""))
    middle = st.text_input("Middle Initial", value=p.get("middle_initial",""))
    # DOB shown as read-only (already provided)
    dob_display = p.get("dob", datetime.date(1990,1,1))
    st.write(f"Date of Birth: **{dob_display}**")
    gender = st.selectbox("Gender *", ["", "Male", "Female", "Other"], index=0)
    home_phone = st.text_input("Home Phone", value=p.get("home_phone",""))
    cell_phone = st.text_input("Cell Phone *", value=p.get("cell_phone",""))
    email = st.text_input("Email Address *", value=p.get("email",""))
    street = st.text_input("Street Address", value=p.get("street",""))
    city = st.text_input("City", value=p.get("city",""))
    state = st.text_input("State", value=p.get("state",""))
    zip_code = st.text_input("ZIP Code", value=p.get("zip_code",""))

    # Emergency Contact
    ec_name = st.text_input("Emergency Contact Name *", value=p.get("ec_name",""))
    ec_rel = st.text_input("Relationship *", value=p.get("ec_rel",""))
    ec_phone = st.text_input("Emergency Contact Phone *", value=p.get("ec_phone",""))

    # Insurance Info
    primary_ins = st.text_input("Primary Insurance", value=p.get("primary_ins",""))
    secondary_ins = st.text_input("Secondary Insurance", value=p.get("secondary_ins",""))
    ins_company = st.text_input("Insurance Company", value=p.get("ins_company",""))
    member_id = st.text_input("Member ID", value=p.get("member_id",""))
    group_num = st.text_input("Group Number", value=p.get("group_num",""))

    # Chief Complaint
    reason = st.text_area("Reason for Visit *", value=p.get("reason",""))
    duration = st.selectbox(
        "Symptom Duration",
        ["", "Less than 1 week", "1-4 weeks", "1-6 months", "More than 6 months"],
        index=0
    )
    symptoms = st.text_area("Symptoms (list all)", value=p.get("symptoms",""))

    # Allergy History
    has_allergies = st.selectbox("Known Allergies? *", ["", "Yes", "No", "Not sure"], index=0)
    allergy_details = st.text_area("Allergy Details (if Yes)", value=p.get("allergy_details",""))
    allergy_test = st.selectbox("Allergy Testing Before", ["", "Yes", "No"], index=0)
    allergy_test_when = st.text_input("If Yes, When", value=p.get("allergy_test_when",""))
    severe_reaction = st.selectbox("Severe Reaction / EpiPen Use", ["", "Yes", "No"], index=0)

    # Medications
    current_meds = st.text_area("Current Medications List", value=p.get("current_meds",""))
    allergy_meds = st.text_area("Allergy Medications Used", value=p.get("allergy_meds",""))

    # Medical History
    past_conditions = st.text_area("Past Conditions", value=p.get("past_conditions",""))
    family_history = st.text_area("Family History of Allergies/Asthma", value=p.get("family_history",""))

    # Acknowledgment & Admin
    signature = st.text_input("Patient Signature", value=p.get("signature",""))
    date_of_form = st.date_input("Date of Form Submission", value=datetime.date.today()).isoformat()
    office_date = st.text_input("Office Use: Date Received", value=p.get("office_date",""))
    staff_init = st.text_input("Staff Initials", value=p.get("staff_init",""))
    chart_num = st.text_input("Chart #", value=p.get("chart_num",""))

    if st.button("Next"):
        # validate required fields (use form values)
        required = [
            last, first, p.get("dob_iso", ""), gender, cell_phone, email,
            street, city, state, zip_code,
            ec_name, ec_rel, ec_phone, reason, has_allergies
        ]
        if any(not v or (isinstance(v, str) and not v.strip()) for v in required):
            st.error("❌ Please fill all required (*) fields before continuing.")
        else:
            # update session patient_record with latest form values (keys used by build_patient_payload_from_form)
            st.session_state.patient_record.update({
                "last_name": last,
                "first_name": first,
                "middle_initial": middle,
                "dob_iso": st.session_state.patient_record.get("dob_iso",""),
                "gender": gender,
                "home_phone": home_phone,
                "cell_phone": cell_phone,
                "email": email,
                "street": street,
                "city": city,
                "state": state,
                "zip_code": zip_code,
                "ec_name": ec_name,
                "ec_rel": ec_rel,
                "ec_phone": ec_phone,
                "primary_ins": primary_ins,
                "secondary_ins": secondary_ins,
                "ins_company": ins_company,
                "member_id": member_id,
                "group_num": group_num,
                "reason": reason,
                "duration": duration,
                "symptoms": symptoms,
                "has_allergies": has_allergies,
                "allergy_details": allergy_details,
                "allergy_test": allergy_test,
                "allergy_test_when": allergy_test_when,
                "severe_reaction": severe_reaction,
                "current_meds": current_meds,
                "allergy_meds": allergy_meds,
                "past_conditions": past_conditions,
                "family_history": family_history,
                "signature": signature,
                "date_of_form": date_of_form,
                "office_date": office_date,
                "staff_init": staff_init,
                "chart_num": chart_num,
            })

            # Build payload using exact column names
            payload = build_patient_payload_from_form(st.session_state.patient_record)
            # Add patient (booking.add_patient will generate PatientID)
            try:
                pid = add_patient(payload)
                st.session_state.patient_id = pid
                st.session_state.created_in_session = True
                st.success(f"✅ Patient registered with ID: {pid}")
                st.session_state.step = 3
                safe_rerun()
            except Exception as e:
                st.error(f"Failed to add patient: {e}")

    st.stop()

# -------------------------
# Step 3: Appointment Booking
# -------------------------
if st.session_state.step == 3:
    st.title("📅 Book an Appointment")

    doctor = st.selectbox(
        "Choose Doctor",
        ["Dr. Priya Nair", "Dr. Arjun Mehta", "Dr. Kavita Rao", "Dr. Rakesh Iyer", "Dr. Anjali Das"]
    )

    # duration logic: new patient (created in this session) -> 60, else 30
    duration = 60 if st.session_state.created_in_session else 30

    slots = find_slots(doctor, duration=duration)
    if not slots:
        st.warning("No free slots available for this doctor.")
        st.stop()

    # Show slots; let patient choose single option
    choices = [f"{s.get('Date')} | {s.get('TimeSlot')}" for s in slots]
    idx = st.selectbox("Available Slots", options=list(range(len(choices))), format_func=lambda i: choices[i])

    if st.button("Confirm Booking"):
        selected = slots[idx]
        # normalize date/timeslot keys (support different case)
        date = selected.get("Date") or selected.get("date") or selected.get("DATE")
        timeslot = selected.get("TimeSlot") or selected.get("TimeSlot") or selected.get("TimeSlot")
        try:
            appt_id = book_appointment(st.session_state.patient_id, doctor, date, timeslot)
            st.session_state.appointment_id = appt_id
            st.success("✅ Appointment Confirmed!")
            st.session_state.step = 4
            safe_rerun()
        except Exception as e:
            st.error(f"Booking failed: {e}")
    st.stop()

# -------------------------
# Reminder UI (Step 4)
# -------------------------
def reminder_flow_ui(appointment_id: str):
    """
    Linear click-driven reminder flow UI (no timers).
    Call this from Step 4: reminder_flow_ui(st.session_state.get("appointment_id"))
    """
    if not appointment_id:
        st.warning("No appointment selected for reminders.")
        return

    st.header("🔔 Reminder Flow (click-driven)")

    key_base = f"rem_{appointment_id}_"
    # initialize session state keys
    if key_base + "step" not in st.session_state:
        st.session_state[key_base + "step"] = 0  # 0 = not started, 1=R1 shown, 2=R2 shown, 3=R3 shown, 4=done

    if key_base + "r2_reply" not in st.session_state:
        st.session_state[key_base + "r2_reply"] = None
    if key_base + "r3_reply" not in st.session_state:
        st.session_state[key_base + "r3_reply"] = None
    if key_base + "r3_reason" not in st.session_state:
        st.session_state[key_base + "r3_reason"] = ""

    # Step 0: initial confirmation + Start button
    if st.session_state[key_base + "step"] == 0:
        col1, col2 = st.columns([1,1])
        with col1:
            if st.button("📧 Resend Confirmation + Intake Form (simulate)", key=key_base + "resend"):
                mark_confirmation_sent(appointment_id, form_sent=True)
                st.success("Confirmation + intake form (simulated) marked/sent.")
        with col2:
            if st.button("▶ Start Reminder Flow", key=key_base + "start"):
                # mark Reminder1 as Sent immediately
                mark_reminder(appointment_id, "Reminder1", "Sent")
                st.session_state[key_base + "step"] = 1
                safe_rerun()

    # Step 1: Reminder 1 (info only)
    elif st.session_state[key_base + "step"] == 1:
        st.success("📧 Reminder 1 (simulated): Your appointment is scheduled. (Info only)")
        st.write("Message: “This is a reminder of your appointment tomorrow at the chosen time.”")
        if st.button("Next → Reminder 2", key=key_base + "to_r2"):
            mark_reminder(appointment_id, "Reminder2", "Pending")
            st.session_state[key_base + "step"] = 2
            safe_rerun()

    # Step 2: Reminder 2 (form completion check)
    elif st.session_state[key_base + "step"] == 2:
        st.warning("📧 Reminder 2 (simulated): Have you completed your intake form?")
        st.write("Please answer: Has the patient completed the intake form?")
        r2 = st.radio("Reminder 2 reply", ["Yes", "No"], index=0, key=key_base + "r2_radio")
        if st.button("Save Reminder 2 Reply", key=key_base + "save_r2"):
            mark_reminder(appointment_id, "Reminder2", "Sent")
            st.session_state[key_base + "r2_reply"] = r2
            # persist Reply into appointments.xlsx (best-effort)
            try:
                import pandas as _pd
                appts = _pd.read_excel(APPOINTMENTS_FILE)
                if "Reminder2Reply" not in appts.columns:
                    appts["Reminder2Reply"] = ""
                appts.loc[appts["AppointmentID"] == appointment_id, "Reminder2Reply"] = r2
                appts.to_excel(APPOINTMENTS_FILE, index=False)
            except Exception:
                pass
            st.success(f"Saved Reminder 2 reply: {r2}")
        if st.button("Next → Reminder 3", key=key_base + "to_r3"):
            st.session_state[key_base + "step"] = 3
            safe_rerun()

    # Step 3: Reminder 3 (final confirmation YES/NO + optional reason)
    elif st.session_state[key_base + "step"] == 3:
        st.error("📧 Reminder 3 (simulated): Please confirm your visit today.")
        st.write("Reply YES to confirm, NO to cancel (provide reason).")
        r3 = st.radio("Reminder 3 reply", ["YES", "NO"], index=0, key=key_base + "r3_radio")
        reason = ""
        if r3 == "NO":
            reason = st.text_input("If NO, please give cancellation reason (optional)", key=key_base + "r3_reason_input")
        if st.button("Save Reminder 3 Reply", key=key_base + "save_r3"):
            mark_reminder(appointment_id, "Reminder3", "Sent")
            st.session_state[key_base + "r3_reply"] = r3
            st.session_state[key_base + "r3_reason"] = reason or ""
            if r3 == "YES":
                set_appointment_status(appointment_id, "Confirmed", "")
                st.success("Patient confirmed the appointment. Status set to Confirmed.")
            else:
                set_appointment_status(appointment_id, "Cancelled", reason or "")
                st.error(f"Patient cancelled. Status set to Cancelled. Reason: {reason or '(none)'}")
            st.session_state[key_base + "step"] = 4
            safe_rerun()

    # Step 4: finished
    elif st.session_state[key_base + "step"] == 4:
        st.success("✅ Reminders completed.")
        st.write(f"Reminder 2 reply: {st.session_state.get(key_base + 'r2_reply')}")
        st.write(f"Reminder 3 reply: {st.session_state.get(key_base + 'r3_reply')}")
        if st.button("📤 Export Admin Report", key=key_base + "export"):
            path = export_admin_report()
            st.success("Admin report generated.")
            try:
                with open(path, "rb") as f:
                    st.download_button(
                        label="⬇️ Download daily report",
                        data=f.read(),
                        file_name=os.path.basename(path),
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
            except FileNotFoundError:
                st.error("Report file not found.")

# -------------------------
# Step 4: Confirmation page (shows reminders)
# -------------------------
if st.session_state.step == 4:
    st.title("✅ Appointment Confirmed")
    st.write(f"Your Appointment ID: **{st.session_state.appointment_id}**")
    st.caption("Use the actions below to simulate confirmations and patient replies (no timers).")

    reminder_flow_ui(st.session_state.get("appointment_id"))

    if st.button("📤 Export Admin Report"):
        path = export_admin_report()
        st.success("Report generated.")
        try:
            with open(path, "rb") as f:
                st.download_button(
                    label="⬇️ Download daily report",
                    data=f.read(),
                    file_name=os.path.basename(path),
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
        except FileNotFoundError:
            st.error("Report file not found on disk. Please try again.")
