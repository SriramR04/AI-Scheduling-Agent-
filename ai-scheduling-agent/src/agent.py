# src/agent.py
"""
Fallback rule-based agent improved:
- Uses exact patient column names provided by you.
- Detects returning patients by Name+DOB or by EmailAddress (if provided).
- When creating a patient, writes keys that exactly match your sheet schema.
- Marks created_in_session so booking becomes 60min for new patients.
- Uses existing booking.py functions for booking actions.
"""

import re
import os
import pandas as pd
from typing import Optional, Dict, Any


# Import booking helpers (must exist in src/booking.py)
from booking import (
    lookup_patient,
    add_patient,
    find_slots,
    book_appointment,
    mark_confirmation_sent,
    mark_reminder,
    set_appointment_status,
)


# project data path (assumes same layout you provided)
BASE_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
DATA_DIR = os.path.join(BASE_DIR, "data")
PATIENTS_FILE = os.path.join(DATA_DIR, "patients_full.xlsx")

# Exact column names you provided — we'll use these keys when adding a new patient
PATIENT_COLUMNS = [
    "PatientID", "First Name", "MiddleInitial", "Last Name", "Date of Birth", "Gender",
    "HomePhone", "CellPhone", "EmailAddress", "StreetAddress", "City", "State", "ZIPCode",
    "EmergencyContactName", "Relationship", "EmergencyContactPhone", "PrimaryInsurance",
    "SecondaryInsurance", "InsuranceCompany", "MemberID", "GroupNumber", "ChiefComplaint",
    "SymptomDuration", "Symptoms", "HasAllergies", "AllergyList", "AllergyTesting",
    "AllergyTestingWhen", "SevereReaction", "CurrentMedications", "AllergyMedications",
    "MedicalHistory", "FamilyHistory"
]

# DOB regex helpers
ISO_DOB_RE = re.compile(r"\b(19|20)\d{2}[-/]\d{2}[-/]\d{2}\b")
MMDDYYYY_RE = re.compile(r"\b\d{1,2}/\d{1,2}/\d{4}\b")
# Name extraction
NAME_RE = re.compile(r"(?:I am|I'm|My name is)\s+([A-Za-z][A-Za-z\s\-']+)", re.IGNORECASE)


def _normalize_dob(dob_text: str) -> Optional[str]:
    """
    Return a normalized YYYY-MM-DD string if possible.
    Accepts 'YYYY-MM-DD' or 'MM/DD/YYYY' inputs.
    """
    if not dob_text or not isinstance(dob_text, str):
        return None
    dob_text = dob_text.strip()
    m_iso = ISO_DOB_RE.search(dob_text)
    if m_iso:
        return m_iso.group(0)
    m_mm = MMDDYYYY_RE.search(dob_text)
    if m_mm:
        # convert MM/DD/YYYY -> YYYY-MM-DD
        mm, dd, yyyy = m_mm.group(0).split("/")
        mm = mm.zfill(2); dd = dd.zfill(2)
        return f"{yyyy}-{mm}-{dd}"
    return None


def _read_patients_df() -> pd.DataFrame:
    """
    Load patients_full.xlsx returning a dataframe (or empty df if not present).
    """
    try:
        df = pd.read_excel(PATIENTS_FILE, dtype=str)
        # normalize column names trimming whitespace
        df.columns = [c.strip() for c in df.columns]
        return df
    except FileNotFoundError:
        # return empty df with expected columns
        return pd.DataFrame(columns=PATIENT_COLUMNS)


def _find_patient_by_name_dob(first: str, last: str, dob: str) -> Optional[Dict[str, Any]]:
    """
    Try to find an exact match by first + last (case-insensitive) and normalized DOB.
    Returns the row as dict or None.
    """
    if not (first and last and dob):
        return None
    dob_norm = _normalize_dob(dob)
    if dob_norm is None:
        return None
    df = _read_patients_df()
    if df.empty:
        return None
    # perform case-insensitive match on first and last, DOB exact match
    mask = (
        df["First Name"].fillna("").str.strip().str.lower() == first.strip().lower()
    ) & (
        df["Last Name"].fillna("").str.strip().str.lower() == last.strip().lower()
    ) & (
        df["Date of Birth"].fillna("").astype(str).str.strip() == dob_norm
    )
    found = df[mask]
    if not found.empty:
        return found.iloc[0].to_dict()
    return None


def _find_patient_by_email(email: str) -> Optional[Dict[str, Any]]:
    """
    Find patient by EmailAddress (case-insensitive). Returns row dict or None.
    """
    if not email:
        return None
    df = _read_patients_df()
    if df.empty or "EmailAddress" not in df.columns:
        return None
    mask = df["EmailAddress"].fillna("").str.strip().str.lower() == email.strip().lower()
    found = df[mask]
    if not found.empty:
        return found.iloc[0].to_dict()
    return None


def _create_patient_payload_from_parsed(name_first: str, name_last: str, dob: str, extras: Dict[str, str]) -> Dict[str, Any]:
    """
    Build a patient dict with exact sheet keys from parsed fields plus extras (email/phone/gender).
    Extras keys expected: EmailAddress, CellPhone, Gender, HomePhone, StreetAddress, City, State, ZIPCode, EmergencyContactName, Relationship, EmergencyContactPhone, etc.
    """
    payload = {k: "" for k in PATIENT_COLUMNS}
    payload["First Name"] = name_first or ""
    payload["Last Name"] = name_last or ""
    payload["Date of Birth"] = _normalize_dob(dob) or ""
    # fill extras mapping: accept keys like 'email', 'phone', 'gender' and map them
    if extras:
        if "email" in extras:
            payload["EmailAddress"] = extras["email"]
        if "phone" in extras:
            payload["CellPhone"] = extras["phone"]
        if "cell" in extras:
            payload["CellPhone"] = extras["cell"]
        if "gender" in extras:
            payload["Gender"] = extras["gender"]
        # also accept full-form keys
        for key in extras:
            k = key.strip()
            if k in PATIENT_COLUMNS:
                payload[k] = extras[key]
    # leave PatientID blank — booking.add_patient will generate one
    return payload


def _parse_name_and_dob_from_text(text: str) -> Optional[Dict[str, str]]:
    """
    Attempt to extract first+last name and dob from freeform text.
    returns {'first':..., 'last':..., 'dob': ...} or None
    """
    # try patterns like: "I'm John Doe, DOB 1992-05-15" or "I am John Doe DOB 05/15/1992"
    dob = None
    m_iso = ISO_DOB_RE.search(text)
    m_mm = MMDDYYYY_RE.search(text)
    if m_iso:
        dob = m_iso.group(0)
    elif m_mm:
        dob = m_mm.group(0)
    # name heuristic: look for "I am X" or "I'm X", else take first two capitalized words
    m_name = NAME_RE.search(text)
    if m_name:
        full = m_name.group(1).strip()
    else:
        # fallback: capture first two titlecase words
        m2 = re.search(r"\b([A-Z][a-z]+(?:\s+[A-Z][a-z]+)?)\b", text)
        full = m2.group(1).strip() if m2 else ""
    if full and dob:
        parts = full.split()
        first = parts[0]
        last = parts[-1] if len(parts) > 1 else ""
        return {"first": first, "last": last, "dob": dob}
    return None


class RuleBasedAgent:
    def __init__(self):
        self.state = "start"
        self.buffer: Dict[str, Any] = {}
        self.history = []

    def _say(self, text: str) -> str:
        self.history.append(("assistant", text))
        return text

    def _ask_name_dob(self):
        self.state = "awaiting_name_dob"
        return self._say("Please tell me your full name and date of birth (YYYY-MM-DD or MM/DD/YYYY). Example: \"I am Rohit Sharma, DOB 1998-04-12\"")

    def _ask_registration(self):
        self.state = "awaiting_registration_fields"
        return self._say("I couldn't find you. Please provide required details like: email=you@example.com; phone=9876543210; gender=Male")

    def _ask_doctor(self):
        self.state = "awaiting_doctor"
        return self._say("Which doctor would you like? Options: Dr. Priya Nair, Dr. Arjun Mehta, Dr. Kavita Rao, Dr. Rakesh Iyer, Dr. Anjali Das")

    def run(self, user_input: str) -> str:
        text = user_input.strip()
        self.history.append(("user", text))

        # START: try to parse name+dod
        if self.state == "start":
            parsed = _parse_name_and_dob_from_text(text)
            if parsed:
                first, last, dob = parsed["first"], parsed["last"], parsed["dob"]
                # Try name+DOB lookup first
                row = _find_patient_by_name_dob(first, last, dob)
                if row:
                    # found returning patient
                    self.buffer["patient_id"] = row.get("PatientID")
                    self.buffer["first"] = first
                    self.buffer["last"] = last
                    self.buffer["dob"] = _normalize_dob(dob)
                    self.buffer["created_in_session"] = False
                    self.state = "got_patient"
                    return self._say(
    f"Welcome back {first} {last}. I found your record (PatientID: {self.buffer['patient_id']}). "
    "Which doctor would you like to book with? "
    "The available doctors are: Dr. Priya Nair, Dr. Arjun Mehta, "
    "Dr. Kavita Rao, Dr. Rakesh Iyer, and Dr. Anjali Das."
)

                # not found by name+dob — ask for email/phone/gender
                self.buffer["first"] = first
                self.buffer["last"] = last
                self.buffer["dob"] = dob
                return self._ask_registration()
            else:
                return self._ask_name_dob()

        # AWAIT NAME+DOB
        if self.state == "awaiting_name_dob":
            parsed = _parse_name_and_dob_from_text(text)
            if parsed:
                first, last, dob = parsed["first"], parsed["last"], parsed["dob"]
                row = _find_patient_by_name_dob(first, last, dob)
                if row:
                    self.buffer["patient_id"] = row.get("PatientID")
                    self.buffer["first"] = first
                    self.buffer["last"] = last
                    self.buffer["dob"] = _normalize_dob(dob)
                    self.buffer["created_in_session"] = False
                    self.state = "got_patient"
                    return self._say(
    f"Welcome back {first} {last}. "
    "Which doctor would you like to book with? "
    "The available doctors are: Dr. Priya Nair, Dr. Arjun Mehta, "
    "Dr. Kavita Rao, Dr. Rakesh Iyer, and Dr. Anjali Das."
)

                else:
                    self.buffer["first"] = first
                    self.buffer["last"] = last
                    self.buffer["dob"] = dob
                    return self._ask_registration()
            else:
                return self._say("I couldn't parse that. Please reply like: I am Rohit Sharma, DOB 1998-04-12")

        # AWAIT REGISTRATION FIELDS
        if self.state == "awaiting_registration_fields":
            # parse simple key=value; allow separators ; or ,
            parts = re.split(r"[;,]", text)
            extras = {}
            for p in parts:
                if "=" in p:
                    k, v = p.split("=", 1)
                    extras[k.strip().lower()] = v.strip()
            # if user gave email, we can check by email to prevent duplicates
            email = extras.get("email")
            existing = _find_patient_by_email(email) if email else None
            if existing:
                # If email exists, treat as returning patient
                self.buffer["patient_id"] = existing.get("PatientID")
                self.buffer["created_in_session"] = False
                self.state = "got_patient"
                return self._say(
    f"I found an existing record for {email} (PatientID: {self.buffer['patient_id']}). "
    "Which doctor would you like to book with? "
    "The available doctors are: Dr. Priya Nair, Dr. Arjun Mehta, "
    "Dr. Kavita Rao, Dr. Rakesh Iyer, and Dr. Anjali Das."
)

            # otherwise create a patient payload using exact sheet keys
            payload = _create_patient_payload_from_parsed(
                self.buffer.get("first", ""),
                self.buffer.get("last", ""),
                self.buffer.get("dob", ""),
                extras
            )
            new_pid = add_patient(payload)
            # flag newly created patient
            self.buffer["patient_id"] = new_pid
            self.buffer["created_in_session"] = True
            self.state = "got_patient"
            return self._say(
    f"Thanks — new patient created with ID {new_pid}. "
    "Which doctor would you like to book with? "
    "The available doctors are: Dr. Priya Nair, Dr. Arjun Mehta, "
    "Dr. Kavita Rao, Dr. Rakesh Iyer, and Dr. Anjali Das."
)

        

        # GOT PATIENT: expect doctor preference
        if self.state == "got_patient":
            # match doctor by name mention
            doctors = ["Dr. Priya Nair", "Dr. Arjun Mehta", "Dr. Kavita Rao", "Dr. Rakesh Iyer", "Dr. Anjali Das"]
            chosen = None
            for d in doctors:
                if d.lower() in text.lower() or d.split()[-1].lower() in text.lower():
                    chosen = d
                    break
            if chosen:
                self.buffer["doctor"] = chosen
                self.state = "awaiting_date_pref"
                return self._say(
    f"Got it — {chosen} is available. "
    "Do you have a date preference for the appointment? "
    "or say 'Any' if you’re flexible."
)

            else:
                return self._say("Please specify a doctor from: Dr. Priya Nair, Dr. Arjun Mehta, Dr. Kavita Rao, Dr. Rakesh Iyer, Dr. Anjali Das.")

        # AWAIT DATE PREFERENCE
        if self.state == "awaiting_date_pref":
            if re.search(r"\bany\b", text, re.IGNORECASE):
                date_pref = None
            else:
                m_iso = ISO_DOB_RE.search(text)
                m_mm = MMDDYYYY_RE.search(text)
                date_pref = m_iso.group(0) if m_iso else (m_mm.group(0) if m_mm else None)
            self.buffer["date_pref"] = date_pref
            # duration: 60 if created_in_session else 30
            duration = 60 if self.buffer.get("created_in_session") else 30
            self.buffer["duration"] = duration
            # find slots
            doctor = self.buffer.get("doctor")
            slots_reply = self._list_slots_and_ask(doctor, duration)
            return slots_reply

        # AWAIT SLOT CHOICE
        if self.state == "awaiting_slot_choice":
            # expect a number
            try:
                idx = int(text.strip()) - 1
            except Exception:
                return self._say("Please reply with the slot number (e.g., '1')")
            slots = self.buffer.get("slots", [])
            if idx < 0 or idx >= len(slots):
                return self._say("Invalid slot number.")
            selected = slots[idx]["raw"]
            date = selected.get("Date") or selected.get("date")
            timeslot = selected.get("TimeSlot") or selected.get("TimeSlot") or selected.get("TimeSlot")
            # book
            pid = self.buffer.get("patient_id")
            doctor = self.buffer.get("doctor")
            appt_id = book_appointment(pid, doctor, date, timeslot)
            mark_confirmation_sent(appt_id, form_sent=True)
            self.state = "done"
            return self._say(f"Booked appointment {appt_id} for Patient {pid} with {doctor} on {date} at {timeslot}. Confirmation (simulated) sent.")

        # DONE
        if self.state == "done":
            if re.search(r"\b(reset|start over|new booking)\b", text, re.IGNORECASE):
                # reset conversation
                self.state = "start"
                self.buffer = {}
                return self._ask_name_dob()
            return self._say("Booking completed. Say 'reset' to start a new booking.")

        # fallback
        return self._say("Sorry — I couldn't understand. Please tell me your name and DOB to start.")

    # helper to list slots and prompt
    def _list_slots_and_ask(self, doctor: str, duration: int):
        slots = find_slots(doctor, duration=duration)
        if not slots:
            # IMPORTANT FIX: reset to got_patient so user can send a different doctor name
            self.state = "got_patient"
            return self._say(f"No {duration}-minute slots available for {doctor}. Try different date/doctor.")
        normalized = []
        for s in slots:
            date = s.get("Date") or s.get("date")
            ts = s.get("TimeSlot") or s.get("timeslot") or s.get("Time_Slot") or s.get("time_slot")
            normalized.append({"raw": s, "date": date, "timeslot": ts})
        self.buffer["slots"] = normalized
        self.state = "awaiting_slot_choice"
        lines = [f"I found {len(normalized)} option(s):"]
        for i, s in enumerate(normalized, start=1):
            lines.append(f"{i}. {s['date']} | {s['timeslot']}")
        lines.append("Reply with the option number to book.")
        return self._say("\n".join(lines))


def build_agent():
    return RuleBasedAgent()


def run_agent(agent_executor, user_input: str) -> str:
    return agent_executor.run(user_input)
