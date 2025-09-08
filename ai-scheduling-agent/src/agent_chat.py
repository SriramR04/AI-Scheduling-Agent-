# src/agent_chat.py
import os
import re
import streamlit as st
import pandas as pd

# Booking helpers (your existing functions)
from booking import (
    mark_confirmation_sent,
    mark_reminder,
    set_appointment_status,
    export_admin_report,
)

# Optional helpers — these may not exist, import defensively
try:
    from booking import record_reminder2_reply, record_reminder3_final
except Exception:
    record_reminder2_reply = None
    record_reminder3_final = None

# Import the fallback agent (your rule-based agent)
from agent import build_agent, run_agent

st.set_page_config(page_title="AI Scheduling Agent — Chat (Fallback)", layout="centered")

# -------------------------
# Safe rerun helper (works if st.experimental_rerun missing)
# -------------------------
def safe_rerun():
    try:
        st.experimental_rerun()
    except Exception:
        st.stop()

# -------------------------
# Chat UI helper (CSS + render functions)
# Paste this near top so styles load before messages render
# -------------------------
from html import escape

CHAT_CSS = """
<style>
.chat-row { display: flex; margin: 8px 0; align-items: flex-start; }
.chat-bubble {
  max-width: 78%;
  padding: 10px 14px;
  border-radius: 14px;
  line-height: 1.3;
  box-shadow: 0 1px 2px rgba(0,0,0,0.06);
  font-family: Inter, ui-sans-serif, system-ui, -apple-system, "Segoe UI", Roboto, "Helvetica Neue", Arial;
  font-size: 14px;
}
.chat-left { justify-content: flex-start; }
.chat-right { justify-content: flex-end; }
.bubble-left { background: #f1f5f9; color: #0f172a; border-top-left-radius: 4px; border-top-right-radius: 14px; border-bottom-right-radius: 14px; border-bottom-left-radius: 14px; }
.bubble-right { background: linear-gradient(90deg,#7c3aed,#4f46e5); color: white; border-top-left-radius: 14px; border-top-right-radius: 4px; border-bottom-right-radius: 14px; border-bottom-left-radius: 14px; }
.meta { font-size: 11px; color: #64748b; margin-top:6px; }
.chat-avatar { width:32px; height:32px; border-radius:50%; display:inline-block; margin:0 8px; }
.user-avatar { background: linear-gradient(90deg,#06b6d4,#3b82f6); }
.agent-avatar { background: linear-gradient(90deg,#f97316,#ef4444); }
.chat-container { padding: 12px 8px; }
.container-box { border: 1px solid #e2e8f0; border-radius:12px; padding: 8px; background: #ffffff; }
</style>
"""

def render_chat_css():
    st.markdown(CHAT_CSS, unsafe_allow_html=True)

def render_agent_message(text: str, meta: str = None):
    """Left-aligned agent message."""
    safe = escape(text).replace("\n", "<br>")
    html = f"""
    <div class="chat-row chat-left">
      <div style="display:flex; align-items:flex-start;">
        <div class="chat-avatar agent-avatar" title="Agent"></div>
      </div>
      <div class="chat-bubble bubble-left">
        {safe}
        {'<div class="meta">'+escape(meta)+'</div>' if meta else ''}
      </div>
    </div>
    """
    st.markdown(html, unsafe_allow_html=True)

def render_user_message(text: str, meta: str = None):
    """Right-aligned user message."""
    safe = escape(text).replace("\n", "<br>")
    html = f"""
    <div class="chat-row chat-right">
      <div class="chat-bubble bubble-right">
        {safe}
        {'<div class="meta" style="text-align:right;">'+escape(meta)+'</div>' if meta else ''}
      </div>
      <div style="display:flex; align-items:flex-start;">
        <div class="chat-avatar user-avatar" title="You"></div>
      </div>
    </div>
    """
    st.markdown(html, unsafe_allow_html=True)

# -------------------------
# Agent reminder block for agent_chat (linear, no timers)
# -------------------------
# Replace the existing agent_chat_reminder_block with this version
# Replace existing agent_chat_reminder_block with this function
def agent_chat_reminder_block(appointment_id: str):
    """
    Non-interactive reminder block for agent_chat:
      - Shows agent messages for Reminder 1, 2, 3 (no reply controls).
      - Marks Reminder1/2/3 as 'Sent' immediately in background (best-effort).
      - Persists 'Reminder1','Reminder2','Reminder3' columns in appointments.xlsx.
      - Keeps Export Admin Report button.
    """
    if not appointment_id:
        return

    key = f"agent_rem_{appointment_id}_"
    # one-time init: mark reminders Sent and persist to XLSX
    if key + "inited" not in st.session_state:
        st.session_state[key + "inited"] = True
        # Best-effort: mark via helper
        try:
            mark_reminder(appointment_id, "Reminder1", "Sent")
        except Exception:
            pass
        try:
            mark_reminder(appointment_id, "Reminder2", "Sent")
        except Exception:
            pass
        try:
            mark_reminder(appointment_id, "Reminder3", "Sent")
        except Exception:
            pass

        # persist flags into appointments.xlsx (non-fatal)
        try:
            import pandas as _pd
            df = _pd.read_excel(APPOINTMENTS_FILE)
            for col in ("Reminder1", "Reminder2", "Reminder3"):
                if col not in df.columns:
                    df[col] = ""
            df.loc[df["AppointmentID"] == appointment_id, "Reminder1"] = "Sent"
            df.loc[df["AppointmentID"] == appointment_id, "Reminder2"] = "Sent"
            df.loc[df["AppointmentID"] == appointment_id, "Reminder3"] = "Sent"
            df.to_excel(APPOINTMENTS_FILE, index=False)
        except Exception:
            # ignore persistence failures silently
            pass

    # Render chat UI messages (agent only) - no reply controls
    render_chat_css()
    st.markdown('<div class="container-box">', unsafe_allow_html=True)
    st.markdown("### 🔔 Agent Reminders (simulated) — all sent (simulated)")

    # Reminder 1 (info)
    render_agent_message(
        "Agent (Reminder 1): Your appointment is scheduled. (Info only)",
        meta="Reminder 1: Sent (simulated)"
    )
    st.write("Message: “This is a reminder of your appointment tomorrow at [time].”")
    st.markdown("---")

    # Reminder 2 (form completion) — show agent prompt only (no controls)
    render_agent_message(
        "Agent (Reminder 2): Have you completed your intake form?",
        meta="Reminder 2: Sent (simulated)"
    )
    st.write("Note: Intake form was sent with confirmation. (Simulated)")
    st.markdown("---")

    # Reminder 3 (final confirmation) — show agent prompt only (no controls)
    render_agent_message(
        "Agent (Reminder 3): Please confirm your visit today. Reply YES to confirm, NO to cancel.",
        meta="Reminder 3: Sent (simulated)"
    )
    st.write("Note: Final confirmation requested (simulated).")
    st.markdown("---")

    # Show stored (if any) replies/flags from XLSX so demoers can verify
    try:
        import pandas as _pd
        df = _pd.read_excel(APPOINTMENTS_FILE)
        row = df.loc[df["AppointmentID"] == appointment_id]
        if not row.empty:
            rem2 = row.iloc[0].get("Reminder2Reply", "")
            rem3 = row.iloc[0].get("Reminder3Reply", "")
            status = row.iloc[0].get("Status", "")
            if rem2:
                st.markdown(f"**Saved Reminder 2 reply:** {rem2}")
            if rem3:
                st.markdown(f"**Saved Reminder 3 reply:** {rem3}")
            if status:
                st.markdown(f"**Appointment status:** {status}")
    except Exception:
        # ignore read errors
        pass

    # Admin report button
    # Admin report button (download directly)
    try:
        path = export_admin_report()
        with open(path, "rb") as f:
            st.download_button(
                label="📤 Export Admin Report ⬇️",
                data=f.read(),
                file_name=os.path.basename(path),
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=key + "export_dl"
            )
    except FileNotFoundError:
        st.error("Report not found.")
    except Exception as e:
        st.error(f"Failed to export report: {e}")

    st.markdown("</div>", unsafe_allow_html=True)





# -------------------------
# Init agent + chat state
# -------------------------
if "agent_executor" not in st.session_state:
    st.session_state.agent_executor = build_agent()
if "chat_history" not in st.session_state:
    st.session_state.chat_history = []  # list of (role, text)

DATA_DIR = os.path.join(os.path.dirname(__file__), "..", "data")
APPOINTMENTS_FILE = os.path.abspath(os.path.join(DATA_DIR, "appointments.xlsx"))

# -------------------------
# Page header & sidebar
# -------------------------
st.title("🤖 AI Scheduling Agent(Fallback)")
st.write(
    "Talk to the receptionist. Example: "
    "\"I'm Riya Sharma, DOB 1998-04-12\""
)
#st.caption("This fallback agent is rule-based and updates the real Excel files in /data (no OpenAI required).")

with st.sidebar:
    st.header("Demo controls")
    if st.button("Show last 5 appointments (from Excel)"):
        try:
            df = pd.read_excel(APPOINTMENTS_FILE)
            st.dataframe(df.tail(5).reset_index(drop=True))
        except FileNotFoundError:
            st.warning("appointments.xlsx not found in data/. Make sure the file exists.")
        except Exception as e:
            st.error(f"Failed to read appointments.xlsx: {e}")

    if st.button("Open data folder"):
        st.write(f"Data path: `{os.path.abspath(DATA_DIR)}`")

st.divider()

# -------------------------
# Show chat history (with new chat UI)
# -------------------------
render_chat_css()
st.markdown('<div class="chat-container">', unsafe_allow_html=True)
for role, text in st.session_state.chat_history:
    if role == "user":
        render_user_message(text)
    else:
        render_agent_message(text)
st.markdown('</div>', unsafe_allow_html=True)

# -------------------------
# Chat input
# -------------------------
user_input = st.chat_input("Type your request here… (e.g., I'm John Doe, DOB 1992-05-15)")
if user_input:
    # append and show user message
    st.session_state.chat_history.append(("user", user_input))
    render_user_message(user_input)

    # call the fallback agent
    try:
        reply = run_agent(st.session_state.agent_executor, user_input)
    except Exception as e:
        reply = f"Agent error: {e}"

    # append and show assistant reply
    st.session_state.chat_history.append(("assistant", reply))
    render_agent_message(reply)

    # detect appointment id in assistant reply and save to session state
    match = re.search(r"\bA\d{3,}\b", reply)
    if match:
        appt_id = match.group(0)
        st.session_state.appointment_id = appt_id
        # show reminder UI immediately
        st.success(f"Detected Appointment ID: {appt_id} — showing reminder UI below.")
        agent_chat_reminder_block(st.session_state.get("appointment_id"))
    else:
        # if there's already an appointment in session, still show reminders
        if st.session_state.get("appointment_id"):
            agent_chat_reminder_block(st.session_state.get("appointment_id"))

    # Helpful note for demoers
    st.info("Note: If a booking or update occurred, the Excel files in the `data/` folder were updated accordingly.")
