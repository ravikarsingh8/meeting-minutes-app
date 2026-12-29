"""Meeting Minutes & Transcript Generator - Streamlit app.

Upload a meeting recording, add optional context, and download formatted Word
Meeting Minutes and a cleaned transcript. Audio is transcribed by Google Gemini.
"""
import hmac
import os
import tempfile

import streamlit as st

import pipeline
from pipeline import (
    DEFAULT_GEMINI_MODEL,
    DOCX_MIME,
    GEMINI_MODEL_CHOICES,
    SUPPORTED_EXTENSIONS,
    PipelineError,
)

st.set_page_config(page_title="Meeting Minutes & Transcript Generator", page_icon="📝", layout="centered")

CUSTOM_MODEL = "Custom model ID..."
LANGUAGE_OPTIONS = ["Auto-detect", "English", "Hindi"]


# ---------------------------------------------------------------------------
# Secrets helpers
# ---------------------------------------------------------------------------
def _secret(name):
    """Read a secret from st.secrets, then the environment. Returns '' if missing."""
    try:
        value = st.secrets.get(name, "")
        if value:
            return str(value).strip()
    except Exception:
        pass
    return (os.environ.get(name) or "").strip()


def _check_passcode():
    """Optional team passcode gate. Does nothing if APP_PASSCODE is not set."""
    expected = _secret("APP_PASSCODE")
    if not expected:
        return
    if st.session_state.get("passcode_ok"):
        return
    st.title("📝 Meeting Minutes & Transcript Generator")
    st.write("This app is for team members. Please enter the team passcode to continue.")
    with st.form("passcode_form"):
        entered = st.text_input("Team passcode", type="password")
        submitted = st.form_submit_button("Unlock")
    if submitted:
        if hmac.compare_digest(entered.strip().encode(), expected.encode()):
            st.session_state["passcode_ok"] = True
            st.rerun()
        else:
            st.error("Incorrect passcode. Please try again.")
    st.stop()


def _resolve_api_key():
    """Server-side key if configured; otherwise a masked sidebar field for local testing."""
    key = _secret("GOOGLE_API_KEY")
    if key:
        return key
    with st.sidebar:
        st.subheader("Gemini API key")
        st.caption("No server key is configured, so enter a Gemini API key for this session. "
                   "On the hosted app this is stored in Secrets and colleagues never see this box.")
        return st.text_input("Gemini API key", type="password", key="session_api_key").strip()


# ---------------------------------------------------------------------------
# Page
# ---------------------------------------------------------------------------
_check_passcode()
api_key = _resolve_api_key()

st.title("📝 Meeting Minutes & Transcript Generator")
st.caption("Upload a meeting recording and get professionally formatted Meeting Minutes and a cleaned transcript in Word.")

if not api_key:
    st.warning("The Gemini API key is not configured yet. Please contact the app owner, "
               "or enter a key in the sidebar for local testing.")

st.subheader("1. Upload Audio")
uploaded = st.file_uploader(
    "Choose a meeting recording",
    type=SUPPORTED_EXTENSIONS,
    help="Supported formats: MP3, WAV, M4A, MPEG, OGG, FLAC, AAC, MP4, WEBM. Maximum 1 GB.",
)

st.subheader("2. Meeting Context (Optional)")
user_context = st.text_area(
    "Meeting context",
    placeholder=("e.g., Monthly review meeting on NQAS and Kayakalp in Nagaland, chaired by Dr. ... "
                 "Participants: state NHM team, district programme officers. "
                 "Add attendee names and acronyms so they are spelled correctly."),
    height=120,
    label_visibility="collapsed",
)

with st.expander("3. Focus / Large Recording Options (Optional)"):
    st.caption("Limit the output to part of a long recording, or to one topic. "
               "Timestamps in the documents always follow the original recording.")
    c1, c2 = st.columns(2)
    with c1:
        start_time = st.text_input("Start Time", placeholder="e.g. 00:25:00", help="HH:MM:SS or MM:SS")
    with c2:
        end_time = st.text_input("End Time", placeholder="e.g. 00:55:00", help="HH:MM:SS or MM:SS")
    focus_topic = st.text_input(
        "Focus Topic",
        placeholder="e.g., NQAS certification in Nagaland (leave blank for the full recording)",
    )

st.subheader("4. Outputs")
o1, o2 = st.columns(2)
with o1:
    want_minutes = st.checkbox("Generate Meeting Minutes (.docx)", value=True)
with o2:
    want_transcript = st.checkbox("Generate Cleaned Transcript (.docx)", value=True)

with st.expander("Advanced Settings"):
    language = st.selectbox("Language hint", LANGUAGE_OPTIONS, index=0)
    model_choice = st.selectbox("Gemini model", GEMINI_MODEL_CHOICES + [CUSTOM_MODEL], index=0)
    if model_choice == CUSTOM_MODEL:
        gemini_model = st.text_input("Custom Gemini model ID", value=DEFAULT_GEMINI_MODEL).strip()
    else:
        gemini_model = model_choice

generate = st.button("Generate Minutes & Transcript", type="primary", use_container_width=True)


def _save_upload(uploaded_file, folder):
    ext = os.path.splitext(uploaded_file.name)[1].lower() or ".mp3"
    path = os.path.join(folder, "input" + ext)
    uploaded_file.seek(0)
    with open(path, "wb") as f:
        while True:
            chunk = uploaded_file.read(8 * 1024 * 1024)
            if not chunk:
                break
            f.write(chunk)
    return path


if generate:
    errors = []
    if uploaded is None:
        errors.append("Please upload an audio file first.")
    if not api_key:
        errors.append("No Gemini API key is available.")
    if not (want_minutes or want_transcript):
        errors.append("Please tick at least one output: Meeting Minutes or Cleaned Transcript.")
    if not gemini_model:
        errors.append("Please choose a Gemini model in Advanced Settings.")
    try:
        s = pipeline.parse_timestamp_to_seconds(start_time)
        e = pipeline.parse_timestamp_to_seconds(end_time)
        pipeline.validate_time_range(s, e)
    except ValueError as ve:
        errors.append(str(ve))

    if errors:
        for err in errors:
            st.error(err)
    else:
        st.session_state.pop("result", None)
        progress_bar = st.progress(0, text="Starting...")
        status = st.status("Working on your recording...", expanded=True)

        def on_progress(pct, message):
            progress_bar.progress(int(pct), text=f"{int(pct)}% · {message}")
            status.write(message)

        tmp_dir = tempfile.mkdtemp(prefix="mm_upload_")
        try:
            audio_path = _save_upload(uploaded, tmp_dir)
            result = pipeline.run_pipeline(
                audio_path,
                original_filename=uploaded.name,
                user_context=user_context,
                start_time=start_time,
                end_time=end_time,
                focus_topic=focus_topic,
                language=language,
                gemini_model=gemini_model,
                api_key=api_key,
                want_minutes=want_minutes,
                want_transcript=want_transcript,
                progress=on_progress,
                work_root=tmp_dir,
            )
            st.session_state["result"] = result
            if result.get("no_match"):
                progress_bar.progress(100, text="Finished: no matching discussion found")
                status.update(label="No matching discussion found", state="complete", expanded=False)
            else:
                status.update(label="Done! Your documents are ready below.", state="complete", expanded=False)
        except (ValueError, PipelineError, FileNotFoundError) as err:
            progress_bar.empty()
            status.update(label="Could not finish", state="error", expanded=True)
            st.error(str(err))
        except Exception as err:  # unexpected
            progress_bar.empty()
            status.update(label="Could not finish", state="error", expanded=True)
            st.error(f"Something went wrong: {err}")
        finally:
            import shutil
            shutil.rmtree(tmp_dir, ignore_errors=True)


# ---------------------------------------------------------------------------
# Results (kept in session state so download clicks do not clear them)
# ---------------------------------------------------------------------------
result = st.session_state.get("result")
if result:
    if result.get("no_match"):
        st.warning(result.get("message", "No matching discussion was found."))
    elif result.get("ok"):
        st.subheader("5. Download")
        d1, d2 = st.columns(2)
        with d1:
            if result.get("minutes_docx"):
                st.download_button(
                    "⬇️ Download Meeting Minutes (.docx)",
                    data=result["minutes_docx"],
                    file_name=result["minutes_filename"],
                    mime=DOCX_MIME,
                    type="primary",
                    use_container_width=True,
                    key="dl_minutes",
                )
        with d2:
            if result.get("transcript_docx"):
                st.download_button(
                    "⬇️ Download Transcript (.docx)",
                    data=result["transcript_docx"],
                    file_name=result["transcript_filename"],
                    mime=DOCX_MIME,
                    type="primary",
                    use_container_width=True,
                    key="dl_transcript",
                )

        tabs = st.tabs(["Meeting Minutes", "Cleaned Transcript"])
        with tabs[0]:
            if result.get("minutes_text"):
                st.markdown(result["minutes_text"])
            else:
                st.caption("Meeting Minutes were not requested.")
        with tabs[1]:
            if result.get("transcript_text"):
                st.markdown(result["transcript_text"])
            else:
                st.caption("The transcript was not requested.")

st.divider()
st.caption("Audio is sent securely to Google Gemini for transcription and deleted from Gemini's storage "
           "as soon as processing finishes. Please review names, figures and action items before sharing.")
