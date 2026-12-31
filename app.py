"""Meeting Minutes & Transcript Generator - Streamlit app.

Upload a meeting recording, add optional context, and download formatted Word
Meeting Minutes and a cleaned transcript. Audio is transcribed by Grok (default) or Google Gemini.
"""
import hmac
import os
import tempfile

import streamlit as st

import grok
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


def _resolve_grok_server_key():
    """XAI_API_KEY (or GROK_API_KEY), from Streamlit Secrets first, then the environment."""
    names = ("XAI_API_KEY", "GROK_API_KEY")
    try:
        for name in names:
            value = st.secrets.get(name, "")
            if value and str(value).strip():
                return str(value).strip()
    except Exception:
        pass
    for name in names:
        value = (os.environ.get(name) or "").strip()
        if value:
            return value
    return ""


def _resolve_api_key(provider):
    """Server-side key if configured; otherwise a masked sidebar field for local testing."""
    is_grok = provider == grok.PROVIDER_GROK
    key = _resolve_grok_server_key() if is_grok else _secret("GOOGLE_API_KEY")
    if key:
        return key
    label = "Grok API key" if is_grok else "Gemini API key"
    with st.sidebar:
        st.subheader(label)
        st.caption(f"No server key is configured, so enter a {'Grok' if is_grok else 'Gemini'} API key for this session. "
                   "On the hosted app this is stored in Secrets and colleagues never see this box.")
        return st.text_input(label, type="password",
                             key="session_grok_api_key" if is_grok else "session_api_key").strip()


# ---------------------------------------------------------------------------
# Page
# ---------------------------------------------------------------------------
_check_passcode()
st.title("📝 Meeting Minutes & Transcript Generator")
st.caption("Upload a meeting recording and get professionally formatted Meeting Minutes and a cleaned transcript in Word.")

key_notice = st.empty()

st.subheader("1. Upload Audio")
uploaded = st.file_uploader(
    "Choose a meeting recording",
    type=SUPPORTED_EXTENSIONS,
    help="Supported formats: MP3, WAV, M4A, MPEG, OGG, FLAC, AAC, MP4, WEBM. Maximum 500 MB.",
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
    provider = st.selectbox("AI provider", [grok.PROVIDER_GROK, grok.PROVIDER_GEMINI], index=0, key="provider")
    is_grok = provider == grok.PROVIDER_GROK
    provider_name = "Grok" if is_grok else "Gemini"
    language = st.selectbox("Language hint", LANGUAGE_OPTIONS, index=0)
    if is_grok:
        model_choice = st.selectbox("Grok model", grok.GROK_MODEL_CHOICES + [CUSTOM_MODEL], index=0,
                                    key="grok_model_choice")
        if model_choice == CUSTOM_MODEL:
            gemini_model = st.text_input("Custom Grok model ID", value=grok.DEFAULT_GROK_MODEL,
                                         key="custom_grok_model").strip()
        else:
            gemini_model = model_choice
    else:
        model_choice = st.selectbox("Gemini model", GEMINI_MODEL_CHOICES + [CUSTOM_MODEL], index=0,
                                    key="gemini_model_choice")
        if model_choice == CUSTOM_MODEL:
            gemini_model = st.text_input("Custom Gemini model ID", value=DEFAULT_GEMINI_MODEL).strip()
        else:
            gemini_model = model_choice

api_key = _resolve_api_key(provider)
if not api_key:
    key_notice.warning(f"The {provider_name} API key is not configured yet. Please contact the app owner, "
                       "or enter a key in the sidebar for local testing.")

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
        errors.append(f"No {provider_name} API key is available.")
    if not (want_minutes or want_transcript):
        errors.append("Please tick at least one output: Meeting Minutes or Cleaned Transcript.")
    if not gemini_model:
        errors.append(f"Please choose a {provider_name} model in Advanced Settings.")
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
        st.session_state.pop("raw_transcript", None)
        progress_bar = st.progress(0, text="Starting...")
        status = st.status("Working on your recording...", expanded=True)

        def on_progress(pct, message):
            progress_bar.progress(int(pct), text=f"{int(pct)}% · {message}")
            status.write(message)

        def keep_raw(raw):
            st.session_state["raw_transcript"] = raw

        extra = {}
        if is_grok:
            extra = {"provider": "grok", "base_url": _secret("XAI_BASE_URL"), "on_raw_transcript": keep_raw}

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
                **extra,
            )
            st.session_state["result"] = result
            if result.get("partial"):
                progress_bar.progress(100, text="Finished with a problem: transcript available")
                status.update(label="Processing incomplete; transcript available below.", state="error", expanded=False)
            elif result.get("no_match"):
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
        if result.get("partial"):
            st.warning(result.get("message", "Processing was incomplete."))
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
            elif result.get("partial"):
                st.caption("Meeting Minutes could not be created.")
            else:
                st.caption("Meeting Minutes were not requested.")
        with tabs[1]:
            if result.get("transcript_text"):
                if result.get("transcript_is_raw"):
                    st.caption("This is the original transcript, before AI cleaning.")
                st.markdown(result["transcript_text"])
            else:
                st.caption("The transcript was not requested.")

st.divider()
st.caption("Audio is sent securely to the selected AI provider (Grok by default, or Google Gemini) for transcription. "
           "Files uploaded to Gemini's file storage are deleted as soon as processing finishes. "
           "Please review names, figures and action items before sharing.")
