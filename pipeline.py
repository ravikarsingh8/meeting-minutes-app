"""Core pipeline for the Meeting Minutes & Transcript Generator (Streamlit edition).

Audio -> Gemini native audio understanding (Files API) -> timestamped transcript
      -> Gemini structured Meeting Minutes -> formatted Word documents.

No local Whisper is used, so the app runs on Streamlit Community Cloud's free CPU tier.
The Markdown -> Word conversion is copied unchanged from the verified Colab notebook
(Audio_to_Meeting_Minutes_Colab.ipynb) so both tools produce identical documents.
"""
import html
import io
import os
import re
import shutil
import subprocess
import tempfile
import time

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

DOC_FONT = "Calibri"
ACCENT = RGBColor(0x2F, 0x2A, 0x72)      # indigo
TABLE_HEADER_FILL = "2F2A72"

DEFAULT_GEMINI_MODEL = "gemini-3.5-flash-lite"
GEMINI_MODEL_CHOICES = ["gemini-3.5-flash-lite", "gemini-3.5-flash", "gemini-2.5-flash-lite"]
NO_MATCH = "NO_MATCHING_DISCUSSION"
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
SUPPORTED_EXTENSIONS = ["mp3", "wav", "m4a", "mpeg", "ogg", "flac", "aac", "mp4", "webm"]

AUDIO_MIME_TYPES = {
    ".mp3": "audio/mp3",
    ".mpeg": "audio/mpeg",
    ".wav": "audio/wav",
    ".m4a": "audio/mp4",
    ".mp4": "audio/mp4",
    ".ogg": "audio/ogg",
    ".flac": "audio/flac",
    ".aac": "audio/aac",
    ".webm": "audio/webm",
}

# Files above this size that are not already compact get re-encoded to mono MP3 before upload.
COMPRESS_THRESHOLD_BYTES = 40 * 1024 * 1024
COMPACT_EXTENSIONS = {".mp3", ".m4a", ".aac", ".ogg", ".mpeg"}


class PipelineError(RuntimeError):
    """An error whose message is safe and useful to show to the user."""


# ---------------------------------------------------------------------------
# Gemini client
# ---------------------------------------------------------------------------
def get_gemini_client(api_key):
    """Create a google-genai client from the given API key."""
    api_key = (api_key or "").strip()
    if not api_key:
        raise PipelineError(
            "No Gemini API key is configured. The app owner should add GOOGLE_API_KEY in the app's Secrets."
        )
    from google import genai
    return genai.Client(api_key=api_key)


def _strip_code_fence(text):
    text = (text or "").strip()
    fence = re.match(r"^\x60\x60\x60[a-zA-Z]*\s*\n(.*)\n\x60\x60\x60$", text, flags=re.DOTALL)
    if fence:
        text = fence.group(1).strip()
    return text


def _response_text(response):
    try:
        return getattr(response, "text", None) or ""
    except Exception:
        # response.text raises if the candidate has no text parts (e.g. blocked output).
        return ""


def _friendly_gemini_error(exc, model):
    msg = str(exc)
    low = msg.lower()
    if "api key" in low or "api_key" in low or "unauthenticated" in low or "401" in low:
        return PipelineError("The Gemini API key was rejected. Please check GOOGLE_API_KEY in the app's Secrets.")
    if "not found" in low or "404" in low or "no longer available" in low:
        return PipelineError(
            f"The Gemini model '{model}' is not available for this API key. "
            "Open Advanced Settings and choose or type another model ID. "
            f"(Details: {msg[:300]})"
        )
    if "resource_exhausted" in low or "429" in low or "quota" in low:
        return PipelineError(
            "Gemini's usage limit was reached for this API key. Please wait a few minutes and try again."
        )
    if "permission" in low or "403" in low:
        return PipelineError("This Gemini API key does not have permission to use the selected model.")
    return PipelineError(f"Gemini request failed: {msg[:500]}")


def _gemini_generate(client, model, contents, what="response"):
    try:
        response = client.models.generate_content(model=model, contents=contents)
    except Exception as e:
        raise _friendly_gemini_error(e, model) from e
    text = _strip_code_fence(_response_text(response))
    if not text:
        raise PipelineError(
            f"Gemini ({model}) returned an empty {what}. Try again, or choose another Gemini model in Advanced Settings."
        )
    return text


# ---------------------------------------------------------------------------
# Timestamps and audio preparation
# ---------------------------------------------------------------------------
def _format_timestamp(seconds):
    seconds = int(seconds or 0)
    hours, rem = divmod(seconds, 3600)
    minutes, secs = divmod(rem, 60)
    if hours:
        return f"{hours:d}:{minutes:02d}:{secs:02d}"
    return f"{minutes:02d}:{secs:02d}"


def _format_hhmmss(seconds):
    seconds = int(round(seconds or 0))
    hours, rem = divmod(seconds, 3600)
    minutes, secs = divmod(rem, 60)
    return f"{hours:02d}:{minutes:02d}:{secs:02d}"


def parse_timestamp_to_seconds(ts_str):
    """Convert 'SS', 'MM:SS' or 'HH:MM:SS' to seconds (float). Empty/None returns None."""
    if ts_str is None:
        return None
    s = str(ts_str).strip()
    if not s:
        return None
    parts = s.split(":")
    if len(parts) > 3 or not all(re.fullmatch(r"\d+(\.\d+)?", p.strip()) for p in parts):
        raise ValueError(
            f"Invalid time '{ts_str}'. Use seconds (90), MM:SS (25:00) or HH:MM:SS (00:25:00)."
        )
    nums = [float(p) for p in parts]
    if len(nums) >= 2 and nums[-1] >= 60:
        raise ValueError(f"Invalid time '{ts_str}': seconds must be below 60.")
    if len(nums) == 3 and nums[1] >= 60:
        raise ValueError(f"Invalid time '{ts_str}': minutes must be below 60.")
    seconds = 0.0
    for n in nums:
        seconds = seconds * 60 + n
    return seconds


def validate_time_range(start_sec, end_sec, duration_sec=None):
    """Raise ValueError if the start/end range is not usable."""
    if start_sec is not None and end_sec is not None and end_sec <= start_sec:
        raise ValueError(
            f"End Time ({_format_timestamp(end_sec)}) must be later than Start Time ({_format_timestamp(start_sec)})."
        )
    if duration_sec:
        if start_sec is not None and start_sec >= duration_sec:
            raise ValueError(
                f"Start Time ({_format_timestamp(start_sec)}) is at or after the end of the recording "
                f"({_format_timestamp(duration_sec)})."
            )
        # An End Time beyond the recording length is harmless: ffmpeg simply stops at the end.


def get_audio_duration_sec(path):
    """Return audio duration in seconds using ffprobe, or None if unavailable."""
    try:
        r = subprocess.run(
            ["ffprobe", "-v", "error", "-show_entries", "format=duration",
             "-of", "default=noprint_wrappers=1:nokey=1", path],
            check=True, capture_output=True, text=True,
        )
        return float(r.stdout.strip())
    except Exception:
        return None


def _run_ffmpeg(cmd):
    try:
        subprocess.run(cmd, check=True, capture_output=True)
    except FileNotFoundError as e:
        raise PipelineError(
            "ffmpeg was not found on the server. On Streamlit Community Cloud, make sure packages.txt "
            "containing 'ffmpeg' is in the repository root."
        ) from e
    except subprocess.CalledProcessError as e:
        err = (e.stderr or b"").decode(errors="replace").strip()
        raise PipelineError(f"The audio file could not be processed. It may be damaged or in an unsupported format. "
                            f"({err[-300:]})") from e


def trim_audio_with_ffmpeg(input_path, start_sec=None, end_sec=None, output_path=None):
    """Cut [start_sec, end_sec] from input_path with ffmpeg and return the clip path.

    The clip is written as a compact mono MP3 (48 kbps, 16 kHz) so long recordings upload quickly.
    """
    if not os.path.exists(input_path):
        raise FileNotFoundError(f"Audio file not found at '{input_path}'")
    if start_sec is None and end_sec is None:
        return input_path
    if output_path is None:
        base = os.path.splitext(os.path.basename(input_path))[0]
        output_path = os.path.join(tempfile.gettempdir(), f"{base}_clip.mp3")

    cmd = ["ffmpeg", "-y", "-hide_banner", "-loglevel", "error"]
    if start_sec is not None:
        cmd += ["-ss", f"{float(start_sec):.3f}"]
    cmd += ["-i", input_path]
    if end_sec is not None:
        length = float(end_sec) - float(start_sec or 0.0)
        if length <= 0:
            raise ValueError("End Time must be later than Start Time.")
        cmd += ["-t", f"{length:.3f}"]
    cmd += ["-vn", "-ac", "1", "-ar", "16000"]
    if output_path.lower().endswith(".wav"):
        cmd += ["-c:a", "pcm_s16le"]
    else:
        cmd += ["-c:a", "libmp3lame", "-b:a", "48k"]
    cmd += [output_path]
    _run_ffmpeg(cmd)
    return output_path


def compress_audio_with_ffmpeg(input_path, output_path):
    """Re-encode audio to compact mono MP3 (48 kbps, 16 kHz)."""
    cmd = ["ffmpeg", "-y", "-hide_banner", "-loglevel", "error", "-i", input_path,
           "-vn", "-ac", "1", "-ar", "16000", "-c:a", "libmp3lame", "-b:a", "48k", output_path]
    _run_ffmpeg(cmd)
    return output_path


def safe_stem(filename):
    """Filesystem/download-safe base name without extension."""
    stem = os.path.splitext(os.path.basename(filename or "meeting"))[0]
    stem = re.sub(r"[^\w\-. ]+", "_", stem).strip(" ._")
    return stem or "meeting"


# ---------------------------------------------------------------------------
# Gemini Files API: upload, wait, delete
# ---------------------------------------------------------------------------
def _state_name(file_obj):
    state = getattr(file_obj, "state", None)
    if state is None:
        return "ACTIVE"
    name = getattr(state, "name", None)
    return str(name if name is not None else state).upper().split(".")[-1]


def upload_audio_to_gemini(client, path, poll_interval=2.0, timeout_sec=900):
    """Upload an audio file with the Gemini Files API and wait until it is ACTIVE."""
    ext = os.path.splitext(path)[1].lower()
    mime = AUDIO_MIME_TYPES.get(ext)
    try:
        if mime:
            uploaded = client.files.upload(file=path, config={"mime_type": mime})
        else:
            uploaded = client.files.upload(file=path)
    except Exception as e:
        raise _friendly_gemini_error(e, "Files API") from e

    waited = 0.0
    while _state_name(uploaded) == "PROCESSING":
        if waited >= timeout_sec:
            _delete_gemini_file(client, uploaded)
            raise PipelineError("Gemini took too long to prepare the audio file. Please try again.")
        time.sleep(poll_interval)
        waited += poll_interval
        try:
            uploaded = client.files.get(name=uploaded.name)
        except Exception as e:
            _delete_gemini_file(client, uploaded)
            raise _friendly_gemini_error(e, "Files API") from e
    if _state_name(uploaded) == "FAILED":
        _delete_gemini_file(client, uploaded)
        raise PipelineError("Gemini could not process this audio file. Try converting it to MP3 and upload again.")
    return uploaded


def _delete_gemini_file(client, uploaded):
    """Delete an uploaded file from Gemini storage; never raises."""
    name = getattr(uploaded, "name", None)
    if not name:
        return False
    try:
        client.files.delete(name=name)
        return True
    except Exception:
        return False


# ---------------------------------------------------------------------------
# Step 1: transcription with Gemini
# ---------------------------------------------------------------------------
def _language_instruction(language):
    lang = (language or "").strip().lower()
    if lang in ("", "auto", "auto-detect", "autodetect"):
        return ("- Keep the original language(s) of the speech. Do not translate. If speakers mix languages "
                "(for example Hindi and English), keep each part as spoken.\n")
    if lang in ("english", "en"):
        return ("- The meeting is expected to be mainly in English. Write the transcript in English, keeping the "
                "original language of any passage spoken in another language.\n")
    if lang in ("hindi", "hi"):
        return ("- The meeting is expected to be mainly in Hindi. Transcribe Hindi speech in Hindi (Devanagari script) "
                "and keep English words or passages as spoken. Do not translate.\n")
    return f"- The meeting is expected to be mainly in {language}. Keep the original language of the speech.\n"


def build_transcription_prompt(user_context="", focus_topic="", time_offset_sec=0.0, language="Auto-detect",
                               clip_duration_sec=None):
    offset = float(time_offset_sec or 0.0)
    context_block = (
        "Meeting context provided by the user (use it to spell names, places, programmes and acronyms correctly):\n"
        f"{user_context.strip()}\n\n"
        if user_context and user_context.strip() else ""
    )
    if offset > 0:
        clock_rule = (
            f"- The attached audio is a clip cut from a longer recording. The clip starts at "
            f"{_format_hhmmss(offset)} ({int(round(offset))} seconds) on the original recording clock. "
            "Write every timestamp on the ORIGINAL recording clock, i.e. add this offset to the position within the clip. "
            f"So the first moment of the clip is [{_format_hhmmss(offset)}].\n"
        )
    else:
        clock_rule = "- Timestamps refer to the position in the recording, starting at [00:00:00].\n"
    if clip_duration_sec:
        clock_rule += (f"- The attached audio is about {_format_hhmmss(clip_duration_sec)} long; do not write timestamps "
                       "beyond its end.\n")

    focus_rule = ""
    if focus_topic and focus_topic.strip():
        ft = focus_topic.strip()
        focus_rule = (
            f"- FOCUS TOPIC: {ft}\n"
            "  Locate EVERY part of the audio where this topic is discussed, including closely related questions, "
            "decisions and action items. Judge the topic by meaning, not only exact words.\n"
            "  Transcribe ONLY those parts. Before each kept part, write a separate line with the time window on the "
            "original recording clock, like: [01:15:16 - 01:16:52] --- Focus-topic segment ---\n"
            f"  If the topic is not discussed anywhere in the audio, reply with exactly {NO_MATCH} and nothing else.\n"
        )

    return (
        "You are an expert meeting transcriptionist. Listen to the attached audio recording carefully and produce an "
        "accurate, clean, verbatim transcript.\n\n"
        "Rules:\n"
        "- Transcribe everything that is said, in order. Do not summarise, and do not invent or omit content.\n"
        "- Start a new line for each speaker turn or natural segment, and begin each line with its start time in "
        "square brackets in HH:MM:SS format, for example [00:04:12].\n"
        + clock_rule +
        "- If different speakers can be distinguished, label each turn in bold, using the speaker's name when it is "
        "known from the audio or the context, otherwise **Speaker 1:**, **Speaker 2:**, and so on.\n"
        "- Add correct punctuation and capitalisation. Remove only filler sounds, false starts and accidental repetitions.\n"
        "- Spell names, places, programmes and acronyms correctly (for example NQAS, IPHS, NHM, RRC-NE, Kayakalp), "
        "using the meeting context where provided.\n"
        "- Mark unintelligible passages as [inaudible].\n"
        + _language_instruction(language)
        + focus_rule +
        "- Return Markdown only: plain timestamped lines, **bold** for speaker labels. No preamble, no commentary "
        "and no code fences.\n\n"
        + context_block
    ).rstrip() + "\n"


def transcribe_audio_with_gemini(client, uploaded_file, user_context="", focus_topic="", time_offset_sec=0.0,
                                gemini_model=DEFAULT_GEMINI_MODEL, language="Auto-detect", clip_duration_sec=None):
    """Step 1: ask Gemini to transcribe an uploaded audio file into a timestamped transcript.

    With focus_topic, only the parts discussing that topic are transcribed; if none match, the
    returned text is the sentinel NO_MATCHING_DISCUSSION.
    """
    prompt = build_transcription_prompt(user_context, focus_topic, time_offset_sec, language, clip_duration_sec)
    return _gemini_generate(client, gemini_model, [uploaded_file, prompt], what="transcript")


def is_no_match(text):
    """True if Gemini reported that the focus topic is not discussed."""
    t = _strip_code_fence(text or "")
    t = re.sub(r"[*_\x60\"'.\s]", "", t).upper()
    target = NO_MATCH.replace("_", "")
    return t == target or (target in t and len(t) < len(target) + 40)


# ---------------------------------------------------------------------------
# Step 2: structured Meeting Minutes
# ---------------------------------------------------------------------------
def generate_contextual_meeting_minutes(transcript_text, user_context="", client=None,
                                        gemini_model=DEFAULT_GEMINI_MODEL, focus_topic=""):
    """Draft structured Meeting Minutes in Markdown from a transcript, guided by optional context."""
    if client is None:
        client = get_gemini_client(os.environ.get("GOOGLE_API_KEY", ""))

    context_prompt = (
        f"Additional Meeting Context / Objectives:\n{user_context.strip()}\n\n"
        if user_context and user_context.strip() else ""
    )
    prompt = (
        "You are an expert executive assistant. Convert the following speech-to-text transcript "
        "into highly professional, structured Meeting Minutes. Use any provided context to correctly interpret terms, names, and objectives.\n\n"
        f"{context_prompt}"
        "Write the minutes in Markdown, in English. Ensure the final output has these exact clear sections, "
        "each introduced by a level-2 Markdown heading (##):\n"
        "1. Document Header: Title (Meeting Minutes), Date/Location/Context (infer from the text/context, otherwise use placeholders).\n"
        "2. Executive Summary: A brief overview of the meeting purpose and core message.\n"
        "3. Key Discussions & Topics: Structured bulleted sections mapping out the main items discussed. "
        "Where the transcript shows timestamps, cite them in [HH:MM:SS] format.\n"
        "4. Decisions Made: Key decisions agreed upon during the meeting.\n"
        "5. Action Plan & Milestones: A Markdown table with exactly these columns: "
        "| Owner | Task | Target Date | Checkpoint Frequency |, based on the transcript details. "
        "Write 'Not specified' where the transcript gives no owner, date or frequency.\n"
        "6. Sustainability & Future Steps: Notes on maintaining standards, surveillance, or next steps.\n\n"
        + (
            f"FOCUS TOPIC: {focus_topic.strip()}. Base the minutes ONLY on the parts of the transcript relevant to this topic: "
            "its discussions, decisions and action items. In section 1 (Document Header), add a line "
            f"'**Focus topic:** {focus_topic.strip()}' stating that these minutes cover only this topic. "
            "Where the transcript shows timestamps, cite them in [HH:MM:SS] format in the discussions and decisions. "
            "If the topic is not discussed, say so plainly in the Executive Summary and do not fill the minutes with unrelated content.\n\n"
            if focus_topic and focus_topic.strip() else ""
        )
        + "Use only information supported by the transcript or the context; do not invent decisions, owners or dates. "
        "Return Markdown only, with no preamble and no code fences.\n\n"
        f"Transcript:\n{transcript_text}"
    )
    return _gemini_generate(client, gemini_model, prompt, what="Meeting Minutes")


# ---------------------------------------------------------------------------
# Markdown -> Word
# ---------------------------------------------------------------------------
_INLINE_RE = re.compile(
    r"(\*\*\*(?=\S)(.+?)(?<=\S)\*\*\*"
    r"|\*\*(?=\S)(.+?)(?<=\S)\*\*"
    r"|__(?=\S)(.+?)(?<=\S)__"
    r"|(?<![\w*])\*(?=\S)(.+?)(?<=\S)\*(?![\w*])"
    r"|(?<![\w_])_(?=\S)(.+?)(?<=\S)_(?![\w_]))",
    flags=re.DOTALL,
)
_HEADING_RE = re.compile(r"^(#{1,6})\s+(.*)$")
_BULLET_RE = re.compile(r"^[-*+•]\s+(.*)$")
_NUMBER_RE = re.compile(r"^(\d+)[.)]\s+(.*)$")
_HR_RE = re.compile(r"^\s*([-*_])(\s*\1){2,}\s*$")
_TABLE_SEP_RE = re.compile(r"^\s*\|?\s*:?-{1,}:?\s*(\|\s*:?-{1,}:?\s*)*\|?\s*$")


def _clean_inline_text(text):
    text = html.unescape(text)
    text = re.sub(r"\x60([^\x60]*)\x60", r"\1", text)          # inline code
    text = re.sub(r"\[([^\]]+)\]\((?:[^)]+)\)", r"\1", text)   # links -> link text
    return text


def _add_runs(paragraph, text, bold=False, italic=False, size=None, color=None):
    """Add text to a paragraph, converting **bold**, *italic* and ***both*** into formatted runs."""
    text = _clean_inline_text(text)
    pos = 0
    for m in _INLINE_RE.finditer(text):
        if m.start() > pos:
            _plain_run(paragraph, text[pos:m.start()], bold, italic, size, color)
        if m.group(2) is not None:
            _add_runs(paragraph, m.group(2), True, True, size, color)
        elif m.group(3) is not None:
            _add_runs(paragraph, m.group(3), True, italic, size, color)
        elif m.group(4) is not None:
            _add_runs(paragraph, m.group(4), True, italic, size, color)
        elif m.group(5) is not None:
            _add_runs(paragraph, m.group(5), bold, True, size, color)
        elif m.group(6) is not None:
            _add_runs(paragraph, m.group(6), bold, True, size, color)
        pos = m.end()
    if pos < len(text):
        _plain_run(paragraph, text[pos:], bold, italic, size, color)


def _plain_run(paragraph, text, bold, italic, size, color):
    text = text.replace("**", "")  # never leave stray bold markers in the document
    if not text:
        return
    run = paragraph.add_run(text)
    run.bold = bold or None
    run.italic = italic or None
    if size is not None:
        run.font.size = size
    if color is not None:
        run.font.color.rgb = color


def _set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def _set_table_borders(table):
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "8C8C9E")
        borders.append(el)
    tbl_pr.append(borders)


def _split_table_row(line):
    line = line.strip()
    if line.startswith("|"):
        line = line[1:]
    if line.endswith("|") and not line.endswith("\\|"):
        line = line[:-1]
    cells = re.split(r"(?<!\\)\|", line)
    return [c.replace("\\|", "|").strip() for c in cells]


def _add_markdown_table(doc, rows):
    n_cols = max(len(r) for r in rows)
    table = doc.add_table(rows=len(rows), cols=n_cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True
    _set_table_borders(table)
    for r_idx, row in enumerate(rows):
        for c_idx in range(n_cols):
            cell = table.cell(r_idx, c_idx)
            para = cell.paragraphs[0]
            para.paragraph_format.space_after = Pt(2)
            para.paragraph_format.space_before = Pt(2)
            value = row[c_idx] if c_idx < len(row) else ""
            if r_idx == 0:
                _set_cell_shading(cell, TABLE_HEADER_FILL)
                _add_runs(para, value, bold=True, size=Pt(10.5), color=RGBColor(0xFF, 0xFF, 0xFF))
            else:
                if r_idx % 2 == 0:
                    _set_cell_shading(cell, "F1F0F8")
                _add_runs(para, value, size=Pt(10.5))
    # Repeat the header row on each page.
    tr_pr = table.rows[0]._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return table


def _add_page_number_field(paragraph):
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    cached = OxmlElement("w:t")
    cached.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for el in (begin, instr, separate, cached, end):
        run._r.append(el)
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)


def _setup_document(doc, doc_title, subtitle, header_note=""):
    for section in doc.sections:
        section.top_margin = Cm(2.2)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.3)
        section.right_margin = Cm(2.3)

    normal = doc.styles["Normal"]
    normal.font.name = DOC_FONT
    normal.font.size = Pt(11)
    rpr = normal.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), DOC_FONT)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.15

    for style_name, size in (("Title", 22), ("Heading 1", 16), ("Heading 2", 13.5), ("Heading 3", 12)):
        try:
            st = doc.styles[style_name]
        except KeyError:
            continue
        st.font.name = DOC_FONT
        st.font.size = Pt(size)
        st.font.color.rgb = ACCENT
        st_rpr = st.element.get_or_add_rPr()
        st_rfonts = st_rpr.find(qn("w:rFonts"))
        if st_rfonts is None:
            st_rfonts = OxmlElement("w:rFonts")
            st_rpr.append(st_rfonts)
        for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            st_rfonts.set(qn(attr), DOC_FONT)

    # Header: document title. Footer: subtitle (if any) and page number.
    grey = RGBColor(0x66, 0x66, 0x66)
    header_p = doc.sections[0].header.paragraphs[0]
    header_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    header_text = doc_title.title() if doc_title.isupper() else doc_title
    if header_note:
        header_text = f"{header_text}  |  {header_note}"
    hrun = header_p.add_run(header_text)
    hrun.font.size = Pt(9)
    hrun.font.color.rgb = grey
    hrun.italic = True

    footer_p = doc.sections[0].footer.paragraphs[0]
    footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    frun = footer_p.add_run(f"{subtitle}   |   Page " if subtitle else "Page ")
    frun.font.size = Pt(9)
    frun.font.color.rgb = grey
    _add_page_number_field(footer_p)


def save_as_docx(markdown_text, output_filename="meeting_minutes.docx", doc_title="MEETING MINUTES", subtitle="",
                 header_note=""):
    """Save Markdown-style text (from Gemini) as a formatted .docx file.

    If output_filename is None, the document is not written to disk and its bytes are returned instead.
    """
    doc = Document()
    _setup_document(doc, doc_title or "MEETING MINUTES", subtitle, header_note)

    title_p = doc.add_paragraph(style="Title")
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_runs(title_p, doc_title or "MEETING MINUTES", bold=True, color=ACCENT)
    if subtitle:
        sub_p = doc.add_paragraph()
        sub_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_runs(sub_p, subtitle, italic=True, size=Pt(10.5), color=RGBColor(0x55, 0x55, 0x55))

    lines = (markdown_text or "").replace("\r\n", "\n").split("\n")
    i = 0
    in_code = False
    while i < len(lines):
        raw = lines[i]
        line = raw.strip()

        if line.startswith("\x60\x60\x60"):
            in_code = not in_code
            i += 1
            continue
        if not line or _HR_RE.match(line):
            i += 1
            continue

        # Markdown table: consecutive rows containing '|'.
        if "|" in line and not in_code:
            block = []
            j = i
            while j < len(lines) and "|" in lines[j].strip() and lines[j].strip():
                block.append(lines[j].strip())
                j += 1
            looks_like_table = len(block) >= 2 and (
                any(_TABLE_SEP_RE.match(b) for b in block) or all(b.startswith("|") for b in block)
            )
            if looks_like_table:
                rows = [_split_table_row(b) for b in block if not _TABLE_SEP_RE.match(b)]
                if rows:
                    _add_markdown_table(doc, rows)
                i = j
                continue

        m = _HEADING_RE.match(line)
        if m:
            level = len(m.group(1))
            text = m.group(2).strip().rstrip("#").strip()
            # Skip a top-level heading that only repeats the document title.
            if level == 1 and re.sub(r"[*_\s]", "", text).upper() == re.sub(r"\s", "", doc_title or "").upper():
                i += 1
                continue
            heading = doc.add_heading(level=min(level, 3))
            _add_runs(heading, text, bold=True, color=ACCENT)
            i += 1
            continue

        indent = len(raw) - len(raw.lstrip(" "))
        m = _BULLET_RE.match(line)
        if m and not line.startswith("**"):
            style = "List Bullet 2" if indent >= 2 else "List Bullet"
            try:
                p = doc.add_paragraph(style=style)
            except KeyError:
                p = doc.add_paragraph(style="List Bullet")
            _add_runs(p, m.group(1))
            i += 1
            continue

        m = _NUMBER_RE.match(line)
        if m:
            style = "List Number 2" if indent >= 2 else "List Number"
            try:
                p = doc.add_paragraph(style=style)
            except KeyError:
                p = doc.add_paragraph(style="List Number")
            _add_runs(p, m.group(2))
            i += 1
            continue

        if line.startswith(">"):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(1)
            _add_runs(p, line.lstrip("> ").strip(), italic=True)
            i += 1
            continue

        p = doc.add_paragraph()
        _add_runs(p, line)
        i += 1

    if output_filename is None:
        buffer = io.BytesIO()
        doc.save(buffer)
        return buffer.getvalue()
    doc.save(output_filename)
    return output_filename


# ---------------------------------------------------------------------------
# Full pipeline
# ---------------------------------------------------------------------------
def _report(progress, pct, message):
    if progress:
        try:
            progress(pct, message)
        except Exception:
            pass


def run_pipeline(audio_path, original_filename=None, user_context="", start_time="", end_time="",
                 focus_topic="", language="Auto-detect", gemini_model=DEFAULT_GEMINI_MODEL,
                 api_key="", want_minutes=True, want_transcript=True, client=None, progress=None,
                 work_root=None, provider="gemini", base_url="", on_raw_transcript=None):
    """Run the whole flow and return a result dict.

    progress(percent, message) is called at each milestone.
    Result keys: ok, no_match, message, minutes_text, transcript_text,
                 minutes_docx (bytes|None), transcript_docx (bytes|None),
                 minutes_filename, transcript_filename, focus_topic, time_range, gemini_file_deleted.
    The uploaded Gemini file and all temporary audio files are removed in finally blocks.
    """
    if provider in ("grok", "Grok (xAI)"):
        import grok
        return grok.run_grok_pipeline(
            audio_path, original_filename=original_filename, user_context=user_context,
            start_time=start_time, end_time=end_time, focus_topic=focus_topic, language=language,
            grok_model=gemini_model if gemini_model != DEFAULT_GEMINI_MODEL else grok.DEFAULT_GROK_MODEL,
            api_key=api_key, want_minutes=want_minutes, want_transcript=want_transcript,
            client=client, progress=progress, work_root=work_root, base_url=base_url,
            on_raw_transcript=on_raw_transcript,
        )
    if provider not in ("gemini", "Gemini (Google)"):
        raise ValueError(f"Unknown provider: {provider}")

    if not (want_minutes or want_transcript):
        raise ValueError("Please tick at least one output: Meeting Minutes or Cleaned Transcript.")
    if not os.path.exists(audio_path):
        raise FileNotFoundError("The audio file could not be found. Please upload it again.")

    display_name = os.path.basename(original_filename or audio_path)
    stem = safe_stem(display_name)
    focus_topic = (focus_topic or "").strip()
    user_context = (user_context or "").strip()
    gemini_model = (gemini_model or DEFAULT_GEMINI_MODEL).strip() or DEFAULT_GEMINI_MODEL

    _report(progress, 10, "Preparing audio...")
    start_sec = parse_timestamp_to_seconds(start_time)
    end_sec = parse_timestamp_to_seconds(end_time)
    duration = get_audio_duration_sec(audio_path)
    validate_time_range(start_sec, end_sec, duration)

    if client is None:
        client = get_gemini_client(api_key)

    work_dir = tempfile.mkdtemp(prefix="mm_streamlit_", dir=work_root)
    uploaded = None
    deleted = False
    try:
        upload_path = audio_path
        time_offset_sec = float(start_sec or 0.0)
        trimmed = start_sec is not None or end_sec is not None
        if trimmed:
            _report(progress, 25, "Trimming audio to the selected time range...")
            upload_path = os.path.join(work_dir, "trimmed.mp3")
            trim_audio_with_ffmpeg(audio_path, start_sec, end_sec, upload_path)
        else:
            _report(progress, 25, "Checking audio...")
            ext = os.path.splitext(audio_path)[1].lower()
            try:
                size = os.path.getsize(audio_path)
            except OSError:
                size = 0
            if size > COMPRESS_THRESHOLD_BYTES and ext not in COMPACT_EXTENSIONS:
                _report(progress, 25, "Compressing large audio file...")
                compact = os.path.join(work_dir, "compact.mp3")
                try:
                    compress_audio_with_ffmpeg(audio_path, compact)
                    upload_path = compact
                except PipelineError:
                    upload_path = audio_path  # fall back to uploading the original

        clip_duration = get_audio_duration_sec(upload_path)

        _report(progress, 45, "Uploading audio...")
        uploaded = upload_audio_to_gemini(client, upload_path)

        _report(progress, 70, "Transcribing audio..." + (f" (focus: {focus_topic})" if focus_topic else ""))
        transcript_text = transcribe_audio_with_gemini(
            client, uploaded, user_context=user_context, focus_topic=focus_topic,
            time_offset_sec=time_offset_sec, gemini_model=gemini_model, language=language,
            clip_duration_sec=clip_duration,
        )

        if focus_topic and is_no_match(transcript_text):
            return {
                "ok": False, "no_match": True,
                "message": (f"No part of the recording matched the focus topic '{focus_topic}'. "
                            "No minutes or transcript were generated, so nothing unrelated is presented as a match. "
                            "Try a broader or differently worded topic, widen the Start/End Time range, "
                            "or leave Focus Topic blank to process the whole recording."),
                "minutes_text": "", "transcript_text": "",
                "minutes_docx": None, "transcript_docx": None,
                "minutes_filename": None, "transcript_filename": None,
                "focus_topic": focus_topic, "gemini_file_deleted": None,
            }

        minutes_text = ""
        if want_minutes:
            _report(progress, 85, "Drafting Meeting Minutes...")
            minutes_text = generate_contextual_meeting_minutes(
                transcript_text, user_context, client=client, gemini_model=gemini_model, focus_topic=focus_topic,
            )
        else:
            _report(progress, 85, "Meeting Minutes not requested.")

        _report(progress, 95, "Formatting Word documents...")
        subtitle_bits = [f"Source audio: {display_name}"]
        time_range = ""
        if trimmed:
            rng_end = end_sec if end_sec is not None else duration
            time_range = f"{_format_timestamp(time_offset_sec)}-{_format_timestamp(rng_end) if rng_end else 'end'}"
            subtitle_bits.append(f"Time range: {time_range}")
        header_note = ""
        if focus_topic:
            subtitle_bits.append(f"Focus topic: {focus_topic}")
            header_note = f"Focus topic: {focus_topic}"
        subtitle = " | ".join(subtitle_bits)
        suffix = "_topic" if focus_topic else ""

        minutes_docx = transcript_docx = None
        minutes_filename = transcript_filename = None
        if want_minutes:
            minutes_filename = f"{stem}{suffix}_minutes.docx"
            minutes_docx = save_as_docx(minutes_text, None, doc_title="MEETING MINUTES", subtitle=subtitle,
                                        header_note=header_note)
        if want_transcript:
            transcript_filename = f"{stem}{suffix}_transcript.docx"
            body = transcript_text
            if not re.match(r"^\s*#", body):
                body = "## Cleaned Transcript\n\n" + body
            transcript_docx = save_as_docx(body, None, doc_title="MEETING TRANSCRIPT", subtitle=subtitle,
                                           header_note=header_note)

        _report(progress, 100, "Done!")
        return {
            "ok": True, "no_match": False, "message": "Done!",
            "minutes_text": minutes_text, "transcript_text": transcript_text,
            "minutes_docx": minutes_docx, "transcript_docx": transcript_docx,
            "minutes_filename": minutes_filename, "transcript_filename": transcript_filename,
            "focus_topic": focus_topic, "time_range": time_range, "gemini_file_deleted": None,
        }
    finally:
        if uploaded is not None:
            deleted = _delete_gemini_file(client, uploaded)
        shutil.rmtree(work_dir, ignore_errors=True)
        run_pipeline.last_gemini_file_deleted = deleted
