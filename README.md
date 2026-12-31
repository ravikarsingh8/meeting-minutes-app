# Meeting Minutes & Transcript Generator (Streamlit)

A simple web app for colleagues: **upload a meeting recording → add optional context → watch the progress bar → download Word documents**.

- **Meeting Minutes (.docx)** in six sections: Document Header, Executive Summary, Key Discussions & Topics, Decisions Made, Action Plan & Milestones (a table), and Sustainability & Future Steps.
- **Cleaned Transcript (.docx)** with timestamps and speaker turns.
- **Large recordings:** optionally set a **Start Time / End Time**, and/or a **Focus Topic** to get minutes and a transcript about only that topic. Timestamps always follow the original recording. If the topic is not discussed, the app says so instead of inventing minutes.
- **Grok (xAI) is the default provider.** Grok transcribes the audio (no local Whisper), distinguishes speakers, and writes the minutes, so the app runs on Streamlit Community Cloud's free CPU tier. Google Gemini remains available under **Advanced Settings**.
- The API key stays on the server (Streamlit Secrets). Colleagues never see it.

## Updating an existing deployment to Grok

1. On [Streamlit Community Cloud](https://share.streamlit.io), open the app's menu (⋮) → **Settings → Secrets**. Add `XAI_API_KEY` and `APP_PASSCODE` as shown in step 6 below, then save. You can keep your existing `GOOGLE_API_KEY` if you still want Gemini as an option.
2. Re-upload these changed files to the same location in your GitHub repository:
   - `app.py`
   - `pipeline.py`
   - `grok.py` (new file)
   - `requirements.txt`
   - `README.md`
   - `.streamlit/secrets.toml.example`
3. Streamlit should restart automatically. If it still shows the old version, choose **Reboot app**. The other files, including `.streamlit/config.toml` (500 MB upload limit), do not need to change.

## Costs and access

Grok usage is **paid** and billed from prepaid credits in the [Grok Console](https://console.x.ai). The published rates are:

- Transcription: **$0.10 per audio hour**.
- Text with `grok-4.3`: **$1.25 per million input tokens** and **$2.50 per million output tokens** (for prompts under 200,000 tokens). Text generation is usually a few cents per meeting.
- Very long recordings cost more. See [Grok pricing](https://docs.x.ai/developers/pricing) for current rates.

**Strongly recommended:** set `APP_PASSCODE`. Without it, anyone who has the app link can use it and spend your Grok credits.

## Files

| File | Purpose |
| --- | --- |
| `app.py` | The web page (upload, context, options, progress, downloads) |
| `pipeline.py` | Audio trimming, Gemini transcription and minutes, Word formatting |
| `grok.py` | Grok transcription, transcript cleaning and minutes |
| `requirements.txt` | Python packages |
| `packages.txt` | System package `ffmpeg` (used to trim/compress audio) |
| `.streamlit/config.toml` | Upload limit (500 MB) and theme |
| `.streamlit/secrets.toml.example` | Template for the secrets |
| `.gitignore` | Keeps real secrets out of GitHub |

## Deploy on Streamlit Community Cloud (about 5 minutes)

1. **Get a Grok API key.** Sign in to the [Grok Console](https://console.x.ai), add prepaid credits, create an API key, and copy it.
2. **Create a GitHub repository.** Sign in at [github.com](https://github.com), click **+ → New repository**, give it a name (for example `meeting-minutes-app`), choose **Private** or **Public**, and click **Create repository**.
3. **Upload the app files.** On the new repository page click **uploading an existing file** (or **Add file → Upload files**). Drag in **all** files from this folder, including the hidden ones (the `.streamlit` folder and `.gitignore`). If your computer hides them, turn on hidden files (Windows: View → Hidden items; Mac: Cmd + Shift + .). Then click **Commit changes**.
   - Make sure `app.py`, `pipeline.py`, `grok.py`, `requirements.txt` and `packages.txt` are at the **top level** of the repository, not inside another folder.
   - Do **not** upload `.streamlit/secrets.toml` if you created one locally.
4. **Create the app.** Go to [https://share.streamlit.io](https://share.streamlit.io) and sign in with GitHub. Click **Create app** and choose to deploy from GitHub.
5. **Choose the repository**, branch `main`, and **Main file path** `app.py`.
6. **Add the secrets.** Click **Advanced settings** and paste into **Secrets**:

```toml
XAI_API_KEY = "paste-your-grok-key-here"
APP_PASSCODE = "choose-a-passcode"

# Optional: enables Gemini as an alternative provider
# GOOGLE_API_KEY = "paste-your-gemini-key-here"
```

   Never share or upload your API key to GitHub. Share only the team passcode with colleagues.
7. Click **Save**, then **Deploy**. The first build takes a few minutes while packages and `ffmpeg` are installed. You then get a link such as `https://your-app-name.streamlit.app` to share with colleagues.

To change the key or passcode later: open the app's menu (⋮) → **Settings → Secrets**, edit, and save. The app restarts automatically.

## Using the app

1. **Upload Audio** – choose the recording (MP3, WAV, M4A, MPEG, OGG, FLAC, AAC, MP4 or WEBM), up to 500 MB.
2. **Meeting Context (Optional)** – meeting title, state/programme, attendee names and acronyms. This helps spell names correctly.
3. **Focus / Large Recording Options (Optional)** – Start Time / End Time (`HH:MM:SS` or `MM:SS`) and/or a Focus Topic.
4. Tick the outputs you want (both are ticked by default), then click **Generate Minutes & Transcript**.
5. When the progress bar reaches 100%, download **Meeting Minutes** and **Transcript**, and check the previews in the tabs.

**Advanced Settings** (collapsed) lets you choose the AI provider, set a language hint (Auto-detect, English, Hindi), and choose the model. Grok uses `grok-4.3` by default for writing the documents; `grok-4.7` and `grok-4.6` are also available. Gemini uses `gemini-3.5-flash-lite` by default. If a provider retires a model name, choose another or type the new model ID under "Custom model ID...".

Topic-focused files are named `<recording>_topic_minutes.docx` and `<recording>_topic_transcript.docx`; full-recording files are `<recording>_minutes.docx` and `<recording>_transcript.docx`.

If Grok transcribes the recording but fails to write the minutes, the app still offers the transcript for download.

## Run locally

```bash
# from this folder
python -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
pip install -r requirements.txt
# ffmpeg must be installed (Ubuntu/Debian: sudo apt-get install ffmpeg; Mac: brew install ffmpeg)

cp .streamlit/secrets.toml.example .streamlit/secrets.toml
# edit .streamlit/secrets.toml and paste your key

streamlit run app.py
```

If no key is found for the selected provider in Secrets or the environment (`XAI_API_KEY` or `GROK_API_KEY` for Grok; `GOOGLE_API_KEY` for Gemini), a masked key box appears in the sidebar for local testing.

## Notes

- Very long recordings take longer. Use Start/End Time to process only the relevant part.
- AI output can contain mistakes. Please review names, figures, decisions and action items before circulating the minutes.
