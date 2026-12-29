# Meeting Minutes & Transcript Generator (Streamlit)

A simple web app for colleagues: **upload a meeting recording → add optional context → watch the progress bar → download Word documents**.

- **Meeting Minutes (.docx)** in six sections: Document Header, Executive Summary, Key Discussions & Topics, Decisions Made, Action Plan & Milestones (a table), and Sustainability & Future Steps.
- **Cleaned Transcript (.docx)** with timestamps and speaker turns.
- **Large recordings:** optionally set a **Start Time / End Time**, and/or a **Focus Topic** to get minutes and a transcript about only that topic. Timestamps always follow the original recording. If the topic is not discussed, the app says so instead of inventing minutes.
- Audio is transcribed by **Google Gemini** (no local Whisper), so it runs on Streamlit Community Cloud's free CPU tier. Each recording is deleted from Gemini's file storage as soon as processing finishes.
- The Gemini API key stays on the server (Streamlit Secrets). Colleagues never see it.

## Files

| File | Purpose |
| --- | --- |
| `app.py` | The web page (upload, context, options, progress, downloads) |
| `pipeline.py` | Audio trimming, Gemini transcription and minutes, Word formatting |
| `requirements.txt` | Python packages |
| `packages.txt` | System package `ffmpeg` (used to trim/compress audio) |
| `.streamlit/config.toml` | Upload limit (1 GB) and theme |
| `.streamlit/secrets.toml.example` | Template for the secrets |
| `.gitignore` | Keeps real secrets out of GitHub |

## Deploy on Streamlit Community Cloud (about 5 minutes)

1. **Get a Gemini API key.** Open [Google AI Studio](https://aistudio.google.com/apikey), click **Create API key**, and copy it.
2. **Create a GitHub repository.** Sign in at [github.com](https://github.com), click **+ → New repository**, give it a name (for example `meeting-minutes-app`), choose **Private** or **Public**, and click **Create repository**.
3. **Upload the app files.** On the new repository page click **uploading an existing file** (or **Add file → Upload files**). Drag in **all** files from this folder, including the hidden ones (the `.streamlit` folder and `.gitignore`). If your computer hides them, turn on hidden files (Windows: View → Hidden items; Mac: Cmd + Shift + .). Then click **Commit changes**.
   - Make sure `app.py`, `pipeline.py`, `requirements.txt` and `packages.txt` are at the **top level** of the repository, not inside another folder.
   - Do **not** upload `.streamlit/secrets.toml` if you created one locally.
4. **Create the app.** Go to [https://share.streamlit.io](https://share.streamlit.io) and sign in with GitHub. Click **Create app** and choose to deploy from GitHub.
5. **Choose the repository**, branch `main`, and **Main file path** `app.py`.
6. **Add the secrets.** Click **Advanced settings** and paste into **Secrets**:

```toml
GOOGLE_API_KEY = "paste-your-key-here"

# Optional: require a team passcode before the app opens
# APP_PASSCODE = "choose-a-passcode"
```

   Remove the `#` in front of `APP_PASSCODE` and set your own passcode if you want the link to be usable only by colleagues who know it.
7. Click **Save**, then **Deploy**. The first build takes a few minutes while packages and `ffmpeg` are installed. You then get a link such as `https://your-app-name.streamlit.app` to share with colleagues.

To change the key or passcode later: open the app's menu (⋮) → **Settings → Secrets**, edit, and save. The app restarts automatically.

## Using the app

1. **Upload Audio** – choose the recording (MP3, WAV, M4A, MPEG, OGG, FLAC, AAC, MP4 or WEBM).
2. **Meeting Context (Optional)** – meeting title, state/programme, attendee names and acronyms. This helps spell names correctly.
3. **Focus / Large Recording Options (Optional)** – Start Time / End Time (`HH:MM:SS` or `MM:SS`) and/or a Focus Topic.
4. Tick the outputs you want (both are ticked by default), then click **Generate Minutes & Transcript**.
5. When the progress bar reaches 100%, download **Meeting Minutes** and **Transcript**, and check the previews in the tabs.

**Advanced Settings** (collapsed) lets you set a language hint (Auto-detect, English, Hindi) and the Gemini model (default `gemini-3.5-flash-lite`). If Google ever retires a model name, choose another or type the new model ID under "Custom model ID...".

Topic-focused files are named `<recording>_topic_minutes.docx` and `<recording>_topic_transcript.docx`; full-recording files are `<recording>_minutes.docx` and `<recording>_transcript.docx`.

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

If no key is found in Secrets or the `GOOGLE_API_KEY` environment variable, a masked key box appears in the sidebar for local testing.

## Notes

- Very long recordings take longer and use more of the Gemini API quota. Use Start/End Time to process only the relevant part.
- AI output can contain mistakes. Please review names, figures, decisions and action items before circulating the minutes.
