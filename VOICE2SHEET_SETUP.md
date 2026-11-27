# Voice2Sheet AI — implementation guide

## What changed

This is an extension of the uploaded Voice-Controlled Excel Assistant. Existing `/api/command`, accessibility.py, and accessibility.js remain intact. New features are in `voice2sheet_pipeline.py`, `whisper_handler.py`, `structured_data.py`, `powerbi_integration.py`, and `static/js/voice2sheet.js`.

## Setup

1. Use Python 3.10 or 3.11 in a virtual environment. Existing pinned dependencies may require version adjustments on newer Python.
2. Install FFmpeg on the system and ensure `ffmpeg` is on PATH.
3. Install dependencies: `pip install -r requirements.txt`.
4. Optional NER: `python -m spacy download en_core_web_sm`. If absent, regex extraction still works.
5. Optional: set `WHISPER_MODEL=tiny` for a faster lower-accuracy model, or `base` (default). The first run downloads model weights and needs internet; later transcription runs locally.
6. Set a unique `SECRET_KEY` in the environment for stable sessions and keep `DEBUG=False` outside development.
7. Start with `python app.py`, then open `http://127.0.0.1:5000`.
8. In the Voice2Sheet panel, choose Start recording, Stop and transcribe, review/correct fields, then Confirm and save. Alternatively type a transcript and click Extract structured fields.
9. Download the workbook using the original Download control, or click Download CSV for Power BI. In Power BI Desktop choose Get Data > Text/CSV and select the exported file.

## Accessibility

The original voice-first mode (Alt+A) and spreadsheet reading commands are preserved. The new panel supports keyboard navigation, labels, live status messages, text-to-speech readback, and spoken summary. Microphone access generally requires localhost or HTTPS and explicit permission. Full hands-free operation of the *new* panel is not yet implemented; it currently uses accessible keyboard/button controls. Test with NVDA and blind users before claiming full accessibility.

## Data schema

The `Voice2Sheet Records` sheet stores UTC timestamp, name, item, quantity, unit price, date, identifier and original transcript in notes. Missing fields remain blank. Regex extraction is deliberately conservative; general-purpose speech can be ambiguous. Review before saving. NER may identify extra people/dates if the optional spaCy model is installed. `Power BI` integration currently means CSV export, not a live or automatic Power BI dashboard.

## Endpoints

- `POST /api/v2s/transcribe`: multipart audio file field `audio` (webm, wav, mp3, m4a, ogg, mp4).
- `POST /api/v2s/extract`: JSON `{ "text": "..." }`.
- `POST /api/v2s/save`: JSON `{ "session_id": "...", "record": { ... } }`.
- `GET /api/v2s/summary?session_id=...`.
- `GET /api/v2s/export.csv?session_id=...`.

## Limitations

No runtime microphone or Whisper-model transcription was tested in this build environment. The existing app keeps workbooks in memory, is not production multi-user hardened, and its original requirements contain older pinned packages. This is a local prototype; don't expose it publicly or use sensitive personal data without authentication, privacy controls, and further security review. Audio files are temporarily saved during transcription and removed afterward. Do not use model outputs without confirmation.
