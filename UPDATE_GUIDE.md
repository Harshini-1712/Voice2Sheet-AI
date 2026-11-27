# Voice2Sheet conversational update

Stop the old server. Back up your existing project and any Excel files. Copy the updated source files into your existing voice-excel folder (keep your .venv, .env, uploads and output folders). Run using Python 3.11:

    python -m pip install -r requirements.txt
    python app.py

Open http://127.0.0.1:5000 and refresh. If your old workbook was downloaded or saved, upload that workbook once. Unsaved data from an earlier terminated process cannot be recovered by this update.

## Test
Upload a workbook with headers in row 1, e.g. ID, Name, January Sales, February Sales, and data in subsequent rows. Say or type Find number 1, then Only January's sales. The preview shows requested fields. Ask for another field, or say cancel. A new spreadsheet operation clears search context. Try Could you place Ravi in B2? and Update B2 to 500. Restart the server and verify the values remain. Existing browser voice commands and Whisper record extraction remain separate interfaces.

## Optional AI
In a local .env file set OPENAI_API_KEY to your own API key and optionally OPENAI_MODEL=gpt-4o-mini. Restart. API use may cost money and sends command text to the API. Do not share the key. Without a key, supported offline paraphrases work; arbitrary instructions are not guaranteed. Review edits and keep backups. Existing rule-based operations remain, and not every ambiguous instruction is handled safely; this is a local prototype, not a production agent. Do not expose it publicly. The workspace is shared by tabs on the same server.

## Tests
python -m unittest test_conversation test_voice2sheet
Six unit tests passed in the build environment; Flask and browser/microphone end-to-end testing were unavailable. Power BI remains CSV export. Search assumes row 1 headers and searches the active sheet. Monthly columns must exist; no invented monthly values from quarterly totals.
