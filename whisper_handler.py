"""Lazy local Whisper transcription; requires ffmpeg and an installed model."""
import os
import tempfile

_model = None

def transcribe_audio(file_storage):
    global _model
    try: import whisper
    except ImportError as exc:
        raise RuntimeError('Whisper is not installed. Install openai-whisper and FFmpeg.') from exc
    if _model is None:
        _model = whisper.load_model(os.getenv('WHISPER_MODEL', 'base'))
    suffix = os.path.splitext(file_storage.filename or '')[1].lower()
    if suffix not in ('.webm','.wav','.mp3','.m4a','.ogg','.mp4'):
        raise ValueError('Unsupported audio format.')
    with tempfile.NamedTemporaryFile(suffix=suffix, delete=False) as f:
        path = f.name
        file_storage.save(f)
    try:
        result = _model.transcribe(path, fp16=False)
        return str(result.get('text','')).strip()
    finally:
        os.unlink(path)
