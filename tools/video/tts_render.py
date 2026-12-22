"""NOT USED NOW: the videos are voiced in Google Vids (see STUDENT_GUIDE section 5a). Kept for later,
for example if a Google Cloud billing account becomes available.

Turn the voice-ready scene files in production/ into audio clips with Google Cloud Text-to-Speech.

One MP3 per cue, so each clip can be lined up with its screen action in the video editor.
Audio is written OUTSIDE the repository (default: ~/Checkbook-audio/), because audio files
are never committed; copy the finished clips to Google Drive.

Setup (once):
  pip install google-cloud-texttospeech
  gcloud auth application-default login      (or set GOOGLE_APPLICATION_CREDENTIALS to a key file)
  The Google Cloud project must have the Text-to-Speech API enabled and billing turned on.

Usage:
  python3 tools/video/tts_render.py veg 03_daily_routine          render one episode for a group
  python3 tools/video/tts_render.py veg all                       all five episodes for a group
  python3 tools/video/tts_render.py veg 03_daily_routine --cue 6  one scene only
  python3 tools/video/tts_render.py --test veg 03_daily_routine 6 Algenib Iapetus Charon Achird
        voice test: the same cue in several voices (files named after the voice)
Options: --out FOLDER   --rate 0.9   --voice en-US-Chirp3-HD-Name
"""
import argparse, json, pathlib, sys

ROOT = pathlib.Path(__file__).resolve().parents[2]
VOICE = json.loads((ROOT / 'masters' / 'voice.json').read_text(encoding='utf8'))
VOICE = VOICE.get('cloud_tts_settings_for_later', VOICE)          # the videos use Google Vids; these are the Cloud settings

def synth(client, tts, text, voice_name, rate, out):
    resp = client.synthesize_speech(
        input=tts.SynthesisInput(text=text),
        voice=tts.VoiceSelectionParams(language_code=VOICE['language_code'], name=voice_name),
        audio_config=tts.AudioConfig(audio_encoding=tts.AudioEncoding.MP3, speaking_rate=rate))
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_bytes(resp.audio_content)
    print('wrote', out)

def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('args', nargs='+')
    ap.add_argument('--cue', type=int)
    ap.add_argument('--test', action='store_true')
    ap.add_argument('--out', default=str(pathlib.Path.home() / 'Checkbook-audio'))
    ap.add_argument('--rate', type=float, default=VOICE['speaking_rate'])
    ap.add_argument('--voice', default=VOICE['voice_name'])
    a = ap.parse_args()
    try:
        from google.cloud import texttospeech as tts
    except ImportError:
        sys.exit('Install the Google library first:  pip install google-cloud-texttospeech')
    client = tts.TextToSpeechClient()
    out = pathlib.Path(a.out)
    if a.test:                                    # group episode cue voice1 voice2 ...
        group, ep, cue, *names = a.args
        text = next((ROOT / 'production' / group / ep).glob(f'scene_{int(cue):02d}_*.txt')).read_text(encoding='utf8')
        for n in names:
            name = n if n.startswith(VOICE['language_code']) else f"{VOICE['language_code']}-Chirp3-HD-{n}"
            synth(client, tts, text, name, a.rate, out / 'voice_test' / f'{group}_{ep}_cue{int(cue):02d}_{n}.mp3')
        return
    group, ep = a.args[:2]
    eps = sorted(p.name for p in (ROOT / 'production' / group).iterdir() if p.is_dir()) if ep == 'all' else [ep]
    for e in eps:
        for f in sorted((ROOT / 'production' / group / e).glob('scene_*.txt')):
            if a.cue and f.stem != f'scene_{a.cue:02d}': continue
            synth(client, tts, f.read_text(encoding='utf8'), a.voice, a.rate, out / group / e / f'{group}_{e}_{f.stem}.mp3')

if __name__ == '__main__':
    main()
