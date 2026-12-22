# Student guide – making the Checkbook videos

Read this first. It explains what we are making, the rules, and how to record, name and store
each video. If something here is unclear, ask the project lead before you guess.

## 1. What we are making

Training videos for farmers who use the FAO-56 Irrigation Checkbook (Excel workbooks). Many of
them are not used to spreadsheets, so the videos are slow, plain and step by step.

- **Four series, one per crop group**, each complete on its own, so a farmer watches only his
  own group:
  - `tree` – Tree and vine crops (orchards and vineyards; the word is "block")
  - `veg` – Vegetable and field crops
  - `forage` – Annual forage (corn and sorghum silage, winter forage)
  - `alfalfa` – Alfalfa
- **Five episodes in every series** (20 videos in all):

| # | Episode | File stem | Narration |
|---|---|---|---|
| 1 | Introduction – what the checkbook does, every tab including the hidden ones | `01_introduction` | ~7½ min |
| 2 | Setting up (Day 1) – the Questions tab | `02_setup` | ~6 min |
| 3 | The daily routine – Weather Log, Irrigation Log, Summary | `03_daily_routine` | ~4 min |
| 4 | During the season – Observations (alfalfa: Cuttings) and sensor readings | `04_season` | ~4 min |
| 5 | End of season and results – Water Balance, Charts, next season | `05_season_end` | ~5 min |

The four versions of an episode share the same narration wherever the workbooks are the same,
so the series look and sound like one family.

## 2. Rules (decided by the project lead – do not change them without asking)

1. **Grower copies only.** The analysis copies (`Checkbook_Analysis_Auto-Irrigation_*`) are for
   the project team; never show them.
2. **One field and one crop per checkbook** in every video. The demo workbooks here are set up
   that way (Tree/Vine: Almond; Vegetable/Field: Processing tomato; Annual forage: Field 3 corn
   silage; Alfalfa: Alfalfa), all on 40 example acres.
3. **The hidden tabs are shown and explained** in episode 1, opened with the steps the
   workbook's own Instructions tab gives (Review → Unprotect Workbook, right-click a tab →
   Unhide). At the end of the video they are hidden again and the workbook protected.
4. **Crops and Lookups are typical values, not the farmer's.** Always present them as values to
   review with the local farm advisor or consultant before relying on the advice.
5. **Privacy and backups:** the data stays only on the farmer's computer (no internet, no macros,
   no add-ins); save often and keep a backup. Episode 1 says this; keep it.
6. **Never edit the generated scripts** in `scripts/`. Change the master (`masters/`) or its
   values file, then regenerate (section 6).
7. **Never commit video or audio files** to GitHub (`.gitignore` blocks them; GitHub refuses
   files over 100 MB). Videos go to Google Drive.
8. **Do not change the Checkbook workbooks themselves** (repository `shawnCIT/Checkbooks`). If a
   workbook looks wrong in a video, write down the tab, cell and what you saw, and tell the
   project lead.

## 3. What is in this repository

- `masters/<episode>.md` – one script for all four groups; `{slots}` are filled from
  `masters/<episode>.values.json`.
- `scripts/<group>/<episode>.md` – the script to read for each group (generated – do not edit).
  Each cue has a heading line saying **what to do on screen**, followed by **what to say**.
- `workbooks/<group>/<episode>/` – the workbooks to record from (see section 4).
- `tools/video/` – scripts that built the workbooks and generate the group scripts.
- `RELEASES.md` – which Checkbook version each episode was built from.
- `VIDEOS.md` – links to the Google Drive folders, and a table to fill in for each video.
- `tts/` – the voice-ready narration, one text file per cue (`tts/<group>/<episode>/cue_NN.txt`),
  and `tts/voice.json`, the voice and speed for all videos.
- `diagrams/` – the diagrams used in the videos (PNG for the video, SVG to edit). Episode 1 uses
  `ep1_soil_bank_account_en.png` (cue 2) and `ep1_daily_balance_en.png` (cue 3);
  `ep2_mad_and_p_en.png` (MAD and crop stress, p) is kept for episode 2 and not used in a script yet. They are drawn by
  `tools/video/diagrams.py`; to change a word, edit its `TEXT` list and run the script again.
- `captions/` – empty for now (subtitles go here).

## 4. Which workbook to open

Always work on a **copy** of the workbook (copy it out of the repository folder first), so the
files in the repository stay clean.

| Episode | Record from | Spare / check files |
|---|---|---|
| 1 Introduction | `workbooks/<group>/base/<group>_one_field_demo.xlsx` (the full demo season, one field) | Cue 9 only (Summary): `workbooks/<group>/03_daily_routine/<group>_2_weather_entered.xlsx` (alfalfa: `alf_…`), because the full-season demo shows "Not in season" there |
| 2 Setting up | `<group>_2_setup_start.xlsx` (no answers, no weather) | `<group>_2_setup_done.xlsx` = the finished result |
| 3 Daily routine | `<group>_1_before.xlsx` | `_2_weather_entered`, `_3_irrigation_logged`, `_4_next_morning` = the same story saved at later steps |
| 4 During the season | stage demo: `<group>_4a_stage_before.xlsx` (alfalfa: `alf_4a_cut_planned.xlsx`); sensor demo: `<group>_4c_sensor_before.xlsx` | `_4b_…` and `_4d_…` = after the entry |
| 5 End of season | `<group>_5_season_end.xlsx` | – |

In episodes 2–4 you type the entries on camera exactly as the script says (dates, amounts,
choices). If a take goes wrong, open the matching spare file instead of starting over. The
numbers you see on screen should match the numbers in the script; if they do not, stop and
report it.

## 5. How to make one episode

The narration is read by an AI voice (Google Cloud Text-to-Speech, Chirp 3: HD), not a person.
The audio comes first and the screen follows it: make one audio clip per cue, then record or
trim the screen action to fit each clip.

1. **Make the audio clips** (section 5a). One MP3 per cue, for example
   `veg_03_daily_routine_cue_06.mp3`. Listen to every clip before you use it.
2. **Prepare Excel**
   - Windows, Excel (desktop), screen 1920 × 1080; close other windows and notifications.
   - Open the workbook copy, maximize Excel, zoom about 120% so the Summary fits from column A to
     the Data note; collapse the ribbon (Ctrl+F1) except when a step uses it (episode 1 uses the
     Review tab).
   - Start each take with the cursor in cell A1 of the tab named in the first cue.
3. **Record the screen, cue by cue.** The heading of each cue in `scripts/<group>/<episode>.md`
   says what to do on screen. Play the cue's clip while you do it, or record the action and
   trim it to the clip's length afterwards. Move the mouse slowly and pause after each click.
   Diagrams (episode 1, cues 2 and 3) are shown as still pictures for the length of their clip.
4. **Assemble** in the video editor: clips and screen recordings in cue order. Leave about half
   a second of silence between cues.
5. **Title card** at the start: "<Group title> – Irrigation Checkbook. <n>: <episode title>" (the
   first cue of each script gives the exact text). Keep title cards identical in style across all
   20 videos.
6. **End card:** the list of the five episodes, and the line "Narration: AI voice (Google)".
7. **Check** the finished video against the script: every cue shown, the numbers on screen match
   the narration, nothing private on screen (no e-mail, no other files, no desktop clutter).

## 5a. The AI voice (Google Text-to-Speech)

**Where the text is.** `tts/<group>/<episode>/cue_01.txt`, `cue_02.txt`, … hold the narration of
each cue, ready for the voice: abbreviations are spelled out ("E T O", "K C", "M A D"), status
words are in normal case ("irrigate now"), and the screen directions are left out. These files
are made by `make_scripts.py`; never edit them by hand.

**The voice.** Every video uses the same voice and speed, recorded in `tts/voice.json`
(proposed: `en-US-Chirp3-HD-Algenib`, speed 0.9). Before the first episode, do a listening
test: render one cue (episode 3, cue 6) in Algenib and in two or three clearer voices (Iapetus,
Charon, Achird), listen on a phone speaker, and let the project lead and a few growers choose.
Then write the chosen voice in `tts/voice.json` and do not change it for the rest of the series.

**Making the clips, option A – in the browser.** In Google Cloud, open Text-to-Speech (or Vertex
AI Studio, Speech), pick the voice and speed from `tts/voice.json`, paste the text of one cue
file, and download the MP3. Name it `<group>_<episode>_cue_NN.mp3`.

**Option B – all clips at once with the script.** Once set up (instructions at the top of
`tools/video/tts_render.py`: a Google Cloud project with Text-to-Speech and billing enabled,
`pip install google-cloud-texttospeech`, and `gcloud auth application-default login`):

    python3 tools/video/tts_render.py veg 03_daily_routine        # one episode
    python3 tools/video/tts_render.py veg all                     # all five episodes
    python3 tools/video/tts_render.py veg 03_daily_routine --cue 6
    python3 tools/video/tts_render.py --test veg 03_daily_routine 6 Algenib Iapetus Charon Achird

The clips go to a `Checkbook-audio` folder in your home folder, never into the repository.
Copy the clips you use to Google Drive (`1 Raw recordings/<group>/`).

**When the voice says a word wrong,** add it to `masters/pronunciation.json` (written form →
how to say it), run `python3 tools/video/make_scripts.py`, and render that cue again. Tell the
project lead, so the fix is committed and every video gets it.

**Cost.** Chirp 3: HD includes 1 million free characters a month; all 20 English videos are
about 100,000 characters, so normal use costs nothing. Billing must still be enabled. Ask the
project lead to set a budget alert on the Google Cloud project.

## 6. Changing a script

1. Edit `masters/<episode>.md` (text shared by all groups) or `masters/<episode>.values.json`
   (the group-specific words and numbers).
2. Regenerate: `python3 tools/video/make_scripts.py <episode>` (or no argument for all).
   Cues with no narration for a group are dropped automatically and the cues renumbered.
3. Check the changed scripts in `scripts/<group>/`, commit both the master and the scripts, and
   describe the change in the commit message.

Changes to wording are fine. Changes to what the checkbook is said to do, to the rules in
section 2, or to the numbers need the project lead's OK.

## 7. Naming and storing the videos

- File names: `<group>_<number>_<episode>_v<version>.mp4`, for example
  `alfalfa_03_daily_routine_v1.mp4`. Use the same name (other extension) for the editing project.
- Google Drive folder **Checkbook videos** (links in `VIDEOS.md`):
  - `1 Raw recordings/<group>/` – the raw takes
  - `2 Editing projects/<group>/` – editing project files
  - `3 Final videos/<group>/` – the finished videos
- After each finished video, fill in its row in `VIDEOS.md` (Drive links, date) and commit.
- Do not keep the GitHub folder inside a Google Drive–synced folder.

## 8. Suggested order

First do the voice listening test (section 5a) and get the voice approved. Then make one group completely (suggestion: `veg`), episodes 1–5, and show it to the project
lead. After feedback, record the other three groups.

## 9. Working with Claude

Start a new Claude chat with this repository attached and paste this message:

> I am preparing the farmer training videos for the FAO-56 Irrigation Checkbooks. The production
> files are in the GitHub repository shawnCIT/Checkbook-Videos. Please read STUDENT_GUIDE.md and
> README.md first and follow their rules. Do not change the Checkbook workbooks or the rules in
> section 2 of the guide; if something needs a change there, tell me so I can ask the project
> lead. Ask me before pushing anything to GitHub. Today I want to work on: <episode and group>.

Useful things to ask Claude: explain what a cue shows; add a word to the pronunciation list; check that a workbook shows the numbers
the script expects; reword a sentence in a master and regenerate the scripts; draft captions
(.srt) from a script; fill in `VIDEOS.md`.
