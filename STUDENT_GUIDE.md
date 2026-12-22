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
- `storyboards/` – one storyboard per group and episode: the scene list to build each video from.
- `cards/` – title cards (`<group>_<NN>_title.png`) and end cards (`<group>_end.png`), drawn by
  `tools/video/cards.py`.
- `tts/` – the voice-ready narration, one text file per scene (`tts/<group>/<episode>/scene_NN_<title>.txt`),
  to paste into Google Vids, and `tts/voice.json`, the voice used for all videos (Lomi).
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

Each episode is built in **Google Vids** from its **storyboard**,
`storyboards/<group>/<episode>.md`: one row per scene, in order. Every scene has a number and a
title, and the same number and title are in the name of its voice text file
(`tts/<group>/<episode>/scene_06_instructions_tab.txt`), so scene and text always match. The
narration is the AI voice **Lomi**: English (California), low pitch.

1. **Open the storyboard** of the episode. It lists, for each scene: the title, what to show,
   the voice text file, and about how long the scene runs. Below the table is the voice text of
   every scene, to read while you record. The workbooks to open are named at the top.
2. **Record the Excel scenes.** For each row that says "Record in Excel", do what it says, one
   clip per scene, named after the scene (`veg_01_scene_06.mp4`). Record inside Vids (Record)
   or with the Windows Snipping Tool, whichever gives a sharper picture.
   - Windows, Excel (desktop), screen 1920 × 1080; close other windows and notifications.
   - Open a copy of the workbook, maximize Excel, zoom about 120% so the Summary fits from
     column A to the Data note; collapse the ribbon (Ctrl+F1) except when a step uses it
     (episode 1 uses the Review tab).
   - Start each take with the cursor in cell A1 of the tab named. Move the mouse slowly and
     pause after each click. Record a little longer than the "About" time.
3. **Build the vid in Google Vids**, named as the storyboard says (`veg_01_introduction_v1`), in
   the shared Drive folder `2 Editing projects/<group>/`. Add one scene per storyboard row, in
   order, so Vids' scene numbers match the storyboard:
   - put in what the Show column says: the Excel clip, or the picture from `cards/` (title and
     end cards) or `diagrams/`;
   - paste the text of the scene's voice file into the scene's voiceover, choose **Lomi**, and
     generate. Vids lengthens the scene to fit the voice;
   - the last scene is the end card, with no voice (5 seconds).
4. **Check** the whole vid against the storyboard: every scene present and in order, the numbers
   on screen match what the voice says, nothing private on screen (no e-mail, no other files, no
   desktop clutter). If a clip is shorter than its voiceover, hold its last frame or record it
   again. Captions (Vids, Captions) can be turned on; check that numbers show correctly.
5. **Share for review**: share the vid with the project lead, who comments on scenes by number.
6. **Export**: File → Download → MP4, save to `3 Final videos/<group>/` (named
   `veg_01_introduction_v1.mp4`), and fill in `VIDEOS.md`.

Do not use Vids' AI video, avatar, or stock clips, and no background music: the videos show
the real workbook and one calm voice.

## 5a. The AI voice (Google Vids)

**What to paste.** Always paste the text from the scene's file in `tts/<group>/<episode>/`
(`scene_NN_<title>.txt`), never from the scripts in `scripts/`. The `tts` files are the same narration made ready for the voice:
abbreviations spelled out ("E T O", "K C", "M A D"), status words in normal case ("irrigate
now"), and no screen directions. They are made by `make_scripts.py`; never edit them by hand.

**The voice.** Every video uses the voice **Lomi** (English, California, low pitch), chosen by the project lead
and written in `tts/voice.json`. Do not change it, and keep Vids' other voice settings the same
for every scene, so all 20 videos sound like one series. Use the normal pace: do not add
[slowly] or other audio tags (tested; [slowly] is too slow), and do not use "Apply audio tags".

**When the voice says a word wrong,** do not fix it inside Vids. Add the word to
`masters/pronunciation.json` (written form → how to say it), run
`python3 tools/video/make_scripts.py`, paste the new text, and generate that scene again. Tell
the project lead, so the fix is committed and every video gets it. The first words to listen
for: CIMIS, MAGSA, ETo, Kc, MAD, F01.

**Changing words.** If you change the narration (in the masters), regenerate the scripts, then
paste the new text of the scene file into the matching scene and generate its voiceover again.

**Cost.** Vids comes with the Fresno State Google account; there is no Google Cloud project or
billing for the videos. (`tools/video/tts_render.py`, for Google Cloud Text-to-Speech, is kept
for later and is not used now.)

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

The voice is chosen (Lomi, in Google Vids). Make one group completely first (suggestion: `veg`), episodes 1–5, and show it to the project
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
