# Student guide – making the Checkbook videos

Read this first. It explains what we are making, the rules, and how to record, name and store
each video. If something here is unclear, ask the project lead before you guess.

## 1. What we are making

Training videos for farmers who use the FAO-56 Irrigation Checkbook (Excel workbooks). Many of
them are not used to spreadsheets, so the videos are slow, plain and step by step.

- **Four series, one per crop group**, each complete on its own, so a farmer watches only his
  own group:
  - `tree` – Tree and vine crops (orchards and vineyards; the word is "block")
  - `veg` – Field and vegetable crops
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
   that way (Tree/Vine: Almond; Field/Vegetable: Processing tomato; Annual forage: Field 3 corn
   silage; Alfalfa: Alfalfa), all on 40 example acres.
3. **The hidden tabs are shown and explained** in episode 1, opened with the steps the
   workbook's own Instructions tab gives (Review → Unprotect Workbook, right-click a tab →
   Unhide). At the end of the video they are hidden again and the workbook protected.
4. **Crops and Lookups are typical values, not the farmer's.** Always present them as values to
   review with the local farm advisor or consultant before relying on the advice.
5. **Privacy and backups:** the data stays only on the farmer's computer (no internet, no macros,
   no add-ins); save often and keep a backup. Episode 1 says this; keep it.
6. **Never edit generated files** (`production/`, `scripts/`). Change the master (`masters/`),
   then rebuild (section 6).
7. **Never commit your recordings, edits or finished videos** to GitHub (`.gitignore` blocks
   video and audio; GitHub refuses files over 100 MB). They go to Google Drive. The only videos in
   the repository are the short animations made by `tools/video/` (`animations/`, and copies named
   `scene_NN_….mp4` in the episode folders), which are scenes like the diagrams.
8. **Do not change the Checkbook workbooks themselves** (repository `shawnCIT/Checkbooks`). If a
   workbook looks wrong in a video, write down the tab, cell and what you saw, and tell the
   project lead.

## 3. What is in this repository

**You work only in `production/`.** Everything else is source material that the project lead
edits and the tools turn into the production folders.

- `production/<group>/<episode>/` – **one folder per video, with everything for it in scene
  order**. `x1_one_inch` is a related video ("What does 1 inch of water mean?") that the project lead
  makes once for all series: **skip it**. Farmers are pointed to it in episode 2. Never call it an
  extra video on screen (section 5): `00_START_HERE.md` (the checklist), the workbooks to record from, and for
  each scene its voice text and its picture or reference screenshot. Generated – do not edit.
- `masters/` – the source: `<episode>.md` (one script for all four groups; `{slots}` filled from
  `<episode>.values.json`), `<episode>.screens.json` (what to record in each Excel scene),
  `pronunciation.json` (how the voice should say words) and `voice.json` (the voice: Lomi).
- `scripts/<group>/<episode>.md` – the readable script for each group (generated – do not edit).
- `workbooks/<group>/<episode>/` – all demo workbooks (the production folders hold copies).
- `cards/` – title and end cards; `diagrams/` – the diagrams (PNG for the video, SVG to edit);
  `animations/` – short animated scenes (MP4, no sound), made by `tools/video/animate_*.py`.
- `tools/video/` – the scripts that build the workbooks, cards, diagrams and production folders.
- `RELEASES.md` – which Checkbook version each episode was built from.
- `VIDEOS.md` – links to the Google Drive folders, and a table to fill in for each video.
- `captions/` – empty for now (subtitles go here).

## 4. Which workbook to open

Each production folder has a `workbooks/` folder with exactly the workbooks that episode needs,
and every Excel scene in `00_START_HERE.md` says which one to open. Always record from a
**copy**, so the files stay clean.

| Episode | Record from | Spare / check files |
|---|---|---|
| 1 Introduction | `<group>_one_field_demo.xlsx` (the full demo season, one field) | the Summary scene: `<group>_2_weather_entered.xlsx` (alfalfa: `alf_…`), because the full-season demo shows "Not in season" there |
| 2 Setting up | `<group>_2_setup_start.xlsx` (no answers, no weather) | `<group>_2_setup_done.xlsx` = the finished result |
| 3 Daily routine | `<group>_1_before.xlsx` | `_2_weather_entered`, `_3_irrigation_logged`, `_4_next_morning` = the same story saved at later steps |
| 4 During the season | stage demo: `<group>_4a_stage_before.xlsx` (alfalfa: `alf_4a_cut_planned.xlsx`); sensor demo: `<group>_4c_sensor_before.xlsx` | `_4b_…` and `_4d_…` = after the entry |
| 5 End of season | `<group>_5_season_end.xlsx` | – |

In episodes 2–4 you type the entries on camera exactly as the checklist says (dates, amounts,
choices). If a take goes wrong, open the matching spare file instead of starting over. The
numbers you see on screen should match the reference picture and the voice text; if they do
not, stop and report it.

## 5. How to make one episode

**The full step-by-step, with every path and button, is in `HOW_TO_MAKE_A_VIDEO.md`.** This
section is the overview.

Open the episode's folder, for example `production/veg/01_introduction/`, and its
`00_START_HERE.md`. The files are numbered by scene, so you work straight down the folder:

| File | What it is |
|---|---|
| `scene_06_instructions_tab.txt` | the voice text of scene 6: paste it into the scene's voiceover |
| `scene_02_…png`, `scene_03_…mp4` | a picture or an animation to use in the video (title card, diagram, animation, end card) |
| `reference_screens\scene_06_…_SCREEN.png` | **reference only**: what the Excel screen should look like. Record that screen live; never put these pictures in the video. Every `.png` in the episode folder itself does go in the video |

For every Excel scene the checklist gives a short recipe: **Open** (which workbook), **Start on**
(where the take begins), **Do** (the actions), **End on** (what is on screen at the end), and
the tabs you will show. When a scene shows several tabs, the reference picture shows them side
by side, numbered in order. (The reference pictures in `reference_screens\` are drawn by LibreOffice, so fonts and
colors differ a little from Excel; the tab, the area and the numbers are what count.)

1. **Record the Excel scenes**, one clip per scene, named as the checklist says
   (`veg_01_scene_06.mp4`). Record inside Vids (Record) or with the Windows Snipping Tool,
   whichever gives a sharper picture.
   - Windows, Excel (desktop), screen 1920 × 1080; close other windows and notifications.
   - Open a copy of the workbook, maximize Excel, and check that the sheet tabs show along the
     bottom (they must be visible in every clip). Zoom to about 150% so the text is easy to
     read in the video (120% was too small); scroll during a take if an area does not fit.
     Collapse the ribbon (Ctrl+F1) except when a step uses it (episode 1 uses the Review tab).
   - The Snipping Tool (Win + Shift + R) saves each clip automatically to
     `C:\Users\<you>\Videos\Screen Recordings\`; move and rename it as the checklist says.
   - Read the voice text before each take. Move the mouse slowly and pause after each click.
     Record a little longer than the "about" time.
2. **Build the vid in Google Vids**, named as the checklist says (`veg_01_introduction_v1`), in
   the shared Drive folder `2 Editing projects/<group>/`. Add one scene per checklist block, in
   order, so Vids' scene numbers match:
   - select the scene in the timeline first (blue border): everything you insert goes into the
     selected scene;
   - put in the scene's picture or your Excel clip (Insert → Upload);
   - paste the text of the scene's `.txt` file into the voiceover, choose **Lomi**, and
     generate. Vids lengthens the scene to fit the voice;
   - the last scene is the end card, with no voice (5 seconds);
   - shorten each scene to its voice and put a Dissolve transition between scenes, so there are
     no long silences at the scene changes;
   - check that the scene has exactly one picture or clip (yellow bar) and one voice (blue bar);
   - tick the scene's box in your copy of the checklist.
3. **Check** the whole vid against the checklist: every scene present and in order, the numbers
   on screen match what the voice says, nothing private on screen (no e-mail, no other files, no
   desktop clutter). If a clip is shorter than its voiceover, hold its last frame or record it
   again. Captions (Vids, Captions) can be turned on; check that numbers show correctly.
4. **Share for review**: share the vid with the project lead, who comments on scenes by number.
5. **Export**: File → Download → MP4, save to `3 Final videos/<group>/` (named
   `veg_01_introduction_v1.mp4`), and fill in `VIDEOS.md`.

Do not use Vids' AI video, avatar, or stock clips, and no background music: the videos show
the real workbook and one calm voice.

## 5a. The AI voice (Google Vids)

**What to paste.** Always paste the text from the scene's `.txt` file in the production folder,
never from the scripts in `scripts/`. The `.txt` files are the same narration made ready for the voice:
abbreviations spelled out ("E T O", "K C", "M A D"), status words in normal case ("irrigate
now"), and no screen directions. They are made by `make_production.py`; never edit them by hand.

**The voice.** Every video uses the voice **Lomi** (English, California, low pitch), chosen by the project lead
and written in `masters/voice.json`. Do not change it, and keep Vids' other voice settings the same
for every scene, so all 20 videos sound like one series. Use the normal pace: do not add
[slowly] or other audio tags (tested; [slowly] is too slow), and do not use "Apply audio tags".

**When the voice says a word wrong,** do not fix it inside Vids. Add the word to
`masters/pronunciation.json` (written form → how to say it), run
`python3 tools/video/make_production.py --no-screens`, paste the new text, and generate that scene again. Tell
the project lead, so the fix is committed and every video gets it. The first words to listen
for: CIMIS, MAGSA, ETo, Kc, MAD, F01.

**Changing words.** If the narration changes (in the masters), the production folders are
rebuilt; paste the new text of the scene file into the matching scene and generate its
voiceover again.

**Cost.** Vids comes with the Fresno State Google account; there is no Google Cloud project or
billing for the videos. (`tools/video/tts_render.py`, for Google Cloud Text-to-Speech, is kept
for later and is not used now.)

## 6. Changing a script

1. Edit `masters/<episode>.md` (text shared by all groups), `masters/<episode>.values.json`
   (the group-specific words and numbers) or `masters/<episode>.screens.json` (what to record in
   each Excel scene).
2. Rebuild: `python3 tools/video/make_scripts.py` (the readable scripts) and
   `python3 tools/video/make_production.py` (the production folders; add `--no-screens` when
   only words changed, which is much faster, or an episode and `--group veg` to rebuild one).
   Cues with no narration for a group are dropped automatically and the scenes renumbered.
3. Check the changed files, commit the masters together with what was rebuilt, and describe the
   change in the commit message.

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

Useful things to ask Claude: explain what a scene shows or which screen to record; add a word to the pronunciation list; check that a workbook shows the numbers
the script expects; reword a sentence in a master and regenerate the scripts; draft captions
(.srt) from a script; fill in `VIDEOS.md`.
