# Checkbook videos

**New to the project? Read [STUDENT_GUIDE.md](STUDENT_GUIDE.md) first.**

Production files for the grower video series of the FAO-56 irrigation Checkbooks
(repository `shawnCIT/Checkbooks`). One series per crop group, each complete on its own:
Tree/Vine (`tree`), Field/Vegetable (`veg`), Annual forage (`forage`) and Alfalfa (`alfalfa`).
Analysis copies get no videos.

## Episodes (same in every series)

| # | Episode | Status |
|---|---|---|
| 1 | Introduction – what the checkbook does, every tab including the hidden ones | script drafted |
| 2 | Setting up (Day 1) – Questions and Help | script drafted |
| 3 | The daily routine – Weather Log, Irrigation Log, Summary | script drafted |
| 4 | During the season – Observations or Cuttings | script drafted |
| 5 | End of season and results – Water Balance, Charts | script drafted |

## How a video is made

1. `masters/<episode>.md` holds one script for all groups; `{slots}` are filled from
   `masters/<episode>.values.json`. Shared text is written once.
2. `masters/<episode>.screens.json` says what to record in each Excel scene (workbook, where to
   start, where to end, which tabs), keyed by scene title. Each cue heading in a master carries
   its scene title in brackets: `## Cue 6 – [Instructions tab] …`.
3. `python3 tools/video/make_production.py` builds `production/<group>/<episode>/`: everything
   for one video in scene order – `00_START_HERE.md` (checklist with a recipe for each Excel
   scene), the workbooks, the voice text of each scene (`scene_NN_<title>.txt`, with
   `masters/pronunciation.json` applied), the title card, diagrams and end card, and a reference
   screenshot of each Excel scene (`reference_screens/…_SCREEN.png`, drawn by LibreOffice; never in the video). `--no-screens` rebuilds
   only the text. `python3 tools/video/make_scripts.py` writes the readable scripts in `scripts/`.
   Edit the masters, never the generated files.
4. `workbooks/<group>/<episode>/` holds the workbooks to record from. Episode 2: record from `_2_setup_start` (no answers, no weather); `_2_setup_done` is the finished result. For episode 3:
   `_1_before` is the one to record from; `_2`, `_3`, `_4` are the same story saved at later
   steps, as spares. Each video shows one field with one crop.
5. The student works from the production folder: records each Excel scene live, builds the video
   in Google Vids (one scene per checklist block, voiceover by the AI voice Lomi from the scene's
   text file), and exports. Raw recordings and finished videos are NOT stored here
   (see VIDEOS.md for where they live).

## Folders

- `HOW_TO_MAKE_A_VIDEO.md` – the step-by-step for the student, from download to MP4
- `production/` – generated: one folder per group and episode, everything the student needs
- `masters/` – master scripts, group values, screen lists, pronunciation and voice settings
- `scripts/` – generated scripts, one folder per group
- `cards/` – title and end cards (`tools/video/cards.py`)
- `workbooks/` – snapshot workbooks per episode; `base/` = the one-field demo of each group (episode 1)
- `diagrams/` – diagrams
- `animations/` – short animated scenes (MP4, no sound; `tools/video/animate_*.py`)
- `captions/` – subtitle files (.srt), later also Spanish and Punjabi
- `tools/video/` – scripts that build snapshots, one-field copies, screenshots and group scripts
- `tools/checkbook_build/` – the scripts used to build and check the Checkbook workbooks
  (raw OOXML editing, recalculation with LibreOffice, comparisons). Several have paths such as
  `/home/claude/m5` written in; adjust them before reuse.

## Rules

- Never commit video or audio files (`.gitignore` blocks the usual formats; GitHub refuses files over 100 MB).
- Record which Checkbooks version each episode used in `RELEASES.md`.
