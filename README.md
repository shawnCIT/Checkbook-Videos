# Checkbook videos

**New to the project? Read [STUDENT_GUIDE.md](STUDENT_GUIDE.md) first.**

Production files for the grower video series of the FAO-56 irrigation Checkbooks
(repository `shawnCIT/Checkbooks`). One series per crop group, each complete on its own:
Tree/Vine (`tree`), Vegetable/Field (`veg`), Annual forage (`forage`) and Alfalfa (`alfalfa`).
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
2. `python3 tools/video/make_scripts.py` writes, for each group: the script `scripts/<group>/<episode>.md`,
   the storyboard `storyboards/<group>/<episode>.md`, and the voice text of each scene
   `tts/<group>/<episode>/scene_NN_<title>.txt` (with `masters/pronunciation.json` applied).
   Each cue heading in a master carries its scene title in brackets: `## Cue 6 – [Instructions tab] …`.
   Edit the master or the values, never the generated scripts.
3. `workbooks/<group>/<episode>/` holds the workbooks to record from. Episode 2: record from `_2_setup_start` (no answers, no weather); `_2_setup_done` is the finished result. For episode 3:
   `_1_before` is the one to record from; `_2`, `_3`, `_4` are the same story saved at later
   steps, as spares. Each video shows one field with one crop.
4. Record the screen in Excel, build each video in Google Vids (one scene per cue, voiceover by the
   AI voice Lomi from the `tts/` text), and export. Raw recordings and finished videos are NOT stored here
   (see VIDEOS.md for where they live).

## Folders

- `masters/` – master scripts and their group values
- `scripts/` – generated scripts, one folder per group
- `storyboards/` – generated scene lists, one per group and episode (what the student builds from)
- `cards/` – title and end cards (`tools/video/cards.py`)
- `tts/` – generated voice-ready narration (one file per cue, pasted into Google Vids) and `voice.json` (the AI voice: Lomi)
- `workbooks/` – snapshot workbooks per episode; `base/` = the one-field demo of each group (episode 1)
- `diagrams/` – diagrams and title cards
- `captions/` – subtitle files (.srt), later also Spanish and Punjabi
- `tools/video/` – scripts that build snapshots, one-field copies, screenshots and group scripts
- `tools/checkbook_build/` – the scripts used to build and check the Checkbook workbooks
  (raw OOXML editing, recalculation with LibreOffice, comparisons). Several have paths such as
  `/home/claude/m5` written in; adjust them before reuse.

## Rules

- Never commit video or audio files (`.gitignore` blocks the usual formats; GitHub refuses files over 100 MB).
- Record which Checkbooks version each episode used in `RELEASES.md`.
