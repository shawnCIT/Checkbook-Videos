# Workbook version used by each episode

When a Checkbook workbook changes, check this list to see which episodes need re-recording.

| Episode | Group | Checkbooks commit | Workbooks folder | Notes |
|---|---|---|---|---|
| 3 Daily routine | all four | 25eebdd (veg 9b0e426) | `workbooks/<group>/03_daily_routine/` | Tree/Vine and Annual forage use one-field demo copies (`workbooks/<group>/base/`) |
| 2 Setting up | all four | 25eebdd (veg 9b0e426) | `workbooks/<group>/02_setup/` | Start copy: all answers, weather and log cleared (blankq.py, snapshot.py); answers typed = the demo field |
| 1 Introduction | all four | 25eebdd (Tree/Vine aa2e91d; veg 9b0e426) | `workbooks/<group>/base/` | veg and alfalfa base = the released grower copies; cue 9 (Summary) is shown from the episode 3 `_2_weather_entered` copy (mid-season status, water to apply and run time) |
| 4 During the season | all four | 25eebdd (Tree/Vine base aa2e91d; veg 9b0e426) | `workbooks/<group>/04_season/` | Stage date (alfalfa: cutting) and sensor reading demos, before/after pairs; built with setcell.py |
| 5 End of season | all four | 25eebdd (Tree/Vine base aa2e91d; veg 9b0e426) | `workbooks/<group>/05_season_end/` | Whole demo season with 40 example acres and flow rates |

Tree/Vine one-field demo (`workbooks/tree/base/`): root depth left blank (recommended 48 in), matching the released demo from Checkbooks aa2e91d; its irrigation log was recomputed with the analysis copy (54 irrigations of 1.02 in gross).

Vegetable/Field (veg), Checkbooks 9b0e426: processing tomato Kc initial 0.15 (was 0.6). All veg workbooks were rebuilt
from the new grower copy. The demo season now has 17 irrigations. Episode 3 demo day moved to June 16 (weather June 14–15),
episode 4 sensor reading to June 15; the crop stage demo stays on June 1 (now Kc 0.98, 76% → IRRIGATE NOW, 56%).
