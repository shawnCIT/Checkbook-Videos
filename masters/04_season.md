# Episode 4 – During the season (master script)

Words in {braces} are filled in for each crop group from `04_season.values.json`.
A slot whose value is empty is left out; a cue whose narration is empty is dropped.
Run `python3 tools/video/make_scripts.py 04_season`.

Target length: about 6 minutes. Recorded in Excel, demo season 2021.
Workbooks: `workbooks/<group>/04_season/`. Each demo has a "before" file to record from and an
"after" file with the entry already made (spare and check):
stage date `_4a_stage_before` → `_4b_stage_recorded` (alfalfa: cutting `_4a_cut_planned` → `_4b_cut_confirmed`);
sensor reading `_4c_sensor_before` → `_4d_sensor_recorded`.

## Cue 1 – [Title card] Title card: "{series_title} – Irrigation Checkbook. 4: During the season".
The checkbook starts the season with typical dates, and a calculated soil water balance. Your {unit} will not follow the plan exactly. In this video, we tell the checkbook what really happens: {intro_list}.

## Cue 2 – [Observations tab] Click the Observations tab. Point at the columns, then open the list in "What you observed or changed", then the notes on the right.
Everything you see in the {unit} goes on the Observations tab. Each observation gets one row: the date, the {unit}, and what you observed, picked from the list. The list has the crop stages, a change of your irrigation target, and a soil moisture reading. The notes on the right explain each choice. The Check column must say OK.

## Cue 3 – [Crop stage: the plan] {stage_screen_1}
{stage_text_1}

## Cue 4 – [Crop stage: record the date] {stage_screen_2}
{stage_text_2}

## Cue 5 – [Crop stage: the result] {stage_screen_3}
{stage_text_3}

## Cue 6 – [Cuttings tab] {cut_screen_1}
{cut_text_1}

## Cue 7 – [A cutting is due] {cut_screen_2}
{cut_text_2}

## Cue 8 – [Cut-on date entered] {cut_screen_3}
{cut_text_3}

## Cue 9 – [Soil moisture reading: before] Open `_4c_sensor_before`. Summary: {sensor_field} shows {sensor_status_before}, {sensor_pct_before} percent available water.
The checkbook calculates the soil water. A soil moisture sensor, or a probe, measures it. When you have a reading, use it. Here the Summary says {sensor_status_before}, with {sensor_pct_before} percent of the available water left. But this morning, the sensor shows the soil is wetter than that.

## Cue 10 – [Enter the sensor reading] Observations: type {sensor_date}, pick the {unit}, pick "Soil water measurement – sensor (vol %)", type {sensor_value}. Point at Check = OK.
On the Observations tab, add a row. For the date, use yesterday: {sensor_date_say}. A reading taken early in the morning describes the soil at the end of the day before. Pick the {unit}. Pick Soil water measurement, sensor. Then type the reading in volume percent: {sensor_value}. Use the average of several depths and spots across the root zone.

## Cue 11 – [Sensor reading: the result] Summary (`_4d_sensor_recorded`): {sensor_field} now shows {sensor_status_after}, {sensor_pct_after} percent.
Back on the Summary, the checkbook now starts from the measured soil water. {sensor_field} shows {sensor_status_after}, with {sensor_pct_after} percent of the available water left. {sensor_after_line} From here on, the balance carries on from your reading.

## Cue 12 – [Changing the irrigation target] Observations: open the list on a new row and point at "Target MAD change from this date (%)". Do not enter it.
You can also change your irrigation target during the season. Pick Target MAD change, and type the new MAD in percent. It applies from that date until the next change. Earlier days keep the target they had. {mad_example} Talk such changes over with your farm advisor first.

## Cue 13 – [Make it a habit] Summary, then the Daily routine links (line 3).
Line 3 of the daily routine on the Summary takes you straight to {line3_tab}. Make it a habit: when you see something in the {unit}, write it down the same day. In the last video, we look at the season's results.
