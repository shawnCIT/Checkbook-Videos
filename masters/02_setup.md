# Episode 2 – Setting up (Day 1) (master script)

Words in {braces} are filled in for each crop group from `02_setup.values.json`.
A slot whose value is empty is left out; a cue whose narration is empty is dropped.
Run `python3 tools/video/make_scripts.py 02_setup`.

Target length: about 7 minutes. Recorded in Excel.
Workbooks: `workbooks/<group>/02_setup/`: record from `_2_setup_start` (no answers, no weather);
`_2_setup_done` is the finished result, as a spare and for checking. The answers typed are the
demo field's, so the result matches the daily-routine video.

## Cue 1 – Title card: "{series_title} – Irrigation Checkbook. 2: Setting up".
In this video we set up the checkbook for a new season: the season, your {unit}, and your irrigation target. You do this once a season, and it takes about fifteen minutes.

## Cue 2 – File → Save As. Type a new name, for example "Checkbook 2021", and save.
First, save a copy of the checkbook with a new name for this season. Keep the original as it is, so you can start again from it next year.

## Cue 3 – Questions tab, top. Point at a yellow cell, a grey row, a short note in column B and its → link.
Everything is set up on the Questions tab. You type only in the yellow cells; one column is one {unit}, up to five. If you leave a cell blank, the checkbook uses the typical value, shown in the grey row underneath. The short note next to each question says what to enter, and the arrow link opens more help.

## Cue 4 – Section 1. Type {season_date} in "When does the season start?". Type "MAGSA Zone 1" as the weather source.
Section 1 is the season. Type the first day of the season: {season_date}. {season_advice} The workbook covers one year from this date. The weather source is only a note for your records.

## Cue 5 – Section 1, the two rain rows (and the regrowth row for alfalfa). Leave them blank.
Leave the rain rows blank: rain under a tenth of an inch is ignored, and all other rain is counted as soaking in. Change them only if very light rain should count, or if rain runs off your {units}. {season_extra}

## Cue 6 – Section 2. Type the name "{field_name}" and 40 acres. Pick "{crop}" from the crop list (open the list first).
Section 2 is your {unit}. Give it a name – each {unit} needs its own – and type the irrigated acres. Acres are optional, but you need them for gallons, acre-feet and run times. Then pick the crop from the list. {crop_list_line}

## Cue 7 – Point at the grey typical dates that appeared. {dates_screen}
As soon as you pick the crop, the grey rows show its typical dates for our region. {dates_text}

## Cue 8 – "What is your soil like?": click the → Soil feel test link, show the table, click ← Back to Questions, pick "Sandy loam".
Next, the soil. Check the MAGSA soil map, or click the link for the soil feel test: a ball, a ribbon and a grit test tell you the texture, and the table shows how much water each soil holds. Then go back and pick your soil. Ours is a sandy loam.

## Cue 9 – "At {start_word}, is the soil full of water?" – open the list, then leave it blank.
At {start_word}, is the soil full of water? Blank means yes – for example after a wet winter or a pre-irrigation. If it is partly dry, pick another answer and type how full it is, a sensor reading, or the deficit in inches per foot.

## Cue 10 – Pick "{system}". {system_screen} Type the flow rate {flow} and pick {flow_unit}.
Pick how you irrigate this {unit}. The system sets the typical application efficiency. {system_text} Then type the flow rate while this {unit} runs, and its unit. The flow rate is optional; you need it for run times.

## Cue 11 – Section 3. Point at each grey "recommended" row. {root_screen}
Section 3 is your irrigation target. Blank uses the recommended value in grey. The root depth to manage is {root_rec} inches for this crop. {root_text} MAD, the Management Allowed Depletion, is {mad_rec} percent: the share of the soil's available water the crop uses before you irrigate. Lower means a wetter soil and more frequent irrigations. The application efficiency for this system is {eff_rec} percent.

## Cue 12 – "How much water to put on each time?" – open the list, then leave it blank.
{amount_text}

## Cue 13 – {cuttings_screen}
{cuttings_text}

## Cue 14 – Section "Result". Point at Check = OK, then the three result rows.
The result section checks your answers. Check must say OK; otherwise it tells you what to fix. Then it shows what to expect: irrigate when about {target} inches of water has been used, put on about {gross} inches each time, gross – that includes the losses – and that takes about {hours} hours with your flow rate. {result_extra}

## Cue 15 – Scroll to section {own_values_section} "For growers & advisors". Do not type.
Section {own_values_section} is for growers and advisors. Here you can enter measured field capacity and wilting point, or your own crop values for this {unit} only. Leave it blank unless you have measured values or your farm advisor recommends a change. To change a crop's values for all your {units}, use the Crops tab, as shown in the first video.

## Cue 16 – Point at column D, the next {unit}.
For another {unit}, answer the same questions in the next column. Each column gets a permanent ID, F01 to F05, so do not move a {unit} to another column later in the season.

## Cue 17 – Click the Summary tab: the {unit} shows NO WEATHER DATA. Then save.
On the Summary, your {unit} now appears, with NO WEATHER DATA – the checkbook is waiting for the first day of weather. That is the daily routine, in the next video. Save the file now, and keep a backup copy.
