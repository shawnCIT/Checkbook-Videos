# Episode 2 – Setting up (Day 1) (master script)

Words in {braces} are filled in for each crop group from `02_setup.values.json`.
A slot whose value is empty is left out; a cue whose narration is empty is dropped.
Run `python3 tools/video/make_scripts.py 02_setup`.

Target length: about 7 minutes. Recorded in Excel.
Workbooks: `workbooks/<group>/02_setup/`: record from `_2_setup_start` (no answers, no weather);
`_2_setup_done` is the finished result, as a spare and for checking. The answers typed are the
demo field's, so the result matches the daily-routine video.

## Cue 1 – [Title card] Title card: "{series_title} – Irrigation Checkbook. 2: Setting up".
In this video, we set up the checkbook for a new season: the season itself, your {unit}, and your irrigation target. You do this once a season. It takes about fifteen minutes.

## Cue 2 – [Save a copy for the season] File → Save As. Type a new name, for example "Checkbook 2021", and save.
First, save a copy of the checkbook with a new name for this season. Keep the original file as it is. Then you can start again from it next year.

## Cue 3 – [How the Questions tab works] Questions tab, top. Point at a yellow cell, a grey row, a short note in column B and its → link.
Everything is set up on the Questions tab. You type only in the yellow cells. Each column is one {unit}, and you can have up to five. If you leave a cell blank, the checkbook uses the typical value, shown in the grey row underneath. Next to each question is a short note on what to enter. Its arrow link opens more help.

## Cue 4 – [Season start] Section 1. Type {season_date} in "When does the season start?". Type "MAGSA Zone 1" as the weather source.
Section 1 is the season. Type the first day of the season: {season_say}. {season_advice} The workbook covers one year from this date. The weather source is only a note for your own records.

## Cue 5 – [Rain settings] Section 1, the two rain rows (and the regrowth row for alfalfa). Leave them blank.
Leave the two rain rows blank. Then rain under a tenth of an inch is ignored, and all other rain counts as soaking in. Change them only if very light rain should count, or if rain runs off your {units}. {season_extra}

## Cue 6 – [Name, acres and crop] Section 2. Type the name "{field_name}" and 40 acres. Pick "{crop}" from the crop list (open the list first).
Section 2 is your {unit}. Give it a name. Each {unit} needs its own name. Then type the irrigated acres. Acres are optional, but you need them for gallons, acre-feet, and run times. Next, pick the crop from the list. {crop_list_line}

## Cue 7 – [Typical dates] Point at the grey typical dates that appeared. {dates_screen}
As soon as you pick the crop, the grey rows show its typical dates for our region. {dates_text}

## Cue 8 – [Soil] "What is your soil like?": click the → Soil feel test link, show the table, click ← Back to Questions, pick "Sandy loam".
Next is the soil. You can check the MAGSA soil map, or click the link for the soil feel test. A ball test, a ribbon test, and a grit test tell you the texture. The table shows how much water each soil holds. Then go back, and pick your soil. Ours is a sandy loam.

## Cue 9 – [Soil water at the start] "At {start_word}, is the soil full of water?" – open the list, then leave it blank.
The next question asks whether the soil is full of water at {start_word}. Blank means yes, for example after a wet winter or a pre-irrigation. If the soil is partly dry, pick another answer. Then type how full it is, a sensor reading, or the shortage in inches per foot.

## Cue 10 – [Irrigation system and flow rate] Pick "{system}". {system_screen} Type the flow rate {flow} and pick {flow_unit}.
Now pick how you irrigate this {unit}. The system sets the typical application efficiency. {system_text} Then type the flow rate while this {unit} runs, and pick its unit. The flow rate is optional. You need it for run times.

## Cue 11 – [Irrigation target] Section 3. Point at each grey "recommended" row. {root_screen}
Section 3 is your irrigation target. If you leave a row blank, the checkbook uses the recommended value in grey. For this crop, the root depth to manage is {root_rec} inches. {root_text} Next is MAD, the management allowed depletion. Here it is {mad_rec} percent. That is the share of the soil's available water the crop uses before you irrigate. A lower MAD keeps the soil wetter, with more frequent irrigations. The application efficiency for this system is {eff_rec} percent.

## Cue 12 – [How much water each time] "How much water to put on each time?" – open the list, then leave it blank.
{amount_text} If inches of water or application efficiency are new to you, two other videos explain them: What does one inch of water mean, and Choosing your irrigation efficiency. Watch them any time. You do not need them to set up your checkbook.

## Cue 13 – [Irrigating around cuttings] {cuttings_screen}
{cuttings_text}

## Cue 14 – [The result] Section "Result". Point at Check = OK, then the three result rows.
The Result section checks your answers. Check must say OK. If not, it tells you what to fix. Then it shows what to expect. You irrigate when about {target} inches of water has been used. Each time, you put on about {gross} inches. That is the gross amount, including the losses. With your flow rate, that takes about {hours} hours. {result_extra}

## Cue 15 – [Section for growers and advisors] Scroll to section {own_values_section} "For growers & advisors". Do not type.
Section {own_values_section} is for growers and advisors. Here you can enter a measured field capacity and wilting point, or your own crop values for this {unit} only. Leave it blank unless you have measured values, or your farm advisor recommends a change. To change a crop's values for all your {units}, use the Crops tab. We showed it in the first video.

## Cue 16 – [More fields] Point at column D, the next {unit}.
For another {unit}, answer the same questions in the next column. Each column gets a permanent ID, from F01 to F05. So do not move a {unit} to another column later in the season.

## Cue 17 – [Summary: waiting for weather] Click the Summary tab: the {unit} shows NO WEATHER DATA. Then save.
Now go to the Summary tab. Your {unit} appears, and it says NO WEATHER DATA. The checkbook is waiting for the first day of weather. Entering it is the daily routine, in the next video. Save the file now, and update your backup.
