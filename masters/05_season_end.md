# Episode 5 – End of season and results (master script)

Words in {braces} are filled in for each crop group from `05_season_end.values.json`.
A slot whose value is empty is left out; a cue whose narration is empty is dropped.
Run `python3 tools/video/make_scripts.py 05_season_end`.

Target length: about 6 minutes. Recorded in Excel on `workbooks/<group>/05_season_end/<group>_5_season_end.xlsx`
(the whole demo season, with 40 example acres and the example flow rate).

## Cue 1 – [Title card] Title card: "{series_title} – Irrigation Checkbook. 5: End of season and results".
The season is over. In this last video, we look back at the whole season: what the crop used, what you applied, and whether the crop was ever short of water. Then we start next season's file.

## Cue 2 – [Summary at season end] Summary tab: Latest weather date {last_date}; Status = {end_status}.
On the Summary, the {unit} now shows {end_status}. After {end_event}, the checkbook stops the balance. The daily advice is done. The results are on the other tabs.

## Cue 3 – [Weather Log totals] Weather Log: the "This season so far" box at the top right.
The Weather Log keeps the season's weather totals: {eto_total} inches of ETo, and {rain_total} inches of rain. Every day is filled in. A missing day would show up here. Fill in any gaps, even late. The whole season is then recalculated.

## Cue 4 – [Irrigation Log totals] Irrigation Log: scroll to the last rows; point at "Irrigations recorded".
The Irrigation Log lists every irrigation of the season: {irr_count} for {field}. The Check column should say OK on every row.

## Cue 5 – [Cuttings: the season's record] {cut_screen}
{cut_text}

## Cue 6 – [Water Balance: season totals] Water Balance tab: pick "{field_label}" at the top. Point at the season box: Irrigations, Gross applied, acre-feet, Effective rainfall, ETc act, ETc well-watered.
The Water Balance tab shows one {unit} at a time. Pick it at the top. The box on the right covers the season so far, from {season_from} to {season_to}. {field} got {irr_count} irrigations, with {gross_total} inches gross. On our 40 acres, that is {acft} acre-feet. Effective rain added {eff_rain} inches. The crop used {eta} inches. That is the actual crop water use, labeled ETc act. With plenty of water all season, the crop would have used {etc} inches.

## Cue 7 – [Was the crop short of water?] Same box: compare ETc act with ETc; then gross applied with the crop use.
{compare_text}

## Cue 8 – [The day-by-day table] Scroll down the day-by-day table (newest day at the top). Point at Growth stage, Kc, Ks, Net irrigation, Depletion, and the advice column.
Below is the day-by-day table, with the newest day at the top. It shows the growth stage, the crop coefficient, the water use, rain and irrigation, the water used from the soil, and the advice for that day. The stress value, Ks, drops below 1 on a day of water stress. This table lets you check any day of the season.

## Cue 9 – [Charts: soil water] Charts tab: pick the {unit}. Chart 1, soil water depletion: point at the blue line, the red Target MAD line, the orange stress line, the green circles{chart1_marks}.
The Charts tab shows the same season as pictures. The first chart is the soil water. Here the blue line shows the water used from the soil. It rises as the soil dries, and drops after each irrigation or rain. The red line is your irrigation point. The orange line is where crop stress begins. The green circles along the bottom are your irrigations{chart1_text}. In a good season, the blue line stays below the red line most of the time.

## Cue 10 – [Charts: water use] Chart 2, cumulative water use; Chart 3, weekly water use with irrigation and rain bars.
The second chart adds up the season: the crop's water use, and the water you supplied. If the actual water use falls below the well-watered line, the crop was short of water. The third chart shows each week. The crop's water use is drawn as lines, and irrigation and rain as bars.

## Cue 11 – [Charts: weekly balance] Chart 4, weekly water balance. Then type a date in "Show from" and "Show to", and clear them again.
The last chart is the weekly water balance. Water in is above zero, and water out is below zero. The line shows whether the soil gained or lost water that week. To look at part of the season, type the dates in Show from and Show to. Leave them blank for the whole season.

## Cue 12 – [Starting next season] Instructions tab: "For the next season", steps 1–{next_steps}.
For next season, the Instructions tab lists the steps. First, save a copy of this file under a new name, and keep this one as your record. In the new copy, type the new season start date on the Questions tab. The planned dates move into the new season by themselves. Then clear the Weather Log, the Irrigation Log, and the Observations{next_clear}. Also clear the Show from and Show to dates on the Charts tab. Finally, on the Questions tab, answer the starting soil water for each {unit}.{next_extra}

## Cue 13 – [The whole season] Summary tab. End card with the five videos.
That is a whole season with the Irrigation Checkbook. Set it up once. Enter the weather every morning. Log each irrigation. Record what you see. And look back at the end. Your data stays on your computer, so keep your backups, and keep each season's file. As you learn how your {units} behave, review the crop and soil values with your local farm advisor.
