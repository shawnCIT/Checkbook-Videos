# Episode 5 – End of season and results (master script)

Words in {braces} are filled in for each crop group from `05_season_end.values.json`.
A slot whose value is empty is left out; a cue whose narration is empty is dropped.
Run `python3 tools/video/make_scripts.py 05_season_end`.

Target length: about 6 minutes. Recorded in Excel on `workbooks/<group>/05_season_end/<group>_5_season_end.xlsx`
(the whole demo season, with 40 example acres and the example flow rate).

## Cue 1 – Title card: "{series_title} – Irrigation Checkbook. 5: End of season and results".
The season is over. In this last video we look back at the whole season – what the crop used, what you applied, and whether the crop was ever short of water – and then start next season's file.

## Cue 2 – Summary tab: Latest weather date {last_date}; Status = {end_status}.
On the Summary, the {unit} now shows {end_status}: after {end_event}, the checkbook stops the balance. The daily advice is done; the results are on the other tabs.

## Cue 3 – Weather Log: the "This season so far" box at the top right.
The Weather Log keeps the season's weather totals: {eto_total} inches of ETo and {rain_total} inches of rain, with every day filled in. A day without ETo would show here – fill such gaps in, even late; the whole season is recalculated.

## Cue 4 – Irrigation Log: scroll to the last rows; point at "Irrigations recorded".
The Irrigation Log has every irrigation of the season: {irr_count} for {field}. Every row's Check should say OK.

## Cue 5 – {cut_screen}
{cut_text}

## Cue 6 – Water Balance tab: pick "{field_label}" at the top. Point at the season box: Irrigations, Gross applied, acre-feet, Effective rainfall, ETc act, ETc well-watered.
The Water Balance tab shows one {unit} at a time; pick it at the top. The box on the right is the season to date, from {season_from} to {season_to}. {field} got {irr_count} irrigations, {gross_total} inches gross – that is {acft} acre-feet on our 40 acres. Effective rain added {eff_rain} inches. The crop used {eta} inches – that is ETc act, the actual crop water use – compared with {etc} inches if it had never been short of water.

## Cue 7 – Same box: compare ETc act with ETc; then gross applied with the crop use.
{compare_text}

## Cue 8 – Scroll down the day-by-day table (newest day at the top). Point at Growth stage, Kc, Ks, Net irrigation, Depletion, and the advice column.
Below is the day-by-day table, newest day at the top: the growth stage, Kc, the water use, rain and irrigation, the soil water depletion, and the advice the checkbook gave that day. Ks below 1 marks a day of water stress. This table is where you check any day of the season.

## Cue 9 – Charts tab: pick the {unit}. Chart 1, soil water depletion: point at the blue line, the red Target MAD line, the orange stress line, the green circles{chart1_marks}.
The Charts tab shows the same season as pictures. The first chart is the soil water: the blue line rises as the soil dries and drops after each irrigation or rain. The red line is your irrigation point and the orange line is where crop stress begins. The green circles along the bottom are your irrigations{chart1_text}. A good season keeps the blue line below the red line most of the time.

## Cue 10 – Chart 2, cumulative water use; Chart 3, weekly water use with irrigation and rain bars.
The second chart adds up the season: crop water use, and the water you supplied. If the actual water use falls below the well-watered line, the crop was short of water. The third chart shows each week: the crop's water use as lines, and irrigation and rain as bars.

## Cue 11 – Chart 4, weekly water balance. Then type a date in "Show from" and "Show to", and clear them again.
The last chart is the weekly water balance: water in above zero, water out below zero, and the line shows whether the soil gained or lost water that week. To look at part of the season, type the dates in Show from and Show to; leave them blank for the whole season.

## Cue 12 – Instructions tab: "For the next season", steps 1–{next_steps}.
For next season, the Instructions tab lists the steps. First, save a copy of this file under a new name, and keep this one as your record. In the new copy, type the new season start date on the Questions tab; the planned dates move into the new season by themselves. Then clear the Weather Log, the Irrigation Log and the Observations{next_clear}, and the Show from and Show to dates on the Charts tab. Finally, answer the starting soil water for each {unit} on the Questions tab.{next_extra}

## Cue 13 – Summary tab. End card with the five videos.
That is the whole season with the Irrigation Checkbook: set it up once, enter the weather every morning, log each irrigation, record what you see, and look back at the end. Your data stays on your computer – keep your backups, and keep each season's file. And review the crop and soil values with your local farm advisor as you learn how your {units} behave.
