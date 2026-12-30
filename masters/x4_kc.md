# Related video – Kc and crop water use (master script)

One version per crop group, each with its own crop and Kc curve: almond (tree), processing tomato (veg),
spring-planted corn silage (forage), alfalfa (alfalfa). No Excel recording: every scene is an animation
from `animations/` (made by `tools/video/animate_kc.py`, which reads ETo and Kc day by day from the group's
demo workbook). The numbers in the narration are those values, rounded; run
`python3 tools/video/animate_kc.py --numbers` to see them.

## Cue 1 – [Title card] Title card: "{series_title} – Irrigation Checkbook. Kc and crop water use".
This video explains the crop coefficient, Kc, and how it turns the daily ETo into the water used by your {crop_plural}.

## Cue 2 – [From ETo to your crop] Animation `animations/x4_kc_{g}_02_eto_to_etc.mp4`: the reference grass, a young and a full crop, then ETc = ETo × Kc.
ETo is the water a reference grass would use in one day. Your crop is not that grass. {young_text} The crop coefficient, Kc, tells the checkbook how your crop compares with the grass. Crop water use, called ETc, is ETo times Kc.

## Cue 3 – [Kc through the season] Animation `animations/x4_kc_{g}_03_kc_curve.mp4`: the season's Kc curve drawn day by day, the crop growing with it.
{curve_text}

## Cue 4 – [Two days, two Kc values] Animation `animations/x4_kc_{g}_04_two_days.mp4`: two days of the season, ETo × Kc, the water used that day, and over a week.
{two_days_text}

## Cue 5 – [In the checkbook] Animation `animations/x4_kc_{g}_05_in_the_checkbook.mp4`: the Crops tab row, where the real dates are recorded, ETo × Kc every day.
The checkbook does this for you. The Crops tab has the typical Kc values and stage dates for {crop_plural}. Check them with your farm advisor. {record_text} Then, every day, the checkbook multiplies ETo by Kc to find how much water your crop used.
