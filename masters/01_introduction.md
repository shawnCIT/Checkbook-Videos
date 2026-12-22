# Episode 1 – Introduction (master script)

Words in {braces} are filled in for each crop group from `01_introduction.values.json`.
A slot whose value is empty is left out. Run `python3 tools/video/make_scripts.py 01_introduction`.

Target length: about 7 minutes. Recorded in Excel on the grower copy with the demo season.
Workbook: the released grower copy for the group (the Tree/Vine and Annual forage videos use the
one-field demo copies in `workbooks/<group>/base/`). The hidden tabs are opened on camera in part 4,
using the same steps the Instructions tab gives.

## Part 1 – What the checkbook does

### Cue 1 – Title card: "{series_title} – Irrigation Checkbook. 1: Introduction".
This is the Irrigation Checkbook for {crop_group}. It tells you when to irrigate each {unit} and how much water to put on. In this first video we look at what the checkbook does, what you need to use it, and every tab or page in the workbook.

### Cue 2 – Diagram `diagrams/ep1_soil_bank_account_en.png`: point at Deposits, Withdrawal, Full and Empty, then the red and orange lines.
Think of the soil in the root zone as a bank account for water. Rain and irrigation are deposits. Every day the crop makes a withdrawal, known as crop water use, which the checkbook works out from the weather water demand, known as reference ET, or ETo, and the crop's stage, which represented by crop coefficient, or Kc. When the soil water balance drops to your irrigation point, the checkbook says IRRIGATE NOW, and it tells you how much to put back.

### Cue 3 – Diagram `diagrams/ep1_daily_balance_en.png`: follow the blue line down, then up at each green irrigation mark; point at the rain.
The checkbook keeps this balance day by day for up to five {units}, from the start of the season to the end. It uses the FAO-56 method and crop values from FAO and University of California research.

### Cue 4 – Excel open on the Summary tab.
The checkbook is a plain Excel file. It has no macros and no add-ins, and it needs no internet connection. Your data stays only on your computer – nothing is sent anywhere. So save the file often, and keep a backup copy, for example on a USB drive or in your own cloud folder.

## Part 2 – What you need

### Cue 5 – Questions tab, scrolling slowly from section 1 to section 3.
To set it up you need a few facts about each {unit}: the crop, the soil, the irrigation system, the acres, and the flow rate if you want run times. During the season you need the daily ETo, and rain if any, from your CIMIS station or your own weather source – about two minutes each morning.

## Part 3 – The tabs you work with

### Cue 6 – Click the Instructions tab.
The tabs are in the order you use them. Instructions explains the whole workbook: every tab, every term, and the sources of the numbers. Come back to it whenever something is unclear.

### Cue 7 – Click the Questions tab. Point at a yellow cell, then a grey cell.
Questions is where you set up the season and your {units} – one column for each {unit}. You answer in the yellow cells. Grey cells fill in by themselves, and a blank yellow cell means the typical value is used. The Check row at the bottom must say OK. We set it up together in the next video.

### Cue 8 – Click the Help tab, then one "← Back to Questions" link.
Help explains each question in more detail. The short notes next to each question link straight to the right part of Help, and each part has a link back to Questions.

### Cue 9 – Open the spare copy `{summary_file}` (a morning in mid-season) and click its Summary tab. Close it afterwards and go back to the demo workbook.
Summary is your daily page. Today – what to do shows each {unit}'s status – OK, Irrigate soon or IRRIGATE NOW – with the water to apply and the run time. The links on the right take you through the daily routine.

### Cue 10 – Click the Weather Log tab, then the Irrigation Log tab.
In the Weather Log you type yesterday's ETo and rain each morning. In the Irrigation Log you add one line after each irrigation: the date, the {unit}, and the amount.

### Cue 11 – Click {obs_tabs_click}.
{obs_tabs_text}

### Cue 12 – Click the Water Balance tab, then the Charts tab. Change the field picker once.
Water Balance shows the day-by-day numbers for one {unit}: water use, rain, irrigation and the soil water balance. Charts shows the same season as pictures. Pick the {unit} at the top of each tab.

### Cue 13 – Point at the colors: a yellow cell, a grey cell, then a red Check cell (or the legend).
On every tab the colors mean the same: yellow is for you to type, grey is calculated, and red means something to check – the Check column next to it says what.

## Part 4 – The hidden tabs

### Cue 14 – Instructions tab, the paragraph about hidden tabs. Then Review → Unprotect Workbook, right-click a tab → Unhide.
Behind these tabs are {hidden_count} more that are hidden. They do the calculations and hold the crop, soil and irrigation data. To see them, choose Review, then Unprotect Workbook – there is no password. Then right-click any tab, choose Unhide, and pick the tab you want. The Instructions tab lists these steps.

### Cue 15 – Unhide and click Setup, then Field Data.
Setup and Field Data take your answers from the Questions tab and turn them into the numbers each {unit} needs: the soil water the root zone can hold, the root depth, the crop coefficients and the stage dates. Each {unit} has a permanent ID, F01 to F05, which links it to your irrigation records.

### Cue 16 – Unhide and click Daily Calc{calc_tabs_click}, then Chart Data and QLists.
Daily Calc is the engine: one row for every day of the season and one block of columns for each {unit}. {calc_tabs_text}Chart Data feeds the charts, and QLists holds the dropdown lists and the help text. These tabs are protected because they fill in by themselves. Never type in them.

### Cue 17 – Unhide and click Crops. Point at a crop row, the column headers, then the yellow rows below the library.
Crops is the crop library. For each crop it holds the crop coefficients – Kc – for each growth stage, the typical stage dates for our region, the root depth, and the depletion levels: p, where crop stress begins, and MAD, your irrigation point. {crops_extra} When you pick a crop on the Questions tab, its values come from this row.

### Cue 18 – Stay on Crops. Point at row 2 and the yellow rows {crops_user_rows}.
These are typical values, not the values of your {unit}. Look at them closely and talk them over with your local farm advisor or consultant before you rely on the advice. If a value should be different for all your {units} of that crop, change it here. If it is different for one {unit} only, enter it in section {own_values_section} of the Questions tab instead. To keep a library crop as it is and make your own version, add it in the yellow rows {crops_user_rows} with a new name.

### Cue 19 – Unhide and click Lookups. Point at the soil table, then the irrigation system table.
Lookups holds the soil and irrigation tables. For each soil texture it gives the field capacity, the wilting point and the available water in inches per foot. For each irrigation system it gives the application efficiency – the share of the water you apply that stays in the root zone. The blue values may be adjusted. Here too, check the numbers with your advisor: the soil texture and the system efficiency on your farm decide how much water you put on and how often.

### Cue 20 – Right-click each extra tab → Hide. Then Review → Protect Workbook → OK (no password).
When you are done, hide the extra tabs again: right-click each one and choose Hide. Then choose Review, Protect Workbook, and click OK. If you changed Crops or Lookups, save the file – and your backup.

## Part 5 – Next

### Cue 21 – Summary tab. End card with the series list.
That is the whole workbook. Remember: save often and keep a backup. In the next video we answer the Questions tab and set up your first {unit}.
