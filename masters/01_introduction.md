# Episode 1 – Introduction (master script)

Words in {braces} are filled in for each crop group from `01_introduction.values.json`.
A slot whose value is empty is left out. Run `python3 tools/video/make_scripts.py 01_introduction`.

Target length: about 7 minutes. Recorded in Excel on the grower copy with the demo season.
Workbook: the released grower copy for the group (the Tree/Vine and Annual forage videos use the
one-field demo copies in `workbooks/<group>/base/`). The hidden tabs are opened on camera in part 4,
using the same steps the Instructions tab gives.

## Part 1 – What the checkbook does

### Cue 1 – [Title card] Title card: "{series_title} – Irrigation Checkbook. 1: Introduction".
This is the Irrigation Checkbook for {crop_group}. It tells you when to irrigate each {unit}, and how much water to put on. In this first video, we look at what the checkbook does, what you need to use it, and every tab, or page, in the workbook.

### Cue 2 – [The soil is a water bank account] Diagram `diagrams/ep1_soil_bank_account_en.png`: point at Deposits, Withdrawal, Full and Empty, then the red irrigation-point line.
Think of the soil in the root zone as a bank account for water. Rain and irrigation are deposits. Every day, the crop makes a withdrawal: the water it uses. The checkbook works out the crop water use from two things. The first is the weather's demand for water, called reference ET, or ETo. The second is the crop's growth stage, described by the crop coefficient, or Kc. When the water in the account drops to your irrigation point, the checkbook says IRRIGATE NOW. It also tells you how much water to put back.

### Cue 3 – [Day by day] Animation `animations/ep1_daily_balance_en.mp4` (made by tools/video/animate_daily_balance.py): the soil column and the chart, day by day, with irrigation and rain.
The checkbook keeps this balance day by day, from the start of the season to the end, for up to five {units}. Each day, the crop uses some water. Each irrigation fills the account again. The method comes from the FAO-56 guidelines, with crop values from FAO and University of California research.

### Cue 4 – [A plain Excel file] Excel open on the Summary tab.
The checkbook is a plain Excel file. It has no macros and no add-ins, and it needs no internet connection. Your data stays on your computer. Nothing is sent anywhere. So save the file often, and keep a backup copy, for example on a USB drive or in your own cloud folder.

## Part 2 – What you need

### Cue 5 – [What you need] Questions tab, scrolling slowly from section 1 to section 3.
To set up the checkbook, you need a few facts about each {unit}: the crop, the soil, the irrigation system, and the acres. For run times, you also need the flow rate. During the season, you need the daily ETo, and the rain, if there was any. You get them from the MAGSA weather stations, for the zone closest to your farm. That takes about two minutes each morning.

## Part 3 – The tabs you work with

### Cue 6 – [Instructions tab] Click the Instructions tab.
The tabs at the bottom are in the order you use them. The first tab, Instructions, explains the whole workbook: every tab, every term, and where the numbers come from. Come back to it whenever something is unclear.

### Cue 7 – [Questions tab] Click the Questions tab. Point at a yellow cell, then a grey cell.
The Questions tab is where you set up the season and your {units}. Each {unit} has its own column. You type your answers in the yellow cells. The grey cells fill in by themselves. If you leave a yellow cell blank, the checkbook uses the typical value. At the bottom, the Check row must say OK. We fill in this tab together in the next video.

### Cue 8 – [Help tab] Click the Help tab, then one "← Back to Questions" link.
The Help tab explains each question in more detail. On the Questions tab, each question has a short note with a link. The link jumps to the right part of Help, and a link there brings you back.

### Cue 9 – [Summary tab] Open the spare copy `{summary_file}` (a morning in mid-season) and click its Summary tab. Close it afterwards and go back to the demo workbook.
The Summary tab is your daily page. Under Today, what to do, each {unit} has a status: OK, Irrigate soon, or IRRIGATE NOW. Next to it, you see how much water to apply, and how long to run. The links on the right walk you through the daily routine.

### Cue 10 – [Weather Log and Irrigation Log] Click the Weather Log tab, then the Irrigation Log tab.
On the Weather Log, you type yesterday's ETo and rain each morning. On the Irrigation Log, you add one line after each irrigation: the date, the {unit}, and the amount.

### Cue 11 – [Recording what you see] Click {obs_tabs_click}.
{obs_tabs_text}

### Cue 12 – [Water Balance and Charts] Click the Water Balance tab, then the Charts tab. Change the field picker once.
The Water Balance tab shows the numbers for one {unit}, day by day: water use, rain, irrigation, and the water left in the soil. The Charts tab shows the same season as pictures. On both tabs, you pick the {unit} at the top.

### Cue 13 – [What the colors mean] Point at the colors: a yellow cell, a grey cell, then a red Check cell (or the legend).
The colors mean the same thing on every tab. Yellow is for you to type in. Grey is calculated. Red means something needs checking, and the Check column next to it tells you what.

## Part 4 – The hidden tabs

### Cue 14 – [Opening the hidden tabs] Instructions tab, the paragraph about hidden tabs. Then Review → Unprotect Workbook, right-click a tab → Unhide.
Behind these tabs are {hidden_count} more tabs, which are hidden. They do the calculations, and they hold the crop, soil, and irrigation data. Here is how to see them. On the Review menu, choose Unprotect Workbook. There is no password. Then right-click any tab, choose Unhide, and pick the tab you want. These steps are also on the Instructions tab.

### Cue 15 – [Setup and Field Data] Unhide and click Setup, then Field Data.
Setup and Field Data take your answers from the Questions tab. They turn them into the numbers each {unit} needs: how much water the root zone can hold, the root depth, the crop coefficients, and the stage dates. Each {unit} also gets a permanent ID, from F01 to F05. The ID links the {unit} to your irrigation records.

### Cue 16 – [Daily Calc and the other calculation tabs] Unhide and click Daily Calc{calc_tabs_click}, then Chart Data and QLists.
Daily Calc is the engine. It has one row for each day of the season, and a block of columns for each {unit}. {calc_tabs_text}Chart Data feeds the charts. QLists holds the dropdown lists and the help text. These tabs fill in by themselves, so they are protected. Never type in them.

### Cue 17 – [Crops tab: the crop library] Unhide and click Crops. Point at a crop row, the column headers, then the yellow rows below the library.
Crops is the crop library, with one row for each crop. It holds the crop coefficients for each growth stage, the typical stage dates for our region, the root depth, and the typical irrigation point. {crops_extra} When you pick a crop on the Questions tab, the checkbook takes its values from this row.

### Cue 18 – [Crops tab: check with your advisor] Stay on Crops. Point at row 2 and the yellow rows {crops_user_rows}.
These are typical values. They are not the values of your {unit}. Look at them closely, and talk them over with your local farm advisor or consultant before you rely on the advice. If a value is different for all your {units} with this crop, change it here. If it is different for one {unit} only, enter it on the Questions tab instead, in section {own_values_section}. You can also make your own version of a crop. Add it in the yellow rows below the library, with a new name. The library crop stays as it is.

### Cue 19 – [Lookups tab: soils and irrigation systems] Unhide and click Lookups. Point at the soil table, then the irrigation system table.
Lookups holds the soil and irrigation tables. For each soil texture, it lists the field capacity, the wilting point, and the available water in inches per foot of soil. For each irrigation system, it lists the application efficiency. That is the share of the water you apply that stays in the root zone. You may adjust the values in blue. Here too, check the numbers with your advisor. Your soil and your system decide how much water you put on, and how often.

### Cue 20 – [Hiding the tabs again] Right-click each extra tab → Hide. Then Review → Protect Workbook → OK (no password).
When you are done, hide the extra tabs again. Right-click each one and choose Hide. Then, on the Review menu, choose Protect Workbook, and click OK. If you changed Crops or Lookups, save the file, and update your backup.

## Part 5 – Next

### Cue 21 – [Next video] Summary tab. End card with the series list.
That is the whole workbook. Remember to save often, and keep a backup. In the next video, we answer the questions on the Questions tab, and set up your first {unit}.
