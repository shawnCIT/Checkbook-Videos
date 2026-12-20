# 01 Introduction – Alfalfa

Generated from masters/01_introduction.md. Edit the master or the values file, not this file.

## Part 1 – What the checkbook does

### Cue 1 – Title card: "Alfalfa – Irrigation Checkbook. 1: Introduction".
This is the Irrigation Checkbook for alfalfa. It tells you when to irrigate each field and how much water to put on. In this first video we look at what the checkbook does, what you need to use it, and every tab in the workbook.

### Cue 2 – Diagram `diagrams/ep1_soil_bank_account_en.png`: point at Deposits, Withdrawal, Full and Empty, then the red and orange lines.
Think of the soil in the root zone as a bank account for water. Rain and irrigation are deposits. Every day the crop makes a withdrawal: the crop water use, which the checkbook works out from the weather (the reference ET, or ETo) and the crop's stage. When the balance drops to your irrigation point, the checkbook says IRRIGATE NOW, and it tells you how much to put back.

### Cue 3 – Diagram `diagrams/ep1_daily_balance_en.png`: follow the blue line down, then up at each green irrigation mark; point at the rain.
The checkbook keeps this balance day by day for up to five fields, from the start of the season to the end. It uses the FAO-56 method and crop values from FAO and University of California research.

### Cue 4 – Excel open on the Summary tab.
The checkbook is a plain Excel file. It has no macros and no add-ins, and it needs no internet connection. Your data stays only on your computer – nothing is sent anywhere. So save the file often, and keep a backup copy, for example on a USB drive or in your own cloud folder.

## Part 2 – What you need

### Cue 5 – Questions tab, scrolling slowly from section 1 to section 3.
To set it up you need a few facts about each field: the crop, the soil, the irrigation system, the acres, and the flow rate if you want run times. During the season you need the daily ETo, and rain if any, from your CIMIS station or your own weather source – about two minutes each morning.

## Part 3 – The tabs you work with

### Cue 6 – Click the Instructions tab.
The tabs are in the order you use them. Instructions explains the whole workbook: every tab, every term, and the sources of the numbers. Come back to it whenever something is unclear.

### Cue 7 – Click the Questions tab. Point at a yellow cell, then a grey cell.
Questions is where you set up the season and your fields – one column for each field. You answer in the yellow cells. Grey cells fill in by themselves, and a blank yellow cell means the typical value is used. The Check row at the bottom must say OK. We set it up together in the next video.

### Cue 8 – Click the Help tab, then one "← Back to Questions" link.
Help explains each question in more detail. The short notes next to each question link straight to the right part of Help, and each part has a link back to Questions.

### Cue 9 – Open the spare copy `workbooks/alfalfa/03_daily_routine/alf_2_weather_entered.xlsx` (a morning in mid-season) and click its Summary tab. Close it afterwards and go back to the demo workbook.
Summary is your daily page. Today – what to do shows each field's status – OK, Irrigate soon or IRRIGATE NOW – with the water to apply and the run time. The links on the right take you through the daily routine.

### Cue 10 – Click the Weather Log tab, then the Irrigation Log tab.
In the Weather Log you type yesterday's ETo and rain each morning. In the Irrigation Log you add one line after each irrigation: the date, the field, and the amount.

### Cue 11 – Click the Cuttings tab, then the Observations tab.
Cuttings is where you type the date of each cutting. The checkbook uses it to restart the crop water use after each cut and to hold irrigation while the hay dries. Observations is where you record anything else you see: a stage date, a change of your irrigation target, or a soil moisture reading.

### Cue 12 – Click the Water Balance tab, then the Charts tab. Change the field picker once.
Water Balance shows the day-by-day numbers for one field: water use, rain, irrigation and the soil water balance. Charts shows the same season as pictures. Pick the field at the top of each tab.

### Cue 13 – Point at the colors: a yellow cell, a grey cell, then a red Check cell (or the legend).
On every tab the colors mean the same: yellow is for you to type, grey is calculated, and red means something to check – the Check column next to it says what.

## Part 4 – The hidden tabs

### Cue 14 – Instructions tab, the paragraph about hidden tabs. Then Review → Unprotect Workbook, right-click a tab → Unhide.
Behind these tabs are eight more that are hidden. They do the calculations and hold the crop, soil and irrigation data. To see them, choose Review, then Unprotect Workbook – there is no password. Then right-click any tab, choose Unhide, and pick the tab you want. The Instructions tab lists these steps.

### Cue 15 – Unhide and click Setup, then Field Data.
Setup and Field Data take your answers from the Questions tab and turn them into the numbers each field needs: the soil water the root zone can hold, the root depth, the crop coefficients and the stage dates. Each field has a permanent ID, F01 to F05, which links it to your irrigation records.

### Cue 16 – Unhide and click Daily Calc, Cutting Calc, then Chart Data and QLists.
Daily Calc is the engine: one row for every day of the season and one block of columns for each field. Cutting Calc turns your cutting dates into the regrowth cycles, the next expected cutting and the last day to irrigate before it. Chart Data feeds the charts, and QLists holds the dropdown lists and the help text. These tabs are protected because they fill in by themselves. Never type in them.

### Cue 17 – Unhide and click Crops. Point at a crop row, the column headers, then the yellow rows below the library.
Crops is the crop library. For each crop it holds the crop coefficients – Kc – for each growth stage, the typical stage dates for our region, the root depth, and the depletion levels: p, where crop stress begins, and MAD, your irrigation point. For alfalfa it also holds the cutting cycle: how long Kc stays low after a cut, how fast it recovers, and how many days the hay needs to dry – that sets when the Summary says HOLD – HAY ON FIELD. When you pick a crop on the Questions tab, its values come from this row.

### Cue 18 – Stay on Crops. Point at row 2 and the yellow rows 9 to 18.
These are typical values, not the values of your field. Look at them closely and talk them over with your local farm advisor or consultant before you rely on the advice. If a value should be different for all your fields of that crop, change it here. If it is different for one field only, enter it in section 6 of the Questions tab instead. To keep a library crop as it is and make your own version, add it in the yellow rows 9 to 18 with a new name.

### Cue 19 – Unhide and click Lookups. Point at the soil table, then the irrigation system table.
Lookups holds the soil and irrigation tables. For each soil texture it gives the field capacity, the wilting point and the available water in inches per foot. For each irrigation system it gives the application efficiency – the share of the water you apply that stays in the root zone. The blue values may be adjusted. Here too, check the numbers with your advisor: the soil texture and the system efficiency on your farm decide how much water you put on and how often.

### Cue 20 – Right-click each extra tab → Hide. Then Review → Protect Workbook → OK (no password).
When you are done, hide the extra tabs again: right-click each one and choose Hide. Then choose Review, Protect Workbook, and click OK. If you changed Crops or Lookups, save the file – and your backup.

## Part 5 – Next

### Cue 21 – Summary tab. End card with the series list.
That is the whole workbook. Remember: save often and keep a backup. In the next video we answer the Questions tab and set up your first field.
