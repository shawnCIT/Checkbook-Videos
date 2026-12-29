# Episode 1 – Introduction – Alfalfa

Generated from masters/01_introduction.md. Edit the master or the values file, not this file.

## Part 1 – What the checkbook does

### Scene 01 – Title card
*On screen:* Title card: "Alfalfa – Irrigation Checkbook. 1: Introduction".

This is the Irrigation Checkbook for alfalfa. It tells you when to irrigate each field, and how much water to put on. In this first video, we look at what the checkbook does, what you need to use it, and every tab, or page, in the workbook.

### Scene 02 – The soil is a water bank account
*On screen:* Diagram `diagrams/ep1_soil_bank_account_en.png`: point at Deposits, Withdrawal, Full and Empty, then the red irrigation-point line.

Think of the soil in the root zone as a bank account for water. Rain and irrigation are deposits. Every day, the crop makes a withdrawal: the water it uses. The checkbook works out the crop water use from two things. The first is the weather's demand for water, called reference ET, or ETo. The second is the crop's growth stage, described by the crop coefficient, or Kc. When the water in the account drops to your irrigation point, the checkbook says IRRIGATE NOW. It also tells you how much water to put back.

### Scene 03 – Day by day
*On screen:* Animation `animations/ep1_daily_balance_en.mp4` (made by tools/video/animate_daily_balance.py): the soil column and the chart, day by day, with irrigation and rain.

The checkbook keeps this balance day by day, from the start of the season to the end, for up to five fields. Each day, the crop uses some water. Each irrigation fills the account again. The method comes from the FAO-56 guidelines, with crop values from FAO and University of California research.

### Scene 04 – A plain Excel file
*On screen:* Excel open on the Summary tab.

The checkbook is a plain Excel file. It has no macros and no add-ins, and it needs no internet connection. Your data stays on your computer. Nothing is sent anywhere. So save the file often, and keep a backup copy, for example on a USB drive or in your own cloud folder.

## Part 2 – What you need

### Scene 05 – What you need
*On screen:* Questions tab, scrolling slowly from section 1 to section 3.

To set up the checkbook, you need a few facts about each field: the crop, the soil, the irrigation system, and the acres. For run times, you also need the flow rate. During the season, you need the daily ETo, and the rain, if there was any. You get them from the MAGSA weather stations, for the zone closest to your farm. That takes about two minutes each morning.

## Part 3 – The tabs you work with

### Scene 06 – Instructions tab
*On screen:* Click the Instructions tab.

The tabs at the bottom are in the order you use them. The first tab, Instructions, explains the whole workbook: every tab, every term, and where the numbers come from. Come back to it whenever something is unclear.

### Scene 07 – Questions tab
*On screen:* Click the Questions tab. Point at a yellow cell, then a grey cell.

The Questions tab is where you set up the season and your fields. Each field has its own column. You type your answers in the yellow cells. The grey cells fill in by themselves. If you leave a yellow cell blank, the checkbook uses the typical value. At the bottom, the Check row must say OK. We fill in this tab together in the next video.

### Scene 08 – Help tab
*On screen:* Click the Help tab, then one "← Back to Questions" link.

The Help tab explains each question in more detail. On the Questions tab, each question has a short note with a link. The link jumps to the right part of Help, and a link there brings you back.

### Scene 09 – Summary tab
*On screen:* Open the spare copy `workbooks/alfalfa/03_daily_routine/alf_2_weather_entered.xlsx` (a morning in mid-season) and click its Summary tab. Close it afterwards and go back to the demo workbook.

The Summary tab is your daily page. Under Today, what to do, each field has a status: OK, Irrigate soon, or IRRIGATE NOW. Next to it, you see how much water to apply, and how long to run. The links on the right walk you through the daily routine.

### Scene 10 – Weather Log and Irrigation Log
*On screen:* Click the Weather Log tab, then the Irrigation Log tab.

On the Weather Log, you type yesterday's ETo and rain each morning. On the Irrigation Log, you add one line after each irrigation: the date, the field, and the amount.

### Scene 11 – Recording what you see
*On screen:* Click the Cuttings tab, then the Observations tab.

The Cuttings tab is where you type the date of each cutting. The checkbook uses it to restart the crop's water use after each cut, and to hold irrigation while the hay dries. The Observations tab is for anything else you see: a stage date, a change of your irrigation target, or a soil moisture reading.

### Scene 12 – Water Balance and Charts
*On screen:* Click the Water Balance tab, then the Charts tab. Change the field picker once.

The Water Balance tab shows the numbers for one field, day by day: water use, rain, irrigation, and the water left in the soil. The Charts tab shows the same season as pictures. On both tabs, you pick the field at the top.

### Scene 13 – What the colors mean
*On screen:* Point at the colors: a yellow cell, a grey cell, then a red Check cell (or the legend).

The colors mean the same thing on every tab. Yellow is for you to type in. Grey is calculated. Red means something needs checking, and the Check column next to it tells you what.

## Part 4 – The hidden tabs

### Scene 14 – Opening the hidden tabs
*On screen:* Instructions tab, the paragraph about hidden tabs. Then Review → Unprotect Workbook, right-click a tab → Unhide.

Behind these tabs are eight more tabs, which are hidden. They do the calculations, and they hold the crop, soil, and irrigation data. Here is how to see them. On the Review menu, choose Unprotect Workbook. There is no password. Then right-click any tab, choose Unhide, and pick the tab you want. These steps are also on the Instructions tab.

### Scene 15 – Setup and Field Data
*On screen:* Unhide and click Setup, then Field Data.

Setup and Field Data take your answers from the Questions tab. They turn them into the numbers each field needs: how much water the root zone can hold, the root depth, the crop coefficients, and the stage dates. Each field also gets a permanent ID, from F01 to F05. The ID links the field to your irrigation records.

### Scene 16 – Daily Calc and the other calculation tabs
*On screen:* Unhide and click Daily Calc, Cutting Calc, then Chart Data and QLists.

Daily Calc is the engine. It has one row for each day of the season, and a block of columns for each field. Cutting Calc turns your cutting dates into regrowth cycles. It finds the next expected cutting, and the last day to irrigate before it. Chart Data feeds the charts. QLists holds the dropdown lists and the help text. These tabs fill in by themselves, so they are protected. Never type in them.

### Scene 17 – Crops tab: the crop library
*On screen:* Unhide and click Crops. Point at a crop row, the column headers, then the yellow rows below the library.

Crops is the crop library, with one row for each crop. It holds the crop coefficients for each growth stage, the typical stage dates for our region, the root depth, and the typical irrigation point. For alfalfa, it also holds the cutting cycle: how long the water use stays low after a cut, and how fast it recovers. It also holds how many days the hay needs to dry. That sets when the Summary says HOLD, HAY ON FIELD. When you pick a crop on the Questions tab, the checkbook takes its values from this row.

### Scene 18 – Crops tab: check with your advisor
*On screen:* Stay on Crops. Point at row 2 and the yellow rows 9 to 18.

These are typical values. They are not the values of your field. Look at them closely, and talk them over with your local farm advisor or consultant before you rely on the advice. If a value is different for all your fields with this crop, change it here. If it is different for one field only, enter it on the Questions tab instead, in section 6. You can also make your own version of a crop. Add it in the yellow rows below the library, with a new name. The library crop stays as it is.

### Scene 19 – Lookups tab: soils and irrigation systems
*On screen:* Unhide and click Lookups. Point at the soil table, then the irrigation system table.

Lookups holds the soil and irrigation tables. For each soil texture, it lists the field capacity, the wilting point, and the available water in inches per foot of soil. For each irrigation system, it lists the application efficiency. That is the share of the water you apply that stays in the root zone. You may adjust the values in blue. Here too, check the numbers with your advisor. Your soil and your system decide how much water you put on, and how often.

### Scene 20 – Hiding the tabs again
*On screen:* Right-click each extra tab → Hide. Then Review → Protect Workbook → OK (no password).

When you are done, hide the extra tabs again. Right-click each one and choose Hide. Then, on the Review menu, choose Protect Workbook, and click OK. If you changed Crops or Lookups, save the file, and update your backup.

## Part 5 – Next

### Scene 21 – Next video
*On screen:* Summary tab. End card with the series list.

That is the whole workbook. Remember to save often, and keep a backup. In the next video, we answer the questions on the Questions tab, and set up your first field.
