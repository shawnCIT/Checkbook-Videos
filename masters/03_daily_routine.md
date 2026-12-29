# Episode 3 – The daily routine (master script)

Words in {braces} are filled in for each crop group from `03_daily_routine.values.json`.
A slot whose value is empty is left out. Run `python3 tools/video/make_scripts.py` to write
the four group scripts into `scripts/<group>/`.

Target length: about 4 minutes. Recorded in Excel on the grower copy, demo season 2021.
Workbooks: `workbooks/<group>/03_daily_routine/` (record from `_1_before`; the others are spares).

## Cue 1 – [Title card] Title card: "{series_title} – Irrigation Checkbook. 3: The daily routine".
This video shows the daily routine. You enter yesterday's weather, log an irrigation, and read the advice on the Summary tab.

## Cue 2 – [Open the Summary] Summary tab, top of the sheet. Point at Latest weather date.
Every morning, your checkbook needs about two minutes. Open the workbook, and go to the Summary tab. At the top, Latest weather date shows the last day you entered weather. Here it says {date01_say}, so yesterday's weather is still missing. Until you enter it, the Status column still shows yesterday's advice.

## Cue 3 – [The daily routine links] move the pointer down the Daily routine links on the right. Click line 1.
On the right is the daily routine. Each line is a link. Line 1 takes you to the Weather Log. Line 2 is for irrigations. {line3}. Line 4 reminds you to read the status. Let's start with line 1.

## Cue 4 – [Weather Log] Weather Log. Point at Filled in through, then at yesterday's empty row.
The Weather Log has one row for each day. Filled in through shows the last day with ETo. When you use your own checkbook during the season, today's row is highlighted in blue. Yesterday was {date03_say}. Get yesterday's ETo and rain from the MAGSA weather website: on the Daily Summary page, pick the zone closest to your farm, from Zone 1 to Zone 5.

## Cue 5 – [Enter yesterday's weather] type {eto} in the ETo cell and press Enter. Leave Rain blank.
Type yesterday's ETo in the ETo column: {eto} inches. If it rained, type the rain in inches in the Rain column. If not, leave it blank. Source and notes is optional. If a cell turns red, the Check column tells you what to fix. Filled in through now shows {date03_say}.

## Cue 6 – [Summary: today's status] click the Summary tab. Point at Latest weather date, then the Status column.
Back on the Summary, Latest weather date now shows {date03_say}. Look at Today, what to do. Each {unit} has one row and one status. OK means the soil still holds enough water. Irrigate soon means the {unit} will reach its irrigation point within the next few days. IRRIGATE NOW means it has reached it. {extra_status}

## Cue 7 – [Summary: how much to apply] move the pointer across the row of {field}: Net, Gross, Acre-inches, Run time, Available water left{cue6_screen}.
{field} shows IRRIGATE NOW. Net to apply is {net} inches. That is the water the root zone needs. Gross to apply is {gross} inches. It adds your system's losses, so that is what you put on. Acre-inches and run time use the acres and the flow rate from your Questions tab. Here, the run time is about {hours} hours. Available water left shows how full the soil is: {pct_today} percent. {line6}

## Cue 8 – [Log the irrigation] click line 2. In the Irrigation Log type {date05}, pick {field}, type {gross}, leave Unit blank. Point at Check = OK.
You irrigate today. When the set is done, open the Irrigation Log with line 2. In the next empty row, type today's date, {date05_say}. Pick the {unit} from the list. Type the amount: {gross}. Leave Unit blank for gross inches. Or pick another unit, such as hours run, gallons, or acre-inches, and the log converts it for you. When the Check column says OK, the irrigation is recorded.

## Cue 9 – [Status after logging] click the Summary tab. Point at the Status, still IRRIGATE NOW.
Back on the Summary, the status still says IRRIGATE NOW. That is normal. Today's advice is based on the soil this morning. Your irrigation counts when you enter today's weather, tomorrow morning.

## Cue 10 – [The next morning] next morning (open `_4_next_morning`). Point at the Status and Available water left.
The next morning, enter the weather for {date05_say}, just as before. Now {field} shows OK, and Available water left is back up to {pct_next} percent. {line9}

## Cue 11 – [That is the routine] pointer back on the Daily routine links.
That is the whole routine. Enter the weather every morning. Add one log line after each irrigation. Then read the status. {line3_closing} We show that in another video.
