import openpyxl, warnings, datetime as dt, subprocess, sys; warnings.filterwarnings('ignore')
X = {'tree': dt.date(2021,6,9), 'forage': dt.date(2021,6,27)}
def run(*a): subprocess.run(['python3', '/home/claude/m5/render.py', *a], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
for g, x in X.items():
    S = lambda n: f'../snap/{g}_{n}.xlsx'
    v = openpyxl.load_workbook(S('2_weather_entered'), data_only=True); wl = v['Weather Log']
    r1 = [r for r in range(5, 372) if isinstance(wl.cell(r,1).value, dt.datetime) and wl.cell(r,1).value.date() == x - dt.timedelta(1)][0]
    il = openpyxl.load_workbook(S('3_irrigation_logged'), data_only=True)['Irrigation Log']
    last = max(r for r in range(5, 305) if il.cell(r,1).value)
    run(S('1_before'), 'Summary', 'A1:N22', f'{g}_01_summary_yesterdays_advice.png')
    run(S('1_before'), 'Weather Log', f'A1:E{r1+3}', f'{g}_02_weather_log_before.png', f'5-{r1-8}')
    run(S('2_weather_entered'), 'Weather Log', f'A1:E{r1+3}', f'{g}_03_weather_log_after.png', f'5-{r1-8}')
    run(S('2_weather_entered'), 'Summary', 'A1:N22', f'{g}_04_summary_today.png')
    run(S('3_irrigation_logged'), 'Irrigation Log', f'A1:I{last+2}', f'{g}_05_irrigation_log.png', f'5-{max(4,last-7)}' if last-7 >= 5 else '')
    run(S('4_next_morning'), 'Summary', 'A1:N22', f'{g}_06_summary_next_morning.png')
    print(g, 'done', r1, last)
