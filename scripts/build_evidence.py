"""Снимки браузерного просмотра фактических диагностических данных, без имитации интерфейса ОС."""
from pathlib import Path
import json
import html
import subprocess

ROOT = Path(__file__).resolve().parents[1]
E = ROOT/'evidence'
load = lambda name: json.loads((E/name).read_text(encoding='utf-8-sig'))
def table(rows):
    if isinstance(rows, dict):
        rows = [{'Показатель': k, 'Значение': v} for k,v in rows.items()]
    keys = list(rows[0])
    return '<table><tr>'+''.join('<th>'+html.escape(k)+'</th>' for k in keys)+'</tr>'+''.join('<tr>'+''.join('<td>'+html.escape(str(row[k]))+'</td>' for k in keys)+'</tr>' for row in rows)+'</table>'
pages = {
    'os-version': ('Версия ОС и ресурсы компьютера',
        'Get-CimInstance Win32_OperatingSystem; Get-CimInstance Win32_Processor; Get-CimInstance Win32_LogicalDisk',
        table(load('os.json'))+table(load('cpu.json'))+table(load('disk.json'))),
    'os-processes': ('Запущенные процессы учебного стенда',
        'Get-CimInstance Win32_Process | Where-Object ExecutablePath -like <каталог стенда>', table(load('processes.json'))),
    'os-access': ('Права на учебные файлы и локальные порты',
        'Get-Acl data; Get-NetTCPConnection -LocalPort 11025,11110,18025 -State Listen',
        table(load('access-readable.json'))+table(load('network.json'))),
}
css = 'body{font:21px Arial;margin:25px;color:#18212b;background:white}h1{font-size:28px}p{line-height:1.35}table{border-collapse:collapse;width:100%;margin:18px 0;font-size:21px;table-layout:auto}td,th{border:1px solid #888;padding:8px;text-align:left;overflow-wrap:anywhere}th{background:#e8edf2}code{font-size:17px}footer{font-size:18px;color:#444;margin-top:22px}'
css += 'pre{font:18px Consolas,monospace;line-height:1.4;white-space:pre-wrap;overflow-wrap:anywhere}'
if (E/'git-commands.txt').exists():
    pages['git-commands']=('Проверка Git и истории практики','Фактический вывод команд',
        '<pre>'+html.escape((E/'git-commands.txt').read_text(encoding='utf-8-sig'))+'</pre>')
chrome = r'C:\Program Files\Google\Chrome\Application\chrome.exe'
for name,(title,command,body) in pages.items():
    content = f'<!doctype html><meta charset="utf-8"><style>{css}</style><h1>{title}</h1><p>Учебная практика ПМ.03. Фактический вывод команд, 08.12.2026.</p><code>{html.escape(command)}</code>{body}<footer>Локальный просмотрщик результатов диагностики. Это не окно «Параметры Windows». Имена личных учётных записей скрыты.</footer>'
    path = E/f'{name}.html'
    path.write_text(content, encoding='utf-8')
    subprocess.run([chrome,'--headless=new','--disable-gpu','--no-first-run',
        '--user-data-dir='+str(ROOT/'internal'/'chrome-evidence'),
        '--screenshot='+str(E/f'{name}.png'),'--window-size=1100,1500',path.as_uri()],
        check=True,capture_output=True,timeout=40)
    print(name)
