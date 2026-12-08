"""Создаёт только учебные данные и отдельные профили; личную почту не читает."""
from pathlib import Path
from email.message import EmailMessage
from email.utils import format_datetime
from datetime import datetime, timezone
import mailbox
import json

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / 'data'
DATA.mkdir(exist_ok=True)
attachment = 'План практики\n1. Исследование ОС\n2. Почтовый стенд\n3. Проверка и отчёт\n'
(DATA / 'plan.txt').write_text(attachment, encoding='utf-8')
subjects = ['План учебной практики', 'Встреча по проекту', 'Срок сдачи отчёта']
bodies = ['Направляю план учебной практики. Файл приложен к письму.',
          'Консультация по почтовой системе назначена на 10 декабря в 14:00. Учебный пример.',
          'Просьба подготовить отчёт и проверить резервную копию. Учебное уведомление.']
messages = []
for i, (subject, body) in enumerate(zip(subjects, bodies), 1):
    msg = EmailMessage()
    msg['From'] = 'Учебный руководитель <teacher@example.test>'
    msg['To'] = 'Дружинин Арсений <student@example.test>'
    msg['Subject'] = subject
    msg['Date'] = format_datetime(datetime(2026, 12, 8, 9, i, tzinfo=timezone.utc))
    msg['Message-ID'] = f'<practice-{i}@example.test>'
    msg.set_content(body)
    if i == 1:
        msg.add_attachment(attachment.encode('utf-8'), maintype='text', subtype='plain', filename='plan.txt')
    (DATA / f'message-{i}.eml').write_bytes(msg.as_bytes())
    messages.append(msg)
mbox_path = DATA / 'practice.mbox'
if mbox_path.exists():
    mbox_path.unlink()  # Пересоздаётся только генерируемый учебный MBOX.
box = mailbox.mbox(mbox_path)
for msg in messages:
    box.add(msg)
box.close()
for client in ['thunderbird', 'r7']:
    profile = ROOT / 'runtime' / client
    local = profile / 'Mail' / 'Local Folders'
    local.mkdir(parents=True, exist_ok=True)
    target = local / 'Практика'
    if not target.exists():
        target.write_bytes(mbox_path.read_bytes())
    prefs = {
        'mail.accountmanager.accounts': 'account1',
        'mail.accountmanager.defaultaccount': 'account1',
        'mail.accountmanager.localfoldersserver': 'server1',
        'mail.account.account1.server': 'server1',
        'mail.account.account1.identities': 'id1',
        'mail.server.server1.type': 'none',
        'mail.server.server1.hostname': 'Local Folders',
        'mail.server.server1.userName': 'nobody',
        'mail.server.server1.name': 'Учебная почта',
        'mail.server.server1.directory': str(local),
        'mail.identity.id1.fullName': 'Дружинин Арсений Юрьевич',
        'mail.identity.id1.useremail': 'student@example.test',
        'mail.identity.id1.smtpServer': 'smtp1',
        'mail.identity.id1.valid': True,
        'mail.identity.id1.fcc_folder': 'mailbox://nobody@Local%20Folders/Sent',
        'mail.smtpservers': 'smtp1',
        'mail.smtp.defaultserver': 'smtp1',
        'mail.smtpserver.smtp1.hostname': '127.0.0.1',
        'mail.smtpserver.smtp1.port': 11025,
        'mail.smtpserver.smtp1.authMethod': 1,
        'mail.smtpserver.smtp1.try_ssl': 0,
        'mail.shell.checkDefaultClient': False,
        'mail.provider.enabled': False,
        'mailnews.start_page.enabled': False,
        'mailnews.start_page.url': '',
        'mailnews.start_page.override_url': '',
        'mail.rights.version': 1,
        'mailnews.quotingPrefs.version': 1,
        'browser.startup.homepage_override.mstone': 'ignore',
        'mail.tabs.drawInTitlebar': True,
    }
    (profile / 'user.js').write_text('\n'.join(f'user_pref({json.dumps(k)}, {json.dumps(v, ensure_ascii=False)});' for k,v in prefs.items()), encoding='utf-8')
print('Созданы 3 EML, MBOX и два отдельных учебных профиля.')
