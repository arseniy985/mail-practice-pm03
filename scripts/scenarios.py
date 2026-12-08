"""Один сквозной сценарий: отправка, получение, вложение, копия и восстановление."""
from pathlib import Path
from email import policy
from email.parser import BytesParser
import smtplib
import poplib
import hashlib
import json
import shutil
import time
from datetime import datetime, timezone
from contextlib import closing

ROOT = Path(__file__).resolve().parents[1]
stamp = datetime.now(timezone.utc).strftime('%Y%m%dT%H%M%SZ')
result = {'run_utc': stamp, 'scope': 'loopback SMTP/POP3; не нагрузочный тест клиента', 'operations': []}
with smtplib.SMTP('127.0.0.1', 11025, timeout=10) as smtp:
    for i in range(1,4):
        raw = (ROOT / 'data' / f'message-{i}.eml').read_bytes()
        start = time.perf_counter()
        smtp.sendmail('teacher@example.test', ['student@example.test'], raw)
        result['operations'].append({'operation': f'SMTP message-{i}', 'milliseconds': round((time.perf_counter()-start)*1000, 3), 'bytes': len(raw), 'accepted': True})
with closing(poplib.POP3('127.0.0.1', 11110, timeout=10)) as pop:
    pop.user('student')
    pop.pass_('practice-local-only')
    count, size = pop.stat()
    result['server_messages'] = count
    found = {}
    for i in range(1,count+1):
        _, lines, _ = pop.retr(i)
        raw = b'\r\n'.join(lines)+b'\r\n'
        msg = BytesParser(policy=policy.default).parsebytes(raw)
        if msg['Message-ID'] in [f'<practice-{n}@example.test>' for n in range(1,4)]:
            found[str(msg['Message-ID'])] = str(msg['Subject'])
            for part in msg.iter_attachments():
                result['attachment_preserved'] = part.get_payload(decode=True) == (ROOT/'data'/'plan.txt').read_bytes()
    pop.quit()
    result['retrieved'] = found
assert len(found) == 3, 'POP3 не вернул все три учебных письма'
assert result.get('attachment_preserved'), 'Изменилось вложение'
source = ROOT/'data'/'practice.mbox'
backup = ROOT/'backups'/stamp/'practice.mbox'
restored = ROOT/'runtime'/'restore'/stamp/'practice.mbox'
for destination in [backup, restored]:
    destination.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(source if destination == backup else backup, destination)
digest = lambda p: hashlib.sha256(p.read_bytes()).hexdigest()
assert digest(source) == digest(backup) == digest(restored)
result['mbox_sha256'] = digest(source)
result['backup_restore_identical'] = True
result['limitations'] = 'Скопирован учебный MBOX, не весь профиль; безопасность TLS и производительность GUI не измерялись.'
path = ROOT/'evidence'/f'scenario-{stamp}.json'
path.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding='utf-8')
print(json.dumps(result, ensure_ascii=False, indent=2))
