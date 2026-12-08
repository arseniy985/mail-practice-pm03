from pathlib import Path
import json
import subprocess
import html
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image
import report_text as T

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT/'docs'
ASSETS = ROOT/'internal'/'report-assets'
ASSETS.mkdir(parents=True, exist_ok=True)
doc = Document()
sec = doc.sections[0]
sec.page_width,sec.page_height = Cm(21),Cm(29.7)
sec.left_margin,sec.right_margin = Cm(3),Cm(1.5)
sec.top_margin,sec.bottom_margin = Cm(2),Cm(2)
sec.footer_distance = Cm(1)
sec.different_first_page_header_footer = True
for name in ['Normal','Heading 1','Heading 2','Caption','TOC 1','TOC 2','Footer']:
    if name not in doc.styles:
        doc.styles.add_style(name,1)
    style = doc.styles[name]
    style.font.name = 'Times New Roman'
    style.font.size = Pt(14)
    style.font.color.rgb = RGBColor(0,0,0)
    style.element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'),'Times New Roman')
    fonts=style.element.get_or_add_rPr().get_or_add_rFonts()
    for attr in ['asciiTheme','hAnsiTheme','eastAsiaTheme','cstheme']:
        fonts.attrib.pop(qn('w:'+attr),None)
    pf = style.paragraph_format
    pf.line_spacing = 1.5
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.first_line_indent = Cm(1.25)
    pf.widow_control = True
for name in ['Heading 1','Heading 2']:
    doc.styles[name].font.bold = True
    doc.styles[name].paragraph_format.keep_with_next = True
    doc.styles[name].paragraph_format.space_after = Pt(12)
doc.styles['Heading 1'].paragraph_format.page_break_before = True
doc.styles['Heading 2'].paragraph_format.space_before = Pt(12)
for name in ['TOC 1','TOC 2']:
    doc.styles[name].paragraph_format.first_line_indent = Cm(0)
    doc.styles[name].font.bold = False
doc.styles['Caption'].font.bold = False
doc.styles['Caption'].paragraph_format.first_line_indent = Cm(0)
doc.styles['Caption'].paragraph_format.line_spacing = 1
doc.core_properties.author = 'Дружинин Арсений Юрьевич'
doc.core_properties.title = 'Учебная практика ПМ.03. Почтовая система'
doc.core_properties.subject = 'Thunderbird, Mailpit и российские аналоги'
doc.core_properties.keywords = 'ПМ.03, учебная практика, почтовая система'
footer = sec.footer.paragraphs[0]
footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
footer.paragraph_format.first_line_indent = Cm(0)
field = OxmlElement('w:fldSimple');field.set(qn('w:instr'),'PAGE')
footer._p.append(field)

pending_page = False

def p(text):
    global pending_page
    para=doc.add_paragraph(text)
    para.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
    if pending_page:
        para.paragraph_format.keep_together=False
        pending_page=False
    return para
def heading(text,level=1,center=False):
    global pending_page
    para=doc.add_paragraph(text.upper() if center else text,f'Heading {level}')
    if pending_page:
        pending_page=False
    if center:
        para.alignment=WD_ALIGN_PARAGRAPH.CENTER
        para.paragraph_format.first_line_indent=Cm(0)
    return para
def paragraphs(values):
    for text in values:p(text)
def image_page(path,caption):
    global pending_page
    doc.paragraphs[-1].paragraph_format.keep_with_next=True
    para=doc.add_paragraph()
    para.paragraph_format.first_line_indent=Cm(0)
    para.paragraph_format.page_break_before=False
    para.paragraph_format.line_spacing=1
    para.paragraph_format.space_before=Pt(10)
    para.paragraph_format.space_after=Pt(8)
    para.paragraph_format.keep_with_next=True
    para.alignment=WD_ALIGN_PARAGRAPH.CENTER
    im=Image.open(path)
    width=min(16.5,14*im.width/im.height)
    if path.name=='tb-read-cropped.png':
        width=min(width,14)
    para.add_run().add_picture(str(path),width=Cm(width))
    caption=caption.replace(', фрагменты окна','').replace(', фрагмент окна','')
    caption=caption.replace('Чтение письма и панель вложений Thunderbird','Письмо с планом учебной практики в Thunderbird')
    cap=doc.add_paragraph(caption,'Caption');cap.alignment=WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.space_before=Pt(6)
    cap.paragraph_format.space_after=Pt(10)
    cap.paragraph_format.keep_with_next=True
    pending_page=True

def picture(name,caption,crop_height=None,footer_fragment=False):
    source=ROOT/'evidence'/name
    im=Image.open(source)
    boxes={
        'tb-folder.jpg':(45,45,635,310),
        'tb-search.jpg':(45,45,635,280),
        'tb-read.jpg':(632,45,1282,280),
        'r7-read.jpg':(236,65,1026,470),
    }
    if name in boxes:
        im=im.crop(boxes[name])
    else:
        bbox=im.convert('L').point(lambda value:255 if value<240 else 0).getbbox()
        if bbox:
            im=im.crop((max(0,bbox[0]-10),max(0,bbox[1]-10),min(im.width,bbox[2]+10),min(im.height,bbox[3]+10)))
    cropped=ASSETS/(source.stem+'-cropped.png')
    im.save(cropped)
    image_page(cropped,caption)

def table(number,title,rows,widths,chunks=6):
    global pending_page
    pending_page=False
    for offset in range(1,len(rows),chunks):
        text=f'Таблица {number} – {title}' if offset==1 else f'Продолжение таблицы {number}'
        cap=doc.add_paragraph(text,'Caption')
        cap.paragraph_format.keep_with_next=True
        cap.paragraph_format.page_break_before=True
        cap.paragraph_format.space_after=Pt(6)
        tb=doc.add_table(rows=1,cols=len(rows[0]));tb.style='Table Grid';tb.autofit=False
        for i,width in enumerate(widths):tb.columns[i].width=Cm(width)
        for i,label in enumerate(rows[0]):tb.rows[0].cells[i].text=label
        repeat=OxmlElement('w:tblHeader');tb.rows[0]._tr.get_or_add_trPr().append(repeat)
        for row in rows[offset:offset+chunks]:
            cells=tb.add_row().cells
            for i,text in enumerate(row):cells[i].text=text
        for row_index,row in enumerate(tb.rows):
            trpr=row._tr.get_or_add_trPr();trpr.append(OxmlElement('w:cantSplit'))
            for i,cell in enumerate(row.cells):
                cell.width=Cm(widths[i])
                for para in cell.paragraphs:
                    para.paragraph_format.first_line_indent=Cm(0)
                    para.paragraph_format.keep_with_next=row_index==0
                    para.paragraph_format.line_spacing=1
                    para.paragraph_format.space_after=Pt(4)
                    para.paragraph_format.space_before=Pt(4)
                    for run in para.runs:
                        run.font.name='Times New Roman';run.font.size=Pt(12)
        doc.add_paragraph()

# Первая страница намеренно оставлена пустой по просьбе автора.
doc.add_paragraph()
doc.add_page_break()
contents=doc.add_paragraph('СОДЕРЖАНИЕ')
contents.alignment=WD_ALIGN_PARAGRAPH.CENTER
contents.paragraph_format.first_line_indent=Cm(0)
contents.runs[0].bold=True
toc=doc.add_paragraph();toc.paragraph_format.first_line_indent=Cm(0)
begin=OxmlElement('w:fldChar');begin.set(qn('w:fldCharType'),'begin')
instr=OxmlElement('w:instrText');instr.set(qn('xml:space'),'preserve');instr.text=' TOC \\o "1-2" \\h \\z \\u '
end=OxmlElement('w:fldChar');end.set(qn('w:fldCharType'),'end')
for element in [begin,instr,end]:toc.add_run()._r.append(element)
heading('Введение',center=True);paragraphs(T.INTRO)
heading('1 Определение характеристик программного обеспечения')
heading('1.1 Исследование операционной системы',2)
paragraphs(T.OS[:2]);picture('os-version.png','Рисунок 1 – Версия ОС и ресурсы, вывод диагностических команд',1420)
paragraphs(T.OS[2:5]);picture('os-processes.png','Рисунок 2 – Процессы стенда, вывод диагностических команд',830)
paragraphs(T.OS[5:7]);picture('os-access.png','Рисунок 3 – ACL и локальные порты, вывод диагностических команд',1170)
paragraphs(T.OS[7:9]);table(1,'Сравнение операционных систем',T.OS_TABLE,[3.2,4.4,4.4,4.5],6)
paragraphs(T.OS[9:])
heading('1.2 Характеристики, установка и настройка ПО. Оценка качества и надёжности ПО',2)
paragraphs(T.PRODUCT[:2]);table(2,'Карточка исследуемого продукта',T.PRODUCT_TABLE,[4.3,12.2],10)
paragraphs(T.PRODUCT[2:6])
# Схема создаётся как SVG, а не как поддельный снимок интерфейса.
flow='''<svg xmlns="http://www.w3.org/2000/svg" width="1000" height="910" viewBox="0 0 1000 910"><defs><marker id="a" markerWidth="10" markerHeight="10" refX="8" refY="3" orient="auto"><path d="M0,0 L0,6 L9,3 z" fill="black"/></marker></defs><rect width="1000" height="910" fill="white"/><g fill="white" stroke="black" stroke-width="2"><rect x="230" y="20" width="540" height="75" rx="25"/><rect x="150" y="140" width="700" height="90"/><path d="M500 275 L800 365 L500 455 L200 365 Z"/><rect x="215" y="500" width="570" height="80"/><path d="M500 625 L800 715 L500 805 L200 715 Z"/><rect x="215" y="845" width="570" height="55" rx="20"/></g><g stroke="black" stroke-width="2" marker-end="url(#a)" fill="none"><path d="M500 95 V140"/><path d="M500 230 V275"/><path d="M500 455 V500"/><path d="M500 580 V625"/><path d="M500 805 V845"/><path d="M200 365 H70 V185 H150"/><path d="M800 715 H940 V185 H850"/></g><g font-family="Arial" font-size="25" text-anchor="middle" fill="black"><text x="500" y="65">Начало: создать письмо</text><text x="500" y="177">Адрес, тема, текст и вложение</text><text x="500" y="212">Входные данные пользователя</text><text x="500" y="358">Адрес и параметры</text><text x="500" y="390">заполнены?</text><text x="500" y="547">Отправить через SMTP в Mailpit</text><text x="500" y="710">Сервер подтвердил</text><text x="500" y="743">приём?</text><text x="500" y="881">Сохранение на сервере. Конец</text><text x="538" y="484">Да</text><text x="538" y="835">Да</text><text x="118" y="341">Нет</text><text x="870" y="690">Нет</text></g></svg>'''
(OUT/'flow.svg').write_text(flow,encoding='utf-8')
subprocess.run([r'C:\Program Files\Google\Chrome\Application\chrome.exe','--headless=new','--disable-gpu','--no-first-run','--user-data-dir='+str(ROOT/'internal'/'chrome-flow'),'--screenshot='+str(ASSETS/'flow.png'),'--window-size=1000,950',(OUT/'flow.svg').as_uri()],capture_output=True,check=True,timeout=40)
image_page(ASSETS/'flow.png','Рисунок 4 – Блок-схема отправки учебного сообщения')
paragraphs(T.PRODUCT[6:10]);picture('tb-folder.jpg','Рисунок 5 – Три импортированных письма в Thunderbird, фрагмент окна',370)
p('Исходный снимок всего окна сохранён в evidence/tb-folder.jpg.')
p('Открыто письмо «План учебной практики»: показаны отправитель, получатель, русская тема и текст. Вложение plan.txt имеет размер 124 байта. Письмо помечено прочитанным. Результат чтения приведён на рисунке 6.')
picture('tb-read.jpg','Рисунок 6 – Чтение письма и панель вложений Thunderbird, фрагменты окна',365,True)
p('Полный снимок с панелью вложения сохранён в evidence/tb-read.jpg, исходное письмо в data/message-1.eml.')
paragraphs(T.PRODUCT[11:12]);picture('tb-search.jpg','Рисунок 7 – Один результат быстрого фильтра Thunderbird, фрагмент окна',370)
paragraphs(T.PRODUCT[12:]);paragraphs(T.QUALITY[:1])
table(3,'Оценка по модели ГОСТ Р ИСО/МЭК 25010-2015',T.QUALITY_TABLE,[3.5,7.2,5.8],4)
paragraphs(T.QUALITY[1:])
heading('2 Рекомендации по использованию российских аналогов')
heading('2.1 Сравнение локальных и онлайн-решений',2)
paragraphs(T.ANALOGUES[:1]);table(4,'Исходный продукт и российские аналоги',T.ANALOGUES_TABLE,[2.7,4.5,4.5,4.8],5)
paragraphs(T.ANALOGUES[1:])
heading('2.2 Практическая проверка и план перехода',2)
paragraphs(T.MIGRATION[:1]);picture('r7-read.jpg','Рисунок 8 – Чтение того же архива в Р7 Органайзере, фрагменты окна',470,True)
paragraphs(T.MIGRATION[1:])
heading('3 Установка и настройка системы контроля версий')
heading('3.1 Установка и настройка Git',2);paragraphs(T.GIT_SETUP)
heading('3.2 Работа с репозиторием',2);paragraphs(T.GIT_WORK[:1])
table(5,'Коммиты и объединение ветки',T.GIT_TABLE,[3.2,13.3],6)
paragraphs(T.GIT_WORK[1:-1])
p('Рисунок 9 показывает фактический вывод git --version, локальной конфигурации, git log, git status и сведений об удалённом репозитории на этапе подготовки отчёта. Вывод сохранён в evidence/git-commands.txt; снимок получен в локальном просмотрщике.')
if (ROOT/'evidence/git-commands.png').exists():
    picture('git-commands.png','Рисунок 9 – История, состояние Git и удалённый репозиторий',1450)
paragraphs(T.GIT_WORK[-1:])
heading('Заключение',center=True);paragraphs(T.CONCLUSION)
heading('Список источников и литературы',center=True)
for i,(title,url) in enumerate(T.SOURCES,1):
    para=p(f'{i}. {title}. Текст: электронный. URL: {url} (дата обращения: 08.12.2026).')
    para.paragraph_format.first_line_indent=Cm(1.25)
heading('Приложение А',center=True)
p('Состав продукта и порядок воспроизведения')
paragraphs([
'Учебный продукт состоит из подготовленных сообщений, двух отдельных клиентских профилей, локального сервера и скриптов проверки. Репозиторий: https://github.com/arseniy985/mail-practice-pm03. Рабочий каталог: E:\\new-work\\mail-practice-druzhinin. Для повторения на другом компьютере нужны собственная поддерживаемая ОС и программы из официальных источников.',
'Порядок запуска: получить репозиторий, загрузить дистрибутивы по docs/INSTALL.md, выполнить python scripts/prepare.py, затем powershell -File scripts/start.ps1. Открыть Thunderbird с параметрами -no-remote -profile runtime/thunderbird. Открыть папку «Практика» и сверить три темы. Для Р7 указать профиль runtime/r7. Эти относительные пути применяются из корня проекта.',
'Для сетевой проверки выполнить python scripts/scenarios.py. Результат записывается отдельным JSON с временем запуска; повторная отправка увеличивает число сообщений Mailpit. Сценарий не удаляет серверные письма. Чтобы сравнить запуски, нужно учитывать накопление сообщений и анализировать ожидаемые Message-ID, а не только общий счётчик.',
'Сервер слушает 127.0.0.1. Его PID хранится в runtime/mailpit.pid. После завершения учебной работы следует закрыть почтовые клиенты и остановить именно этот экземпляр Mailpit. Пользовательские профили и база не публикуются. Инструкция не предполагает изменения рабочей почты или системных настроек безопасности.'
])
heading('Приложение Б',center=True)
p('Протоколы и контрольные данные')
scenario=json.loads((ROOT/'evidence/scenario-20261208T135445Z.json').read_text(encoding='utf-8'))
paragraphs([
'Сетевой протокол выполнен 08.12.2026 в 13:54:45 UTC, то есть 16:54:45 по московскому времени. В нём три успешные отправки размером 1 074, 616 и 608 байт. Веб-интерфейс Mailpit использует порт 18025; POP3 11110. В результате POP3 обнаружены все три ожидаемых идентификатора. Исходный протокол хранится в JSON, а описание проверок в docs/TEST-CASES.md.',
'Восстановление проверено в отдельном каталоге runtime/restore; копия находится в backups. В Git публикуется контрольная сумма и исходный учебный MBOX, а не изменяемая резервная папка. Проверка не затрагивала реальную почту и не моделировала отказ физического носителя.',
'Для диагностики ОС использованы scripts/collect.ps1 и scripts/build_evidence.py. Три PNG получены настоящим снимком браузерного отображения локальных HTML. Подписи прямо указывают тип просмотрщика. Личные имена учётных записей исключены из диагностических данных; состав групп и разрешений сохранён. Полные снимки почтовых клиентов находятся в evidence; в основной части обрезаны пустые области, содержимое видимых областей не изменено.'
])
heading('Приложение В',center=True)
p('Соответствие заданию и использование ИИ')
paragraphs([
'Задание 1 раскрыто в подразделе 1.1: версия ОС, ресурсы, механизмы управления, три снимка, сравнение трёх ОС и вывод. Задание 2 раскрыто в подразделе 1.2: карточка, развёртывание стенда, блок-схема и три операции со снимками. Задание 3 раскрыто в том же подразделе: восемь характеристик ГОСТ, измерения, сохранность данных и отдельное пояснение модели 2023 года.',
'Задание 4 раскрыто в разделе 2: два российских аналога, локальный и веб-доступ, проверка Р7, сведения реестра с датой и оговорками, рекомендация и план возврата. Задание 5 раскрыто в разделе 3: проверка Git, локальная конфигурация, содержательные коммиты, ветка, объединение, удалённый репозиторий и настоящее клонирование. Ссылка открыта для руководителя; факт ознакомления не утверждается.',
'При подготовке материалов использован ИИ-помощник Codex: для анализа задания и методички, поиска официальной документации, подготовки скриптов, выполнения диагностических команд и операций на учебных данных, составления и редактирования отчёта, а также проверки оформления. Результаты представлены как выполненные на компьютере операции с автоматизированной помощью; самостоятельное выполнение этих действий студентом не заявляется.',
'Перед сдачей автор должен проверить содержание, повторить контрольные операции, заполнить титульный лист и подтвердить соответствие требованиям руководителя. Согласование темы, подписи, сведения о руководителе и справка системы «Антиплагиат» не создавались и не подменялись. Процент оригинальности и результат детектора ИИ не измерялись.'
])
path=OUT/'Отчёт_ПМ03_Дружинин_Почтовая_система.docx'
doc.save(path)
plain='\n'.join(para.text for para in doc.paragraphs)
(ROOT/'internal/report-text.txt').write_text(plain,encoding='utf-8')
print(path)
print('Body words:',len(plain.split()))
