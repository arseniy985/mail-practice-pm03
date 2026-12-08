"""Титульный лист по образцу приложения Б методических рекомендаций."""
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

def add_title(doc):
    def line(text,*,bold=False,align=WD_ALIGN_PARAGRAPH.CENTER,
             before=0,after=0,indent=0,size=14,keep=True):
        paragraph=doc.add_paragraph()
        pf=paragraph.paragraph_format
        pf.first_line_indent=Cm(0)
        pf.left_indent=Cm(indent)
        pf.line_spacing=1
        pf.space_before=Pt(before)
        pf.space_after=Pt(after)
        pf.keep_with_next=keep
        pf.keep_together=True
        paragraph.alignment=align
        run=paragraph.add_run(text)
        run.font.name='Times New Roman'
        run.font.size=Pt(size)
        run.bold=bold
        return paragraph

    line('Федеральное государственное бюджетное образовательное учреждение\nвысшего образования')
    line('РОССИЙСКАЯ АКАДЕМИЯ\nНАРОДНОГО ХОЗЯЙСТВА И ГОСУДАРСТВЕННОЙ СЛУЖБЫ\nпри ПРЕЗИДЕНТЕ РОССИЙСКОЙ ФЕДЕРАЦИИ',bold=True)
    line('НИЖЕГОРОДСКИЙ ИНСТИТУТ УПРАВЛЕНИЯ – ФИЛИАЛ',bold=True,before=18)
    line('Колледж',before=6)
    line('Специальность: 09.02.07\nИнформационные системы и программирование',
         align=WD_ALIGN_PARAGRAPH.LEFT,before=28)
    line('ОТЧЁТ\nПО УЧЕБНОЙ ПРАКТИКЕ',bold=True,before=32)
    line('по ПМ.03',before=8)
    line('на тему «Почтовая система»',before=14,after=28)
    line('Выполнил:',bold=True,align=WD_ALIGN_PARAGRAPH.LEFT,indent=8)
    line('студент 3-го курса группы ИСПБ-031\nДружинин Арсений Юрьевич',
         align=WD_ALIGN_PARAGRAPH.LEFT,indent=8)
    line('________________________',align=WD_ALIGN_PARAGRAPH.LEFT,indent=8,before=18)
    line('(подпись)',align=WD_ALIGN_PARAGRAPH.LEFT,indent=8,size=10,after=16)
    line('Руководитель практики:',bold=True,align=WD_ALIGN_PARAGRAPH.LEFT,indent=8)
    line('Шиганова Марина Викторовна',align=WD_ALIGN_PARAGRAPH.LEFT,indent=8)
    line('________________________',align=WD_ALIGN_PARAGRAPH.LEFT,indent=8,before=18)
    line('(подпись)',align=WD_ALIGN_PARAGRAPH.LEFT,indent=8,size=10)
    line('Нижний Новгород\n2026',before=48,keep=False)
