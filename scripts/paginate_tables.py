"""Добавляет подписи продолжения по фактическим переносам таблиц Word."""
from pathlib import Path
from copy import deepcopy
import json
import re
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

def paginate(root: Path) -> int:
    path=root/'docs'/'Отчёт_ПМ03_Дружинин_Почтовая_система.docx'
    doc=Document(path)
    pages=json.loads((root/'internal/table-pages.json').read_text())
    changes=0
    for table,row_pages in reversed(list(zip(doc.tables,pages))):
        data_pages=row_pages[1:]
        starts=[i+1 for i,page in enumerate(data_pages) if i==0 or page!=data_pages[i-1]]
        if len(starts)<2:
            continue
        rows=list(table._tbl.findall(qn('w:tr')))
        label=''.join(table._tbl.getprevious().itertext())
        match=re.search(r'(?:Таблица|таблицы)\s+(\d+)',label)
        if not match:
            raise ValueError(label)
        groups=[rows[start:end] for start,end in zip(starts,starts[1:]+[len(rows)])]
        for row in rows[starts[1]:]:
            table._tbl.remove(row)
        cursor=table._tbl
        for group in groups[1:]:
            cap=OxmlElement('w:p')
            pr=OxmlElement('w:pPr')
            style=OxmlElement('w:pStyle')
            style.set(qn('w:val'),'Caption')
            pr.append(style)
            pr.append(OxmlElement('w:pageBreakBefore'))
            pr.append(OxmlElement('w:keepNext'))
            cap.append(pr)
            run=OxmlElement('w:r')
            text=OxmlElement('w:t')
            text.text='Продолжение таблицы '+match.group(1)
            run.append(text)
            cap.append(run)
            cursor.addnext(cap)
            new=deepcopy(table._tbl)
            for row in list(new.findall(qn('w:tr'))):
                new.remove(row)
            new.append(deepcopy(rows[0]))
            for row in group:
                new.append(deepcopy(row))
            cap.addnext(new)
            cursor=new
            changes+=1
    if changes:
        doc.save(path)
    return changes

if __name__=='__main__':
    print(paginate(Path(__file__).resolve().parents[1]))
