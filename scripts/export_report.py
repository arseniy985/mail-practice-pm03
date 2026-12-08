"""Экспорт отдельным невидимым экземпляром Word, без ввода в пользовательские окна."""
from pathlib import Path
import json
import win32com.client
from paginate_tables import paginate

root=Path(__file__).resolve().parents[1]
path=root/'docs'/'Отчёт_ПМ03_Дружинин_Почтовая_система.docx'
def export_once():
    word=win32com.client.DispatchEx('Word.Application')
    word.Visible=False
    word.DisplayAlerts=0
    document=None
    try:
        document=word.Documents.Open(str(path),ReadOnly=False,AddToRecentFiles=False,Visible=False)
        for _ in range(3):
            document.Repaginate()
            document.Fields.Update()
            for toc in document.TablesOfContents:
                toc.Update()
        document.Save()
        tables=[]
        for table in document.Tables:
            row_pages=[]
            for row in table.Rows:
                span=row.Range.Duplicate
                span.Collapse(1)
                row_pages.append(span.Information(3))
            tables.append(row_pages)
        (root/'internal'/'table-pages.json').write_text(json.dumps(tables),encoding='utf-8')
        document.ExportAsFixedFormat(str(path.with_suffix('.pdf')),17,OpenAfterExport=False)
        print('Pages:',document.ComputeStatistics(2))
    finally:
        if document is not None:
            document.Close(False)
        word.Quit()

for attempt in range(4):
    export_once()
    if paginate(root)==0:
        break
else:
    raise RuntimeError('Table pagination did not converge')
print(path.with_suffix('.pdf'))
