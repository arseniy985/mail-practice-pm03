"""Экспорт отдельным невидимым экземпляром Word, без ввода в пользовательские окна."""
from pathlib import Path
import win32com.client

root=Path(__file__).resolve().parents[1]
path=root/'docs'/'Отчёт_ПМ03_Дружинин_Почтовая_система.docx'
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
    pdf=path.with_suffix('.pdf')
    document.ExportAsFixedFormat(str(pdf),17,OpenAfterExport=False)
    print('Pages:',document.ComputeStatistics(2))
    print(pdf)
finally:
    if document is not None:document.Close(False)
    word.Quit()
