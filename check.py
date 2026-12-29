"""Проверка локальных шагов. Запуск: python check.py 31 (числа 31–36)."""
import sys,tempfile,hashlib
from pathlib import Path
from openpyxl import load_workbook,Workbook
import workshop as w
P=Path(__file__).resolve().parent
sample=[('00125','Товар A',1500),('125','Товар B',4700),('D','Дубликат',100),('D','Дубликат',110)]
actual=[('00125',100,120,'CHANGED',20),('125',200,200,'SAME',0),('B',50,None,'REMOVED',None),('C',None,70,'NEW',None)]
def verify(n):
    if n==31:
        rows=w.read_price(P/'price_old.xlsx')
        assert len(rows)==5 and rows[0][0]=='00125' and rows[1][0]=='125', "Ожидаются 5 строк; первые артикулы 00125 и 125, не числа."
        assert all(isinstance(s,str) and isinstance(p,int) for s,_,p in rows), "Артикул должен быть строкой, цена — целым числом копеек."
    elif n==32:
        assert w.duplicates(sample)==['D'] and w.duplicates([])==[], 'Повтор D должен появиться один раз; пустой список не даёт повторов.'
    elif n==33:
        assert w.price_index(sample)=={'00125':1500,'125':4700}, 'Повторный ключ D нужно исключить, а 00125 и 125 сохранить отдельно.'
    elif n==34:
        old=[('00125','A',100),('125','B',200),('B','C',50),('D','D',100),('D','D',110)]
        new=[('00125','A',120),('125','B',200),('C','C',70),('D','D',900)]
        assert w.compare(old,new)==(actual,['D']), 'Проверь статусы, разницу новая минус старая, сортировку и исключение D.'
    elif n==35:
        assert w.summarize(actual,['D'])=={'NEW':1,'REMOVED':1,'CHANGED':1,'SAME':1,'DUPLICATE':1}, 'Все пять счётчиков должны быть равны 1.'
    elif n==36:
        with tempfile.TemporaryDirectory() as d:
            out=Path(d)/'result.xlsx'
            w.export_report(out,actual,['D'])
            before=hashlib.sha256(out.read_bytes()).hexdigest()
            book=load_workbook(out,data_only=True)
            assert book.sheetnames==['Сверка','Исключения','Итоги'], 'Проверь названия и порядок трёх листов.'
            assert list(book['Сверка'].values)[1:]==actual, 'Строки листа Сверка должны совпасть с результатом compare.'
            assert list(book['Исключения'].values)[1:]==[('D','Повторный артикул')], 'Запиши D и причину Повторный артикул.'
            assert dict(list(book['Итоги'].values)[1:])=={'NEW':1,'REMOVED':1,'CHANGED':1,'SAME':1,'DUPLICATE':1}, 'Сводные количества не совпадают.'
            book.close()
            try:
                w.export_report(out,actual,[])
            except FileExistsError:
                pass
            else:
                raise AssertionError('Существующий файл должен быть защищён от перезаписи')
            assert hashlib.sha256(out.read_bytes()).hexdigest()==before
    else:
        raise ValueError('Укажите шаг 31–36')
if __name__=='__main__':
    step=int(sys.argv[1])
    try:
        verify(step)
    except (AssertionError, TypeError, ValueError, NotImplementedError) as error:
        print(f"Шаг {step}: пока не пройден. {error or 'Проверьте многоточия и возвращаемые значения.'}")
        raise SystemExit(1)
    print(f'Шаг {step}: проверка пройдена')
