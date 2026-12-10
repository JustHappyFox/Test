# 10.12: доп. соглашение пакета юр лица - столбец «Показания» перед «ТРЭТ» (пользователь: «у нас изменения»). Ширина - у «Тарифной
# группы» (самая широкая), таблица по ширине та же. Значение - поле «ПУПОКАЗ» (как в справке и акте). python3 dopsogl_pokaz.py bs_dopsogl.docx
import sys, zipfile, shutil, copy
from lxml import etree
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
NEW = 1000
path = sys.argv[1]
z = zipfile.ZipFile(path); items = [(i, z.read(i.filename)) for i in z.infolist()]; z.close()
data = dict((i.filename, d) for i, d in items)
root = etree.fromstring(data['word/document.xml'])
def text(e): return ''.join(t.text or '' for t in e.iter(W + 't'))
tbl = [t for t in root.iter(W + 'tbl') if 'ТРЭТ' in text(t) and 'Тарифная группа' in text(t)][0]
assert 'Показания' not in text(tbl), 'уже есть'
grid = tbl.find(W + 'tblGrid'); cols = grid.findall(W + 'gridCol')
assert len(cols) == 11
tg = int(cols[8].get(W + 'w')); cols[8].set(W + 'w', str(tg - NEW))
nc = copy.deepcopy(cols[9]); nc.set(W + 'w', str(NEW)); cols[9].addprevious(nc)
def set_w(tc, w): tc.find(W + 'tcPr').find(W + 'tcW').set(W + 'w', str(w))
def set_text(tc, s):
    ts = list(tc.iter(W + 't'))
    if not ts: return
    ts[0].text = s
    for t in ts[1:]: t.text = ''
rows = tbl.findall(W + 'tr')
for i, tr in enumerate(rows):
    tcs = tr.findall(W + 'tc')
    if len(tcs) == 2:                                   # строка «Абонент: ...» - объединена по ширине
        gs = tcs[1].find(W + 'tcPr').find(W + 'gridSpan'); gs.set(W + 'val', str(int(gs.get(W + 'val')) + 1)); continue
    trt = [tc for tc in tcs if text(tc).strip() in ('ТРЭТ', '«ТРЭТ»')]
    if i == 1 or not trt: trt_tc = tcs[-2]              # строка подзаголовков: ячейки-продолжения, ТРЭТ - предпоследняя
    else: trt_tc = trt[0]
    tg_tc = tcs[tcs.index(trt_tc) - 1]
    set_w(tg_tc, int(tg_tc.find(W + 'tcPr').find(W + 'tcW').get(W + 'w')) - NEW)
    c = copy.deepcopy(trt_tc); set_w(c, NEW)
    if i == 0: set_text(c, 'Показания')
    elif text(trt_tc).strip() == '«ТРЭТ»': set_text(c, '«ПУПОКАЗ»')
    trt_tc.addprevious(c)
data['word/document.xml'] = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
with zipfile.ZipFile(path + '.tmp', 'w', zipfile.ZIP_DEFLATED) as o:
    for i, d in items: o.writestr(i, data[i.filename])
shutil.move(path + '.tmp', path)
print('ok', path)
