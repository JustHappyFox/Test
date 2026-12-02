# 02.12: шаблоны .docx - для старого Word (2007 на нетбуке): «новые» имена ISO (w:start/w:end у рамок и полей ячеек,
# w:ind w:start/w:end, выравнивание "start"/"end") Word 2007 не понимает - пропадают вертикальные рамки таблиц, не работают
# отступы и выравнивание вправо. Меняет на left/right (понимают все Word и LibreOffice). Нумерацию (<w:start w:val> в numbering.xml,
# pgNumType/lnNumType w:start) не трогает. Та же правка - в программе (DocxTemplate.ForWord2007) при заполнении.
# python3 word2007.py file.docx [...]
import sys, re, zipfile, shutil, os

def fix(x, numbering):
    if not numbering:
        x = re.sub(r'<w:start([ />])', r'<w:left\1', x)
        x = re.sub(r'<w:end([ />])', r'<w:right\1', x)
    def ind(m):
        s = m.group(0)
        for a, b in ((' w:startChars=', ' w:leftChars='), (' w:endChars=', ' w:rightChars='), (' w:start=', ' w:left='), (' w:end=', ' w:right=')):
            s = s.replace(a, b)
        return s
    x = re.sub(r'<w:ind [^>]*>', ind, x)
    x = re.sub(r'<w:(jc|lvlJc|tab|tblJc)( [^>]*?)w:val="start"', r'<w:\1\2w:val="left"', x)
    x = re.sub(r'<w:(jc|lvlJc|tab|tblJc)( [^>]*?)w:val="end"', r'<w:\1\2w:val="right"', x)
    return x

for path in sys.argv[1:]:
    tmp = path + '.tmp'
    n = 0
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for it in zin.infolist():
            data = zin.read(it.filename)
            if it.filename.startswith('word/') and it.filename.endswith('.xml'):
                s = data.decode('utf-8')
                t = fix(s, it.filename == 'word/numbering.xml')
                if t != s: n += 1; data = t.encode('utf-8')
            zout.writestr(it, data)
    shutil.move(tmp, path)
    print(path, 'частей исправлено:', n)
