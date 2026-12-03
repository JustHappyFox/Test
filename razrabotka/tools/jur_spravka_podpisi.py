# 03.12: справка юр - подписи: черта до одной позиции (табуляция 6237 с подчёркиванием), Ф.И.О. жирным без подчёркивания.
# python3 jur_spravka_podpisi.py dogovor/jur_spravka.docx (то же делает OldTemplate в jur_spravka.cs для старого шаблона)
import re, sys, zipfile, shutil
TAB = '<w:tab w:val="left" w:pos="6237" w:leader="underscore"/>'
def para(m):
    p = m.group(0)
    if '«ИНЖДОЛЖН»' not in p and '«НАЧДОЛЖН»' not in p: return p
    p = p.replace('<w:tab w:val="left" w:pos="3465" w:leader="none"/>', TAB)
    p = re.sub(r'<w:t xml:space="preserve">«ИНЖДОЛЖН» _+/«ИНЖЕНЕР»</w:t>', '<w:t xml:space="preserve">«ИНЖДОЛЖН» </w:t><w:tab/><w:t>/«ИНЖЕНЕР»</w:t>', p)
    p = re.sub(r'<w:t>«НАЧДОЛЖН»_+/</w:t></w:r><w:r><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/><w:u w:val="single"/></w:rPr><w:t>«НАЧАЛЬНИК»</w:t>',
               '<w:t xml:space="preserve">«НАЧДОЛЖН» </w:t><w:tab/><w:t>/«НАЧАЛЬНИК»</w:t>', p)
    return p
path = sys.argv[1]
z = zipfile.ZipFile(path); items = [(i, z.read(i.filename)) for i in z.infolist()]; z.close()
with zipfile.ZipFile(path + '.tmp', 'w', zipfile.ZIP_DEFLATED) as o:
    for i, d in items:
        if i.filename == 'word/document.xml':
            s = d.decode('utf-8'); t = re.sub(r'<w:p>(?:(?!</w:p>).)*</w:p>', para, s, flags=re.S)
            print('изменено:', s != t, t.count('w:leader="underscore"')); d = t.encode('utf-8')
        o.writestr(i, d)
shutil.move(path + '.tmp', path)
