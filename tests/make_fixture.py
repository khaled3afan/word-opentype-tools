from pathlib import Path
from zipfile import ZipFile
from lxml import etree
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

OUT = Path(__file__).with_name('Harf-Word-OpenType-Test.docx')
doc = Document()
s = doc.sections[0]
s.page_width, s.page_height = Cm(21), Cm(29.7)
s.top_margin = s.bottom_margin = Cm(1.4)
s.left_margin = s.right_margin = Cm(1.55)
style = doc.styles['Normal']
style.font.name = 'Arial'
style.font.size = Pt(10)
style.paragraph_format.space_after = Pt(3)
style.paragraph_format.line_spacing = 1.1
ink = RGBColor.from_string('15334A')

def rtl(p):
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p._p.get_or_add_pPr().append(OxmlElement('w:bidi'))

def rfont(run, family, size):
    run.font.name = family
    run.font.size = Pt(size)
    rp = run._r.get_or_add_rPr()
    for k in ['ascii','hAnsi','cs','eastAsia']:
        rp.rFonts.set(qn('w:'+k), family)
    sz = OxmlElement('w:szCs'); sz.set(qn('w:val'),str(round(size*2))); rp.append(sz)
    rp.append(OxmlElement('w:rtl'))
    lang = OxmlElement('w:lang'); lang.set(qn('w:bidi'),'ar-SA'); rp.append(lang)
    return rp

def line(text, size=10, bold=False):
    p = doc.add_paragraph()
    rtl(p)
    r = p.add_run(text); rfont(r, 'Arial', size); r.bold=bold; r.font.color.rgb=ink
    return p

def testrow(label, sample, family, sels):
    p = doc.add_paragraph(); rtl(p)
    p.paragraph_format.keep_together=True
    p.paragraph_format.space_after=Pt(5)
    r = p.add_run(label+'   |   '); rfont(r,'Arial',10);r.bold=True
    r = p.add_run(sample); rp=rfont(r,family,23)
    if sels:
        sets = OxmlElement('w14:stylisticSets')
        for i in sels:
            st = OxmlElement('w14:styleSet')
            st.set(qn('w14:id'),str(i)); st.set(qn('w14:val'),'1'); sets.append(st)
        rp.append(sets)

settings = doc.settings.element
compat = settings.find(qn('w:compat'))
if compat is None:
    compat = OxmlElement('w:compat');settings.append(compat)
for e in list(compat):
    if e.tag == qn('w:compatSetting') and e.get(qn('w:name')) == 'enableOpenTypeFeatures':
        compat.remove(e)
e = OxmlElement('w:compatSetting')
for k,v in [('name','enableOpenTypeFeatures'),('uri','http://schemas.microsoft.com/office/word'),('val','1')]: e.set(qn('w:'+k),v)
compat.append(e)
line('حَرْف | اختبار دمج خصائص OpenType',19,True)
line('ملف تجريبي دون ماكرو • Word لسطح المكتب • لا يحتوي على ملفات خطوط')
line('تصور الشريط الثابت: خيارات مستقلة لكل مجموعة',11,True)
for a,b in [(1,10),(11,20)]:
    p = doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    for i in range(a,b+1):
        run=p.add_run(f' SS{i:02d}  ')
        run.font.name='Arial';run.font.size=Pt(9)
        run.font.color.rgb=RGBColor.from_string('FFFFFF' if i in (1,2) else '15334A')
        sh=OxmlElement('w:shd');sh.set(qn('w:fill'),'295D7D' if i in (1,2) else 'E7EEF3');run._r.get_or_add_rPr().append(sh)
line('أحرف مركبة  •  بدائل سياقية  •  إعادة ضبط')
line('١. خط قمرة (itf Qomra Arabic Regular) — إذا كان مثبّتًا لديك',11,True)
sample1='كتاب عربي، علمٌ وبيانٌ، ليلي وصديقي'
for lab, ids in [('الافتراضي',[]),('SS01',[1]),('SS02',[2]),('SS01 + SS02',[1,2])]:
    testrow(lab,sample1,'itf Qomra Arabic',ids)
line('٢. خط Alkalami المجاني — ثبّته من software.sil.org/alkalami/',11,True)
sample2='ج ججج ح ححح خ خخخ اَ اُ اِ باَ باُ باِ'
for lab, ids in [('الافتراضي',[]),('SS07',[7]),('SS08',[8]),('SS07 + SS08',[7,8])]:
    testrow(lab,sample2,'Alkalami',ids)
line('افتح في Word بالحاسوب، وقارن الصف الرابع بالثاني والثالث، ثم احفظ نسخة وأعد فتحها. إذا لم يظهر الفرق أخبرنا بإصدار Word وأرسل لقطة للنتيجة.',9)
doc.save(OUT)
# The fixture is macro-free and each sample stores two independent feature IDs for combined rows.
ns = {'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main','w14':'http://schemas.microsoft.com/office/word/2010/wordml'}
with ZipFile(OUT) as z:
    assert not any('vbaProject' in f or 'embeddings/' in f for f in z.namelist())
    root = etree.fromstring(z.read('word/document.xml'))
    for sample, family, expected in [(sample1,'itf Qomra Arabic',[[],[1],[2],[1,2]]),(sample2,'Alkalami',[[],[7],[8],[7,8]])]:
        runs = [r for r in root.xpath('//w:r',namespaces=ns) if ''.join(r.xpath('w:t/text()',namespaces=ns))==sample]
        observed = [[int(x) for x in r.xpath('w:rPr/w14:stylisticSets/w14:styleSet/@w14:id',namespaces=ns)] for r in runs]
        assert observed == expected, observed
        assert all(r.xpath('w:rPr/w:rFonts/@w:cs',namespaces=ns)==[family] for r in runs)
        print(family,observed)
    settings = etree.fromstring(z.read('word/settings.xml'))
    assert settings.xpath('//w:compatSetting[@w:name="enableOpenTypeFeatures"]/@w:val',namespaces=ns)==['1']
print(OUT)
