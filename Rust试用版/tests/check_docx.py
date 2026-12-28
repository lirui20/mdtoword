"""独立检查实际导出的 Word 包。只需要 Python 3 标准库。"""
import sys, json
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile
path = Path(sys.argv[1]) if len(sys.argv)>1 else Path(__file__).with_name('validation.docx')
w='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
m='{http://schemas.openxmlformats.org/officeDocument/2006/math}'
def text(el):
    return ''.join(n.text or '' for n in el.iter(w+'t'))
passed=[]
def check(ok,title):
    if not ok: raise AssertionError(title)
    passed.append(title)
with ZipFile(path) as z:
    check(z.testzip() is None,'DOCX 压缩包完整')
    root=ET.fromstring(z.read('word/document.xml'))
    styles=ET.fromstring(z.read('word/styles.xml'))
    check(len(list(root.iter(m+'oMath')))==4 and root.find('.//'+m+'f') is not None,'4 条原生公式，含分式')
    numbers=[]
    for tab in root.iter(w+'tbl'):
        if tab.find('.//'+m+'oMath') is None:
            cells=list(tab.iter(w+'tc'))
            check(len(cells)==6 and text(cells[2])=='55','修改后表格数据')
            check(all(c.find('.//'+w+'jc').get(w+'val')=='center' for c in cells),'三线表横向居中')
            check(all(c.find('.//'+w+'vAlign').get(w+'val')=='center' for c in cells),'三线表纵向居中')
            continue
        row=list(tab.iter(w+'tc'))
        assert len(row)==3
        assert row[1].find('.//'+w+'jc').get(w+'val')=='center'
        assert row[2].find('.//'+w+'jc').get(w+'val')=='right'
        numbers.append(text(row[2]))
    check(numbers==['(2.4)','(2.5)','(2.6)','(3.1)'],'按章连续编号、公式居中与编号右对齐')
    refs={f.get(w+'instr').split()[1] for f in root.iter(w+'fldSimple') if 'REF ' in f.get(w+'instr','')}
    names={b.get(w+'name') for b in root.iter(w+'bookmarkStart')}
    check(len(refs)==3 and refs<=names,'公式、图和表的 REF 域与书签配对')
    check(any(n.startswith('word/media/') and z.read(n).startswith(b'\x89PNG') for n in z.namelist()),'嵌入 PNG 图片')
    check('图2.1' in text(root) and '表2.1' in text(root),'图题及表题')
    para=list(root.find(w+'body').findall(w+'p'))
    check('中文修订' in text(para[0]) and styles.find(".//"+w+"style[@"+w+"styleId='Heading1']//"+w+"ind").get(w+'firstLineChars')=='0','标题编辑和零缩进')
    for level in range(1,7):
        gap=styles.find(f".//{w}style[@{w}styleId='Heading{level}']/{w}pPr/{w}spacing")
        check(gap is not None and gap.get(w+'beforeLines')==gap.get(w+'afterLines')=='50'
              and gap.get(w+'line')=='440' and gap.get(w+'lineRule')=='exact',
              f'{level} 级标题段前段后各 0.5 行、固定行距 22 磅')
    check(para[1].find('.//'+w+'ind').get(w+'firstLineChars')=='200','正文首行缩进二字')
    font=styles.find(".//"+w+"style[@"+w+"styleId='Heading1']//"+w+"rFonts")
    check(font is not None and font.get(w+'eastAsia')=='宋体' and font.get(w+'ascii')=='Times New Roman','标题宋体与新罗马')
    check(root.find('.//'+w+'pgSz').get(w+'w')=='11906','A4 页面')
print(json.dumps(passed,ensure_ascii=False,indent=2))
