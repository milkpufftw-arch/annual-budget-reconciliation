"""Apply native worksheet protection to an artifact-tool export; no workbook data rewritten."""
import json, re, sys, tempfile, zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
ET.register_namespace('', NS)
ET.register_namespace('r', RNS)
Q = lambda name: '{'+NS+'}'+name

def coord(s):
    m = re.fullmatch(r'([A-Z]+)(\d+)', s)
    n=0
    for ch in m[1]: n=n*26+ord(ch)-64
    return int(m[2]), n

def main(path):
    path=Path(path)
    ranges=json.loads(Path(str(path)+'.edit.json').read_text())
    by_sheet={}
    for name, area in ranges:
        ends=area.split(':')
        by_sheet.setdefault(name, []).append((coord(ends[0]), coord(ends[-1])))
    with zipfile.ZipFile(path) as zin:
        styles=ET.fromstring(zin.read('xl/styles.xml'))
        xfs=styles.find(Q('cellXfs'))
        unlocked={}
        book=ET.fromstring(zin.read('xl/workbook.xml'))
        calc=book.find(Q('calcPr'))
        if calc is not None:
            calc.attrib.update(calcMode='autoNoTable',fullCalcOnLoad='1',forceFullCalc='1',iterate='1',iterateCount='100',iterateDelta='0.001')
        sheet_parts={}
        rel=ET.fromstring(zin.read('xl/_rels/workbook.xml.rels'))
        targets={x.get('Id'):x.get('Target') for x in rel}
        for sheet in book.find(Q('sheets')):
            target=targets[sheet.get('{'+RNS+'}id')]
            sheet_parts[target.lstrip('/') if target.startswith('/') else 'xl/'+target]=sheet.get('name')
        output=path.with_suffix('.protected.xlsx')
        with zipfile.ZipFile(output,'w',zipfile.ZIP_DEFLATED) as zout:
            for part in zin.namelist():
                if part in ('xl/styles.xml','xl/workbook.xml'): continue
                data=zin.read(part)
                if part in sheet_parts:
                    root=ET.fromstring(data)
                    for cell in root.iter(Q('c')):
                        if cell.find(Q('f')) is not None: continue
                        r,c=coord(cell.get('r'))
                        if not any(a<=r<=b and x<=c<=y for ((a,x),(b,y)) in by_sheet.get(sheet_parts[part],[])): continue
                        old=int(cell.get('s','0'))
                        if old not in unlocked:
                            style=ET.fromstring(ET.tostring(xfs[old]))
                            protection=style.find(Q('protection'))
                            if protection is None: protection=ET.SubElement(style,Q('protection'))
                            protection.set('locked','0')
                            style.set('applyProtection','1')
                            unlocked[old]=len(xfs);xfs.append(style)
                        cell.set('s',str(unlocked[old]))
                    prot=root.find(Q('sheetProtection'))
                    if prot is None:
                        prot=ET.Element(Q('sheetProtection'),{'sheet':'1','objects':'1','scenarios':'1'})
                        idx=list(root).index(root.find(Q('sheetData')))+1
                        # sheetCalcPr precedes protection in the OOXML schema.
                        if idx<len(root) and root[idx].tag==Q('sheetCalcPr'): idx+=1
                        root.insert(idx,prot)
                    data=ET.tostring(root,encoding='utf-8',xml_declaration=True)
                zout.writestr(part,data)
            xfs.set('count',str(len(xfs)))
            zout.writestr('xl/styles.xml',ET.tostring(styles,encoding='utf-8',xml_declaration=True))
            zout.writestr('xl/workbook.xml',ET.tostring(book,encoding='utf-8',xml_declaration=True))
    output.replace(path)

if __name__=='__main__': main(sys.argv[1])
