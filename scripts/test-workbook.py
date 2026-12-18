"""Test the exported DEMO xlsx by editing disposable copies, recalculating in LibreOffice and reopening.
Requires LibreOffice and openpyxl (read-only assertions; the workbook builder uses artifact-tool).
"""
import sys,json,subprocess,tempfile,zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
import openpyxl
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
ET.register_namespace('',NS);Q=lambda x:'{'+NS+'}'+x
def edit(src,dest,changes):
    parts={s.title:f'xl/worksheets/sheet{i+1}.xml' for i,s in enumerate(openpyxl.load_workbook(src,read_only=True))}
    grouped={}
    for (sheet,cell),val in changes.items():grouped.setdefault(parts[sheet],{})[cell]=val
    with zipfile.ZipFile(src) as zin,zipfile.ZipFile(dest,'w',zipfile.ZIP_DEFLATED) as zout:
        for name in zin.namelist():
            data=zin.read(name)
            if name.startswith('xl/worksheets/sheet') and name.endswith('.xml'):
                root=ET.fromstring(data)
                for cell in root.iter(Q('c')):
                    if cell.find(Q('f')) is not None:
                        cached=cell.find(Q('v'))
                        if cached is not None:cell.remove(cached)
                    if cell.get('r') not in grouped.get(name,{}):continue
                    v=grouped[name].pop(cell.get('r'))
                    for child in list(cell):cell.remove(child)
                    if isinstance(v,str):
                        cell.set('t','inlineStr');ET.SubElement(ET.SubElement(cell,Q('is')),Q('t')).text=v
                    elif v is not None:
                        cell.set('t','n');ET.SubElement(cell,Q('v')).text=str(v)
                    else:cell.attrib.pop('t',None)
                assert not grouped.get(name),grouped.get(name)
                data=ET.tostring(root,encoding='utf-8',xml_declaration=True)
            zout.writestr(name,data)

def main(path):
    src=Path(path).resolve();S='方案設定';I='項目計算';A='預算調整';T='交易底表';Y='年度預算執行'
    cases=[
        ('基準及共用額度',{},[(Y,'C10',700),(Y,'E10',700),(Y,'F10',440),(I,'U6',20),(I,'V8',10),(A,'N6',10),(A,'N7',0),(A,'N8',0),(A,'N9',0)]),
        ('手動修改群組', {(S,'H40'):'G3'},[(I,'U6',0),(I,'V8',25),('勻支群組','E6',100),('勻支群組','E8',100),(Y,'E10',700),(Y,'F10',440)]),
        ('金額上限縮小', {(S,'J39'):15},[(I,'U6',5),(I,'V8',25),(Y,'E10',700)]),
        ('比例與金額取低', {(S,'K39'):.2},[(I,'U6',10),(I,'V8',20)]),
        ('禁止與未知', {(S,'G39'):'不允許',(S,'G41'):'待人工確認'},[(I,'U6',0),(I,'V8',0),(I,'Y6','含:不得勻支項目超支'),(I,'Y8','含:勻支規則待確認')]),
        ('待核准', {(S,'M39'):'是'},[(I,'U6',0),(I,'V6',20),(Y,'E10',700)]),
        ('共同額度縮小', {(S,'D56'):25},[(I,'U6',15),(I,'V8',0),(Y,'I10',15)]),
        ('調整核准生效與撤銷', {(A,'G7'):'已核准',(A,'I7'):'合成核准',(A,'K7'):'符合已確認規則',(A,'G6'):'已撤銷'},[(A,'N7',10),(A,'N6',0),(I,'H8',110),(Y,'E10',700),(Y,'F10',440)]),
        ('未生效轉生效', {(S,'C18'):46266},[(A,'N8',5),(Y,'E10',700)]),
        ('來源切換不重複', {(S,'Q39'):'會計帳列'},[(Y,'F10',440),(T,'M6','含:需重新覆核'),(T,'L15',0)]),
        ('季度警示變動', {(S,'C25'):.1,(S,'C28'):0},[(I,'Y7','不含:執行進度落後'),(Y,'F10',440)]),
        ('補助自籌隔離', {(S,'J39'):0},[(I,'U6',0),(I,'J12',90),(I,'Y6','含:補助額度不足')]),
        ('未知規則不自行推定', {(S,'R39'):''},[(I,'U6',0),(I,'Y6','含:勻支規則待確認')]),
        ('同時保留多個警示',{},[(I,'Y8','含:待核准勻支'),(I,'Y8','含:超出勻支限制'),(I,'Y11','含:未分攤暫計')]),
        ('跨年度方案獨立', {(S,'C6'):'其他合成縣市',(S,'C7'):116,(S,'C8'):'TEST-002',(S,'J39'):10},[(I,'U6',0),(Y,'E10',700),(Y,'F10',440)]),
    ]
    results=[]
    with tempfile.TemporaryDirectory() as td:
        d=Path(td);inp=d/'input';out=d/'output';inp.mkdir();out.mkdir()
        for j,(label,edits,checks) in enumerate(cases):edit(src,inp/f'{j:02}.xlsx',edits)
        cmd=['soffice','--headless','--convert-to','xlsx','--outdir',str(out),*[str(p) for p in sorted(inp.glob('*.xlsx'))]]
        cp=subprocess.run(cmd,capture_output=True,text=True,timeout=600)
        if cp.returncode: raise RuntimeError(cp.stderr+cp.stdout)
        for j,(label,edits,checks) in enumerate(cases):
            w=openpyxl.load_workbook(out/f'{j:02}.xlsx',data_only=True,read_only=False)
            problems=[]
            for sheet,cell,expected in checks:
                actual=w[sheet][cell].value
                if isinstance(expected,str) and expected.startswith('含:'): ok=expected[2:] in str(actual)
                elif isinstance(expected,str) and expected.startswith('不含:'): ok=expected[3:] not in str(actual)
                else:ok=actual==expected
                if not ok:problems.append(f'{sheet}!{cell}: {actual!r} != {expected!r}')
            errors=[f'{s.title}!{c.coordinate}:{c.value}' for s in w for row in s for c in row if c.data_type=='e']
            results.append({'情境':label,'結果':'通過' if not problems and not errors else '失敗','檢查':len(checks),'問題':problems+errors[:5]})
            w.close()
    f=openpyxl.load_workbook(src)
    assert f.sheetnames[:2]==[Y,S]
    assert f[S].protection.sheet and not f[S]['J39'].protection.locked and f[I]['U6'].protection.locked
    assert f[S].data_validations.count>0
    print(json.dumps(results,ensure_ascii=False,indent=2))
    assert all(x['結果']=='通過' for x in results)

if __name__=='__main__':main(sys.argv[1])
