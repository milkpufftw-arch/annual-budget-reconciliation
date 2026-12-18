"""Read-only, explicit-map migration gate. Does not transform or overwrite workbooks.
Usage: python migration-audit.py old.xlsx candidate.xlsx mapping.json backup-directory
mapping: {"budgets":{"old":{"sheet":"...","first":6,"last":10,"fields":{"BudgetID":"A","source":"B","original":"C"}},"new":{...}},"transactions":{...},...}
Map all preserved fields (IDs, source links, confirmations, periods, approved adjustments, reconciliation and history).
"""
import sys, hashlib, json, shutil
from pathlib import Path
from collections import Counter
import openpyxl

def digest(p): return hashlib.sha256(p.read_bytes()).hexdigest()
def read(w,spec):
    sheet=w[spec['sheet']]
    fields=spec['fields']
    rows=[]
    for r in range(spec['first'],spec['last']+1):
        values=tuple((name,sheet[f'{column}{r}'].value) for name,column in sorted(fields.items()))
        if any(v is not None for _,v in values):rows.append(values)
    return Counter(rows)
def audit(old,new,mapping,backup_dir):
    old,new,backup_dir=map(Path,(old,new,backup_dir))
    if old.resolve()==new.resolve(): raise ValueError('候選必須為獨立檔案')
    backup_dir.mkdir(parents=True,exist_ok=True)
    backup=backup_dir/(old.stem+'-'+digest(old)[:12]+old.suffix)
    if not backup.exists():shutil.copy2(old,backup)
    if digest(backup)!=digest(old):raise ValueError('備份不一致')
    w1=openpyxl.load_workbook(old,data_only=True,read_only=True)
    w2=openpyxl.load_workbook(new,data_only=True,read_only=True)
    result={}
    for kind,spec in mapping.items():
        if set(spec['old']['fields'])!=set(spec['new']['fields']):raise ValueError(kind+' 欄位映射不同')
        x,y=read(w1,spec['old']),read(w2,spec['new'])
        result[kind]={'old':sum(x.values()),'new':sum(y.values()),'missing_or_changed':sum((x-y).values()),'added_or_changed':sum((y-x).values())}
    w1.close();w2.close()
    required={'budgets','transactions','confirmations','reconciliation','history'}
    missing=sorted(required-set(mapping))
    passed=not missing and all(not r['missing_or_changed'] and not r['added_or_changed'] for r in result.values())
    return {'passed':passed,'backup_sha256':digest(backup),'missing_mappings':missing,'record_comparison':result}

if __name__=='__main__':
    old,new,mapfile,backup=sys.argv[1:]
    result=audit(old,new,json.loads(Path(mapfile).read_text()),backup)
    print(json.dumps(result,ensure_ascii=False,indent=2))
    sys.exit(0 if result['passed'] else 1)
