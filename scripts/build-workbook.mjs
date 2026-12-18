// v0.4.0 reference generator. Input is a reviewed, normalized JSON snapshot, never raw receipts.
import fs from 'node:fs/promises';
import { Workbook, SpreadsheetFile, FileBlob } from '@oai/artifact-tool';
import assert from 'node:assert/strict';
const q = s => "'" + s.replaceAll("'", "''") + "'";
const col = n => {let r=''; for(;n>0;n=Math.floor((n-1)/26))r=String.fromCharCode(65+(n-1)%26)+r;return r};
const S=q('方案設定'), T=q('交易底表'), A=q('預算調整'), I=q('項目計算');
const date = s => Math.round((Date.parse(s+'T00:00:00Z')-Date.UTC(1899,11,30))/86400000);
const demo = {
  basic: ['合成測試方案',115,'TEST-001','測試縣市','合成核定 v1','合成來源','待確認','待人工確認','否','依確認分攤',date('2026-01-01'),date('2026-12-31'),date('2026-06-30'),date('2026-06-30'),30,'付款日',0,2,.25,.5,.75,1,.1,.9],
  sources: [['S1','補助','測試補助一'],['S2','自籌','測試自籌'],['S3','補助','測試補助二']],
  items: [
    ['B01','子案甲','交通','S1',100,'允許','G1','雙向',50,.5,'原核定', '否',0,0,0,'原始單據','合成規則','測試者',date('2026-01-01')],
    ['B02','子案乙','活動','S1',100,'允許','G1','雙向',50,.5,'原核定', '否',0,0,0,'原始單據','合成規則','測試者',date('2026-01-01')],
    ['B03','子案甲','管理','S1',100,'有條件允許','G2','僅調入',30,.5,'原核定','是',0,0,0,'會計帳列','合成規則','測試者',date('2026-01-01')],
    ['B04','子案乙','設備','S1',100,'允許','G2','僅調出',80,.8,'原核定','否',0,10,10,'原始單據','合成規則','測試者',date('2026-01-01')],
    ['B05','子案甲','禁止項','S1',50,'不允許','','禁止',0,0,'原核定','否',0,0,0,'原始單據','合成規則','測試者',date('2026-01-01')],
    ['B06','子案乙','未確認項','S1',50,'待人工確認','','禁止',null,null,'','待確認',0,0,0,'原始單據','','',null],
    ['B01','子案甲','交通','S2',100,'不允許','','禁止',0,0,'原核定','否',0,0,0,'原始單據','合成規則','測試者',date('2026-01-01')],
    ['B07','子案乙','培訓','S3',100,'不允許','','禁止',0,0,'原核定','否',0,0,0,'原始單據','合成規則','測試者',date('2026-01-01')]
  ],
  groups: [['G1','S1','共同額度 P1',100,1,'群組核定','否','合成規則','測試者',date('2026-01-01')],['G2','S1','共同額度 P1',50,.5,'群組核定','是','合成規則','測試者',date('2026-01-01')],['G3','S1','共同額度 P1',50,.5,'群組核定','否','合成規則','測試者',date('2026-01-01')]],
  pools: [['共同額度 P1','S1',40,0,'合成規則','測試者',date('2026-01-01')]],
  transactions: [
    ['TX01','B01','S1',130,'原始單據','已確認','合成單據01',date('2026-05-01'),'合成','合成確認'],
    ['TX02','B02','S1',25,'原始單據','已確認','合成單據02',date('2026-05-01'),'合成','合成確認'],
    ['TX03','B03','S1',125,'會計帳列','已確認','合成分錄03',date('2026-05-01'),'合成','合成確認'],
    ['TX04','B04','S1',20,'原始單據','已確認','合成單據04',date('2026-05-01'),'合成','合成確認'],
    ['TX05','B05','S1',60,'原始單據','已確認','合成單據05',date('2026-05-01'),'合成','合成確認'],
    ['TX06','B06','S1',60,'原始單據','已確認','合成單據06',date('2026-05-01'),'合成','合成確認'],
    ['TX07','B01','S2',10,'原始單據','已確認','合成單據07',date('2026-05-01'),'合成','合成確認'],
    ['TX08','B07','S3',5,'原始單據','已確認','合成單據08',date('2026-05-01'),'合成','合成確認'],
    ['TX09','B06','未分攤',5,'原始單據','已確認','合成單據09',date('2026-05-01'),'合成','合成確認'],
    ['TX10','B01','S1',130,'會計帳列','佐證不認列','合成分錄10',date('2026-05-01'),'合成','配對 TX01']
  ],
  adjustments: [['AD01','B02','B01','S1',10,'已核准',date('2026-05-01'),'合成核准','測試者','符合已確認規則','G1','共同額度 P1'],['AD02','B04','B03','S1',10,'待核准',date('2026-05-01'),'','測試者','待確認','G2','共同額度 P1'],['AD03','B02','B01','S1',5,'已核准',date('2026-08-01'),'合成核准','測試者','符合已確認規則','G1','共同額度 P1'],['AD04','B04','B03','S1',5,'已撤銷',date('2026-05-01'),'合成撤銷依據','測試者','符合已確認規則','G2','共同額度 P1']],
  history: [['合成設定','舊值','新值',date('2026-04-01'),'合成示例','測試者',date('2026-04-01'),'B01','不追溯']],
  mapping: [['測試會計科目','B03','S1','確認','合成依據']]
};
const basicLabels=['方案名稱','年度','專案代碼','補助單位／縣市','核定版本','雲端／核定來源','付款認定','來源缺漏規則','補助不足可自籌','共同支出分攤','執行起日','執行迄日','管理基準日','會計截止日','合理入帳天數','期限起算','比對容差','目前季別','Q1參考率','Q2參考率','Q3參考率','Q4參考率','落後差距','即將用罄門檻'];
const wb=Workbook.create({defaultFont:'Arial'});
const input= process.argv[2] && process.argv[2]!=='--demo' ? JSON.parse(await fs.readFile(process.argv[2],'utf8')) : demo;
const output=process.argv[3]||'v0.4合成測試.xlsx';
const {basic,sources,items,groups,pools,transactions,adjustments,history=[],mapping=[]}=input;
for (const [k,rows] of Object.entries({sources,items,groups,pools,transactions,adjustments})) if (!Array.isArray(rows)||!rows.length) throw Error(k+' 必須提供已確認或待確認列；沒有調整時提供空 ID 的空白列');
const unique=(rows,key,label)=>{const a=rows.map(key).filter(Boolean);if(new Set(a).size!==a.length)throw Error(label+' 重複');};
unique(items,x=>x[0]+'|'+x[3],'BudgetID/資金來源');unique(groups,x=>x[0]+'|'+x[1],'群組/來源');unique(pools,x=>x[0]+'|'+x[1],'共用額度/來源');unique(sources,x=>x[0],'資金來源');
const subs=[...new Set(items.map(x=>x[1]))]; const names=['年度預算執行','方案設定',...subs,'勻支群組','項目計算','交易底表','預算調整','設定異動紀錄'];
if(new Set(names).size!==names.length || names.some(x=>x.length>31||/[\\/:?*\[\]]/.test(x)))throw Error('分頁名稱不合法或重複');
const sh=Object.fromEntries(names.map(n=>[n,wb.worksheets.add(n)]));
const set=(n,a,v)=>sh[n].getRange(a).values=[[v]];
const formula=(n,a,f)=>sh[n].getRange(a).formulas=[['='+f]];
const row=(n,r,a,values)=>sh[n].getRangeByIndexes(r-1,a-1,1,values.length).values=[values];
const list=(n,a,values)=>sh[n].getRange(a).dataValidation={rule:{type:'list',values}};
const val=(n,a,max)=>sh[n].getRange(a).dataValidation={rule:{type:'decimal',operator:'between',formula1:0,formula2:max}};
const header=(n,r,values)=>{row(n,r,2,values);let a=sh[n].getRange('B'+r+':'+col(values.length+1)+r);a.format={fill:'#233B50',font:{name:'Arial',size:10,bold:true,color:'#FFFFFF'},horizontalAlignment:'center',wrapText:true,rowHeight:30}};
const editable=[];
const edit=(n,a)=>{sh[n].getRange(a).format.fill='#FFF2CC';editable.push([n,a])};
const table=(n,r,heads,rows,inputs=false)=>{header(n,r,heads);rows.forEach((x,i)=>row(n,r+i+1,2,x));if(inputs&&rows.length)edit(n,'B'+(r+1)+':'+col(heads.length+1)+(r+rows.length));return [r+1,r+rows.length]};
for(const n of names){let s=sh[n];s.showGridLines=false;s.getRange(n==='方案設定'?'A1:T65':n==='項目計算'?'A1:AB15':n==='年度預算執行'?'A1:L40':'A1:O25').format.font={name:'Arial',size:10};s.getRange(n==='方案設定'?'A1:T65':n==='項目計算'?'A1:AB15':n==='年度預算執行'?'A1:L40':'A1:O25').format.rowHeight=16;s.getRange('A:A').format.columnWidth=2.83;s.getRange('B:AG').format.columnWidth=16;set(n,'B2',n+' v0.4.0');s.getRange('B2').format.font={bold:true,size:14,color:'#233B50',name:'Arial'};set(n,'B3',n);s.getRange('B2:J2').format.borders={bottom:{style:'thin',color:'#9EB5C3'}};}
const sn='方案設定';
header(sn,5,['基本／勾稽／警示設定','設定值']);basicLabels.forEach((x,i)=>row(sn,6+i,2,[x,basic[i]??null]));edit(sn,'C6:C29');sh[sn].getRange('B:B').format.columnWidth=25;sh[sn].getRange('C:C').format.columnWidth=24;
sh[sn].getRange('C16:C19').setNumberFormat('yyyy/mm/dd');sh[sn].getRange('C24:C29').setNumberFormat('0%');
list(sn,'C13',['補助優先','自籌優先','待人工確認']);list(sn,'C14',['是','否','待確認']);list(sn,'C21',['付款日','請款日','支出日','待確認']);val(sn,'C24:C29',1);val(sn,'C20',365);val(sn,'C22',100000);sh[sn].dataValidations.add({range:'C23',rule:{type:'whole',operator:'between',formula1:1,formula2:4}});
const [sf,se]=table(sn,32,['來源ID','類別','名稱'],sources,false);edit(sn,'C'+sf+':D'+se);
const ir=se+3;
const [bf,be]=table(sn,ir,['BudgetID','子案','項目','來源ID','原核定','勻支狀態','GroupID','方向','金額上限','比例上限','比例基礎','事前核准','歷史已使用','保留額','承諾額','執行來源','依據','確認人','生效日'],items,false);
edit(sn,'G'+bf+':T'+be);val(sn,'J'+bf+':J'+be,1e12);val(sn,'N'+bf+':P'+be,1e12);list(sn,'G'+bf+':G'+be,['允許','不允許','有條件允許','待人工確認']);list(sn,'I'+bf+':I'+be,['雙向','僅調入','僅調出','禁止']);list(sn,'L'+bf+':L'+be,['原核定','群組核定']);list(sn,'M'+bf+':M'+be,['是','否','待確認']);list(sn,'Q'+bf+':Q'+be,['原始單據','會計帳列','其他經確認','待確認']);val(sn,'K'+bf+':K'+be,1);sh[sn].getRange('K'+bf+':K'+be).setNumberFormat('0%');sh[sn].getRange('T'+bf+':T'+be).setNumberFormat('yyyy/mm/dd');
const [gf,ge]=table(sn,be+3,['群組ID','來源ID','共用額度ID','金額上限','比例上限','比例基礎','事前核准','依據','確認人','生效日'],groups,false);edit(sn,'D'+gf+':K'+ge);
val(sn,'E'+gf+':E'+ge,1e12);list(sn,'G'+gf+':G'+ge,['群組核定']);list(sn,'H'+gf+':H'+ge,['是','否','待確認']);val(sn,'F'+gf+':F'+ge,1);sh[sn].getRange('F'+gf+':F'+ge).setNumberFormat('0%');sh[sn].getRange('K'+gf+':K'+ge).setNumberFormat('yyyy/mm/dd');
const [pf,pe]=table(sn,ge+3,['共用額度ID','來源ID','上限','歷史已使用','依據','確認人','生效日'],pools,false);edit(sn,'D'+pf+':H'+pe);
val(sn,'D'+pf+':E'+pe,1e12);sh[sn].getRange('H'+pf+':H'+pe).setNumberFormat('yyyy/mm/dd');
table(sn,pe+3,['會計科目','BudgetID','來源ID','狀態','依據'],mapping,true);
const R=(s,c,f,e)=>s+'!$'+c+'$'+f+':$'+c+'$'+e;
const b=c=>R(S,c,bf,be),g=c=>R(S,c,gf,ge),p=c=>R(S,c,pf,pe),src=c=>R(S,c,sf,se);
const [tf,te]=table('交易底表',5,['交易ID','BudgetID','來源ID','本方案已確認金額','原執行來源','認列狀態','來源連結／識別','日期','依據','人工確認'],transactions);
header('交易底表',5,['交易ID','BudgetID','來源ID','本方案已確認金額','原執行來源','認列狀態','來源連結／識別','日期','依據','人工確認','有效認列','來源設定異動']);
const t=c=>R(T,c,tf,te);const [af,ae]=table('預算調整',5,['調整ID','調出BudgetID','調入BudgetID','來源ID','金額','狀態','生效日','核准依據','核准人','生效時規則覆核','群組快照','共用額度快照'],adjustments);
header('預算調整',5,['調整ID','調出BudgetID','調入BudgetID','來源ID','金額','狀態','生效日','核准依據','核准人','生效時規則覆核','群組快照','共用額度快照','有效核准金額','判定']);
edit('預算調整','B'+af+':M'+ae);list('預算調整','G'+af+':G'+ae,['建議','待核准','已核准','已撤銷']);list('預算調整','K'+af+':K'+ae,['符合已確認規則','待確認','不符合']);sh['預算調整'].getRange('H'+af+':H'+ae).setNumberFormat('yyyy/mm/dd');
const a=c=>R(A,c,af,ae);for(let r=af;r<=ae;r++){
 formula('預算調整','N'+r,`IF(AND(B${r}<>"",COUNTIF(${a('B')},B${r})=1,C${r}<>D${r},COUNTIFS(${b('B')},C${r},${b('E')},E${r})=1,COUNTIFS(${b('B')},D${r},${b('E')},E${r})=1,F${r}>0,G${r}="已核准",H${r}>0,H${r}<=${S}!$C$18,I${r}<>"",J${r}<>"",K${r}="符合已確認規則",L${r}<>"",M${r}<>""),F${r},0)`);
 formula('預算調整','O'+r,`IF(N${r}>0,"生效",IF(G${r}="已撤銷","已撤銷",IF(AND(G${r}="已核准",H${r}>${S}!$C$18),"尚未生效","待確認／未核准")))`);
}
for(let r=tf;r<=te;r++){formula('交易底表','L'+r,`IF(AND(B${r}<>"",COUNTIF(${t('B')},B${r})=1,G${r}="已確認",COUNT(E${r})=1,OR(D${r}="未分攤",COUNTIFS(${b('B')},C${r},${b('E')},D${r})=1)),E${r},0)`);
 formula('交易底表','M'+r,`IF(G${r}<>"已確認","不認列",IF(D${r}="未分攤","待分攤",IF(COUNTIFS(${b('B')},C${r},${b('E')},D${r},${b('Q')},F${r})=1,"未變動","需重新覆核；保留原認列")))`);}
sh['交易底表'].getRange('I'+tf+':I'+te).setNumberFormat('yyyy/mm/dd');
const f=6,e=f+items.length-1,i=c=>R(I,c,f,e);
header('項目計算',5,['BudgetID','子案','項目','來源','原核定','核准淨額','有效預算','已執行','餘額','執行率','群組','共用額度','規則有效','核准要求','項目剩餘限額','調出能力','群組剩餘限額','共同剩餘限額','可分配總額','可勻支','待核准','有效超額','原額超出','警示','資金類別','未分攤（按項目）','免核准調出能力']);
const groupKey=(c,r)=>`SUMIFS(${g(c)},${g('B')},L${r},${g('C')},E${r})`;
// Settings and item rows are keyed and fixed in order; do not sort/delete BudgetID rows.
for(let r=f;r<=e;r++){const sr=bf+r-f,ref=c=>S+'!'+c+sr;
 for(const [c,d] of Object.entries({B:'B',C:'C',D:'D',E:'E',F:'F',L:'H'}))formula('項目計算',c+r,c==='L'?`IF(${ref(d)}="","",${ref(d)})`:ref(d));
 formula('項目計算','G'+r,`SUMIFS(${a('N')},${a('D')},B${r},${a('E')},E${r})-SUMIFS(${a('N')},${a('C')},B${r},${a('E')},E${r})`);
 formula('項目計算','H'+r,`F${r}+G${r}`);formula('項目計算','I'+r,`SUMIFS(${t('L')},${t('C')},B${r},${t('D')},E${r})`);formula('項目計算','J'+r,`H${r}-I${r}`);formula('項目計算','K'+r,`IF(H${r}=0,"N/A",I${r}/H${r})`);
 // Group and pool identity use exact source-specific row lookup through a constructed stable key in formulas.
 const matchG=groups.map((_,j)=>`IF(AND(L${r}=${S}!B${gf+j},E${r}=${S}!C${gf+j}),${S}!D${gf+j},"")`).join('&');
 formula('項目計算','M'+r,matchG);
 const matchP=pools.map((_,j)=>`IF(AND(M${r}=${S}!B${pf+j},E${r}=${S}!C${pf+j},COUNT(${S}!D${pf+j}:${S}!E${pf+j})=2,${S}!F${pf+j}<>"",${S}!G${pf+j}<>"",${S}!H${pf+j}>0,${S}!H${pf+j}<=${S}!$C$18),1,0)`).join('+');
 formula('項目計算','N'+r,`IF(AND(OR(${ref('G')}="允許",${ref('G')}="有條件允許"),L${r}<>"",COUNTIFS(${g('B')},L${r},${g('C')},E${r})=1,COUNTIFS(${p('B')},M${r},${p('C')},E${r})=1,(${matchP})=1,COUNT(${ref('J')}:${ref('K')})=2,COUNT(${ref('N')}:${ref('P')})=3,OR(${ref('L')}="原核定",${ref('L')}="群組核定"),OR(${ref('M')}="是",${ref('M')}="否"),${ref('R')}<>"",${ref('S')}<>"",${ref('T')}>0,${ref('T')}<=${S}!$C$18),1,0)`);
 const gr=groups.map((_,j)=>`IF(AND(L${r}=${S}!B${gf+j},E${r}=${S}!C${gf+j}),${S}!H${gf+j},"")`).join('&');
 formula('項目計算','O'+r,`IF(OR(${ref('M')}="是",(${gr})="是",${ref('G')}="有條件允許"),"是",IF(AND(${ref('M')}="否",(${gr})="否"),"否","待確認"))`);
 const groupOrig=`SUMIFS(${i('F')},${i('L')},L${r},${i('E')},E${r})`;
 const itemUsed=`SUMIFS(${a('N')},${a('D')},B${r},${a('E')},E${r})+SUMIFS(${a('N')},${a('C')},B${r},${a('E')},E${r})`;
 formula('項目計算','P'+r,`IF(N${r}=1,MAX(0,MIN(${ref('J')},${ref('K')}*IF(${ref('L')}="原核定",F${r},${groupOrig}))-${ref('N')}-${itemUsed}),0)`);
 formula('項目計算','Q'+r,`IF(AND(N${r}=1,O${r}<>"待確認",OR(${ref('I')}="雙向",${ref('I')}="僅調出")),MAX(0,MIN(P${r},J${r}-${ref('O')}-${ref('P')})),0)`);
 const validGroup=groups.map((_,j)=>`IF(AND(L${r}=${S}!B${gf+j},E${r}=${S}!C${gf+j},COUNT(${S}!E${gf+j}:${S}!F${gf+j})=2,${S}!G${gf+j}="群組核定",${S}!I${gf+j}<>"",${S}!J${gf+j}<>"",${S}!K${gf+j}>0,${S}!K${gf+j}<=${S}!$C$18),1,0)`).join('+');
 formula('項目計算','R'+r,`IF(AND(N${r}=1,(${validGroup})=1),MAX(0,MIN(${groupKey('E',r)},${groupKey('F',r)}*${groupOrig})-SUMIFS(${a('N')},${a('L')},L${r},${a('E')},E${r})),0)`);
 formula('項目計算','S'+r,`IF(N${r}=1,MAX(0,SUMIFS(${p('D')},${p('B')},M${r},${p('C')},E${r})-SUMIFS(${p('E')},${p('B')},M${r},${p('C')},E${r})-SUMIFS(${a('N')},${a('M')},M${r},${a('E')},E${r})),0)`);
 const prior=(key,c)=>r===f?'0':`SUMIFS($T$${f}:$T$${r-1},$${key}$${f}:$${key}$${r-1},${c}${r},$E$${f}:$E$${r-1},E${r})`;
 formula('項目計算','AB'+r,`IF(O${r}="否",Q${r},0)`);
 const donors=`IF(O${r}="否",SUMIFS(${i('AB')},${i('L')},L${r},${i('E')},E${r}),SUMIFS(${i('Q')},${i('L')},L${r},${i('E')},E${r}))`;
 formula('項目計算','T'+r,`IF(AND(N${r}=1,O${r}<>"待確認",OR(${ref('I')}="雙向",${ref('I')}="僅調入")),MAX(0,MIN(W${r},P${r},R${r}-${prior('L','L')},S${r}-${prior('M','M')},${donors}-${prior('L','L')})),0)`);
 formula('項目計算','U'+r,`IF(O${r}="否",T${r},0)`);formula('項目計算','V'+r,`IF(O${r}="是",T${r},0)`);formula('項目計算','W'+r,`MAX(0,-J${r})`);formula('項目計算','X'+r,`MAX(0,I${r}-F${r})`);
 formula('項目計算','Z'+r,sources.map((_,j)=>`IF(E${r}=${S}!B${sf+j},${S}!C${sf+j},"")`).join('&'));
 formula('項目計算','AA'+r,`SUMIFS(${t('L')},${t('C')},B${r},${t('D')},"未分攤")`);
 formula('項目計算','Y'+r,`IF(AND(W${r}>0,${ref('G')}="不允許"),"🔴 不得勻支項目超支；","")&IF(AND(W${r}>0,N${r}=1,T${r}<W${r}),"🔴 超出勻支限制；","")&IF(AND(W${r}>0,L${r}<>"",SUMIFS(${i('J')},${i('L')},L${r},${i('E')},E${r})<0),"🔴 勻支群組超支；","")&IF(AND(W${r}>0,Z${r}="補助"),"🔴 補助額度不足；","")&IF(AND(${ref('G')}<>"不允許",N${r}=0),"🟠 勻支規則待確認；","")&IF(V${r}>0,"🟠 待核准勻支；","")&IF(AA${r}<>0,"🟠 未分攤暫計；","")&IF(AND(X${r}>0,OR(U${r}>0,G${r}>0)),"🟡 項目超出原編列預算；","")&IF(AND(H${r}>0,K${r}<CHOOSE(${S}!$C$23,${S}!$C$24,${S}!$C$25,${S}!$C$26,${S}!$C$27)-${S}!$C$28),"🟡 執行進度落後；","")&IF(AND(H${r}>0,K${r}>=${S}!$C$29),"🟡 預算即將用罄；","")&IF(AND(W${r}=0,AA${r}=0,OR(N${r}=1,${ref('G')}="不允許"),H${r}>0,K${r}>=CHOOSE(${S}!$C$23,${S}!$C$24,${S}!$C$25,${S}!$C$26,${S}!$C$27)-${S}!$C$28,K${r}<${S}!$C$29,X${r}=0),"🟢 正常執行","")`);
}
sh['項目計算'].getRange('K'+f+':K'+e).setNumberFormat('0.0%');sh['項目計算'].getRange('Y:Y').format.columnWidth=68;
const summary='年度預算執行';header(summary,5,['資金來源','原核定','核准淨額','有效預算','已執行','餘額','執行率','可勻支建議','待核准潛在額','資金類別','來源名稱']);
const sumRow=(n,r,criterion,args,unallocated)=>{for(const [d,c] of Object.entries({C:'F',D:'G',E:'H',F:'I',G:'J',I:'U',J:'V'}))formula(n,d+r,criterion?`SUMIFS(${i(c)},${criterion},${args})`:`SUM(${i(c)})`);if(unallocated)formula(n,'F'+r,`SUM(${i('I')})+SUMIFS(${t('L')},${t('D')},"未分攤")`);if(unallocated)formula(n,'G'+r,`E${r}-F${r}`);formula(n,'H'+r,`IF(E${r}=0,"N/A",F${r}/E${r})`);};
sources.forEach((x,j)=>{const r=6+j;set(summary,'B'+r,x[0]);sumRow(summary,r,i('E'),'B'+r,false);formula(summary,'K'+r,S+'!C'+(sf+j));formula(summary,'L'+r,S+'!D'+(sf+j))});
let rr=6+sources.length;set(summary,'B'+rr,'未分攤');formula(summary,'F'+rr,`SUMIFS(${t('L')},${t('D')},"未分攤")`);rr++;set(summary,'B'+rr,'年度合計');sumRow(summary,rr,null,null,true);
header(summary,rr+3,['子案','原核定','核准淨額','有效預算','已執行（含未分攤）','餘額','執行率','可勻支建議','待核准潛在額']);
subs.forEach((x,j)=>{let r=rr+4+j;set(summary,'B'+r,x);sumRow(summary,r,i('C'),'B'+r,false);const ids=[...new Set(items.filter(y=>y[1]===x).map(y=>y[0]))];formula(summary,'F'+r,`SUMIFS(${i('I')},${i('C')},B${r})+`+ids.map(id=>`SUMIFS(${t('L')},${t('D')},"未分攤",${t('C')},"${id}")`).join('+'));formula(summary,'G'+r,`E${r}-F${r}`)});
header(summary,rr+subs.length+6,['BudgetID','來源','項目','警示']);items.forEach((_,j)=>{let r=rr+subs.length+7+j;for(const [a,b] of Object.entries({B:'B',C:'E',D:'D',E:'Y'}))formula(summary,a+r,I+'!'+b+(f+j));});sh[summary].getRange('E:E').format.columnWidth=23;sh[summary].getRange('E'+(rr+subs.length+7)+':E'+(rr+subs.length+6+items.length)).format.wrapText=true;sh[summary].getRange('E'+(rr+subs.length+7)+':E'+(rr+subs.length+6+items.length)).format.rowHeight=50;sh[summary].getRange('H6:H'+(rr+subs.length+4)).setNumberFormat('0.0%');
const kindRow=rr+subs.length+items.length+9;
header(summary,kindRow,['類別合計（不另加總）','原核定','核准淨額','有效預算','已執行','餘額','執行率','可勻支建議','待核准潛在額']);
['補助','自籌'].forEach((x,j)=>{let r=kindRow+1+j;set(summary,'B'+r,x);sumRow(summary,r,i('Z'),'B'+r,false);});
sh[summary].getRange('H'+(kindRow+1)+':H'+(kindRow+2)).setNumberFormat('0.0%');
set(summary,'B'+(kindRow+4),'分來源餘額');formula(summary,'C'+(kindRow+4),`IF(SUMIFS(${t('L')},${t('D')},"未分攤")<>0,"未分攤：分來源餘額暫計","無未分攤")`);
set(summary,'B'+(kindRow+5),'來源變更待覆核');formula(summary,'C'+(kindRow+5),`COUNTIF(${t('M')},"需重新覆核；保留原認列")`);
const gn='勻支群組';header(gn,5,['群組','來源','共用額度','原核定','淨調整','有效預算','已執行','餘額','執行率','可勻支','待核准']);
for(let j=0;j<groups.length;j++){let r=6+j;for(const [a,b] of Object.entries({B:'B',C:'C',D:'D'}))formula(gn,a+r,S+'!'+b+(gf+j));for(const [a,b] of Object.entries({E:'F',F:'G',G:'H',H:'I',I:'J',K:'U',L:'V'}))formula(gn,a+r,`SUMIFS(${i(b)},${i('L')},B${r},${i('E')},C${r})`);formula(gn,'J'+r,`IF(G${r}=0,"N/A",H${r}/G${r})`)}sh[gn].getRange('J6:J'+(5+groups.length)).setNumberFormat('0.0%');
for(const n of subs){header(n,5,['BudgetID','項目','來源','原核定','淨調整','有效預算','已執行','餘額','執行率','群組','可勻支','待核准','警示']);let cursor=6;items.forEach((x,j)=>{if(x[1]!==n)return;for(const [a,b] of Object.entries({B:'B',C:'D',D:'E',E:'F',F:'G',G:'H',H:'I',I:'J',J:'K',K:'L',L:'U',M:'V',N:'Y'}))formula(n,a+cursor,I+'!'+b+(f+j));cursor++});sh[n].getRange('J6:J'+(cursor-1)).setNumberFormat('0.0%');sh[n].getRange('N:N').format.columnWidth=65;
 header(n,cursor+2,['群組（全群組，勿加總）','來源','原核定','有效預算','已執行','餘額','執行率','可勻支','待核准']);for(let j=0;j<groups.length;j++){const r=cursor+3+j;for(const [a,b] of Object.entries({B:'B',C:'C',D:'E',E:'G',F:'H',G:'I',H:'J',I:'K',J:'L'}))formula(n,a+r,q(gn)+'!'+b+(6+j));}sh[n].getRange('H'+(cursor+3)+':H'+(cursor+2+groups.length)).setNumberFormat('0.0%');cursor+=groups.length+5;
 header(n,cursor,['交易ID','BudgetID','來源','已確認金額','原執行來源','認列','來源識別','日期','有效認列']);const ids=new Set(items.filter(x=>x[1]===n).map(x=>x[0]));transactions.forEach((x,j)=>{if(!ids.has(x[1]))return;cursor++;for(const [a,b] of Object.entries({B:'B',C:'C',D:'D',E:'E',F:'F',G:'G',H:'H',I:'I',J:'L'}))formula(n,a+cursor,T+'!'+b+(tf+j));sh[n].getRange('I'+cursor).setNumberFormat('yyyy/mm/dd')});}
table('設定異動紀錄',5,['異動項目','異動前','異動後','異動日','原因／依據','確認人','生效日','影響範圍','追溯授權'],history,true);
for(const n of names){sh[n].freezePanes.freezeRows(5);sh[n].getRange('B2').format.font.size=14}
// Use native XLSX protection post-export if required; editable range manifest accompanies builder.
wb.calculationSettings={...wb.calculationSettings,mode:'autoNoTable'};
wb.recalculate();
if(process.env.RENDER_PREVIEWS==='1'){for(const n of names){try{let png=await wb.render({sheetName:n,range:'A1:J15',scale:1});await fs.writeFile(output+'.'+n+'.png',new Uint8Array(await png.arrayBuffer()));}catch(e){console.error('render',n,e.message)}}}
await (await SpreadsheetFile.exportXlsx(wb)).save(output);
await fs.writeFile(output+'.edit.json',JSON.stringify(editable));
console.log(JSON.stringify({output,settings:{bf,be,gf,ge,pf,pe},annualRow:rr,items:sh['項目計算'].getRange('B6:AA'+e).values}));
