// Modify real editable cells on an independently imported demo workbook, then recalculate.
import { FileBlob, SpreadsheetFile } from '@oai/artifact-tool';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
const [input,output]=process.argv.slice(2);
const S='方案設定',I='項目計算',A='預算調整',T='交易底表',Y='年度預算執行';
const cases=[
 ['基準及共用額度',[],[[Y,'C10',700],[Y,'E10',700],[Y,'F10',440],[I,'U6',20],[I,'V8',10],[A,'N6',10],[A,'N7',0],[A,'N8',0],[A,'N9',0]]],
 ['群組變更',[[S,'H40','G3']],[[I,'U6',0],[I,'V8',25],['勻支群組','E6',100],['勻支群組','E8',100],[Y,'E10',700],[Y,'F10',440]]],
 ['金額上限',[[S,'J39',15]],[[I,'U6',5],[I,'V8',25]]],
 ['比例及金額',[[S,'K39',.2]],[[I,'U6',10],[I,'V8',20]]],
 ['禁止及待確認',[[S,'G39','不允許'],[S,'G41','待人工確認']],[[I,'U6',0],[I,'V8',0],[I,'Y6','含:不得勻支項目超支'],[I,'Y8','含:勻支規則待確認']]],
 ['待核准',[[S,'M39','是']],[[I,'U6',0],[I,'V6',20],[Y,'E10',700]]],
 ['共同額度縮小',[[S,'D56',25]],[[I,'U6',15],[I,'V8',0],[Y,'I10',15]]],
 ['核准生效及撤銷',[[A,'G7','已核准'],[A,'I7','合成核准'],[A,'K7','符合已確認規則'],[A,'G6','已撤銷']],[[A,'N7',10],[A,'N6',0],[I,'H8',110],[Y,'E10',700],[Y,'F10',440]]],
 ['未生效轉生效',[[S,'C18',46266]],[[A,'N8',5],[Y,'E10',700]]],
 ['來源切換不重複',[[S,'Q39','會計帳列']],[[Y,'F10',440],[T,'M6','含:需重新覆核'],[T,'L15',0]]],
 ['季度門檻修改',[[S,'C25',.1],[S,'C28',0]],[[I,'Y7','不含:執行進度落後'],[Y,'F10',440]]],
 ['資金來源隔離',[[S,'J39',0]],[[I,'U6',0],[I,'J12',90],[I,'Y6','含:補助額度不足']]],
 ['缺依據待確認',[[S,'R39','']],[[I,'U6',0],[I,'Y6','含:勻支規則待確認']]],
 ['同時保留警示',[],[[I,'Y8','含:待核准勻支'],[I,'Y8','含:超出勻支限制'],[I,'Y11','含:未分攤暫計']]],
 ['獨立方案副本',[[S,'C6','其他縣市'],[S,'C7',116],[S,'C8','TEST-002'],[S,'J39',10]],[[I,'U6',0],[Y,'E10',700],[Y,'F10',440]]]
];
const results=[];
for(let j=0;j<cases.length;j++){
 const [name,edits,checks]=cases[j];
 const w=await SpreadsheetFile.importXlsx(await FileBlob.load(input));
 for(const [n,c,v] of edits)w.worksheets.getItem(n).getRange(c).values=[[v]];
 w.recalculate();
 const failures=checks.flatMap(([n,c,e])=>{let v=w.worksheets.getItem(n).getRange(c).values[0][0];let ok=typeof e==='string'&&e.startsWith('含:')?String(v).includes(e.slice(2)):typeof e==='string'&&e.startsWith('不含:')?!String(v).includes(e.slice(3)):v===e;return ok?[]:[{sheet:n,cell:c,expected:e,actual:v}]});
 results.push({name,checks:checks.length,failures});console.log(JSON.stringify(results.at(-1)));
 if(j===1 && !failures.length){await (await SpreadsheetFile.exportXlsx(w)).save(output+'.reopen.xlsx');const reopened=await SpreadsheetFile.importXlsx(await FileBlob.load(output+'.reopen.xlsx'));assert.equal(reopened.worksheets.getItem(I).getRange('U6').values[0][0],0)}
}
await fs.writeFile(output,JSON.stringify(results,null,2));assert.ok(results.every(x=>!x.failures.length));
