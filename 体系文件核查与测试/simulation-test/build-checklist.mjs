import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { Workbook, SpreadsheetFile } from '@oai/artifact-tool';

const out = path.dirname(fileURLToPath(import.meta.url));
const wb = Workbook.create();
const ws = wb.worksheets.add('研发部');
ws.showGridLines = false;
ws.getRange('B2').values = [['研发部模拟文件清单']];
ws.getRange('B3').values = [['研发部']];
const headers = ['过程编号','过程名称','序号','程序名称','程序编号','部门','版本','序号','作业名称','作业编号','部门','版本','序号','记录名称','记录编号','版本'];
ws.getRange('B4:Q4').values = [headers];
const rows = [];
for (const [n, name] of [[3,'产品设计程序'], [13,'样品管理程序']]) {
  const p = `Q-MH-B-RD${n}`;
  rows.push([`P${n}`, name, '', name, p, '研发部', 'A/0', '', '测试作业', `${p}-C1`, '研发部', 'A/0', '', '审批记录', `${p}-D1`, 'A/0']);
  rows.push(['','','','','','','','','','','','','','检查记录',`${p}-C1-D1`,'A/0']);
}
ws.getRange('B5:Q8').values = rows;
ws.getRange('B2:Q8').format.font = {name:'Helvetica Neue',size:10};
ws.getRange('B2').format.font = {name:'Helvetica Neue',size:14};
ws.getRange('B2:Q2').format.borders = {bottom:{style:'thin',color:'#B2C4D0'}};
ws.getRange('B4:Q4').format.fill = '#F2F2F2';
ws.getRange('B4:Q4').format.horizontalAlignment = 'center';
ws.getRange('B4:Q8').format.rowHeight = 18;
ws.getRange('B2:Q8').format.verticalAlignment = 'center';
ws.getRange('B:Q').format.columnWidth = 14;
for (const col of ['E','J','O']) ws.getRange(`${col}:${col}`).format.columnWidth = 22;
for (const col of ['F','K','P']) ws.getRange(`${col}:${col}`).format.columnWidth = 32;
ws.getRange('A:A').format.columnWidth = 2.83203125;
wb.recalculate();
console.log((await wb.inspect({kind:'table',range:'研发部!E4:Q8',include:'values',tableMaxRows:5,tableMaxCols:13,maxChars:3000})).ndjson);
const file = await SpreadsheetFile.exportXlsx(wb);
await file.save(path.join(out,'模拟清单.xlsx'));
const preview = await wb.render({sheetName:'研发部',range:'E4:Q8',scale:1,format:'png'});
await fs.writeFile(path.join(out,'checklist-preview.png'),new Uint8Array(await preview.arrayBuffer()));
