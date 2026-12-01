import fs from 'node:fs/promises';
import path from 'node:path';
import { FileBlob, SpreadsheetFile } from '@oai/artifact-tool';
const root = process.argv[2];
for (const name of ['01-complete','02-missing-record','06-extra-file','07-unregistered-directory']) {
  const dir = path.join(root,name,'报告');
  const filename = (await fs.readdir(dir)).find(f=>f.endsWith('.xlsx'));
  const wb = await SpreadsheetFile.importXlsx(await FileBlob.load(path.join(dir,filename)));
  const range = name==='02-missing-record' ? 'O4:Q8' : name==='01-complete' ? 'E4:Q8' : 'B27:P32';
  const image = await wb.render({sheetName:'研发部',range,scale:1,format:'png'});
  await fs.writeFile(path.join(root,name,'报告预览.png'),new Uint8Array(await image.arrayBuffer()));
  console.log('Previewed',name,range);
}
