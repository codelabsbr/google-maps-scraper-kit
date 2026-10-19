const fs=require('fs'),ExcelJS=require('exceljs');
const [src,dst]=process.argv.slice(2);
let t=fs.readFileSync(src,'utf8').replace(/^﻿/,'');
const rows=[];let row=[],f='',q=false;
for(let i=0;i<t.length;i++){const c=t[i];
 if(q){if(c=='"'){if(t[i+1]=='"'){f+='"';i++}else q=false}else f+=c}
 else if(c=='"')q=true; else if(c==';'){row.push(f);f=''}
 else if(c=='\n'||c=='\r'){if(c=='\r'&&t[i+1]=='\n')i++;row.push(f);f='';rows.push(row);row=[]}
 else f+=c}
if(f||row.length){row.push(f);rows.push(row)}
(async()=>{const wb=new ExcelJS.Workbook(),ws=wb.addWorksheet('Empresas');
 rows.forEach(r=>ws.addRow(r));ws.getRow(1).font={bold:true};
 ws.views=[{state:'frozen',ySplit:1}];
 ws.autoFilter={from:{row:1,column:1},to:{row:1,column:rows[0].length}};
 ws.columns.forEach((c,i)=>{c.width=Math.min(60,Math.max(...rows.map(r=>(r[i]||'').length))+2)});
 await wb.xlsx.writeFile(dst);console.log(rows.length-1,'linhas;',rows[0].join(' | '))})();
