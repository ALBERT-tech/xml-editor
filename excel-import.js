// Imported into the standalone HTML by build.py, after the library bundle.
let pendingBook=null, pendingName='', bookRequest=0;
const picker=$('sheets'), bookDialog=$('bookDialog');
bookDialog.onclose=()=>{bookRequest++;pendingBook=null};
$('bookCancel').onclick=()=>bookDialog.close();
function bookError(e){$('bookError').textContent=e.message||String(e);$('bookError').hidden=false}
// Check the ZIP directory before handing workbook data to the spreadsheet reader.
function checkPackage(buf){
 const data=new DataView(buf), size=buf.byteLength, u16=i=>data.getUint16(i,true), u32=i=>data.getUint32(i,true);
 const invalid=()=>{throw Error('Это не поддерживаемая книга .xlsx. Проверьте формат и снимите пароль с копии файла.')};
 let end=size-22;while(end>=Math.max(0,size-65557)&&(u32(end)!==0x06054b50||end+22+u16(end+20)!==size))end--;
 if(end<Math.max(0,size-65557)||u16(end+4)||u16(end+6))invalid();let pos=u32(end+16),total=0, count=u16(end+10),book=false;
 if(count>4000)throw Error('Слишком много частей в книге.');
 for(let i=0;i<count;i++){if(pos+46>end||u32(pos)!==0x02014b50||u16(pos+8)&1)invalid();let n=u16(pos+28);if(pos+46+n>end)invalid();const path=new TextDecoder().decode(new Uint8Array(buf,pos+46,n));if(path==='xl/workbook.xml')book=true;total+=u32(pos+24);if(total>32*1024*1024)throw Error('Книга превышает лимит распаковки 32 МиБ.');pos+=46+n+u16(pos+30)+u16(pos+32)}if(!book)invalid();
}
async function openWorkbook(f){
 if(bookDialog.open)return;const request=++bookRequest;pendingBook=null;pendingName=f.name;picker.replaceChildren();picker.disabled=$('bookOk').disabled=true;$('bookError').hidden=true;$('bookTitle').textContent='Чтение: '+f.name;bookDialog.showModal();
 try{if(f.size>16*1024*1024)throw Error('Лимит файла Excel — 16 МиБ.');const buf=await f.arrayBuffer();checkPackage(buf);const wb=new ExcelJS.Workbook();await wb.xlsx.load(buf,{ignoreNodes:['mergeCells','drawing','picture','dataValidations','conditionalFormatting']});if(request!==bookRequest||!bookDialog.open)return;
 if(!wb.worksheets.length)throw Error('В книге нет листов с ячейками.');pendingBook=wb;picker.add(new Option('Все листы ('+wb.worksheets.length+')','all'));for(const [i,ws] of wb.worksheets.entries())picker.add(new Option(ws.name+(ws.state==='visible'?'':' · скрытый'),String(i)));$('bookTitle').textContent=f.name+' · Листов: '+wb.worksheets.length;picker.disabled=$('bookOk').disabled=false;
 }catch(e){if(bookDialog.open&&request===bookRequest){$('bookTitle').textContent=f.name;bookError(e)}}
}
const escXml=v=>String(v).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;').replaceAll('\r','&#13;');
function excelValue(v,fmt){if(v==null)return '';if(v instanceof Date)return v.toISOString();if(typeof v==='number'&&v>=0&&Number.isInteger(v)&&/^0{2,32}$/.test(fmt||''))return String(v).padStart(fmt.length,'0');if(typeof v!=='object')return String(v);if(v.richText)return v.richText.map(run=>run.text).join('');if(v.error)return v.error;if(v.hyperlink)return v.text||v.hyperlink;throw Error('Неизвестный тип значения Excel.');}
const cellText=c=>excelValue(c.formula!=null?c.value.result:c.value,c.numFmt);
function validText(s){if(/[^\u0009\u000a\u000d -퟿-�\u{10000}-\u{10ffff}]/u.test(s))throw Error('Значение содержит символ, недопустимый в XML 1.0.');return s}
const attr=s=>escXml(validText(s)).replaceAll('\n','&#10;').replaceAll('\t','&#9;');
// Serialize one populated row at a time. Never assemble a second full workbook tree.
function* workbookLines(sheets,edits){
 yield '<?xml version="1.0" encoding="UTF-8"?>\n<книга>\n';
 for(const ws of sheets){yield `  <лист имя="${attr(ws.name)}"${ws.state&&ws.state!=='visible'?` видимость="${attr(ws.state)}"`:''}>\n`;const last=ws.rowCount;
 for(let n=1;n<=last;n++){const row=ws.findRow(n);if(!row)continue;const lines=[];row.eachCell(c=>{if(c.value==null)return;try{const v=edits?.get(c)??cellText(c);lines.push(`      <ячейка адрес="${c.address}"${c.formula!=null?' формула="'+attr(c.formula)+'"':''}>${escXml(validText(v))}</ячейка>\n`)}catch(e){throw Error(`${ws.name}!${c.address}: ${e.message}`)}});if(lines.length)yield `    <строка номер="${n}">\n`+lines.join('')+'    </строка>\n'}yield '  </лист>\n'}yield '</книга>\n';
}
function smallXML(sheets){let length=0,rows=0;const parts=[];for(const part of workbookLines(sheets)){length+=part.length;if(length>1000000||++rows>3500)return null;parts.push(part)}return parts.join('')}
function startLarge(sheets,filename){resetSheet();large={sheets,filename,edits:new Map(),dirty:false,cells:[],page:0};text=base='';past=[];future=[];list=[];active=null;$('rows').replaceChildren();$('raw').value='';$('bigSheet').replaceChildren(...sheets.map((s,i)=>new Option(s.name+(s.state==='visible'?'':' · скрытый'),i)));$('bigView').hidden=$('bigStatus').hidden=false;$('standard').hidden=true;selectLargeSheet();say(`${filename} · Листов для выгрузки: ${sheets.length}.`)}
function selectLargeSheet(){large.page=0;large.cells=[];large.sheets[Number($('bigSheet').value)].eachRow(row=>row.eachCell(c=>{if(c.value!=null)large.cells.push(c)}));renderLarge();if(sheetState.big){sheetState.r=sheetState.c=0;bigProjection()}}
function renderLarge(){const b=large,first=b.page*PAGE,body=$('bigRows');body.replaceChildren();for(const c of b.cells.slice(first,first+PAGE)){const tr=body.insertRow();tr.insertCell().textContent=c.address;const field=tr.insertCell(),v=b.edits.get(c)??cellText(c),btn=document.createElement('button');btn.className='cell';btn.disabled=c.formula!=null;btn.textContent=v.length>240?v.slice(0,240)+'…':v||'(пусто)';btn.onclick=()=>{b.active=c;$('label').textContent=c.worksheet.name+'!'+c.address;$('value').value=v;$('editerr').hidden=true;$('editor').showModal()};field.append(btn)}$('backPage').disabled=!b.page;$('forwardPage').disabled=first+PAGE>=b.cells.length;$('bigCount').textContent=b.cells.length?`Ячейки ${first+1}–${Math.min(first+PAGE,b.cells.length)} из ${b.cells.length}`:'Пустой лист'}
$('bigSheet').onchange=selectLargeSheet;$('backPage').onclick=()=>{large.page--;renderLarge()};$('forwardPage').onclick=()=>{large.page++;renderLarge()};
function applyLargeCell(){try{const value=validText($('value').value),c=large.active,old=large.edits.get(c)??cellText(c);if(value!==old.replace(/\r\n?/g,'\n')){large.edits.set(c,value);large.dirty=true;say('Правка принята. Скачайте XML, чтобы сохранить изменения.')} $('editor').close();renderLarge();if(sheetState.big)renderSheet()}catch(e){$('editerr').textContent=e.message;$('editerr').hidden=false}}
async function downloadLarge(){const b=large,parts=[];document.querySelector('main').inert=true;try{let chunk='',bytes=0,start=performance.now();const flush=()=>{const blob=new Blob([chunk]);bytes+=blob.size;if(bytes>256*1024*1024)throw Error('Выгрузка превышает 256 МиБ. Выберите меньше листов.');parts.push(blob);chunk=''};for(const line of workbookLines(b.sheets,b.edits)){chunk+=line;if(chunk.length>=65536)flush();if(performance.now()-start>70){say(`Сборка XML: ${(bytes/1048576).toFixed(1)} МиБ…`);await new Promise(r=>setTimeout(r,0));start=performance.now()}}flush();const url=URL.createObjectURL(new Blob(parts,{type:'application/xml;charset=utf-8'})),a=document.createElement('a');a.href=url;a.download=b.filename;a.click();setTimeout(()=>URL.revokeObjectURL(url),60000);b.dirty=false;say(`XML передан для скачивания: ${(bytes/1048576).toFixed(2)} МиБ · листов: ${b.sheets.length}.`)}catch(e){say(e.message,true)}finally{document.querySelector('main').inert=false}}
$('bookOk').onclick=()=>{if(!pendingBook)return;try{const sheets=picker.value==='all'?pendingBook.worksheets:[pendingBook.worksheets[Number(picker.value)]],filename=pendingName.replace(/\.xlsx$/i,'.xml'),xml=smallXML(sheets);if(xml===null)startLarge(sheets,filename);else{load(xml,filename);say(`Импортировано листов: ${sheets.length}. Исходная книга не изменена.`)}bookDialog.close()}catch(e){bookError(e)}};
