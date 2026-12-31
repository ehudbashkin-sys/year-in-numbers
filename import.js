/* A local XLSX reader for the ordinary, unencrypted ZIP/XML format. No uploads. */
(function(){
const $=id=>document.getElementById(id), norm=s=>String(s??'').trim().toLowerCase().replace(/\s+/g,' ');
const xml=s=>new DOMParser().parseFromString(s,'application/xml');
const elements=(doc,tag)=>Array.from(doc.getElementsByTagNameNS('*',tag));
function numeric(v){if(v===null||v===undefined||String(v).trim()==='')return undefined;const n=Number(String(v).replace(/[,\s]/g,''));return Number.isFinite(n)&&n>=0?n:undefined;}
async function unzip(file){
 if(file.size>20*1024*1024)throw Error('Choose an XLSX file under 20 MB.');
 const bytes=new Uint8Array(await file.arrayBuffer()),dv=new DataView(bytes.buffer),out=new Map(),dec=new TextDecoder();
 let end=-1;for(let i=bytes.length-22;i>=Math.max(0,bytes.length-65557);i--){if(dv.getUint32(i,true)===0x06054b50){end=i;break}}
 if(end<0)throw Error('This is not an XLSX workbook.');
 const count=dv.getUint16(end+10,true);let p=dv.getUint32(end+16,true);
 if(count>2000)throw Error('Workbook has too many files.');
 for(let i=0;i<count;i++){
  if(p+46>bytes.length||dv.getUint32(p,true)!==0x02014b50)throw Error('Invalid workbook ZIP.');
  const method=dv.getUint16(p+10,true),size=dv.getUint32(p+20,true),rawSize=dv.getUint32(p+24,true),nl=dv.getUint16(p+28,true),el=dv.getUint16(p+30,true),cl=dv.getUint16(p+32,true),offset=dv.getUint32(p+42,true);
  const name=dec.decode(bytes.slice(p+46,p+46+nl));p+=46+nl+el+cl;
  if(!name.startsWith('xl/')||!name.endsWith('.xml')&&!name.endsWith('.rels'))continue;
  if(rawSize>30*1024*1024||offset+30>bytes.length||dv.getUint32(offset,true)!==0x04034b50)throw Error('Unsupported workbook.');
  const start=offset+30+dv.getUint16(offset+26,true)+dv.getUint16(offset+28,true);
  if(start+size>bytes.length)throw Error('Invalid workbook content.');
  let data=bytes.slice(start,start+size);
  if(method===8){if(typeof DecompressionStream==='undefined')throw Error('XLSX import is not supported in this browser. Try Chrome or Edge.');data=new Uint8Array(await new Response(new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer());}
  else if(method!==0)throw Error('Unsupported workbook compression.');
  out.set(name,dec.decode(data));
 }return out;
}
function readSheets(files){
 const book=xml(files.get('xl/workbook.xml')||''),rels=xml(files.get('xl/_rels/workbook.xml.rels')||''),strings=files.has('xl/sharedStrings.xml')?elements(xml(files.get('xl/sharedStrings.xml')),'si').map(x=>elements(x,'t').map(t=>t.textContent).join('')):[];
 const links=new Map(elements(rels,'Relationship').map(r=>[r.getAttribute('Id'),r.getAttribute('Target')]));
 const sheets={};
 for(const s of elements(book,'sheet')){
  const id=s.getAttribute('r:id')||s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id');
  const target=links.get(id);if(!target)continue;
  const path=target.startsWith('/')?target.slice(1):'xl/'+target.replace(/^\.\//,'');
  if(!files.has(path))continue;
  sheets[norm(s.getAttribute('name'))]=elements(xml(files.get(path)),'row').map(row=>{
   const values=[];
   for(const c of elements(row,'c')){
    const letters=(c.getAttribute('r')||'A').match(/^[A-Z]+/i)?.[0]||'A';
    let idx=0;for(const l of letters.toUpperCase())idx=idx*26+l.charCodeAt(0)-64;
    const t=c.getAttribute('t'),v=elements(c,'v')[0]?.textContent;
    values[idx-1]=t==='s'?strings[Number(v)]??'':t==='inlineStr'?elements(c,'t').map(e=>e.textContent).join(''):v??'';
   }return values;
  });
 }return sheets;
}
function sumColumn(rows,header){const i=rows.findIndex(r=>r.some(v=>norm(v)===header));if(i<0)return undefined;const col=rows[i].findIndex(v=>norm(v)===header);const nums=rows.slice(i+1).filter(r=>r[0]&&numeric(r[col])!==undefined).map(r=>numeric(r[col]));return nums.length?nums.reduce((a,b)=>a+b,0):undefined;}
function facts(sheets,filename){
 let d={},period='';
 const discovery=sheets.discovery||[],engagement=sheets.engagement||[],followers=sheets.followers||[],posts=sheets['top posts']||[];
 for(const r of discovery){
  const key=norm(r[0]),n=numeric(r[1]);
  if(key==='overall performance')period=String(r[1]||'');
  if(key==='impressions'&&n!==undefined)d.impressions=n;
  if(['members reached','people reached','unique impressions'].includes(key)&&n!==undefined)d.reach=n;
 }
 if(d.impressions===undefined)d.impressions=sumColumn(engagement,'impressions');
 d.engagements=sumColumn(engagement,'engagements');
 d.reactions=sumColumn(engagement,'reactions');
 d.comments=sumColumn(engagement,'comments');
 for(const r of followers)if(norm(r[0]).startsWith('total followers')){d.followers=numeric(r[1]);break}
 d.newFollowers=sumColumn(followers,'new followers');
 const i=posts.findIndex(r=>r.some(v=>norm(v)==='impressions'));
 if(i>=0){const col=posts[i].findIndex(v=>norm(v)==='impressions');let nums=posts.slice(i+1).map(r=>numeric(r[col])).filter(n=>n!==undefined);if(nums.length)d.top=Math.max(...nums)}
 const match=filename.match(/^AggregateAnalytics_(.+?)_(\d{4})-\d{2}-\d{2}_(\d{4})-\d{2}-\d{2}/i);
 if(match){d.name=match[1].replace(/_/g,' ').slice(0,42);d.year=Number(match[3]);}
 else {const years=period.match(/\b20\d{2}\b/g);if(years?.length)d.year=Number(years.at(-1))}
 return {data:Object.fromEntries(Object.entries(d).filter(([k,v])=>v!==undefined)),period};
}
window.linkedinWorkbook={unzip,readSheets,facts};
async function importFile(file){
 if(!file)return;
 const out=$('import-status');out.classList.remove('error');out.textContent='Reading your workbook locally…';
 try{
  const {data,period}=facts(readSheets(await unzip(file)),file.name);
  const metrics=Object.keys(data).filter(k=>!['name','year'].includes(k));
  if(!metrics.length)throw Error('No supported LinkedIn analytics found. Export your Creator Analytics XLSX file and try again.');
  window.clearImported();
  for(const key of ['impressions','growth','reach','outside','newFollowers','followers','engagements','reactions','comments','top','posts'])$(key).value='';
  for(const [k,v] of Object.entries(data))if($(k)){$(k).value=v;window.markImported(k,true);}
  document.getElementById('form').dispatchEvent(new Event('input',{bubbles:true}));
  out.textContent='Imported '+metrics.length+' metrics'+(period?' ('+period+')':'')+'. Green fields are filled automatically. Blank optional metrics are skipped in your animation.';
 }catch(err){out.classList.add('error');out.textContent='Unable to import: '+err.message;}
}
const area=$('import-area'), input=$('linkedin-file');
input.addEventListener('change',()=>{importFile(input.files[0]);input.value='';});
area.addEventListener('dragover',e=>{e.preventDefault();area.classList.add('dragging')});
area.addEventListener('dragleave',()=>area.classList.remove('dragging'));
area.addEventListener('drop',e=>{e.preventDefault();area.classList.remove('dragging');importFile(e.dataTransfer.files[0]);});
})();
