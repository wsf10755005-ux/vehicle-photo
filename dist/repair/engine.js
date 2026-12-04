/* 少甫維修版：訂購單讀取、原檔名解析、完整三階段分表及保留範本的Word輸出。 */
(function(g){
'use strict';
const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main', R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const stages=['前','中','後'], normal=s=>String(s??'').normalize('NFKC').replace(/[‐‑‒–—−﹣－]/g,'-');
const cat=id=>id<=243||id===459?'工時':'零件';
const uniq=a=>[...new Set(a)], sorted=a=>uniq(a).sort((x,y)=>x-y), key=a=>JSON.stringify(a);
const xml=s=>{if(/<!DOCTYPE/i.test(s))throw Error('文件含不支援的DOCTYPE');const d=new DOMParser().parseFromString(s,'application/xml');if(d.querySelector('parsererror'))throw Error('文件XML格式錯誤');return d;};
const str=d=>new XMLSerializer().serializeToString(d), els=(p,ns,n)=>[...p.getElementsByTagNameNS(ns,n)];
const children=(p,n)=>[...p.children].filter(x=>x.namespaceURI===W&&x.localName===n);
const attr=(n,a)=>n?.getAttributeNS(W,a), text=c=>els(c,W,'t').map(n=>n.textContent).join('');
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&apos;'}[c]));
function node(d,n,attributes={}){const e=d.createElementNS(W,'w:'+n);for(const [k,v]of Object.entries(attributes))e.setAttributeNS(W,'w:'+k,String(v));return e;}
function props(p){let pr=children(p,'pPr')[0];if(!pr){pr=node(p.ownerDocument,'pPr');p.prepend(pr);}return pr;}
function setCell(c,s){const d=c.ownerDocument;for(const n of [...c.children])if(n.localName!=='tcPr')n.remove();const p=node(d,'p'),r=node(d,'r'),t=node(d,'t');t.textContent=String(s??'');r.append(t);p.append(r);c.append(p);return p;}
function grid(row){const cells=[];for(const c of children(row,'tc')){const span=Number(attr(els(c,W,'gridSpan')[0],'val')||1);for(let i=0;i<span;i++)cells.push(c);}return cells;}
function splitSections(s){let depth=0,start=0,out=[];for(let i=0;i<s.length;i++){if(s[i]==='(')depth++;if(s[i]===')')depth--;if(depth<0)throw Error('括號不成對');if('、,，'.includes(s[i])&&depth===0){out.push(s.slice(start,i).trim());start=i+1;}}if(depth)throw Error('括號不成對');out.push(s.slice(start).trim());if(out.some(x=>!x))throw Error('項次清單有空白');return out;}
function expand(s,depth=0){if(depth>6)throw Error('括號太多層');return splitSections(s).flatMap(part=>{const pos=part.indexOf('(');if(pos<0)return [part];let n=1,end=pos+1;while(n&&end<part.length){if(part[end]==='(')n++;if(part[end]===')')n--;end++;}return expand(part.slice(pos+1,end-1),depth+1).flatMap(choice=>expand(part.slice(0,pos)+' '+choice+' '+part.slice(end),depth+1));});}
function parseFilename(filename,plate){
 let stem=normal(filename.replace(/\.[^.]+$/,'')),m=stem.match(/^(.*?)維\s*修\s*([前中後])\s*(?:[-_ ]*\(?([0-9]+)\)?)?$/)||stem.match(/^(.+?)([前中後])\s*(?:[-_ ]*\(?([0-9]+)\)?)?$/);
 if(!m||/維\s*修\s*[前中後]/.test(m[1]))throw Error('請在檔名標示一個前、中或後');
 let prefix=m[1].trim().replace(/^軍\s*K\s*[- ]?/i,'');const full=prefix.match(/^(\d{5})(?!\d)/),short=prefix.match(/^(\d{3})\s*[-_]\s*(.+)$/);
 if(full){if(full[1]!==plate)throw Error('照片車號與目前車號不同');prefix=prefix.slice(full[0].length);}else if(short){if(short[1]!==plate.slice(-3))throw Error('照片末三碼與目前車號不同');prefix=short[2];}
 prefix=prefix.replace(/^[\s_-]+|[\s_-]+$/g,'');
 if(!/^[0-9\s、,，_\-/+()]+$/.test(prefix)){
  if(!prefix||/維\s*修|(?<![A-Za-z0-9])\d+(?![A-Za-z0-9])/.test(prefix)||!/[A-Za-z\u3400-\u9fff]/.test(prefix))throw Error('無法確認項次或名稱');
  return {members:[],name:prefix,stage:m[2],sequence:Number(m[3]||0)};
 }
 let members=expand(prefix).map(s=>{const tokens=s.trim().split(/[\s_\-/+]+/);if(tokens.some(t=>!/^\d+$/.test(t)))throw Error('項次格式不明');const ids=sorted(tokens.map(Number));if(ids.some(id=>id<1||id>459)||ids.length>18)throw Error('項次須為1至459，每組最多18筆');return ids;});
 const anchor=members.find(a=>a.length>1)||[];
 if(members.length>1)members=members.map(a=>a.length===1?sorted([...a,...anchor.filter(id=>cat(id)!==cat(a[0]))]):a);
 members=[...new Map(members.map(a=>[key(a),a])).values()];return {members,name:'',stage:m[2],sequence:Number(m[3]||0)};
}
function atoms(members){return [...new Map(members.flatMap(ids=>{const labor=ids.filter(i=>cat(i)==='工時'),parts=ids.filter(i=>cat(i)==='零件');return labor.length&&parts.length&&(labor.length===1||parts.length===1)?labor.flatMap(w=>parts.map(p=>sorted([w,p]))):[ids];}).map(a=>[key(a),a])).values()];}
function plan(photos,items){
 const lookup=new Map(items.map(i=>[i.id,i])),assignments=new Map(),names=new Map();
 for(const item of items){const aa=item.name?[['name',item.name]]:atoms(item.members||[]);for(const a of aa){const k=key(a);if(!assignments.has(k))assignments.set(k,{ids:a,stages:Object.fromEntries(stages.map(s=>[s,new Map()]))});}}
 for(const p of photos){const item=lookup.get(p.itemId);if(!item)continue;const source=(p.filename||p.name||'')+':'+p.sha256;
  const aa=item.name?[['name',item.name]]:atoms(item.members||[]);
  for(const a of aa){const k=key(a);if(!assignments.has(k))assignments.set(k,{ids:a,stages:Object.fromEntries(stages.map(s=>[s,new Map()]))});assignments.get(k).stages[p.stage]?.set(source,p);}
 }
 const classes=new Map();for(const [k,a]of assignments){const signature=a.ids[0]==='name'||!stages.every(s=>a.stages[s].size)?k:JSON.stringify(stages.map(s=>[...a.stages[s].keys()].sort()));if(!classes.has(signature))classes.set(signature,[]);classes.get(signature).push(a);}
 let groups=[...classes.values()].map(list=>({ids:list[0].ids[0]==='name'?list[0].ids:sorted(list.flatMap(a=>a.ids)),stages:list[0].stages,atoms:list}));
 const counts=new Map();groups.forEach(a=>counts.set(key(a.ids),(counts.get(key(a.ids))||0)+1));
 groups=groups.flatMap(a=>counts.get(key(a.ids))>1?a.atoms.map(b=>({...b})):a);
 return groups.sort((a,b)=>a.ids[0]==='name'?(b.ids[0]==='name'?String(a.ids[1]).localeCompare(b.ids[1]):1):b.ids[0]==='name'?-1:Number(a.ids[0])-Number(b.ids[0])||key(a.ids).localeCompare(key(b.ids)));
}
async function safeZip(bytes){if(bytes.byteLength>35*1024*1024)throw Error('檔案超過35MB');const z=await JSZip.loadAsync(bytes);const entries=Object.values(z.files);if(entries.length>4000||entries.reduce((s,f)=>s+(f._data?.uncompressedSize||0),0)>180*1024*1024)throw Error('文件解壓縮後太大');return z;}
async function readOrders(bytes){
 const z=await safeZip(bytes),wb=xml(await z.file('xl/workbook.xml').async('string')),rels=xml(await z.file('xl/_rels/workbook.xml.rels').async('string'));
 const sheet=[...wb.getElementsByTagName('sheet')].find(n=>n.getAttribute('name')==='訂購明細');if(!sheet)throw Error('Excel缺少「訂購明細」工作表');
 const rid=sheet.getAttributeNS(R,'id'),rel=[...rels.getElementsByTagName('Relationship')].find(n=>n.getAttribute('Id')===rid);if(!rel)throw Error('找不到Excel工作表');
 let target=rel.getAttribute('Target');target=target.startsWith('/')?target.slice(1):'xl/'+target;target=target.replace(/\/\.\//g,'/');
 const ss=z.file('xl/sharedStrings.xml')?xml(await z.file('xl/sharedStrings.xml').async('string')):null;
 const strings=ss?[...ss.getElementsByTagName('si')].map(si=>[...si.getElementsByTagName('t')].map(t=>t.textContent).join('')):[];
 const data=xml(await z.file(target).async('string')),records=[],seen=new Set();
 for(const row of data.getElementsByTagName('row')){if(Number(row.getAttribute('r'))<6)continue;const vals={};for(const c of row.getElementsByTagName('c')){const col=c.getAttribute('r').replace(/\d+$/,''),v=c.getElementsByTagName('v')[0]?.textContent||'';vals[col]=c.getAttribute('t')==='s'?strings[Number(v)]||'':c.getAttribute('t')==='inlineStr'?[...c.getElementsByTagName('t')].map(n=>n.textContent).join(''):v;}
  if(!vals.A)continue;const id=Number(vals.A);if(!Number.isInteger(id)||id<1||id>459)throw Error('此版本只支援項次1至459');if(seen.has(id))throw Error('Excel項次重複：'+id);seen.add(id);
  const quantity=vals.D!==undefined&&vals.D!==''&&Number.isFinite(Number(vals.D))&&Number(vals.D)>=0?String(Number(vals.D)):'';
  const matches=[...(vals.C||'').matchAll(/(?:原[主王]約)?附件\s*([23])\s*項次\s*(\d+)\s*項/g)].map(m=>`(原主約附件${m[1]}項次${m[2]}項)`);
  records.push({id,name:vals.B||'',detail:vals.C||'',quantity,unit:vals.E||'',category:cat(id),contract:uniq(matches).length===1?matches[0]:''});
 }
 if(!records.length)throw Error('訂購明細第6列起沒有資料');return records;
}
function csvRows(s){const rows=[],row=[];let value='',quote=false;for(let i=0;i<s.length;i++){const c=s[i];if(c==='"'){if(quote&&s[i+1]==='"'){value+='"';i++;}else quote=!quote;}else if((c===','||c==='\n'||c==='\r')&&!quote){row.push(value);value='';if(c!==','){if(c==='\r'&&s[i+1]==='\n')i++;rows.push(row.splice(0));}}else value+=c;}row.push(value);if(row.some(Boolean))rows.push(row);if(quote)throw Error('補充資料CSV引號不成對');return rows;}
function applyOverrides(records,csv,plate){const rows=csvRows(csv.replace(/^\uFEFF/,'')),headers=rows.shift()||[];const result=records.map(x=>({...x}));for(const row of rows){const r=Object.fromEntries(headers.map((h,i)=>[h.trim(),row[i]?.trim()||'']));if(!normal(r.車牌號碼).endsWith(plate))continue;const found=result.find(x=>x.id===Number(r.訂購單項次));if(found)for(const [from,to]of [['分類','category'],['名稱','name'],['合約項次','contract']])if(r[from]&&(from!=='分類'||['工時','零件'].includes(r[from])))found[to]=r[from];}return result;}
async function inspectTemplate(bytes){const z=await safeZip(bytes),d=xml(await z.file('word/document.xml').async('string')),tables=els(d,W,'tbl');if(tables.length!==1||els(d,W,'drawing').length||els(d,W,'pict').length)throw Error('請使用單張表格、尚未貼照片的空白範本');const rows=children(tables[0],'tr');for(const label of ['分類','工時','零件','維修前','維修中','維修後'])if(!rows.some(r=>text(grid(r)[0]).trim()===label))throw Error('範本缺少「'+label+'」列');if(rows.length<10||grid(rows[1]).length<6)throw Error('範本結構與原版不同');return true;}
function missing(groups){return groups.flatMap(a=>stages.filter(s=>!a.stages[s].size).map(s=>(a.ids[0]==='name'?a.ids[1]:a.ids.join('＋'))+' 維修'+s));}
async function missingExcel(groups){const values=missing(groups);if(!values.length)values.push('無缺漏照片');const z=new JSZip();z.file('[Content_Types].xml','<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');z.file('_rels/.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');z.file('xl/workbook.xml','<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="'+R+'"><sheets><sheet name="缺照片清單" sheetId="1" r:id="rId1"/></sheets></workbook>');z.file('xl/_rels/workbook.xml.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>');let rows='';for(let start=0;start<values.length;start+=26){const n=start/26+1;rows+=`<row r="${n}">`+values.slice(start,start+26).map((s,i)=>`<c r="${String.fromCharCode(65+i)}${n}" t="inlineStr"><is><t>${esc(s)}</t></is></c>`).join('')+'</row>';}z.file('xl/worksheets/sheet1.xml','<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'+rows+'</sheetData></worksheet>');return z.generateAsync({type:'uint8array',compression:'DEFLATE'});}
async function buildReport(bytes,vehicle,photos,catalog){
 await inspectTemplate(bytes);const z=await safeZip(bytes),d=xml(await z.file('word/document.xml').async('string')),body=els(d,W,'body')[0],clean=els(d,W,'tbl')[0].cloneNode(true),section=children(body,'sectPr')[0]?.cloneNode(true);body.replaceChildren();
 const rels=xml(await z.file('word/_rels/document.xml.rels').async('string')),ct=xml(await z.file('[Content_Types].xml').async('string'));let serial=1;const used=new Set([...rels.documentElement.children].map(n=>n.getAttribute('Id'))),media=new Map();
 if(![...ct.documentElement.children].some(n=>n.getAttribute('Extension')==='jpg')){const n=ct.createElementNS(ct.documentElement.namespaceURI,'Default');n.setAttribute('Extension','jpg');n.setAttribute('ContentType','image/jpeg');ct.documentElement.append(n);}
 let groups=plan(photos,vehicle.items);const warnings=[];if(!groups.length)groups=[{ids:['name','尚未提供照片'],stages:Object.fromEntries(stages.map(s=>[s,new Map()]))}];const records=new Map(catalog.map(r=>[r.id,r]));let pages=0;
 for(const group of groups){const rowsData=group.ids[0]==='name'?[{category:'零件',name:group.ids[1],quantity:'',unit:'',contract:'',id:''}]:group.ids.map(id=>{const found=records.get(id);if(!found)warnings.push('訂購單缺少項次'+id);else if(!found.name||found.quantity===''||!found.contract)warnings.push('項次'+id+'資料不完整，請核對訂購單');return found||{id,category:cat(id),name:'',quantity:'',unit:'',contract:''};}).sort((a,b)=>(a.category==='工時'?0:1)-(b.category==='工時'?0:1)||a.id-b.id);
  const count=Math.max(1,...stages.map(s=>Math.ceil(group.stages[s].size/2)));for(let page=0;page<count;page++){
   if(pages++){const p=node(d,'p'),r=node(d,'r');r.append(node(d,'br',{type:'page'}));p.append(r);body.append(p);}const table=clean.cloneNode(true),rows=children(table,'tr');
   setCell(grid(rows[1])[1],vehicle.metadata.plate);setCell(grid(rows[1])[5],vehicle.metadata.chassis);setCell(grid(rows[2])[1],vehicle.metadata.equipment);setCell(grid(rows[2])[5],rowsData.filter(r=>r.category==='工時').map(r=>r.name).join('、'));
   const header=rows.find(r=>text(grid(r)[0]).trim()==='分類'),labor=rows.find(r=>text(grid(r)[0]).trim()==='工時'),part=rows.find(r=>text(grid(r)[0]).trim()==='零件');let anchor=header;
   for(const data of rowsData){const row=(data.category==='工時'?labor:part).cloneNode(true),cells=grid(row);for(const [i,value]of [[0,data.category],[1,data.id],[2,String(data.quantity??'')+(/^(公升|L)$/i.test(String(data.unit).trim())?'L':'')],[3,data.name],[5,data.contract]])setCell(cells[i],value);anchor.after(row);anchor=row;}labor.remove();part.remove();rows.filter(r=>text(grid(r)[0]).includes('自行增加')).forEach(r=>r.remove());
   for(const row of children(table,'tr')){const cells=grid(row),label=text(cells[0]).trim();if(!/^維修[前中後]$/.test(label))continue;const stage=label.slice(-1),p=setCell(cells.at(-1),''),list=[...group.stages[stage].values()].sort((a,b)=>(a.sequence||0)-(b.sequence||0)||(a.filename||a.name||'').localeCompare(b.filename||b.name||'')),slice=list.slice(page*2,page*2+2);
    const rowPr=children(row,'trPr')[0]||node(d,'trPr');if(!rowPr.parentNode)row.prepend(rowPr);for(const h of children(rowPr,'trHeight'))h.remove();rowPr.append(node(d,'trHeight',{val:3572,hRule:'atLeast'}));
    if(!slice.length){setCell(cells.at(-1),list.length?'本續頁無此階段照片':'未提供照片');continue;}
    for(const photo of slice){let relId=media.get(photo.sha256);if(!relId){do{relId='repairImg'+serial++;}while(used.has(relId));used.add(relId);const filename='repair_'+relId+'.jpg';z.file('word/media/'+filename,photo.data);const rel=rels.createElementNS(rels.documentElement.namespaceURI,'Relationship');rel.setAttribute('Id',relId);rel.setAttribute('Type',R+'/image');rel.setAttribute('Target','media/'+filename);rels.documentElement.append(rel);media.set(photo.sha256,relId);}
     const cx=Math.round((slice.length===2?7.4:7.73)*360000),cy=2088000,id=100000+serial++;
     const drawing=xml(`<w:r xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="維修照片${id}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="photo.jpg"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${relId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`).documentElement;p.append(d.importNode(drawing,true));
    }
   }body.append(table);
  }
 }
 body.append(node(d,'p'));if(section)body.append(section);
 for(const p of els(d,W,'p')){const pr=props(p);for(const n of children(pr,'jc'))n.remove();pr.append(node(d,'jc',{val:els(p,W,'drawing').length?'left':'center'}));for(const n of children(pr,'spacing'))n.remove();pr.append(node(d,'spacing',{before:0,after:0,line:240,lineRule:'auto'}));}
 for(const run of els(d,W,'r')){let pr=children(run,'rPr')[0];if(!pr){pr=node(d,'rPr');run.prepend(pr);}for(const n of [...pr.children])if(['rFonts','sz','szCs'].includes(n.localName))n.remove();pr.append(node(d,'rFonts',{ascii:'標楷體',hAnsi:'標楷體',eastAsia:'標楷體',cs:'標楷體'}),node(d,'sz',{val:24}),node(d,'szCs',{val:24}));}
 for(const row of els(d,W,'tr')){let pr=children(row,'trPr')[0];if(!pr){pr=node(d,'trPr');row.prepend(pr);}pr.append(node(d,'cantSplit'));}
 z.file('word/document.xml',str(d));z.file('word/_rels/document.xml.rels',str(rels));z.file('[Content_Types].xml',str(ct));return {bytes:await z.generateAsync({type:'uint8array',compression:'DEFLATE'}),groups,warnings,pages};
}
g.RepairEngine={parseFilename,atoms,plan,readOrders,applyOverrides,inspectTemplate,missing,missingExcel,buildReport,cat};
})(window);
