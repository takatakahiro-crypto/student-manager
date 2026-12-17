'use strict';
// Read XLSX locally; no third-party library, no external upload during parsing.
async function readStudentXlsx(file, template, rawWorkbook=false) {
  const fail = () => { throw new Error('Excel の形式を確認してください。'); };
  if (file.size > 20*1024*1024) throw Error('20MB以下のExcelを選択してください。');
  const bytes = new Uint8Array(await file.arrayBuffer()), d = new DataView(bytes.buffer);
  const u16 = n => d.getUint16(n,true), u32 = n => d.getUint32(n,true), decoder = new TextDecoder();
  let e = bytes.length - 22;
  while(e >= Math.max(0,bytes.length-65557) && u32(e)!==0x06054b50) e--;
  if(e<0 || e<bytes.length-65557 || u16(e+4)!==0 || u16(e+6)!==0) fail();
  const entries = new Map(); let p = u32(e+16);
  for(let i=0;i<u16(e+10);i++){
    if(u32(p)!==0x02014b50)fail();
    const n=u16(p+28), extra=u16(p+30), comment=u16(p+32);
    const name=decoder.decode(bytes.subarray(p+46,p+46+n));
    entries.set(name,{flags:u16(p+8),method:u16(p+10),compressed:u32(p+20),size:u32(p+24),offset:u32(p+42)});
    p+=46+n+extra+comment;
  }
  async function xml(name, optional=false){
    const z=entries.get(name); if(!z){if(optional)return null;fail();}
    if(z.flags&1 || z.size>30*1024*1024 || u32(z.offset)!==0x04034b50)fail();
    const start=z.offset+30+u16(z.offset+26)+u16(z.offset+28), chunk=bytes.subarray(start,start+z.compressed);
    let out;
    if(z.method===0)out=chunk;
    else if(z.method===8){
      let stream;try{stream=new Blob([chunk]).stream().pipeThrough(new DecompressionStream('deflate-raw'));}catch{throw Error('この端末ではExcel取込に対応していません。PCのChromeでお試しください。');}
      const reader=stream.getReader(), parts=[];let total=0;
      try{while(true){const {done,value}=await reader.read();if(done)break;total+=value.length;if(total>z.size||total>30*1024*1024)fail();parts.push(value);}}finally{await reader.cancel().catch(()=>{});}
      out=new Uint8Array(total);let at=0;for(const part of parts){out.set(part,at);at+=part.length;}
    }else fail();
    if(out.length!==z.size)fail();
    const text=decoder.decode(out);if(/<!DOCTYPE|<!ENTITY/i.test(text))fail();
    const doc=new DOMParser().parseFromString(text,'application/xml');if(doc.getElementsByTagName('parsererror').length)fail();return doc;
  }
  const all=(node,name)=>Array.from(node?.getElementsByTagNameNS('*',name)||[]), children=(node,name)=>Array.from(node?.children||[]).filter(x=>x.localName===name);
  const rich=node=>all(node,'t').filter(x=>x.parentElement?.localName!=='rPh').map(x=>x.textContent).join('');
  const workbook=await xml('xl/workbook.xml'), rels=await xml('xl/_rels/workbook.xml.rels'), strings=await xml('xl/sharedStrings.xml',true), styles=await xml('xl/styles.xml',true);
  const shared=all(strings,'si').map(rich), custom=new Map(all(styles,'numFmt').map(x=>[Number(x.getAttribute('numFmtId')),x.getAttribute('formatCode')]));
  const formats=children(all(styles,'cellXfs')[0],'xf').map(x=>Number(x.getAttribute('numFmtId')));
  const date1904=['1','true'].includes(all(workbook,'workbookPr')[0]?.getAttribute('date1904'));
  function formatNumber(raw, style){
    const id=formats[Number(style||0)]||0, fmt=custom.get(id)||'';
    if(/^\d+$/.test(raw)&&fmt.includes('####\\-####')){
      if(raw.length<=8)return raw.padStart(8,'0').replace(/(\d{4})(\d{4})/,'$1-$2');
      return '(00) '+raw.slice(0,-4)+'-'+raw.slice(-4);
    }
    const clean=fmt.replace(/"[^"]*"|\\./g,'');
    if((id>=14&&id<=17)||(/[yd]/i.test(clean)&&/[my]/i.test(clean))){
      const n=Number(raw);if(!Number.isFinite(n)||n<0||n>2958465)return raw;
      const dt=new Date((date1904?Date.UTC(1904,0,1):Date.UTC(1899,11,n<60?31:30))+Math.floor(n)*86400000);
      const y=dt.getUTCFullYear(),m=dt.getUTCMonth()+1,day=dt.getUTCDate();
      if(fmt.includes('年'))return `${y}年${m}月`+(/d/i.test(clean)?`${day}日`:'');
      if(!/d/i.test(clean)&&fmt)return `${y}/${m}`;
      return `${y}/${String(m).padStart(2,'0')}/${String(day).padStart(2,'0')}`;
    }
    return raw;
  }
  function value(c){const t=c.getAttribute('t'),raw=children(c,'v')[0]?.textContent??'';if(t==='inlineStr')return rich(children(c,'is')[0]);if(t==='s'){if(!/^\d+$/.test(raw)||shared[Number(raw)]===undefined)fail();return shared[Number(raw)];}if(t==='e')return raw;if(t==='b')return raw==='1'?'TRUE':'FALSE';return (!t||t==='n')&&raw!==''?formatNumber(raw,c.getAttribute('s')):raw;}
  function idx(s){let n=0;for(const ch of s)n=n*26+ch.charCodeAt(0)-64;return n-1;}
  const out=rawWorkbook?{}:structuredClone(template); let found=new Set();
  for(const sheet of all(workbook,'sheet')){
    const name=sheet.getAttribute('name').trim(),key=name==='全員リスト'?'main':/^2019\s*[-–—〜～]\s*2020$/.test(name)?'archive':null;
    if(!rawWorkbook&&!key)continue;if(!rawWorkbook){if(found.has(key))fail();found.add(key);}
    const rid=sheet.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id')||sheet.getAttribute('r:id');
    const rel=all(rels,'Relationship').find(x=>x.getAttribute('Id')===rid);if(!rel||rel.getAttribute('TargetMode')==='External')fail();
    let target=rel.getAttribute('Target');if(!target)fail();target=target.startsWith('/')?target.slice(1):'xl/'+target;
    const doc=await xml(target), headers=rawWorkbook?null:template[key].headers;let columns=null, rows=[];
    for(const row of all(doc,'row')){
      const values=new Map();let last=-1;
      for(const c of children(row,'c')){const letters=/^([A-Z]+)\d+$/.exec(c.getAttribute('r')||'');last=letters?idx(letters[1]):last+1;if(last>16383)fail();values.set(last,value(c));}
      if(rawWorkbook){rows.push({number:Number(row.getAttribute('r')),values:Object.fromEntries(values)});continue;}
      if(!columns){const labels=new Map([...values].map(([i,v])=>[v.trim(),i]));if(headers.every(h=>labels.has(h)))columns=headers.map(h=>labels.get(h));continue;}
      const r=columns.map(i=>values.get(i)||'');if(r[2].trim())rows.push(r);
      else if(r.some(v=>v.trim()))throw Error(`${name}: 学生名が空欄の行があります。Excelを確認してください。`);
    }
    if(rawWorkbook){Object.defineProperty(out,name,{value:rows,enumerable:true});continue;}
    if(!columns)throw Error(`${name}: 必要な見出しが見つかりません。`);
    out[key].rows=rows;
  }
  if(rawWorkbook)return out;
  if(!found.has('main')||!found.has('archive'))throw Error('「全員リスト」と「2019-2020」の2シートが必要です。');
  return out;
}
const excelButton=document.getElementById('excelimport'),excelFile=document.getElementById('excelfile');
excelButton.onclick=()=>excelFile.click();
excelFile.onchange=async()=>{
  const file=excelFile.files[0];excelFile.value='';if(!file)return;
  if(!session){toast('ログインが必要です');return;}
  const originalSession=session.uid;excelButton.disabled=true;
  try{
    const imported=await readStudentXlsx(file,initial);
    if(!valid(imported))throw Error('データ形式が正しくありません。');
    await queue;
    if(!session||session.uid!==originalSession||dirty||conflict)throw Error('未保存の変更があります。保存状態をご確認ください。');
    const m=imported.main.rows.length,a=imported.archive.rows.length,c=imported.main.rows.filter(r=>r[0]==='現在').length;
    if(!confirm(`Excel取込：全員 ${m} 件 / 現在 ${c} 件 / アーカイブ ${a} 件\n学生一覧・アーカイブのみ置き換えます（学費データは保持）。必要なバックアップは保存済みですか？`))return;
    data=carryProfiles({...data,main:imported.main,archive:imported.archive});save();switchView('main');await queue;
  }catch(e){toast(e instanceof Error?e.message:'Excel取込に失敗しました。');}finally{excelButton.disabled=false;}
};
