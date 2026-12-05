// ส่วนการทำงานและสร้าง Excel ไม่จำเป็นต้องแก้เมื่อปรับข้อความหรือสี
function el(t,props={},txt){const e=document.createElement(t);Object.assign(e,props);if(txt!==undefined)e.textContent=txt;return e;}
function renderField(x){const wrap=el('div',{className:'field'+(x.type==='textarea'?' wide':'')});if(x.type==='radio'){const fs=el('fieldset');fs.append(el('legend',{},x.label));for(const [v,l] of x.options){const label=el('label');label.append(el('input',{type:'radio',name:x.id,value:v}),document.createTextNode(l));fs.append(label);}wrap.append(fs);return wrap;}const label=el('label',{htmlFor:x.id},x.label+(x.required?' *':''));let input;if(x.type==='select'){input=el('select',{id:x.id,name:x.id});input.append(el('option',{value:''},'— ไม่ได้บันทึก / ยังไม่เลือก —'));for(const [v,l] of x.options)input.append(el('option',{value:v},l));}else{input=el(x.type==='textarea'?'textarea':'input',{id:x.id,name:x.id,...(x.type==='textarea'?{}:{type:x.type})});for(const k of ['min','max','required','maxLength'])if(x[k]!==undefined)input[k]=x[k];if(x.type==='number')input.step=x.step||'any';}if(x.type==='checkbox'){const select=el('select',{id:x.id,name:x.id});for(const [v,l]of [['','— ไม่ได้บันทึก —'],['1','มี / เลือก'],['0','ไม่มี / ไม่เลือก']])select.append(el('option',{value:v},l));input=select;}wrap.append(label,input);return wrap;}
sections.forEach((s,i)=>{const sec=el('section',{id:'s'+(i+1)});const h=el('h2');h.append(el('span',{},'ส่วนที่ '+(i+1)),document.createTextNode(s.title));sec.append(h);if(s.hint)sec.append(el('p',{className:'hint'},s.hint));if(i===2){const sc=el('div',{className:'scroll'}),t=el('table'),head=el('tr');for(const v of ['ช่วงเวลา','SBP (mmHg)','DBP (mmHg)','PR (ครั้ง/นาที)','AFIB (%)'])head.append(el('th',{},v));const thead=el('thead');thead.append(head);t.append(thead);const tb=el('tbody');for(const a of averages){const row=el('tr');row.append(el('th',{},a.label));for(const x of a.items){const cell=el('td'),ff=renderField(x),input=ff.querySelector('input');input.setAttribute('aria-label',x.label);cell.append(input);row.append(cell);}tb.append(row);}t.append(tb);sc.append(t);sec.append(sc);}const grid=el('div',{className:'grid'});if(i===4){
const changes=s.items.filter(x=>['change_lifestyle','earlier_appointment','increase_med','reduce_med','stop_med','start_med','switch_med'].includes(x.id));
const sources=s.items.filter(x=>x.id.startsWith('source_'));
grid.append(renderField(s.items.find(x=>x.id==='treatment_plan')));
function group(title,items){const box=el('fieldset',{className:'field-group wide'});box.append(el('legend',{},title));const inside=el('div',{className:'grid'});items.forEach(x=>inside.append(renderField(x)));box.append(inside);grid.append(box);}
group('ประเภทการปรับ',changes);group('แหล่งตรวจสอบ',sources);
group('การบันทึกและตรวจทาน',s.items.filter(x=>['recorder','recorder_date','reviewer','reviewer_date'].includes(x.id)));
}else{s.items.forEach(x=>{const field=renderField(x);if(x.id==='afib_category')field.className+=' wide';grid.append(field);});}sec.append(grid);if(s.after)sec.append(el('p',{className:'hint'},s.after));if(i===2)sec.append(el('p',{className:'hint'},'BP load: เอกสารต้นฉบับระบุ ≥135/85 ทั้ง Day และ Night กรุณาคัดลอกค่าตามรายงาน; ไม่คำนวณเกณฑ์ใหม่'));document.getElementById('sections').append(sec);});
const form=document.getElementById('crf'),status=document.getElementById('status');let dirty=false;form.addEventListener('input',()=>{dirty=true;status.textContent='';});form.addEventListener('change',()=>{dirty=true;});window.addEventListener('beforeunload',e=>{if(dirty){e.preventDefault();e.returnValue='';}});
function values(){const fd=new FormData(form);return fields.map(x=>{const v=fd.get(x.id);return v===null||v===''?'':x.type==='number'?Number(v):v;});}
function consistency(){const fd=new FormData(form),get=k=>fd.get(k);const errors=[];for(const [n,c,t] of [['successful_pct','success_category',80],['sbp_dip_pct','sbp_dip_category',10],['dbp_dip_pct','dbp_dip_category',10]])if(get(n)!==''&&get(c)!==null&&get(c)!==String(Number(get(n))>=t?1:0))errors.push('ตัวเลขและหมวดสรุปไม่สอดคล้องกัน: '+fields.find(x=>x.id===n).label);if(get('eligible')==='0'&&!get('exclusion_reason').trim())errors.push('กรุณาระบุเหตุผลที่ไม่เข้าเกณฑ์');if(get('source_line_oa')==='1'&&get('service_period')==='0')errors.push('LINE OA ใช้เฉพาะช่วงหลังพัฒนา');return errors;}
// Minimal OOXML workbook, ZIP STORE. No network or third-party runtime dependencies.
const enc=new TextEncoder();function xml(s){return String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g,'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&apos;'}[c]));}function col(n){let s='';for(n++;n;n=Math.floor((n-1)/26))s=String.fromCharCode(65+(n-1)%26)+s;return s;}
function sheet(rows){return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'+rows.map((r,i)=>'<row r="'+(i+1)+'">'+r.map((v,j)=>typeof v==='number'?'<c r="'+col(j)+(i+1)+'"><v>'+v+'</v></c>':'<c r="'+col(j)+(i+1)+'" t="inlineStr"><is><t xml:space="preserve">'+xml(v)+'</t></is></c>').join('')+'</row>').join('')+'</sheetData></worksheet>';}
function crc32(data){let c=0xffffffff;for(const b of data){c^=b;for(let k=0;k<8;k++)c=(c>>>1)^((c&1)?0xedb88320:0);}return (c^0xffffffff)>>>0;}
function zip(files){const chunks=[],central=[];let offset=0,centralSize=0;function block(size){const b=new Uint8Array(size);return [b,new DataView(b.buffer)];}for(const [name,body]of Object.entries(files)){const n=enc.encode(name),d=enc.encode(body),crc=crc32(d);const [h,v]=block(30);v.setUint32(0,0x04034b50,true);v.setUint16(4,20,true);v.setUint32(14,crc,true);v.setUint32(18,d.length,true);v.setUint32(22,d.length,true);v.setUint16(26,n.length,true);chunks.push(h,n,d);const [c,w]=block(46);w.setUint32(0,0x02014b50,true);w.setUint16(4,20,true);w.setUint16(6,20,true);w.setUint32(16,crc,true);w.setUint32(20,d.length,true);w.setUint32(24,d.length,true);w.setUint16(28,n.length,true);w.setUint32(42,offset,true);central.push(c,n);centralSize+=46+n.length;offset+=30+n.length+d.length;}const [end,e]=block(22);e.setUint32(0,0x06054b50,true);e.setUint16(8,Object.keys(files).length,true);e.setUint16(10,Object.keys(files).length,true);e.setUint32(12,centralSize,true);e.setUint32(16,offset,true);return new Blob([...chunks,...central,end],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});}
function workbook(rows){const names=['Data','Codebook','Readme'],ns='http://schemas.openxmlformats.org/package/2006/relationships',rels='http://schemas.openxmlformats.org/officeDocument/2006/relationships';const files={'[Content_Types].xml':'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'+names.map((_,i)=>'<Override PartName="/xl/worksheets/sheet'+(i+1)+'.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join('')+'</Types>','_rels/.rels':'<?xml version="1.0"?><Relationships xmlns="'+ns+'"><Relationship Id="rId1" Type="'+rels+'/officeDocument" Target="xl/workbook.xml"/></Relationships>','xl/workbook.xml':'<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="'+rels+'"><sheets>'+names.map((n,i)=>'<sheet name="'+n+'" sheetId="'+(i+1)+'" r:id="rId'+(i+1)+'"/>').join('')+'</sheets></workbook>','xl/_rels/workbook.xml.rels':'<?xml version="1.0"?><Relationships xmlns="'+ns+'">'+names.map((_,i)=>'<Relationship Id="rId'+(i+1)+'" Type="'+rels+'/worksheet" Target="worksheets/sheet'+(i+1)+'.xml"/>').join('')+'</Relationships>'};files['xl/worksheets/sheet1.xml']=sheet([fields.map(x=>x.id),...rows]);files['xl/worksheets/sheet2.xml']=sheet([['variable','label','type','coding'],...fields.map(x=>[x.id,x.label,x.type,x.options.length?x.options.map(([v,l])=>v+'='+l).join('; '):x.type==='checkbox'?'1=มี/เลือก; 0=ไม่มี/ไม่เลือก; blank=ไม่ได้บันทึก':x.type==='date'?'YYYY-MM-DD (ค.ศ.); blank=ไม่ได้บันทึก':'blank=ไม่ได้บันทึก'])]);files['xl/worksheets/sheet3.xml']=sheet([['CRF ABPM','v1.0'],['โครงสร้าง','Data: 1 แถวต่อราย; Codebook: คำอธิบายตัวแปร'],['วันที่','YYYY-MM-DD ค.ศ.'],['ค่าว่าง','ไม่มีบันทึก; ไม่เท่ากับ 0'],['ความเป็นส่วนตัว','สร้างไฟล์บนเครื่อง ไม่ส่งข้อมูลแบบฟอร์มไปยังเซิร์ฟเวอร์'],['การจำแนกผล','คัดลอกจาก comment; ไม่วินิจฉัยอัตโนมัติ'],['BP load','ต้นฉบับระบุ ≥135/85 ทั้ง Day และ Night; คัดลอกค่าจากรายงาน'],['AFIB','คัดลอกหมวดจากต้นฉบับ; ไม่คำนวณหมวดอัตโนมัติ'],['ชื่อเรื่อง','ผลลัพธ์ของการพัฒนาระบบบริการตรวจวัดความดันโลหิตตลอด 24 ชั่วโมงแบบพยาบาลเป็นผู้นำ โรงพยาบาลศรีนครินทร์: การศึกษาย้อนหลังเปรียบเทียบก่อนและหลังการพัฒนาระบบ']]);return zip(files);}
let saving = false;
let lastSaved = null;
function message(text, error = false) {
  status.classList.toggle('error', error);
  status.textContent = text;
}
function busy(value) {
  saving = value;
  document.querySelectorAll('button').forEach(button => { button.disabled = value; });
}
for (const [id, existing] of [['create-file', false], ['open-file', true]]) {
  document.getElementById(id).addEventListener('click', async () => {
    if (saving) return;
    busy(true);
    try {
      const count = await selectDataFile(existing);
      lastSaved = null;
      document.getElementById('file-status').textContent = 'เลือก ABPM_data.xlsx แล้ว · มีข้อมูล ' + count + ' ราย';
      message('พร้อมบันทึกต่อแถวถัดไปในไฟล์ที่เลือก');
    } catch (error) {
      if (error.name !== 'AbortError') message(error.message, true);
    } finally { busy(false); }
  });
}
form.addEventListener('submit', async e => {
  e.preventDefault();
  if (saving) return;
  const errs = consistency();
  if (errs.length) { message(errs.join(' • '), true); return; }
  if (!dataFileHandle) { message('กรุณาสร้างหรือเลือกไฟล์ ABPM_data.xlsx ก่อนบันทึก', true); return; }
  const data = values(), signature = JSON.stringify(data);
  if (signature === lastSaved) { message('ข้อมูลชุดนี้บันทึกแล้ว กรุณากดเริ่มรายใหม่', true); return; }
  busy(true);
  try {
    if (await dataFileHandle.requestPermission({ mode: 'readwrite' }) !== 'granted') throw new Error('ไม่ได้รับสิทธิ์เขียนไฟล์ ข้อมูลในแบบฟอร์มยังอยู่');
    const append = async () => {
      const file = await dataFileHandle.getFile();
      const rows = await readWorkbookRows(file, fields.map(x => x.id));
      const blob = workbook([...rows, data]);
      const latest = await dataFileHandle.getFile();
      if (latest.size !== file.size || latest.lastModified !== file.lastModified) throw new Error('ไฟล์ถูกแก้ไขระหว่างบันทึก กรุณาลองใหม่');
      const stream = await dataFileHandle.createWritable();
      try { await stream.write(blob); await stream.close(); }
      catch (error) { try { await stream.abort(); } catch (_) {} throw error; }
      lastSaved = signature;
      if (JSON.stringify(values()) === signature) dirty = false;
      document.getElementById('file-status').textContent = 'ABPM_data.xlsx · มีข้อมูล ' + (rows.length + 1) + ' ราย';
      message('บันทึกลง ABPM_data.xlsx แล้ว · แถว Excel ที่ ' + (rows.length + 2) + ' · พร้อมเริ่มรายใหม่');
    };
    if (navigator.locks) await navigator.locks.request('abpm-data-file-write', append);
    else await append();
  } catch (error) { message('บันทึกไม่สำเร็จ: ' + error.message + ' · ข้อมูลยังอยู่ในแบบฟอร์ม', true); }
  finally { busy(false); }
});
document.getElementById('clear').addEventListener('click', () => {
  if (saving) return;
  if (dirty && !confirm('ข้อมูลที่แก้ไขยังไม่ได้บันทึก ต้องการล้างเพื่อเริ่มรายใหม่หรือไม่?')) return;
  form.reset(); dirty = false; lastSaved = null;
  message('ล้างแบบฟอร์มแล้ว ข้อมูลในไฟล์เดิมยังอยู่ พร้อมเริ่มรายใหม่');
  document.getElementById('study_id').focus();
});
