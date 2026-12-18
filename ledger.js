'use strict';
function csvRows(s){
 const sep=(s.split(/\r?\n/).find(l=>l.includes("금액"))||'').includes('\t')?'\t':',';
 let a=[],row=[],v='',q=false;
 for(let i=0;i<s.length;i++){
  const c=s[i];
  if(c==='"'){if(q&&s[i+1]==='"'){v+='"';i++}else q=!q}
  else if(!q&&(c===sep||c==='\n'||c==='\r')){
   row.push(v); v='';
   if(c!==sep){a.push(row);row=[];if(c==='\r'&&s[i+1]==='\n')i++}
   if(row.length>250||a.length>30000)throw Error('한 번에 3만 행, 250열까지 읽을 수 있어요.')
  }else v+=c
 }
 if(q)throw Error('CSV에 닫히지 않은 따옴표가 있어요.')
 if(row.length||v)a.push([...row,v]);return a
}
function ledgerRows(rows){
 let map,all=[],skip=0,other=0,dates=new Set();
 for(const row of rows){
  if(!map){
   const names=row.map(x=>String(x).replace(/[\s\uFEFF]/g,''));
   const col=(...a)=>names.findIndex(n=>a.includes(n));
   const d=col('날짜','일자','거래일자','거래일','거래날짜'),k=col('구분','타입','유형','거래유형','수입/지출','입출금구분'),g=col('대분류','분류','카테고리','항목'),v=col('금액','거래금액','금액(원)');
   if([d,k,g,v].every(x=>x>=0))map={width:row.length,d,k,g,v,u:col('화폐','통화')};
   continue
  }
  if(row.length>map.width&&row.slice(map.width).some(v=>String(v??'').trim())){skip++;continue}
  const val=i=>String(row[i]??'').trim();
  let {d,k,g,v,u}=map;
  if(!(val(k)||val(d)||val(v)))continue;
  let date=val(d);
  if(/^\d{5}(\.\d+)?$/.test(date))date=new Date((Math.floor(+date)-25569)*86400000).toISOString().slice(0,10);
  const m=date.match(/^(\d{4})[./-]\s*(\d{1,2})[./-]\s*(\d{1,2})(?:$|[. T])/);
  const iso=m&&[m[1],m[2].padStart(2,'0'),m[3].padStart(2,'0')].join('-');
  if(!iso||isNaN(Date.parse(iso))||new Date(iso).toISOString().slice(0,10)!==iso){skip++;continue}
  dates.add(iso.slice(0,7));
  if(!/^(지출|출금|소비)$/.test(val(k))){other++;continue}
  let raw=val(v).replace(/^₩/,'').replace(/\s*원$/,'');
  const amount=Math.abs(Number(raw.replaceAll(',',''))),group=val(g)||'미분류';
  if(!/^[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.0+)?$/.test(raw)||!Number.isSafeInteger(amount)||amount<1||amount>9999999999||!/^(KRW|원|₩|대한민국원)?$/i.test(val(u))||group.length>80||/이체|환급|취소|환불|저축/.test(group)){skip++;continue}
  all.push({month:iso.slice(0,7),group,amount})
 }
 if(!map)return null;
 if(!all.length)throw Error('반영할 원화 지출이 없어요. 날짜·타입·금액과 통화를 확인하세요.')
 let months=[...dates].sort(),groups=[...new Set(all.map(x=>x.group))].sort();
 if(months.length>120||groups.length>200)throw Error('기간을 10년 이내로 줄이고 대분류를 200개 이하로 정리해 주세요.')
 return {months,groups,all,skip,other}
}
function average(data,months,groups){
 let sums=new Map(),sum=0,n=0;
 for(const t of data.all)if(months.has(t.month)){
  sums.set(t.group,(sums.get(t.group)||0)+t.amount);
  if(groups.has(t.group)){sum+=t.amount;n++}
 }
 return {sums,n,amount:months.size?Math.round(sum/months.size):0}
}
async function workbook(buffer){
 const bytes=new Uint8Array(buffer),view=new DataView(buffer),utf=new TextDecoder();
 const word=i=>view.getUint16(i,true),num=i=>view.getUint32(i,true);
 let end=bytes.length-22;
 while(end>=0&&end>=bytes.length-65557&&num(end)!==0x06054b50)end--;
 if(end<0||num(end)!==0x06054b50||word(end+10)>1500)throw Error('일반 XLSX 파일로 다시 저장하거나 CSV를 선택해 주세요.')
 const parts=new Map();
 for(let i=0,p=num(end+16);i<word(end+10);i++){
  if(num(p)!==0x02014b50)throw Error('엑셀 파일을 확인하세요.')
  const key=utf.decode(bytes.subarray(p+46,p+46+word(p+28)));
  if(/^xl\/(sharedStrings|worksheets\/sheet\d+)\.xml$/.test(key)){
   const f=num(p+42),start=f+30+word(f+26)+word(f+28);
   parts.set(key,{zip:word(p+10),raw:bytes.subarray(start,start+num(p+20))})
  }
  p+=46+word(p+28)+word(p+30)+word(p+32)
 }
 let limit=18*1024*1024;
 const nodes=(x,tag)=>Array.from(x.getElementsByTagNameNS('*',tag));
 async function read(key){
  const {zip,raw}=parts.get(key);
  let stream=new Blob([raw]).stream();
  if(zip===8)stream=stream.pipeThrough(new DecompressionStream('deflate-raw'));
  else if(zip!==0)throw Error('이 압축 형식은 CSV로 바꿔 주세요.')
  const reader=stream.getReader(),txt=new TextDecoder();
  let xml='';
  while(true){
   const {done,value}=await reader.read();if(done)break;
   limit-=value.byteLength;if(limit<0){reader.cancel();throw Error('시트가 너무 커요. 거래내역만 CSV로 저장해 주세요.')}
   xml+=txt.decode(value,{stream:true})
  }
  xml+=txt.decode();
  if(/<!DOCTYPE|<!ENTITY/i.test(xml))throw Error('지원하지 않는 XML 형식이에요.')
  const doc=new DOMParser().parseFromString(xml,'application/xml');
  if(nodes(doc,'parsererror').length)throw Error('읽을 수 없는 시트예요.')
  return doc
 }
 const shared=parts.has('xl/sharedStrings.xml')?nodes(await read('xl/sharedStrings.xml'),'si').map(x=>x.textContent):[];
 for(const key of parts.keys())if(key.startsWith('xl/worksheets/')){
  const doc=await read(key),rows=nodes(doc,'row');if(rows.length>30000)throw Error('3만 행 이내로 나눠 주세요.')
  const parsed=rows.map(r=>{
   const a=[];
   for(const cell of nodes(r,'c')){
    const ref=(cell.getAttribute('r')||'').match(/^[A-Z]{1,3}/);
    let idx=ref?[...ref[0]].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0)-1:a.length;
    if(idx>=250)continue;
    const kind=cell.getAttribute('t'),v=nodes(cell,'v')[0]?.textContent??'';
    a[idx]=kind==='s'?shared[Number(v)]??'':kind==='inlineStr'?cell.textContent:v
   }
   return a
  });
  const data=ledgerRows(parsed);if(data)return data
 }
 return null
}
(()=>{
const modal=el('importer'),note=el('importNote'),pv=el('previewLedger'),file=el('ledgerFile'),value=el('meanValue'),apply=el('useMean');
let data,ticket=0;
function reset(){
 ticket++;pv.hidden=true;note.textContent='';el('meanErr').textContent='';value.value='';data=null;
 for(const id of ['monthList','groupList','mean'])el(id).replaceChildren()
}
modal.onclose=()=>{reset();file.value=''};
for(const id of ['ledgerStart','ledgerEdit'])el(id).onclick=()=>{modal.showModal();modal.scrollTop=0};
function list(id,items,test){
 const box=el(id);
 for(const item of items){
  const label=document.createElement('label'),cb=document.createElement('input');cb.type='checkbox';cb.checked=test(item);cb.value=item;cb.onchange=update;
  label.append(cb,document.createTextNode(item),document.createElement('b'));box.append(label)
 }
}
const selection=id=>new Set([...el(id).querySelectorAll('input:checked')].map(n=>n.value));
function update(){
 const ms=selection('monthList'),gs=selection('groupList'),stat=average(data,ms,gs);
 for(const row of el('groupList').children)row.lastElementChild.textContent=won(stat.sums.get(row.firstChild.value)||0);
 el('mean').textContent=stat.n?ms.size+'개월 · 선택 지출 '+stat.n+'건 · 월평균 '+won(stat.amount):'기간과 지출 분류를 선택해 주세요.';
 value.value=stat.n?stat.amount:'';apply.disabled=!stat.n;el('meanErr').textContent=''
}
function show(res,demo=false){
 if(!res)throw Error('필요한 열을 찾지 못했어요. 날짜, 타입, 대분류, 금액이 있는 거래내역을 선택해 주세요.');
 data=res;
 note.textContent=(demo?'가상 예시 · ':'')+'원화 지출 '+data.all.length+'건 · 지출 외 '+data.other+'건 제외 · 기타 제외 '+data.skip+'건'+(data.months.length<3?' · 한 달 전체가 맞는지 확인하세요.':'');
 list('monthList',data.months,x=>demo?x!=='2026-09':data.months.length<3||x!==data.months[0]&&x!==data.months.at(-1));
 list('groupList',data.groups,x=>demo?['식비','교통비'].includes(x):/식비|교통|생활|통신|카페|장보기|마트/.test(x)&&!/월세|등록금|일회성|응시료/.test(x));
 pv.hidden=false;update()
}

const sampleBytes=Uint8Array.from(atob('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'),c=>c.charCodeAt(0));
const sampleBlob=new Blob([sampleBytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
el('sampleLink').href=URL.createObjectURL(sampleBlob);
el('tryFile').onclick=async()=>{
 reset();file.value='';const id=ticket;
 note.textContent='가상 가계부를 읽고 있어요…';
 try{const res=await workbook(await sampleBlob.arrayBuffer());if(ticket===id)show(res,true)}
 catch(e){if(ticket===id)note.textContent='예시를 읽지 못했어요. 최신 Chrome 또는 Edge에서 시도해 주세요.'}
};
file.onchange=async()=>{
 reset();const f=file.files[0],id=ticket;if(!f)return;
 try{
  if(!f.size||f.size>5242880||!(/\.(csv|xlsx)$/i.test(f.name)))throw Error('5MB 이내의 CSV 또는 XLSX를 선택해 주세요.');
  note.textContent='이 기기에서 읽는 중…';
  let b=await f.arrayBuffer(),res;
  if(/\.csv$/i.test(f.name)){
   let s;try{s=new TextDecoder('utf-8',{fatal:true}).decode(b)}catch{s=new TextDecoder('euc-kr').decode(b)}
   res=ledgerRows(csvRows(s))
  }else res=await workbook(b);
  if(ticket===id)show(res,b.byteLength===sampleBytes.length&&new Uint8Array(b).every((v,i)=>v===sampleBytes[i]))
 }catch(e){if(ticket===id){note.textContent=e.constructor===Error?e.message:'파일을 읽지 못했어요. 거래내역을 CSV로 저장한 뒤 다시 시도해 주세요.';file.value=''}}
};
apply.onclick=()=>{
 if(!/^\d{1,10}$/.test(value.value)||!value.validity.valid){el('meanErr').textContent='1~9,999,999,999원 정수로 입력하세요.';return}
 const n=value.value;modal.close();if(!el('editor').open)edit();
 const field=el('form').elements.cost;field.value=n;field.focus();field.select();
 el('error').textContent='월 생활비를 바꿨어요. 매월 출금일과 중복 지출을 확인한 뒤 예보 다시 보기를 눌러 주세요.'
};
const cal=el('calendarBox'),name=el('calName');
let start,end;
el('calendarBtn').onclick=()=>{
 const target=calculate(projection(),'shift',0,0,{d:p.start,amount:0})[2].filter(e=>e.x<0)[el('goal').selectedIndex];
 if(!target||errorForComparison())return;
 start=target.d.replaceAll('-','');end=date(day(target.d)+1).replaceAll('-','');
 el('calSummary').textContent=target.d+' · '+target.name+' (종일)';name.value='납부 일정 확인';cal.showModal()
};
const title=()=>name.value.trim()||'납부 일정 확인';
el('googleDraft').onclick=()=>{
 const url=new URL('https://calendar.google.com/calendar/render');
 url.search=new URLSearchParams({action:'TEMPLATE',text:title(),dates:start+'/'+end});
 window.open(url.href,'_blank','noopener,noreferrer')
};
el('saveIcs').onclick=()=>{
 const text=title().replace(/[\\;,]/g,m=>'\\'+m).replace(/[\r\n]/g,' ');
 let label='SUMMARY:',line=8;
 for(const c of text){const len=new TextEncoder().encode(c).length;if(line+len>73){label+='\r\n ';line=1}label+=c;line+=len}
 const stamp=new Date().toISOString().replace(/[-:]/g,'').split('.')[0]+'Z';
 const content=['BEGIN:VCALENDAR','VERSION:2.0','PRODID:-//Tungjang//Plan//KO','BEGIN:VEVENT','UID:'+crypto.randomUUID()+'@tungjang','DTSTAMP:'+stamp,'DTSTART;VALUE=DATE:'+start,'DTEND;VALUE=DATE:'+end,label,'END:VEVENT','END:VCALENDAR',''].join('\r\n');
 const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([content],{type:'text/calendar;charset=utf-8'}));a.download='tungjang-'+start+'.ics';a.click();setTimeout(()=>URL.revokeObjectURL(a.href),30000)
}
})();
function calendarRows(text,start,end){
 if(!text.includes('BEGIN:VCALENDAR'))throw Error('캘린더에서 내보낸 ICS 파일을 선택하세요.');
 const lines=text.replace(/\r?\n[ \t]/g,'').split(/\r?\n/),items=[],seen=new Set();
 let one=null,skip=0;
 for(const l of lines){
  if(l==='BEGIN:VEVENT'){one={};continue}
  if(!one)continue;
  if(l==='END:VEVENT'){
   const o=one;one=null;
   const m=o.d?.match(/^(\d{4})(\d{2})(\d{2})(?:T(\d{2})(\d{2})(\d{2})(Z)?)?$/);
   if(o.bad||!m){skip++;continue}
   let d=m[1]+'-'+m[2]+'-'+m[3];
   if(isNaN(Date.parse(d))||new Date(d).toISOString().slice(0,10)!==d){skip++;continue}
   if(m[4]){
    if(+m[4]>23||+m[5]>59||+m[6]>59){skip++;continue}
    if(m[7]||o.utc)d=new Date(Date.parse(d)+(+m[4]+9)*3600000).toISOString().slice(0,10)
   }
   const name=(o.name||'일정').trim(),key=d+' '+name;
   if(!name||d<start||d>end||seen.has(key)){skip++;continue}
   seen.add(key);items.push({d,name});continue
  }
  const pos=l.indexOf(':'),h=l.slice(0,pos),k=h.split(';')[0],v=l.slice(pos+1);
  if(k==='DTSTART'){
   one.d=v;const zone=h.match(/TZID="?([^";]+)/)?.[1];
   if(zone&&!['Asia/Seoul','UTC','Etc/UTC'].includes(zone))one.bad=true;
   one.utc=zone==='UTC'||zone==='Etc/UTC'
  }
  if(k==='SUMMARY')one.name=v.replace(/\\[nN]/g,' ').replace(/\\([,;\\])/g,'$1');
  if(['RRULE','RDATE','RECURRENCE-ID'].includes(k)||k==='STATUS'&&v==='CANCELLED')one.bad=true
 }
 if(items.length>500)throw Error('계획 기간을 줄여 500건 이하로 선택하세요.');
 return {skip,items:items.sort((a,b)=>a.d.localeCompare(b.d))}
}
(()=>{
 const box=el('icsBox'),pick=el('icsPick'),note=el('icsNote'),file=el('icsFile'),btn=el('icsAdd');
 let items=[],rev=0;
 const clear=()=>{rev++;items=[];pick.replaceChildren();note.textContent='';btn.disabled=pick.disabled=true};
 box.onclose=()=>{clear();file.value=''};
 el('icsOpen').onclick=()=>{clear();box.showModal()};
 file.onchange=async()=>{
  clear();const id=rev,f=file.files[0];if(!f)return;
  try{
   const {start,end}=el('form').elements;
   if(!start.value||!end.value||start.value>end.value)throw Error('내 조건에서 시작일과 종료일을 먼저 확인하세요.');
   if(f.size>5242880||!f.name.toLowerCase().endsWith('.ics'))throw Error('5MB 이하의 ICS 파일을 선택하세요.');
   const data=calendarRows(await f.text(),start.value,end.value);if(id!==rev)return;
   items=data.items;
   items.forEach((x,i)=>pick.add(new Option(x.d+' · '+x.name,i)));
   note.textContent='계획 기간 내 '+items.length+'건 · 기간 밖, 중복, 반복 등 '+data.skip+'건 제외';
   btn.disabled=pick.disabled=!items.length
  }catch(e){if(id===rev)note.textContent=e.message}
 };
 btn.onclick=()=>{
  const x=items[pick.selectedIndex];if(!x)return;
  const entries=el('entries'),kind=el('icsKind').value,short=x.name.slice(0,24);
  if(entries.children.length>=100){note.textContent='한 계획에 최대 100건까지 등록할 수 있어요.';return}
  for(const row of entries.children){
   const inputs=row.querySelectorAll('input');
   if(inputs[0].value===short&&inputs[1].value===x.d){note.textContent='같은 날짜와 이름이 이미 있어요.';return}
  }
  add([kind,short,x.d,'']);box.close();el('error').textContent='가져온 일정의 제목(최대 24자)을 확인하고 금액을 입력하세요.';
  entries.lastElementChild.querySelector('[name=amount]').focus()
 }
})();
