
const el=id=>document.getElementById(id),fmt=x=>Math.round(x).toLocaleString('id-ID'),rp=x=>'Rp '+fmt(x)
let data=[],shown=[],header,demo=false,filePagu={},format='template'
const natural=(a,b)=>String(a).localeCompare(String(b),'id',{numeric:true})
const JENIS={AO:'Operasi',AI:'Investasi'},PAGU_KEY='pagu-2027',PAGU_SIMULASI={AO:5e6,AI:25e6}
const LABELS=['Baris','Pekerjaan','Unit','Kategori','Jenis','Prioritas','Lokasi','ID Harga','Volume','Satuan','Anggaran']
const clean=x=>String(x??'').trim(),key=x=>clean(x).toUpperCase()
const PENAJAMAN='Penajaman',UNIT='UP3 JAYAPURA',PARTS=['MDU','ACC','Jasa']
const num=x=>{if(typeof x==='number')return x;let t=clean(x).replace(/\s/g,'');if(!t||t==='-')return 0;let n=Number(/^\d{1,3}(,\d{3}){2,}$/.test(t)?t.replace(/,/g,''):t.replace(/\./g,'').replace(',','.'));return Number.isNaN(n)?0:n}
const rows=(b,name)=>b.Sheets[name]?XLSX.utils.sheet_to_json(b.Sheets[name],{header:1,defval:'',range:0}):[]
// Spreadsheet Penajaman Usulan UIW: lembar Usulan AI dan Usulan AO, hanya baris UP3 Jayapura.
function loadPenajaman(b){
let issues=[],skip=0,out=[],cols=['ID USULAN','UNIT PENGUSUL','ULP / LOKASI','PRK','URAIAN PEKERJAAN','PRIORITAS USULAN','JUSTIFIKASI']
let spec={AI:{sheet:'Usulan AI',prk:'PRK (KKP)',vol:['VOL. PENAMBAHAN ASET','VOL. PEMELIHARAAN ASET'],cost:[['MDU'],['MATERIAL NON-MDU'],['JASA','TRANSPORTASI','SLO']]},AO:{sheet:'Usulan AO',prk:'PRK ACUAN ANGGARAN',vol:['VOLUME'],cost:[['TOTAL MATERIAL'],[],['TOTAL JASA']]}}
for(let [t,s] of Object.entries(spec)){
let a=rows(b,s.sheet),h=a.findIndex(r=>key(r[0])==='ID USULAN')
if(h<0)throw Error('Baris judul ID USULAN tidak ditemukan di lembar '+s.sheet+'.')
let head=a[h].map(key),at=c=>head.indexOf(c)
for(let c of [s.prk,...s.vol,...s.cost.flat(),'UNIT PENGUSUL','ULP / LOKASI','URAIAN PEKERJAAN','SATUAN','TOTAL USULAN','PRIORITAS USULAN'])if(at(c)<0)throw Error('Kolom '+c+' tidak ditemukan di lembar '+s.sheet+'.')
let get=(r,c)=>clean(r[at(c)])
a.slice(h+1).forEach((r,i)=>{
if(key(r[at('UNIT PENGUSUL')])!==UNIT||!get(r,'URAIAN PEKERJAAN'))return
let id=get(r,'ID USULAN')||s.sheet+' baris '+(h+i+2),total=num(r[at('TOTAL USULAN')]),z=s.cost.map(g=>g.reduce((n,c)=>n+num(r[at(c)]),0)),sum=z[0]+z[1]+z[2],prio=get(r,'PRIORITAS USULAN')
if(!total){skip++;issues.push(id+' dilewati • total usulan kosong');return}
if(Math.abs(sum-total)>10)issues.push(id+' tetap dihitung • komponen biaya '+rp(sum)+', kolom total '+rp(total))
if(!prio)issues.push(id+' tetap dihitung • prioritas kosong')
out.push([h+i+2,get(r,'URAIAN PEKERJAAN'),get(r,'ULP / LOKASI')||'(kosong)',get(r,s.prk)||'(kosong)',total,t,prio||'(kosong)',get(r,'ULP / LOKASI'),id,s.vol.map(c=>r[at(c)]).find(x=>clean(x))??'',get(r,'SATUAN'),...z,cols.map(c=>c==='PRK'?get(r,s.prk):at(c)<0?'':get(r,c))])})}
let ao=rows(b,'BASE & MONIT AO'),p=ao.findIndex(r=>key(r[3])==='PAGU OPTIMIS 2027'),line=p<0?null:ao.slice(p+1).find(r=>key(r[1])===UNIT)
return {out,issues,skip,cols,pagu:line&&num(line[3])?{AO:Math.round(num(line[3]))}:{}}}
function load(b,n,isDemo=false){
if(b.Sheets['Usulan AI']&&b.Sheets['Usulan AO']){
let p=loadPenajaman(b);if(!p.out.length)throw Error('Tidak ada usulan UP3 Jayapura di file ini.')
header=p.cols;data=p.out;filePagu=p.pagu;format=PENAJAMAN
show(n,p.issues,p.skip,isDemo,'Hanya UP3 Jayapura  •  Total diambil dari kolom TOTAL USULAN');return}
let read=name=>{if(!b.Sheets[name])throw Error('Lembar '+name+' tidak ditemukan.');return XLSX.utils.sheet_to_json(b.Sheets[name],{header:1,defval:'',range:0})}
let a=read('Usulan'),h=read('Harga Satuan'),catalog=read('Katalog AO'),prices=new Map(),issues=[],codes=new Map(catalog.slice(1).map(r=>[key(r[0]),key(r[1])]))
if(key(a[0][12])!=='ID HARGA'||key(h[0][3])!=='HARGA MDU'||key(a[0][6])!=='PEKERJAAN')throw Error('Periksa susunan kolom Template-Usulan-2027.xlsx.')
let valid=new Set(read('Panduan').slice(1).filter(r=>['AI','AO'].includes(key(r[0]))&&key(r[2])).map(r=>key(r[0])+'|'+key(r[2])))
if(!valid.size)throw Error('Daftar kategori pada Panduan kosong.')
header=a[0].slice(0,13);data=[]
h.slice(1).forEach((r,i)=>{let id=key(r[0]);if(!id){if(r.slice(1,6).some(x=>clean(x)))issues.push('Harga Satuan '+(i+2)+' • ID kosong');return}
let parts=r.slice(3,6);if(prices.has(id)||!key(r[2])||parts.length!==3||parts.some(x=>!Number.isInteger(x)||x<0)){prices.set(id,null);issues.push('Harga Satuan '+(i+2)+' • '+id+' ganda atau data harga tidak valid');return}prices.set(id,[key(r[2]),parts])})
let skip=0
a.slice(1).forEach((r,i)=>{if(!r.slice(2,13).some(x=>clean(x)))return
let [year,t,c,k,u,p,j,l,why,prk,v,s,id]=r.map(clean),price=prices.get(key(id)),err=[]
if(year!=='2027'||!['AO','AI'].includes(key(t)))err.push('tahun atau jenis')
if(!valid.has(key(t)+'|'+key(c)))err.push('kategori tidak sesuai dengan Jenis '+t)
if(!j||!u||!c||!/^P[123]$/i.test(p))err.push('pekerjaan, unit, kategori atau prioritas')
if(typeof r[10]!=='number'||r[10]<=0)err.push('volume')
if(!price)err.push('ID Harga '+(id||'kosong')+' tidak tersedia atau tidak valid')
else if(price[0]!==key(s))err.push('satuan berbeda')
if(err.length){skip++;issues.push('Usulan '+(i+2)+' dilewati • '+err.join(', '));return}
if(key(t)==='AO'&&(!k||codes.get(key(k))!==key(c)))issues.push('Usulan '+(i+2)+' tetap dihitung • periksa kode dan kategori AO')
let z=price[1].map(x=>r[10]*x);data.push([i+2,j,u,c,z.reduce((a,b)=>a+b,0),key(t),key(p),l,id,r[10],s,...z,r.slice(0,13)])})
filePagu={};format='template';show(n,issues,skip,isDemo,'Volume × (MDU + ACC + jasa)')}
function show(n,issues,skip,isDemo,rule){
for(let [id,i,label] of [['type',5,'jenis'],['prio',6,'prioritas'],['u',2,'unit'],['c',3,'kategori']])el(id).replaceChildren(new Option('Semua '+label,''),...Array.from(new Set(data.map(r=>r[i]))).sort(natural).map(x=>new Option(x,x)))
el('name').textContent=n;el('note').textContent=data.length+' usulan dihitung  •  '+skip+' dilewati  •  '+rule
el('issues').hidden=!issues.length;el('bad').textContent=issues.length+' catatan pemeriksaan';el('errors').textContent=issues.join('\n')
demo=isDemo;drawPagu();for(let id of ['locs','prios'])el(id).closest('section').hidden=format===PENAJAMAN;el('app').hidden=false;el('start').hidden=true;el('msg').textContent='';reset()}
// Pagu: pada data simulasi dipakai pagu fiktif, bukan pagu yang disimpan pengguna.
function readPagu(){if(demo)return PAGU_SIMULASI;try{return {...filePagu,...JSON.parse(localStorage.getItem(PAGU_KEY))}}catch{return {...filePagu}}}
function drawPagu(){
let pagu=readPagu(),box=el('pagucards');box.replaceChildren()
el('setpagu').hidden=demo
for(let [t,name] of Object.entries(JENIS)){
let total=data.filter(r=>r[5]===t).reduce((s,r)=>s+r[4],0),limit=pagu[t],d=document.createElement('div')
d.className='pagu';d.innerHTML='<span></span><b></b><div class=meter><i></i><em></em></div><p></p>'
d.querySelector('span').textContent=t+' • '+name;d.querySelector('b').textContent=rp(total)
let note=d.querySelector('p'),meter=d.querySelector('.meter')
if(!limit){meter.hidden=true;note.textContent='Pagu belum diisi'}
else{
let max=Math.max(total,limit)*1.05,over=total>limit
meter.querySelector('i').className=t;meter.querySelector('i').style.width=total/max*100+'%';meter.querySelector('em').style.left=limit/max*100+'%'
note.textContent=(total===limit?'Sama dengan pagu ':(over?'▲ Lebih ':'Sisa ')+rp(Math.abs(total-limit))+' dari pagu ')+(demo?'fiktif ':limit===filePagu[t]?'optimis di spreadsheet ':'')+rp(limit)+' (garis tegak)'
note.classList.toggle('over',over)}
el('pagu'+t).value=!demo&&limit?fmt(limit):'';box.append(d)}}
function bars(){
for(let [id,k] of [['units',2],['cats',3],['locs',7],['prios',6]]){
let g=new Map(),box=el(id);box.replaceChildren()
for(let r of shown){let name=r[k]||'(kosong)',v=g.get(name)||{AO:0,AI:0};v[r[5]]+=r[4];g.set(name,v)}
let list=[...g].map(([name,v])=>[name,v,v.AO+v.AI]).sort((a,b)=>id==='prios'?natural(a[0],b[0]):b[2]-a[2]),max=Math.max(1,...list.map(x=>x[2]))
for(let [name,v,sum] of list){
let d=document.createElement('div');d.innerHTML='<div class=pair><span></span><strong></strong></div><div class=bar></div>'
d.querySelector('span').textContent=name;d.querySelector('strong').textContent=rp(sum)
for(let t of Object.keys(JENIS))if(v[t]){let i=document.createElement('i');i.className=t;i.style.width=v[t]/max*100+'%';d.querySelector('.bar').append(i)}
if(v.AO&&v.AI){let p=document.createElement('small');p.className='split';p.textContent='AO '+rp(v.AO)+' • AI '+rp(v.AI);d.append(p)}
box.append(d)}}}
function reset(){for(let id of ['type','prio','u','c','q'])el(id).value='';categories()}
function draw(){shown=data.filter(r=>(!el('type').value||r[5]===el('type').value)&&(!el('prio').value||r[6]===el('prio').value)&&(!el('u').value||el('u').value===r[2])&&(!el('c').value||el('c').value===r[3])&&r[1].toLowerCase().includes(el('q').value.toLowerCase())).sort((a,b)=>b[4]-a[4]);let sum=shown.reduce((s,r)=>s+r[4],0);el('total').textContent=shown.length?rp(sum):'—';el('count').textContent=fmt(shown.length);el('avg').textContent=shown.length?rp(sum/shown.length):'—';el('parts').textContent=(format===PENAJAMAN?['MDU','Non-MDU','Jasa, transportasi, SLO']:PARTS).map((n,i)=>n+'   '+rp(shown.reduce((a,r)=>a+r[11+i],0))).join('　 •　 ');el('save').disabled=!shown.length;
bars();el('body').replaceChildren();for(let r of shown.slice(0,500)){let tr=el('body').insertRow();[...r.slice(0,4),...r.slice(5,11),fmt(r[4])].forEach((x,i)=>{let td=tr.insertCell();td.textContent=x;td.dataset.label=LABELS[i]})}el('footer').textContent=shown.length>500?'Menampilkan 500 nilai terbesar. Unduh untuk seluruh hasil.':shown.length?'Diurutkan dari nilai terbesar. Nomor baris mengacu pada lembar sumber.':'Tidak ada data yang sesuai. Periksa filter dan kolom.'}

el('sync').onsubmit=async e=>{
e.preventDefault();let status=el('status'),dl=el('dl'),url=new URL(el('url').value),m=url.pathname.match(/^\/spreadsheets\/(?:u\/\d+\/)?d\/([a-zA-Z0-9_-]{10,})(?:\/|$)/)
dl.hidden=true
if(url.origin!=='https://docs.google.com'||!m){status.textContent='Gunakan tautan standar Google Sheets dari menu Bagikan.';return}
let link='https://docs.google.com/spreadsheets/d/'+m[1]+'/export?format=xlsx'
dl.href=link;status.textContent='Mengambil data…'
for(let id of ['go','url','file','demo'])el(id).disabled=true
try{
let res=await fetch(link,{credentials:'omit',cache:'no-store',referrerPolicy:'no-referrer',signal:AbortSignal.timeout(25000)})
if(!res.ok)throw Error()
let buf=await res.arrayBuffer()
if(new Uint8Array(buf)[0]!==80)throw Error()
load(XLSX.read(buf),'Google Sheets • '+m[1].slice(-6)+' • '+new Date().toLocaleString('id-ID'))
status.textContent='Data berhasil diperbarui. Klik Perbarui data lagi setelah mengedit spreadsheet.'
}catch(ex){dl.hidden=false;status.textContent='Pembaruan gagal. Periksa izin baca dan empat lembar template. Jika browser memblokir akses, unduh Excel lalu buka file tersebut. Data sebelumnya tetap ditampilkan bila tersedia.'}
finally{for(let id of ['go','url','file','demo'])el(id).disabled=false}
}
el('url').oninput=()=>{el('status').textContent='';el('dl').hidden=true}
el('file').onchange=async e=>{let f=e.target.files[0];if(!f)return;el('status').textContent='';el('dl').hidden=true;try{load(XLSX.read(await f.arrayBuffer()),f.name)}catch(err){el('msg').textContent='Gagal membaca file. '+err.message;el('app').hidden=true;el('start').hidden=false}e.target.value=''}
el('demo').onclick=async()=>{
 try{const response=await fetch('./Contoh-Simulasi.xlsx');if(!response.ok)throw Error();load(XLSX.read(await response.arrayBuffer()),'SIMULASI • Data fiktif',true);el('status').textContent='';el('dl').hidden=true}
 catch{el('msg').textContent='Pilih Buka Excel lalu buka Contoh-Simulasi.xlsx dari paket.'}
}
for(let id of ['prio','u','c','q'])el(id).oninput=draw;
function categories(){let t=el('type').value;el('c').replaceChildren(new Option('Semua kategori',''),...Array.from(new Set(data.filter(r=>!t||r[5]===t).map(r=>r[3]))).sort().map(x=>new Option(x,x)));draw()}
el('type').oninput=categories;el('reset').onclick=reset
el('save').onclick=()=>{let b=XLSX.utils.book_new();XLSX.utils.book_append_sheet(b,XLSX.utils.aoa_to_sheet([['Baris',...header,...(format===PENAJAMAN?['MDU','Non-MDU','Jasa, transportasi, SLO']:['Total MDU','Total ACC','Total jasa']),'Anggaran (Rp)'],...shown.map(r=>[r[0],...r[14],...r.slice(11,14),r[4]])]),'Rincian');XLSX.writeFile(b,'Rincian-Usulan-2027.xlsx')}
el('paguform').onsubmit=e=>{
e.preventDefault();let pagu={},msg=el('pagumsg')
for(let t of Object.keys(JENIS)){
let v=clean(el('pagu'+t).value);if(!v)continue
if(!/^(\d+|\d{1,3}(\.\d{3})+)$/.test(v)){msg.textContent='Pagu '+t+' harus rupiah bulat, misalnya 5.000.000.000.';return}
pagu[t]=Number(v.replace(/\./g,''))}
try{localStorage.setItem(PAGU_KEY,JSON.stringify(pagu));msg.textContent='Pagu disimpan.';drawPagu()}
catch{msg.textContent='Browser ini tidak mengizinkan penyimpanan. Pagu tidak disimpan.'}}
