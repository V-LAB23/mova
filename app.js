'use strict'
const $=id=>document.getElementById(id), esc=s=>String(s??'').replace(/[&<>"']/g,c=>'&#'+c.charCodeAt(0)+';'),now=()=>new Date().toLocaleDateString('sv-SE',{timeZone:'Asia/Jakarta'}),pad=n=>String(n).padStart(2,'0'),fmt=d=>new Date(d+'T12:00').toLocaleDateString('id-ID',{day:'numeric',month:'short',year:'numeric'})
const groups=['KPKP2','Perekonomian','LHK & ESDM','TU','Pimpinan','Anonymous'], units=['Kelautan dan Perikanan','Pertanian dan Peternakan','Ketahanan Pangan','Ekonomi Makro','Perindustrian dan Perdagangan, Koperasi dan UKM','Penanaman Modal, Pariwisata dan Ekonomi Kreatif','Lingkungan Hidup dan Kehutanan','Energi dan Sumber Daya Mineral','Tata Usaha','Tanpa subbag'],parentOf=[0,0,0,1,1,1,2,2,3,5],statuses=['Menunggu paraf','SPT terbit','Terealisasi','Batal']
const opts=arr=>arr.map((v,i)=>'<option value="'+i+'">'+esc(v)+'</option>').join(''),online=!!config.url, key='mova-local-v1',box=$('box'), tabs=[...document.querySelectorAll('nav button')]
let staffCode=''
if(online){
 const fragment=new URLSearchParams(location.hash.slice(1))
 staffCode=fragment.get('akses')||localStorage.getItem('mova.staff.'+config.url)||''
 if(fragment.has('akses')){
 history.replaceState(null,'',location.pathname+location.search)
 localStorage.removeItem('mova.staff.'+config.url)
 }
}
let db,tab=0,filtered=[],token='',timer,busy=false,epoch=0
function toast(s){clearTimeout(timer);$('toast').textContent=s;timer=setTimeout(()=>$('toast').textContent='',4200)}
function modal(title,html){box.innerHTML='<button class="close" onclick="box.close()" aria-label="Tutup">×</button><h2>'+esc(title)+'</h2>'+html+'<div id="warn" role="alert"></div>';if(!box.open)box.showModal();box.scrollTop=0}
function error(e){if(box.open&&$('warn'))$('warn').textContent=e.message;else toast(e.message)}
const who=id=>db.people.find(p=>p.id===id),nameOf=id=>id==="anonymous"?"Anonymous":who(id)?.nama||'—',range=t=>fmt(t.start)+(t.start===t.end?'':' – '+fmt(t.end)),badge=t=>'<span class="badge s'+statuses.indexOf(t.status)+'">'+esc(t.status)+'</span>',active=t=>t.status!=='Batal'
function demo(){
 const people=Array.from({length:46},(_,i)=>{let unit=[3,9,14,18,23,28,32,37,41].filter(n=>i+1>=n).length-1;let group=i<2?4:i<16?0:i<30?1:i<40?2:3
 return {id:'d'+i,nama:['Aji Pratama','Rini Kusuma','Dian Putri','Yoga Aditya','Maya Laras','Dimas Wira','Ayu Sekar','Budi Utomo','Raka Satria','Lia Puspita','Bayu Saputra','Ratna Sari'][i]||'Pegawai '+pad(i+1),source:'internal',face:['LS','PS','P','L'][i%4],color:[0,1,16,30].includes(i)?'#ea4335':[2,8,13,17,22,27,31,36,40].includes(i)?'#ff00ff':'#10162f',unit:i<2||[16,30].includes(i)?null:unit,group}})
 const trips=['Solo','Jepara','Demak','Magelang','Salatiga','Kendal','Pati','Blora','Semarang'].map((city,i)=>{let d=[4,11,17,21,6,12,24,19,2][i],unit=[0,0,2,3,4,5,6,7,8][i];return {id:crypto.randomUUID(),start:now().slice(0,8)+pad(d),end:now().slice(0,8)+pad(d+2),city,title:['Koordinasi program daerah','Monitoring produksi perikanan','Evaluasi ketahanan pangan'][i]||'Rapat koordinasi di '+city,ids:['d'+[0,2,3,4,6,7,8,9,10][i], 'd'+(i+18)],unit,maker:people.find(p=>p.unit===unit).id,number:i%3?'':'CONTOH/'+i,status:statuses[i%3?0:1],rev:1}})
 return {people,trips,history:[],holidays:{},admin:true,demo:true}
}
async function parseMaster(file){
 if(!file)throw Error('Pilih db.xlsx atau LISA-Internal.zip')
 let bytes=await file.arrayBuffer()
 if(file.name.toLowerCase().endsWith('.zip'))bytes=await (await JSZip.loadAsync(bytes)).file('db.xlsx').async('arraybuffer')
 const book=XLSX.read(bytes,{type:'array'}),sheet=book.Sheets[book.SheetNames[0]],rows=XLSX.utils.sheet_to_json(sheet,{header:1,raw:false,defval:'',blankrows:true})
 const zip=await JSZip.loadAsync(bytes),xml=async path=>new DOMParser().parseFromString(await zip.file(path).async('string'),'application/xml'),styles=await xml('xl/styles.xml'),sheetXml=await xml('xl/worksheets/sheet1.xml'),fonts=styles.querySelector('fonts').children,xf=styles.querySelector('cellXfs').children
 const theme=[...(await xml('xl/theme/theme1.xml')).getElementsByTagNameNS('*','clrScheme')[0].children].map(el=>el.firstElementChild.getAttribute('val'))
 const people=rows.slice(1).map((r,i)=>{
 if(!r[1])return null
 const cell=sheetXml.querySelector('c[r="B'+(i+2)+'"]'),font=fonts[+xf[+(cell?.getAttribute('s')||0)].getAttribute('fontId')],color=font.querySelector('color'),idx=Number(color?.getAttribute('theme')||1),rgb=color?.getAttribute('rgb')?.slice(-6)||(idx>=4?theme[idx]:'000000')
 const nama=r[1].trim(),role=r[5].trim().toLowerCase(),unit=units.findIndex(v=>role.includes(v.toLowerCase())),group=unit>=0?parentOf[unit]:role.includes('pengarah kebijakan perekonomian')?1:role.includes('pengarah kebijakan lhk')?2:4
 const p={nama,source:'internal',color:/^[0-9a-f]{6}$/i.test(rgb)?'#'+rgb:'#000000',unit:unit<0?null:unit,group}
 p.id='p'+avatarKey(p);p.face=classify({...p,nip:r[2]});return p
 }).filter(Boolean)
 if(people.length!==46||new Set(people.map(p=>p.id)).size!==46||people.filter(p=>p.unit!==null).length!==42)throw Error('Periksa 46 nama unik dan kolom Peran untuk 42 anggota Subbag.')
 return people
}
async function remote(path,data){
 const r=await fetch(config.url.replace(/\/$/,'')+path,{method:'POST',headers:{apikey:config.key,...token?{Authorization:'Bearer '+token}:{},'Content-Type':'application/json'},body:JSON.stringify(data)})
 const res=await r.json();if(!r.ok)throw Error(r.status===404?'Pengelola perlu menjalankan MOVA-LISA-V1.7.sql di Supabase.':res.message||res.msg||'Gagal terhubung');return res
}
function conflict(t,base=db){return base.trips.find(x=>active(x)&&x.id!==t.id&&x.start<=t.end&&x.end>=t.start&&x.ids.some(id=>t.ids.includes(id)))}
async function run(op='read',payload={}){
 if(busy&&op==='read')return
 if(busy)throw Error('Tunggu penyimpanan selesai')
 const seq=++epoch
 if(op!=='read')busy=true
 try{
 let next
 if(online){
 if(token)next=await remote('/rest/v1/rpc/mova_api',{op,payload})
 else if(!staffCode){
 if(op!=='read')throw Error('Gunakan LISA untuk pengajuan baru.')
 const period=$('month').value||now().slice(0,7)
 const data=await remote('/rest/v1/rpc/mova_calendar_v1',{period})
 next={...data,period,publicView:true,staff:true,trips:[],history:[]}
 }
 else{
 next=await remote('/rest/v1/rpc/mova_staff',{op,payload,access_code:staffCode})
 localStorage.setItem('mova.staff.'+config.url,staffCode)
 }
}
 else{
 next=JSON.parse(localStorage.getItem(key)||'null')||demo()
 if(op==='master'){
 if(!next.demo&&next.people.some(p=>!payload.people.some(q=>q.id===p.id)))throw Error('ID berubah, periksa kembali nama di master.')
 if(next.demo){next.trips=[];next.history=[]}
 next.people=payload.people;next.demo=false
 }
 if(op==='holiday'){if(payload.label)next.holidays[payload.day]=payload.label;else delete next.holidays[payload.day]}
 if(op==='save'){
 if(payload.ids.some(id=>!next.people.some(p=>p.id===id)))throw Error('Master berubah. Buka ulang.');let old=next.trips.find(x=>x.id===payload.id)
 if((old?.rev||0)!==payload.rev||old?.status==='Batal')throw Error('Jadwal sudah berubah. Buka ulang.')
 if(active(payload)&&conflict(payload,next))throw Error('Bentrok. Periksa jadwal terbaru.')
 let trip={...payload,rev:payload.rev+1};next.trips=[...next.trips.filter(x=>x.id!==trip.id),trip];next.history.unshift({time:new Date().toISOString(),trip})
 }
 if(op!=='read'||!localStorage.getItem(key))localStorage.setItem(key,JSON.stringify(next))
 }
 if(seq!==epoch)return
 const changed=JSON.stringify(db)!==JSON.stringify(next);db=next
 if(op!=='read'){box.close();toast(op==='save'?'Jadwal diperbarui':'Pengaturan disimpan')}
 tabs[1].hidden=!!db.publicView
 tabs[2].hidden=!!db.staff
 if(db.publicView&&tab!==0)switchTo(0)
 if(db.staff&&tab===2)switchTo(0)
 if(changed||op!=='read')render()
 $('sync').textContent=online?'Sinkron · '+new Date().toLocaleTimeString('id-ID'):db.demo?'Simulasi · data fiktif':'Lokal · perangkat ini'
 }finally{busy=false}
}
function render(){
 if(!db)return
 const view=$('view'),left=view.scrollLeft,top=view.scrollTop,month=$('month').value||now().slice(0,7),first=month+'-01',days=new Date(+month.slice(0,4),+month.slice(5),0).getDate(),last=month+'-'+days,q=$('search').value.toLowerCase().trim(),g=$('group').value
 $('monthLabel').textContent=new Date(first+'T12:00').toLocaleDateString('id-ID',{month:'long',year:'numeric'})
 document.querySelector('h1').textContent=['Perjalanan Dinas','Rekapan SPT','Riwayat SPT'][tab]
 document.querySelector('main').style.setProperty('--paper',tabs[tab].style.getPropertyValue('--tab'))
 tabs.forEach((b,i)=>b.classList.toggle('active',i===tab))
 $('mode').textContent=db.publicView?'KALENDER':online?'BERSAMA':db.demo?'DEMO':'LOKAL'
 $('count').textContent='Biro Perekonomian · '+db.people.length+' pegawai'
 $('export').hidden=tab!==1;$('add').hidden=!!db.publicView||!db.people.length
 $('search').placeholder=tab?'Cari kegiatan / pembuat':'Cari nama pegawai'
 const match=t=>t.start<=last&&t.end>=first&&(g===''||parentOf[t.unit]===+g)&&[t.title,t.city,t.number,t.status,units[t.unit],nameOf(t.maker),...t.ids.map(nameOf)].join(' ').toLowerCase().includes(q)
 const trips=db.trips.filter(active),today=trips.filter(t=>t.start<=now()&&t.end>=now())
 $('stats').innerHTML=[['Tersedia',db.people.length-new Set(today.flatMap(t=>t.ids)).size],['Menunggu paraf',today.filter(t=>t.status===statuses[0]).flatMap(t=>t.ids).length],['SPT terbit',today.filter(t=>t.status===statuses[1]).flatMap(t=>t.ids).length],['Terealisasi',today.filter(t=>t.status===statuses[2]).flatMap(t=>t.ids).length]].map(([s,n])=>'<div><b>'+n+'</b>'+s+'</div>').join('')
 const foot=document.querySelectorAll('footer span')
 foot[0].hidden=foot[2].hidden=!!db.publicView
 foot[1].lastChild.textContent=db.publicView?'Bertugas':'SPT terbit'
 if(db.publicView){
 const used=(db.days[now()]||[]).length
 $('stats').innerHTML='<div><b>'+(db.people.length-used)+'</b>Tersedia</div><div><b>'+used+'</b>Bertugas</div>'
 if(month!==db.period){view.innerHTML='<div class="empty">Memuat kalender…</div>';return}
 }
 if(!db.people.length){view.innerHTML='<div class="empty">Master belum tersedia. Admin dapat mengimpor Excel melalui Pengaturan.</div>';return}
 filtered=trips.filter(match).sort((a,b)=>a.start.localeCompare(b.start))
 const dates=Array.from({length:days},(_,i)=>month+'-'+pad(i+1)),weekday=d=>new Date(d+'T12:00').getDay(),cls=d=>(db.holidays[d]?'off':[0,6].includes(weekday(d))?'week':'')+(d===now()?' current':'')
 if(tab===0){
 let people=db.people.filter(p=>(g===''||p.group===+g)&&p.nama.toLowerCase().includes(q))
 const width=238
 view.innerHTML='<table style="--days:'+days+';min-width:'+(width+days*30)+'px"><thead><tr><th style="width:'+width+'px">Nama pegawai · '+people.length+'</th>'+dates.map(d=>'<th class="'+cls(d)+'" title="'+esc(db.holidays[d]||fmt(d))+'"><span>'+['Min','Sen','Sel','Rab','Kam','Jum','Sab'][weekday(d)]+'</span>'+Number(d.slice(-2))+'</th>').join('')+'</tr></thead><tbody>'+people.map(p=>{
 const ts=trips.filter(t=>t.ids.includes(p.id)&&t.start<=last&&t.end>=first)
 return '<tr><td><div class="person" style="color:'+(/^#[a-f0-9]{6}$/i.test(p.color)?p.color:'#111')+'" title="'+esc(units[p.unit]||groups[p.group])+'"><svg viewBox="-26 -26 52 52">'+artFace(p)+'</svg>'+esc(p.nama.split(',')[0])+'</div></td>'+dates.map((d,i)=>{
 if(db.publicView){
 const occupied=db.days[d]?.includes(p.id),label=occupied?'Bertugas':'Tersedia'
 return '<td class="'+cls(d)+'" title="'+esc(p.nama+' · '+fmt(d)+' · '+label)+'" style="cursor:default">'+(occupied?'<span class="bar s1" style="width:calc(100% - 4px);display:grid;place-items:center" aria-label="Bertugas">●</span>':'')+'</td>'
 }
 let t=ts.find(t=>t.start===d||i===0&&t.start<first),span=t?(t.end>last?days:+t.end.slice(-2))-i:0
 return '<td class="'+cls(d)+'" data-person="'+esc(p.id)+'" data-date="'+d+'">'+(t?'<button data-trip="'+esc(t.id)+'" title="'+esc(t.city+' · '+range(t)+' · '+t.title)+'" class="bar s'+statuses.indexOf(t.status)+'" style="width:calc('+100*span+'% + '+(span-5)+'px)">'+esc(span===1?t.city.slice(0,2):t.city)+'</button>':'')+'</td>'
 }).join('')+'</tr>'}).join('')+'</tbody></table>'+(people.length?'':'<div class="empty">Pegawai tidak ditemukan</div>')
 }else if(tab===1){
 view.innerHTML='<div class="list">'+(groups.map((group,i)=>{
 const list=filtered.filter(t=>parentOf[t.unit]===i)
 return list.length?'<h3>'+group+' · '+list.length+' perjalanan</h3>'+units.map((unit,j)=>{const rows=list.filter(t=>t.unit===j);return rows.length?'<small>'+esc(unit.toUpperCase())+'</small>'+rows.map(t=>'<details><summary><time>'+range(t)+'</time> <b>'+esc(t.title)+'</b></summary>'+info(t)+'<button data-trip="'+esc(t.id)+'">Lihat jadwal</button></details>').join('')+'<br>':''}).join(''):''}).join('')||'Belum ada perjalanan dalam pilihan ini.')+'</div>'
 }else view.innerHTML='<div class="list">'+(db.history.filter(e=>match(e.trip)).map((e,i)=>'<details><summary>'+esc(new Date(e.time).toLocaleString('id-ID'))+' · '+esc(e.trip.title)+' · v'+Number(e.trip.rev)+' '+badge(e.trip)+'</summary>'+info(e.trip)+'</details>').join('')||'Belum ada perubahan untuk periode perjalanan ini.')+'</div>'
 view.scrollLeft=left;view.scrollTop=top
}
function info(t){return (t.source==='LISA publik'?'<p>Pengajuan LISA · Identitas belum diverifikasi</p>':'')+'<p>'+badge(t)+' '+esc(t.number)+'</p><p>'+range(t)+' · '+esc(t.city)+'</p><p>Pembuat SPT · <b>'+esc(nameOf(t.maker))+'</b><br>'+esc(groups[parentOf[t.unit]]+' / '+units[t.unit])+'</p><b>Peserta ('+t.ids.length+')</b><ol>'+t.ids.map(id=>'<li>'+esc(nameOf(id))+'</li>').join('')+'</ol>'}
function detail(t){
 const edit=!db.staff&&(db.admin||t.owner===db.uid)
 modal(t.title,info(t)+(edit&&active(t)?'<div class="actions"><button class="danger" id="cancel">Batalkan SPT</button><button id="edit" class="mint">Revisi / isi nomor</button></div>':''))
 if($('edit')){
 $('edit').onclick=()=>form(t)
 $('cancel').onclick=()=>{if(confirm('Batalkan SPT dan buka kembali semua tanggal?'))run('save',{...t,status:'Batal'}).catch(error)}
 }
}
function form(t=null,date=now(),person=''){
 const ids=t?.ids||[person]
 modal(t?'Revisi perjalanan':'Jadwal baru','<form id="entry"><label>Nama pembuat SPT<select required id="maker"><option value="">Pilih pembuat</option><option value="anonymous">Anonymous</option>'+db.people.map(p=>'<option value="'+esc(p.id)+'">'+esc(p.nama)+'</option>').join('')+'</select></label><label>Subbag / Pokja<select required id="unit"><option value="">Pilih Subbag penanggung jawab</option>'+opts(units)+'</select></label><span id="dept" class="muted"></span><label>Nama perjalanan<input required id="title" maxlength="500"></label><label>Tujuan<input required id="city" maxlength="120"></label><div class="pair"><label>Mulai<input type="date" required id="start"></label><label>Selesai<input type="date" required id="end"></label></div><label>Peserta<input type="search" id="pick" placeholder="Cari nama"></label><div class="people">'+db.people.map(p=>'<label><input type="checkbox" value="'+esc(p.id)+'" '+(ids.includes(p.id)?'checked':'')+'>'+esc(p.nama)+'<em class="danger"></em></label>').join('')+'</div><p id="chosen"></p><div class="pair"><label>Status<select id="status">'+opts(statuses.slice(0,3))+'</select></label><label>Nomor SPT<input id="number"></label></div><div id="clash" class="danger"></div><div class="actions"><button type="submit" class="mint" id="lock">Kunci jadwal</button></div></form>')
 for(const k of ['title','city','number','maker'])$(k).value=t?.[k]||''
 $('start').value=t?.start||date;$('end').value=t?.end||date;$('status').value=t?statuses.indexOf(t.status):0
 function assign(){let p=$('maker').value==='anonymous'?{unit:9}:who($('maker').value);$('unit').options[10].disabled=p?.unit!==9;$('unit').disabled=p?.unit!=null;$('unit').value=p?.unit??''}
 if(db.staff){$('status').disabled=true;$('number').disabled=true;$('number').placeholder='Diisi admin'}
 assign();if(t)$('unit').value=t.unit
 const checks=[...box.querySelectorAll('[type=checkbox]')],picked=()=>checks.filter(c=>c.checked).map(c=>c.value)
 function check(){
 const start=$('start').value,end=$('end').value
 $('dept').textContent=$('unit').value===''?'':groups[parentOf[$('unit').value]]
 $('number').required=$('status').value!=='0'
 $('chosen').textContent=picked().length+' peserta dipilih'
 let messages=[]
 for(const c of checks){
 let x=conflict({id:t?.id,start,end,ids:[c.value]})
 c.disabled=!!x&&!c.checked;c.nextSibling.nextSibling.textContent=x?' · '+x.city+' '+range(x):''
 if(x&&c.checked)messages.push(nameOf(c.value)+' sudah bertugas di '+x.city+' ('+range(x)+')')
 }
 if(end<start||new Date(end)-new Date(start)>365*86400000)messages.push('Periksa urutan tanggal. Maksimal 366 hari.')
 $('clash').textContent=messages.join(' · ');$('lock').disabled=!!messages.length||!picked().length
 }
 $('entry').oninput=e=>{
 if(e.target.id==='maker')assign()
 if(e.target.id==='start'&&$('end').value<$('start').value)$('end').value=$('start').value
 if(e.target.id==='pick')checks.forEach(c=>c.parentElement.style.display=nameOf(c.value).toLowerCase().includes(e.target.value.toLowerCase())?'flex':'none')
 check()
 };check()
 $('entry').onsubmit=async e=>{
 e.preventDefault();check();if($('lock').disabled)return
 const data={...t,id:t?.id||crypto.randomUUID(),rev:t?.rev||0,ids:picked(),unit:+$('unit').value,status:statuses[$('status').value]}
 for(const k of ['title','city','start','end','maker','number'])data[k]=$(k).value.trim()
 if(!data.title||!data.city||($('number').required&&!data.number))return error(Error('Lengkapi nama, tujuan dan nomor bila sudah terbit.'))
 if(!confirm('Kunci '+picked().length+' peserta untuk '+range(data)+'?'))return
 $('lock').disabled=true
 try{await run('save',data);$('month').value=data.start.slice(0,7);render()}catch(ex){error(ex);await run().catch(error);if($('lock'))check()}
 }
}
function settings(){
 if(db?.publicView){
 modal('Kalender MOVA','<p>Kalender menampilkan ketersediaan pegawai. Untuk membuat SPT, buka LISA. Rekapan tersedia melalui tautan staf.</p><button id="priv">Masuk pengelola</button>')
 $('priv').onclick=login;return
 }
 if(db?.staff){
 modal('Akses staf','<p>Jadwal baru langsung terkunci. Hubungi pengelola untuk revisi atau pembatalan.</p><button id="priv">Masuk pengelola</button> <button id="forget">Lupakan akses</button>')
 $('priv').onclick=login;$('forget').onclick=forget;return
 }
 modal('Pengaturan','<p>'+ (online?'Database bersama · '+(db.admin?'Admin':'Operator'):'Mode lokal. Data disimpan di browser ini dan tidak diperiksa lintas komputer.')+'</p>'+(db.admin?'<hr><b>Master pegawai LISA</b><p>Pilih db.xlsx atau LISA-Internal.zip. Hanya nama, ID, unit, warna dan tipe avatar yang disimpan. Impor pertama mengganti data demo.</p><input type="file" id="file" accept=".xlsx,.zip"><p><button id="import">Impor 46 pegawai</button></p><hr><b>Hari libur dan cuti bersama</b><label>Tanggal<input id="holiday" type="date" value="'+now()+'"></label><label>Keterangan<input id="label" placeholder="Kosongkan untuk menghapus"></label><button id="mark">Simpan tanggal</button>':'')+'<hr>'+(online?'<button id="out">Keluar</button>':'<button id="reset" class="danger">Hapus data lokal dan kembali ke demo</button>'))
 if($('import')){
 $('import').onclick=async()=>{try{let people=await parseMaster($('file').files[0]);if(confirm('Simpan master 46 pegawai '+(online?'ke database bersama?':'di perangkat ini?')))await run('master',{people})}catch(e){error(e)}}
 $('holiday').onchange=()=>$('label').value=db.holidays[$('holiday').value]||'';$('holiday').onchange()
 $('mark').onclick=()=>{if($('holiday').value)run('holiday',{day:$('holiday').value,label:$('label').value.trim()}).catch(error)}
 }
 if(online)$('out').onclick=()=>location.reload()
 else $('reset').onclick=()=>{if(confirm('Semua jadwal lokal akan dihapus. Lanjutkan?')){localStorage.removeItem(key);location.reload()}}
}
function login(){
 modal('Masuk MOVA','<form id="auth"><label>Email<input type="email" required id="email"></label><label>Kata sandi<input type="password" required id="password"></label><button class="mint">Masuk</button></form>')
 box.oncancel=null
 $('auth').onsubmit=async e=>{e.preventDefault();try{token='';token=(await remote('/auth/v1/token?grant_type=password',{email:$('email').value,password:$('password').value})).access_token;await run();box.oncancel=null;box.close()}catch(ex){token='';error(ex)}}
}
$('export').onclick=()=>{
 const rows=[['Bagian','Subbag / Pokja','Pembuat SPT','Mulai','Selesai','Nama perjalanan','Tujuan','Nomor SPT','Status','Peserta','Jumlah peserta'],...filtered.map(t=>[groups[parentOf[t.unit]],units[t.unit],nameOf(t.maker),t.start,t.end,t.title,t.city,t.number,t.status,t.ids.map(nameOf).join(' | '),t.ids.length])]
 let w=XLSX.utils.book_new(),s=XLSX.utils.aoa_to_sheet(rows);s['!cols']=[20,40,35,14,14,50,25,20,20,80,16].map(wch=>({wch}));s['!autofilter']={ref:s['!ref']};XLSX.utils.book_append_sheet(w,s,'Rekapan');XLSX.writeFile(w,'MOVA-'+$('month').value+'.xlsx')
}
function switchTo(i){
 if(db?.publicView&&i)return
 tab=i;$('group').innerHTML='<option value="">Semua bagian</option>'+opts(i?groups:groups.slice(0,5));$('search').value='';$('view').scrollTop=0;render()
}
tabs.forEach((b,i)=>b.onclick=()=>switchTo(i))
$('lisa').href=config.lisa;$('month').value=now().slice(0,7)
$('settings').onclick=()=>db?settings():login();$('add').onclick=()=>form(null,$('month').value===now().slice(0,7)?now():$('month').value+'-01')
$('view').onclick=e=>{
 if(!db||db.publicView)return
 let b=e.target.closest('[data-trip]'),c=e.target.closest('[data-person]')
 if(b)detail(db.trips.find(t=>t.id===b.dataset.trip))
 else if(c){let {date,person}=c.dataset,t=db.trips.find(t=>active(t)&&t.ids.includes(person)&&t.start<=date&&t.end>=date);t?detail(t):form(null,date,person)}
}
function monthChange(){render();if(db?.publicView||!db)syncStaff()}
for(let k of ['group','search'])$(k).oninput=render
$('month').oninput=monthChange
$('back').onclick=()=>{$('month').stepDown();monthChange()};$('next').onclick=()=>{$('month').stepUp();monthChange()}
$('today').onclick=()=>{$('month').value=now().slice(0,7);monthChange();document.querySelector('th.current')?.scrollIntoView({inline:'center',block:'nearest'})}
$('month').onclick=()=>{try{$('month').showPicker()}catch{}}
switchTo(0);lucide.createIcons();tabs[1].hidden=tabs[2].hidden=$('add').hidden=$('export').hidden=true
function forget(){localStorage.removeItem('mova.staff.'+config.url);location.reload()}
function gate(msg){
 $('mode').textContent='MOVA';$('add').hidden=true;tabs[2].hidden=true
 $('view').innerHTML='<div class="empty"><h2>Kalender belum tersedia</h2><p>'+esc(msg)+'</p><button id="manage">Masuk pengelola</button> <button id="retry">Muat ulang</button></div>'
 $('manage').onclick=login;$('retry').onclick=()=>location.reload()
}
async function syncStaff(){
 if(busy)return
 try{await run()}catch(e){
 if(!token&&staffCode&&e.message.includes('Tautan staf')){
 staffCode='';localStorage.removeItem('mova.staff.'+config.url);box.close();db=null;filtered=[];switchTo(0);gate('Memuat kalender…');return syncStaff()
 }
 if(!db){
 db=null;box.close();$('stats').innerHTML='';$('count').textContent='';filtered=[];$('sync').textContent='';gate(e.message)
 }else $('sync').textContent='Gagal sinkron · muat ulang'
 }
}
if(online){
 syncStaff()
 window.addEventListener('focus',()=>{if(!box.open)syncStaff()})
 setInterval(()=>{if(!document.hidden&&db)syncStaff()},15000)
}
else{run().catch(error);window.onstorage=e=>{if(e.key===key)run().catch(error)}}
window.addEventListener('hashchange',()=>{if(online&&location.hash.startsWith('#akses='))location.reload()})
