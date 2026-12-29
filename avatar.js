const avatarKey=p=>[...String(p.nama||'').split(',')[0].trim().toLowerCase().replace(/\s+/g,' ')].reduce((h,c)=>(Math.imul(h,31)+c.charCodeAt(0))>>>0,0);
const avatarChoices=new Map(),labels={L:'Mas',P:'Mbak',LS:'Bapak',PS:'Ibu',I:'Anonim'};
function classify(p,today=now()){ if(p.face)return p.face;
 const n=String(p.nip||'').replace(/^\s*NIP\.?/i,'').replace(/[ .-]/g,'');
 if(/^\d{14}[12]\d{3}$/.test(n)){
 const dob=n.slice(0,4)+'-'+n.slice(4,6)+'-'+n.slice(6,8);
 const d=new Date(dob+'T00:00:00Z');
 if(!isNaN(d)&&d.toISOString().startsWith(dob)&&dob<=today&&+n.slice(0,4)>1900){
 const age=+today.slice(0,4)-Number(n.slice(0,4))-(today.slice(5)<dob.slice(5)?1:0);
 return (n[14]==='1'?'L':'P')+(age>=40?'S':'')
 }}
 if(p.source!=='internal')return 'I';
 const db=p;
 const k=({4132188049:'L',3624372067:'L',565150665:'P',3385502564:'L'})[avatarKey(db)];
 if(k)return k;
 const jk=String(db.jk||'').trim().toLowerCase();
 return ['p','perempuan','wanita','2'].includes(jk)?'P':['l','laki-laki','laki laki','pria','1'].includes(jk)?'L':'I'
}
function iconKey(p){return 'lisa12.'+p.source+'.'+avatarKey(p)+'.'+classify(p)}
function avatarFor(p){
 const id=iconKey(p);let v=avatarChoices.get(id);
 if(!v)try{v=localStorage.getItem(id)}catch{}
 return Object.hasOwn(labels,v)?v:classify(p)
}
function artFace(p){
 const k=avatarFor(p);
 if(k==='I')return '<rect x="-26" y="-26" width="52" height="52" rx="10" fill="#d9dfe8" stroke="none"/><path d="M-21 26Q-21 10-6 8V5C-16-2-14-20 0-20S16-2 6 5V8Q21 10 21 26Z" stroke="none" fill="#68738a"/>';
 const old=k.endsWith('S'),woman=k[0]==='P',v=avatarKey(p)%3;
 const bg=({L:['#ffca27','#ff9d4d','#ffcf44'],LS:['#67bcef','#329df3','#7fafff'],P:['#ff88a4','#ffac9c','#f794bf'],PS:['#92b280','#ffbf97','#86c9af']})[k][v];
 const fabric=(old?['#753454','#694881','#8b444c']:['#056a73','#117773','#244481'])[v];
 const tilt=([-6,5,-3])[v],flip=v===1?-1:1;
 const hair=old?'#fffdf4':'#262127';
 return `<svg x="-26" y="-26" width="52" height="52" viewBox="0 0 100 100">
 <rect width="100" height="100" rx="18" fill="${bg}" stroke="none"/>
 <g transform="translate(${flip===-1?100:0} 0) scale(${flip} 1)" stroke="#231c26" stroke-width="2.8" stroke-linejoin="round" stroke-linecap="round">
 ${woman?`<path fill="${fabric}" d="M4 100Q12 72 14 47C15 12 42 0 61 7Q83 12 86 50L96 100Z"/>`:''}
 <path fill="#c09549" d="M14 105Q17 86 39 82L62 80Q83 81 94 104Z"/>
 <path fill="#ffccad" d="M41 62L40 82 58 95 64 81 62 60Z"/>
 <path fill="#d5ae68" d="M29 85L41 79 58 94 43 99ZM58 94L64 79 73 84 70 99Z"/>
 <path d="M58 95v9M24 91l8-4m46 1 6 4" fill="none"/>
 <g transform="rotate(${tilt} 52 44)">
 ${woman?`<path fill="${fabric}" d="M23 55C18 32 31 7 55 7Q84 8 86 49Q85 79 61 88L27 76Z" stroke="none"/><path d="M24 62Q32 81 66 83L60 91 29 80" fill="${fabric}"/>`:''}
 <path fill="#ffd4bd" d="${woman?'M33 45Q38 19 64 18Q81 23 85 48C91 82 33 89 33 45Z':'M24 42C24 7 75 5 81 37Q83 47 86 51C91 72 51 87 31 65C17 68 13 49 24 49Z'}"/>
 ${woman?'':`<path fill="${hair}" d="M24 49C10 45 10 21 29 20Q42 -1 65 9Q82 13 80 32Q68 31 63 20Q60 30 39 34Q41 46 32 54Q30 49 24 49Z"/><path d="M26 55q4 0 4 4" fill="none" stroke-width="1.6"/>`}
 <g fill="#ff9e9e" opacity=".82" stroke="none"><circle cx="45" cy="55" r="9"/><ellipse cx="79" cy="49" rx="5.6" ry="7"/></g>
 <g fill="#241c25" stroke="none"><ellipse cx="51" cy="44" rx="3.2" ry="4.6"/><ellipse cx="74" cy="40" rx="3" ry="4.4"/></g>
 <path fill="none" stroke-width="2.4" d="M64 46q-6 6 2 6M56 59q7 5 14-2"/>
 ${old?'<path fill="none" stroke-width="2" d="M45 36q3-4 8-3m16-2 6-1"/>':'<g fill="none"><circle cx="50" cy="44" r="11"/><circle cx="75" cy="40" r="10"/><path d="M61 42l4-1M39 44l-7-1"/></g>'}
 </g></g></svg>`
}
