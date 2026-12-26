const {chromium}=require('playwright'),http=require('http'),fs=require('fs'),path=require('path'),assert=require('assert');
const R=path.join(__dirname,'../../');
const srv=http.createServer((q,a)=>{let p=q.url.split(/[?#]/)[0];if(p.endsWith('/'))p+='index.html';p=p.replace('/Stempelzeit/','');
 try{let b=fs.readFileSync(R+p);if(p==='app/google.js')b=Buffer.from(b.toString().replace(/GOOGLE_CLIENT_ID='[^']*'/,"GOOGLE_CLIENT_ID='"+(global.ohneId?'':'test.apps.googleusercontent.com')+"'"));
 if(p==='app/index.html'&&q.headers['sec-fetch-mode']==='navigate')global.geladen++;
 if(p==='app/index.html'&&global.altFassung){global.altFassung--;b=Buffer.from(b.toString().replace('<title>','<title>ALT '))}
 a.writeHead(200,{'cache-control':'max-age=600','last-modified':new Date(b.includes('<title>ALT ')?1.79e12:1.791e12).toUTCString(),'content-type':{html:'text/html',js:'text/javascript',json:'application/json',png:'image/png'}[p.split('.').pop()]||'application/octet-stream'});a.end(b)}catch(e){a.writeHead(404);a.end()}}).listen(8123);
// ---- nachgebautes Google: nur die Aufrufe, die google.js benutzt
const MN=['Januar','Februar','März','April','Mai','Juni','Juli','August','September','Oktober','November','Dezember'];
let dateien={},n=0,log=[],kaputt=null,popups=0;
const col=c=>c.charCodeAt(0)-64;
function neueDatei(job){const id='f'+(++n),s=[];s.push({sheetId:1,title:'Info',cells:{}},{sheetId:2,title:'Übersicht',cells:{},rows:job==='Hauptjob'?40:41});
 for(const j of[2026,2027])MN.forEach((m,i)=>s.push({sheetId:100+(j-2026)*12+i,title:m+' '+j,cells:{}}));
 const u=s[1].cells,f=job==='Hauptjob'?17:26;for(let i=0;i<24;i++)u['B'+(f+i)]=s[2+i].title;
 if(job==='Hauptjob')Object.assign(s[2].cells,{D4:.25,E4:7.5,F4:.3});
 s.push({sheetId:999,title:'Feiertage',cells:{}});dateien[id]={job,s,trashed:false,prop:{stempelzeit:job}};return id}
const sh=(d,t)=>{const x=d.s.find(q=>q.title===t);if(!x)throw Error('Blatt '+t);return x};
function rng(d,r){const m=/^'(.+)'!([A-Z])(\d+)(?::([A-Z])(\d*))?$/.exec(r);if(!m)throw Error('Bereich '+r);const s=sh(d,m[1]);return{s,c1:col(m[2]),r1:+m[3],c2:col(m[4]||m[2]),r2:m[4]?(m[5]?+m[5]:200):+m[3]}}
const A=(c,r)=>String.fromCharCode(64+c)+r;
function wert(d,s,k){let v=s.cells[k];const m=/^='(.+)'!([A-Z]\d+)$/.exec(v||'');if(m)return wert(d,sh(d,m[1]),m[2]);if(v===undefined&&/^[CDEF]4$/.test(k)){const i=d.s.indexOf(s);return i>2&&d.s[i-1].title.match(/\d{4}$/)?wert(d,d.s[i-1],k):undefined}return v}
function google(m,url,body,ct){const u=new URL(url),p=u.pathname;log.push(m+' '+p);
 if(p==='/drive/v3/about')return{user:{emailAddress:'test@example.com'}};
 if(p==='/drive/v3/files'){const j=/value='(\w+)'/.exec(u.searchParams.get('q'))[1];return{files:Object.keys(dateien).filter(i=>dateien[i].job===j&&!dateien[i].trashed).map(id=>({id,appProperties:dateien[id].prop}))}}
 if(p==='/upload/drive/v3/files'){const t=body.toString('latin1');const j=/"stempelzeit":"(\w+)"/.exec(t)[1];const i=t.indexOf('PK\x03\x04');assert(i>0);assert(body.length>1e5);assert(/^multipart\/related; boundary=/.test(ct));
   const x=fs.readFileSync(R+'app/vorlagen/'+j+'.xlsx');assert(body.indexOf(x)>0,'xlsx unverändert');return{id:neueDatei(j)}}
 let q=/^\/drive\/v3\/files\/(\w+)$/.exec(p);if(q&&m==='PATCH'){const x=JSON.parse(body).appProperties;Object.entries(x).forEach(([k,v])=>assert((k+v).length<=124));Object.assign(dateien[q[1]].prop,x);return{id:q[1]}}if(q)return dateien[q[1]]?{id:q[1],trashed:dateien[q[1]].trashed}:null;
 q=/^\/v4\/spreadsheets\/(\w+)(.*)$/.exec(p);const d=dateien[q[1]];if(!d)return null;const w=body&&body.length?JSON.parse(body):null;
 if(q[2]==='')return{sheets:d.s.map((s,index)=>({properties:{sheetId:s.sheetId,title:s.title,index,gridProperties:{rowCount:s.rows||1000}}}))};
 if(q[2]==='/values:batchGet')return{valueRanges:u.searchParams.getAll('ranges').map(r=>{const g=rng(d,r),v=[];for(let i=g.r1;i<=g.r2;i++){const z=[];for(let c=g.c1;c<=g.c2;c++){const x=wert(d,g.s,A(c,i));z.push(x===undefined?'':x)}while(z.length&&z[z.length-1]==='')z.pop();v.push(z)}while(v.length&&!v[v.length-1].length)v.pop();return v.length?{values:v}:{}})};
 if(q[2]==='/values:batchClear'){w.ranges.forEach(r=>{const g=rng(d,r);for(let i=g.r1;i<=g.r2;i++)for(let c=g.c1;c<=g.c2;c++)delete g.s.cells[A(c,i)]});return{}}
 if(q[2]==='/values:batchUpdate'){w.data.forEach(x=>{const g=rng(d,x.range);x.values.forEach((z,i)=>z.forEach((v,j)=>{const k=A(g.c1+j,g.r1+i);assert(g.c1+j<=g.c2&&g.r1+i<=g.r2,'außerhalb '+x.range);if(w.valueInputOption==='RAW')assert(!String(v).startsWith('='));assert(!/[;,]/.test(String(v))||w.valueInputOption==='RAW');assert(v!=='','leerer Text in '+k);if(v!==null)g.s.cells[k]=v}))});return{}}
 if(q[2]===':batchUpdate'){w.requests.forEach(r=>{if(r.duplicateSheet){const y=r.duplicateSheet,o=d.s.find(s=>s.sheetId===y.sourceSheetId);d.s.splice(y.insertSheetIndex,0,{sheetId:y.newSheetId,title:y.newSheetName,cells:{...o.cells}})}
   else if(r.copyPaste){const y=r.copyPaste;assert(y.destination.endRowIndex<=(sh(d,'Übersicht').rows))}
   else if(r.updateCells){const y=r.updateCells,s=d.s.find(s=>s.sheetId===y.start.sheetId);assert.equal(y.fields,'userEnteredValue');y.rows.forEach((z,i)=>z.values.forEach((v,j)=>{const k=A(y.start.columnIndex+1+j,y.start.rowIndex+1+i),w=v.userEnteredValue;assert(y.start.rowIndex+i<47);if(!w){delete s.cells[k];return}const x=Object.values(w)[0];assert(x!=='');s.cells[k]=x}))}
   else if(r.updateDimensionProperties)assert.equal(r.updateDimensionProperties.range.startIndex,10);
   else if(r.appendDimension)sh(d,'Übersicht').rows+=r.appendDimension.length;else assert(r.updateSpreadsheetProperties)});return{}}
 throw Error('unbekannt '+url)}
const GIS=`window.google={accounts:{oauth2:{hasGrantedAllScopes:()=>!window.keinRecht,revoke:()=>{},initTokenClient:c=>({requestAccessToken:()=>{window.popup();setTimeout(()=>window.abbruch?c.error_callback({type:'popup_closed'}):c.callback({access_token:'T',expires_in:3600}),20)}})}}}`;
async function geraet(b,opt={}){const c=await b.newContext({viewport:{width:412,height:915},deviceScaleFactor:opt.dsf||1,timezoneId:'Europe/Berlin',locale:'de-DE'});
 await c.clock.install({time:new Date('2026-12-26T20:45:00+01:00')});   // fester Tag, die Prüfungen hängen am Dezember 2026
 const p=await c.newPage();p.setDefaultTimeout(8000);p.fehler=[];p.on('pageerror',e=>p.fehler.push(e.message));await p.exposeFunction('popup',()=>{popups++});
 await c.route(u=>!u.href.startsWith('http://localhost'),async r=>{const q=r.request(),u=q.url();
  if(u.includes('gsi/client'))return r.fulfill({contentType:'text/javascript',body:GIS});
  if(!u.includes('googleapis.com')||u.includes('fonts'))return r.abort();
  if(kaputt){const k=kaputt;if(k.wann(q))return r.fulfill({status:k.status,headers:{'access-control-allow-origin':'*'},body:'{"error":{"message":"kaputt"}}'})}
  if(q.method()==='OPTIONS')return r.fulfill({status:204,headers:{'access-control-allow-origin':'*','access-control-allow-headers':'*','access-control-allow-methods':'*'}});
  let e;try{e=google(q.method(),u,q.postDataBuffer(),q.headers()['content-type'])}catch(x){console.log('MOCK',x);e=null;p.fehler.push('mock '+x.message)}
  r.fulfill({status:e?200:404,headers:{'access-control-allow-origin':'*'},contentType:'application/json',body:JSON.stringify(e||{})})});
 await p.goto('http://localhost:8123/Stempelzeit/app/');return p}
const ruhe=p=>p.waitForFunction(()=>!/Verbunden, einen|Wird in/.test(document.getElementById('sync').textContent));
const zl=(job,blatt)=>{const d=Object.values(dateien).find(x=>x.job===job&&!x.trashed),s=sh(d,blatt),i=job==='Hauptjob'?'L':'J',r=[];for(let k=8;k<=47;k++)if((s.cells['B'+k]||s.cells[i+k])&&!/^f/.test(s.cells[i+k]))r.push([k,...'BCDE'.split('').map(c=>s.cells[c+k]),s.cells[i+k]]);return r};
const ftz=blatt=>{const d=Object.values(dateien).find(x=>x.job==='Hauptjob'&&!x.trashed),c=sh(d,blatt).cells,r=[];for(let k=8;k<=47;k++)if(/^f/.test(c['L'+k]))r.push([k,c['B'+k],c['K'+k]]);return r};
const kopf=(job,blatt)=>{const d=Object.values(dateien).find(x=>x.job===job&&!x.trashed);return 'CDEF'.split('').map(c=>sh(d,blatt).cells[c+'4'])};
async function verb(p){await p.click('#gan');await p.click('#gja');await p.waitForFunction(()=>/✓|Mit Google verb|noch nicht|Häkchen|Kein Platz/.test(document.getElementById('gtext').textContent+document.getElementById('sync').textContent)&&!/freiwillig/.test(document.getElementById('gtext').textContent)||/Häkchen|abgebrochen/.test(document.getElementById('gtext').textContent));await ruhe(p)}
async function eintrag(p,d,a,b){await p.click('#add');await p.fill('#ed',d);await p.fill('#ec',a);await p.fill('#eg',b);await p.click('#esv')}
const sync=async(p,t)=>{await p.waitForTimeout(1700);await ruhe(p);const s=await p.textContent('#sync');if(t!==undefined)assert.match(s,t);return s};
(async()=>{const b=await chromium.launch({env:{...process.env,TZ:'Europe/Berlin'}});   // document.lastModified richtet sich nach TZ, nicht nach timezoneId
 // 0 ohne Kennung: reine Handy-Fassung, private Daten unberührt
 global.ohneId=1;let p=await geraet(b);
 assert(await p.isHidden('#gkarte'));await p.evaluate(()=>localStorage.setItem('marcel-stempelzeit-v1','PRIVAT'));
 await eintrag(p,'2026-12-01','05:15','17:00');assert.equal(await p.evaluate(()=>S.days[0].pay),0);
 await p.click('#wage');await p.keyboard.type('25');
 assert.equal(await p.evaluate(()=>S.days[0].pay.toFixed(3)),'296.875');assert.deepEqual(await p.evaluate(()=>S.hist),{});
 // zweite Änderung gilt ab heute
 await p.click('#ot');await p.click('#wage');await p.keyboard.press('Control+A');await p.keyboard.type('30');
 assert.equal(await p.evaluate(()=>Object.values(S.hist)[0].wage),25);assert.equal(await p.evaluate(()=>S.days[0].pay.toFixed(3)),'296.875');
 assert.equal(await p.evaluate(()=>localStorage.getItem('marcel-stempelzeit-v1')),'PRIVAT');assert.deepEqual(p.fehler,[]);
 // eigener Minijob-Lohn über den Knopf im Hauptjob
 await p.click('#zumini');await p.keyboard.type('14');assert.equal(await p.evaluate(()=>S.set.mw),14);assert.equal(await p.evaluate(()=>S.set.wage),30);
 await p.click('#mh-haupt');assert.match(await p.textContent('#zumini'),/14,00/);assert.deepEqual(p.fehler,[]);
 global.ohneId=0;console.log('ok 0');
 // 0b Lohnänderung am Tag des ersten Eintrags: nur der laufende Monat bekommt den neuen Lohn
 p=await geraet(b);await p.click('#wage');await p.keyboard.type('30');await p.click('#in');await p.click('#out');await verb(p);
 assert.equal(kopf('Hauptjob','Januar 2026')[0],30);
 await p.click('#ot');await p.click('#wage');await p.keyboard.press('Control+A');await p.keyboard.type('35');await sync(p,/✓/);
 assert.equal(kopf('Hauptjob','Januar 2026')[0],30);assert.equal(kopf('Hauptjob','November 2026')[0],undefined);assert.equal(kopf('Hauptjob','Dezember 2026')[0],35);
 // Tippfehler: alten Wert unter den Einstellungen löschen, dann gilt der neue überall
 await p.click('[data-h]');await p.click('#yes');await sync(p,/✓/);assert.equal(kopf('Hauptjob','Januar 2026')[0],35);assert.deepEqual(p.fehler,[]);
 dateien={};console.log('ok 0b');
 // 0c Browser zeigt noch die alte Fassung: App holt sich beim Öffnen die neue, genau einmal
 global.altFassung=1;global.geladen=0;p=await geraet(b);await p.waitForFunction(()=>!document.title.startsWith('ALT'));await p.waitForTimeout(500);
 assert.match(await p.textContent('#stand'),/^Fassung vom \d\d\.\d\d\.\d{4}, \d\d:\d\d Uhr$/);assert.equal(global.geladen,2);assert.deepEqual(p.fehler,[]);
 global.geladen=0;p=await geraet(b);await p.waitForTimeout(500);assert.equal(global.geladen,1);console.log('ok 0c');
 // 1 verbinden + anlegen
 p=await geraet(b);await p.click('#wage');await p.keyboard.type('20');
 await eintrag(p,'2026-12-01','05:15','17:00');await eintrag(p,'2026-12-02','22:00','06:00');
 await verb(p);assert.match(await p.textContent('#sync'),/✓/);
 let z=zl('Hauptjob','Dezember 2026');assert.equal(z.length,2);assert.equal(z[0][1],46357);assert(Math.abs(z[0][2]-5.25/24)<1e-9);assert.equal(typeof z[0][5],'string');
 assert.deepEqual(kopf('Hauptjob','Januar 2026'),[20,.25,7.5,.3]);assert(!Object.values(dateien).some(d=>d.job==='Minijob'));
 console.log('ok 1',Object.keys(dateien).length);
 // 2 still nachtragen, ändern, löschen, Monat wechseln
 const pop=popups;await eintrag(p,'2026-12-03','06:00','14:00');await sync(p,/✓/);assert.equal(popups,pop);assert.equal(zl('Hauptjob','Dezember 2026').length,3);
 await p.click('[data-ed] >> nth=2');await p.fill('#ed','2026-11-30');await p.click('#esv');await sync(p,/✓/);
 assert.equal(zl('Hauptjob','November 2026').length,1);assert.deepEqual(zl('Hauptjob','Dezember 2026').map(x=>x[0]),[8,9]);
 await p.click('[data-id] >> nth=0');await p.click('#yes');await sync(p,/✓/);assert.deepEqual(zl('Hauptjob','Dezember 2026').map(x=>x[0]),[8]);
 console.log('ok 2');
 // 2b Bundesland, minutengenau, Pausen: neue Einträge anders, alte bleiben
 const nacht=await p.evaluate(()=>S.days.find(x=>x.date==='2026-12-02').net);
 await p.selectOption('#land','BY');await sync(p,/✓/);
 const ft=()=>{const c=sh(Object.values(dateien)[0],'Feiertage').cells;return Object.keys(c).filter(k=>/^B\d/.test(k)&&k!=='B1').map(k=>c[k])};
 assert(ft().includes('Mariä Himmelfahrt')&&ft().length===130,ft().length);
 await p.selectOption('#land','SN');await sync(p,/✓/);assert(ft().includes('Buß- und Bettag')&&!ft().includes('Mariä Himmelfahrt'));assert.equal(ft().length,110);
 // Tabelle aus der ersten Fassung (leere Texte unter den Feiertagen) wird beim nächsten Übertragen repariert
 sh(Object.values(dateien)[0],'Feiertage').cells.A150='';await p.evaluate(()=>{const g=JSON.parse(localStorage.getItem('stempelzeit-app-google-v1'));g.jobs.Hauptjob.land='SN';localStorage.setItem('stempelzeit-app-google-v1',JSON.stringify(g))});
 await p.reload();await p.waitForFunction(()=>window.google);await p.click('#gjetzt');await sync(p,/✓/);assert(!('A150' in sh(Object.values(dateien)[0],'Feiertage').cells));assert.equal(ft().length,110);await p.click('#regeln summary');
 await p.selectOption('#rd','m');await p.fill('#p6','20');await p.fill('#p9','0');
 await eintrag(p,'2026-12-26','07:03','15:08');await sync(p,/✓/);
 assert.equal(await p.evaluate(()=>S.days.find(x=>x.date==='2026-12-26').net),485-20);assert.equal(await p.evaluate(()=>S.days.find(x=>x.date==='2026-12-02').net),nacht);
 assert.deepEqual(await p.evaluate(()=>[pauseFor(600,'2026-12-20'),pauseFor(600,'2026-12-26'),pauseFor(400,'2026-12-26')]),[45,0,20]);
 let zn=zl('Hauptjob','Dezember 2026').find(x=>x[1]===46382);assert.equal(sh(Object.values(dateien)[0],'Dezember 2026').cells['N'+zn[0]],20);assert(Math.abs(zn[2]*1440-423)<1e-6);
 await p.click('[data-id] >> nth=0');await p.click('#yes');await sync(p,/✓/);assert.equal(sh(Object.values(dateien)[0],'Dezember 2026').cells['N'+zn[0]],undefined);
 await p.selectOption('#rd','v');console.log('ok 2b');
 // 3 Zeile ohne ID von Hand bleibt stehen
 const d=Object.values(dateien)[0];Object.assign(sh(d,'Dezember 2026').cells,{B12:46360,C12:.3,D12:.6,K12:'von Hand'});
 // 4 Urlaub über das Ende der Vorlage hinaus: neue Monate + Übersicht
 await p.click('#uadd');await p.fill('#uf','2028-01-31');await p.fill('#ut','2028-02-02');await p.click('#usv');await sync(p,/✓/);
 assert.equal(zl('Hauptjob','Februar 2028').length,2);assert.equal(sh(d,'Februar 2028').cells.C4,"='Januar 2028'!C4");
 const u=sh(d,'Übersicht').cells;assert.equal(u.B41,'Januar 2028');assert.equal(u.B42,'Februar 2028');assert.equal(u.I42,"='Februar 2028'!J4-'Februar 2028'!H4*(1-('Februar 2028'!B4<=TODAY())*K42)");assert.equal(u.E17,"=('Januar 2026'!B4<=TODAY())*K17*'Januar 2026'!D6");assert.equal(u.F42,'=D42-E42');assert.equal(u.K42,"=SIGN(N(K41)+COUNT('Februar 2028'!C8:D47)+'Februar 2028'!G6+'Februar 2028'!I6)");
 assert.equal(sh(d,'Dezember 2026').cells.K12,'von Hand');assert.equal(zl('Hauptjob','Dezember 2026').length,2);console.log('ok 4');
 // 4b Feiertage als eigene Zeilen, nach Datum sortiert; Stempeln am Feiertag überschreibt nichts
 {const tab=b=>{const c=sh(d,b).cells,r=[];for(let k=8;k<=47;k++)if(c['L'+k])r.push([c['B'+k],c['C'+k]===undefined?'-':Math.round(c['C'+k]*1440),c['K'+k]||'',c['N'+k]===undefined?'':c['N'+k]]);return r};
  assert.deepEqual(ftz('Januar 2027'),[[8,46388,'Feiertag: Neujahr']]);assert.deepEqual(ftz('Dezember 2026').map(x=>x[2]),['Feiertag: 1. Weihnachtstag']);assert.deepEqual(ftz('Januar 2028'),[]);
  await p.selectOption('#land','BW');await sync(p,/✓/);assert.deepEqual(ftz('Januar 2027').map(x=>x[2]),['Feiertag: Neujahr','Feiertag: Heilige Drei Könige']);
  await eintrag(p,'2027-01-06','14:00','17:00');await eintrag(p,'2027-01-06','06:00','10:00');await eintrag(p,'2027-01-04','06:00','14:00');await sync(p,/✓/);
  assert.deepEqual(tab('Januar 2027').map(x=>x.slice(0,3)),[[46388,'-','Feiertag: Neujahr'],[46391,360,''],[46393,'-','Feiertag: Heilige Drei Könige'],[46393,360,''],[46393,840,'']]);
  // Bemerkung wandert mit, wenn sich ein Tag davorschiebt
  sh(d,'Januar 2027').cells.K9='meine Notiz';await p.selectOption('#land','SN');await eintrag(p,'2027-01-02','08:00','12:00');await sync(p,/✓/);
  const t=tab('Januar 2027');assert.deepEqual(t.map(x=>x.slice(0,3)),[[46388,'-','Feiertag: Neujahr'],[46389,480,''],[46391,360,'meine Notiz'],[46393,360,''],[46393,840,'']]);assert(t[2][3]>0&&t[1][3]===0);
  // volles Blatt: Einträge gehen vor
  const merk=await p.evaluate(()=>JSON.stringify(S.days));await p.evaluate(()=>{for(let i=0;i<36;i++)S.days.push({id:5e12+i,date:'2027-01-'+pad(10+i%15),c:300+i,g:310+i,net:10,pay:1});save()});await sync(p,/✓/);
  assert.equal(tab('Januar 2027').length,40);assert.equal(ftz('Januar 2027').length,0);
  await p.evaluate(m=>{S.days=JSON.parse(m).filter(x=>x.date<'2027');save();render()},merk);await sync(p,/✓/);assert.deepEqual(ftz('Januar 2027').map(x=>x[0]),[8]);assert.equal(tab('Januar 2027').length,1);
  console.log('ok 4b')}
 // 5 Lohnänderung
 await p.click('#ot');await p.click('#wage');await p.keyboard.press('Control+A');await p.keyboard.type('22');await sync(p,/✓/);
 const heute=await p.evaluate(()=>monthLabel(realMonth()));assert.equal(kopf('Hauptjob',heute)[0],22);assert.equal(kopf('Hauptjob','Januar 2026')[0],20);console.log('ok 5',heute);
 // 6 Minijob mit eigenem Lohn, Kommen/Gehen
 await p.click('#mh-mini');await p.click('#mw');await p.keyboard.type('14');
 assert.equal(await p.inputValue('#mp'),'0');await p.selectOption('#mp','1');await p.click('#in');await p.click('#out');await sync(p,/✓/);
 await eintrag(p,'2026-12-03','15:00','19:00');await eintrag(p,'2026-12-02','08:00','16:00');await sync(p,/✓/);
 assert.equal(kopf('Minijob','Januar 2026')[0],14);z=zl('Minijob','Dezember 2026');assert.equal(z.filter(x=>x[4]>0).length>0,true);console.log('ok 6',JSON.stringify(z));
 // 6b Pausenabzug im Minijob: Umstellen gilt ab heute, ohne Einträge davor für alles
 const abz=d=>p.evaluate(d=>miniTag(d,{id:'x',date:d,c:600,g:1200}).x.abzug,d);
 assert.equal(await abz('2026-12-26'),0);assert(await abz('2026-12-25')>0); // p9=0 seit heute (2b), davor 45
 await p.evaluate(()=>{S.set.p9=45;save();render()});assert.equal(await abz('2026-12-26'),45);
 await p.selectOption('#mp','0');assert.equal(await abz('2026-12-26'),0);assert.equal(await abz('2026-12-25'),45);await sync(p,/✓/);
 {const [m,h]=await p.evaluate(()=>[S.mdays,JSON.stringify(S.hist)]);assert(JSON.parse(h)['2026-12-26'].mp===1);
  await p.evaluate(()=>{S.mdays=[]});await p.selectOption('#mp','1');await p.selectOption('#mp','0');assert.equal(await abz('2026-12-25'),0);
  await p.evaluate(([m,h])=>{S.mdays=m;S.hist=JSON.parse(h);save();render()},[m,h]);await sync(p,/✓/)}
 console.log('ok 6b');
 // 7 Neu laden: Zugang weg, Änderung wartet, Knopf überträgt
 await p.reload();await p.waitForTimeout(200);assert.match(await p.textContent('#sync'),/✓/);await eintrag(p,'2026-12-04','15:00','19:00');assert.match(await sync(p),/1 Änderung ist noch nicht/);
 await p.click('#gjetzt');await p.waitForTimeout(300);await sync(p,/✓/);
 // 8 Fehler mitten beim Schreiben: nichts doppelt
 kaputt={status:500,wann:q=>q.url().endsWith(':batchUpdate')};await eintrag(p,'2026-12-07','15:00','19:00');assert.match(await sync(p),/500.*1 Änderung/);kaputt=null;
 await p.click('#gjetzt');await sync(p,/✓/);assert.equal(zl('Minijob','Dezember 2026').filter(x=>x[1]===46363).length,1);console.log('ok 8');
 // 9 abgelaufener Zugang
 kaputt={status:401,wann:()=>true};await eintrag(p,'2026-12-08','15:00','19:00');assert.match(await sync(p),/Jetzt übertragen/);kaputt=null;await p.click('#gjetzt');await sync(p,/✓/);
 // 10 Neues Handy
 const q2=await geraet(b);await verb(q2);await q2.waitForTimeout(300);await ruhe(q2);
 const st=x=>x.evaluate(()=>JSON.stringify([Object.keys(S.set).sort().map(k=>k+S.set[k]),S.days.map(x=>[x.id,x.date,x.c,x.g,x.net]),S.mdays.map(x=>[x.id,x.date,x.c,x.g]),S.urlaub.map(x=>[x.id,x.date]),S.krank]));
 assert.equal(await st(q2),await st(p));assert.equal(Object.keys(dateien).length,2);
 console.log('Einst.',await q2.evaluate(()=>JSON.stringify([S.set,S.hist])),'alt',await p.evaluate(()=>JSON.stringify([S.set,S.hist])));console.log(await q2.textContent('#gtext'));
 const vor=log.filter(x=>/(:batchUpdate|:batchClear)$/.test(x)).length;await q2.click('#gjetzt');await sync(q2,/✓/);console.log('ok 10, Schreibzugriffe ohne Änderung:',log.filter(x=>/(:batchUpdate|:batchClear)$/.test(x)).length-vor);
 // 11 Tabelle im Papierkorb -> neue mit allem
 Object.values(dateien).forEach(x=>x.trashed=true);await p.click('#gjetzt');await sync(p,/✓/);assert.equal(Object.keys(dateien).length,4);assert(zl('Hauptjob','Februar 2028').length===2);console.log('ok 11');
 // 12 Abbruch, fehlendes Häkchen, trennen
 const q3=await geraet(b);await q3.evaluate(()=>{window.abbruch=1});await verb(q3);assert.match(await q3.textContent('#gtext'),/abgebrochen/);await q3.evaluate(()=>{window.abbruch=0;window.keinRecht=1});await q3.click('#gan');await q3.click('#gja');await q3.waitForFunction(()=>/Häkchen/.test(document.getElementById('gtext').textContent));assert.match(await q3.textContent('#gtext'),/Häkchen/);
 await p.click('#gaus');await p.click('#gja');assert(await p.isVisible('#gan'));assert.equal(await p.evaluate(()=>S.days.length>0),true);
 // offline Gehen
 console.log('Seitenfehler',p.fehler,q2.fehler,q3.fehler);
 const f=await geraet(b,{dsf:2});await f.click('#wage');await f.keyboard.type('18');await f.screenshot({path:require('os').tmpdir()+'/stempelzeit-a.png',fullPage:true});await q2.screenshot({path:require('os').tmpdir()+'/stempelzeit-b.png',fullPage:true});await f.selectOption('#land','BY');await f.locator('#regeln').scrollIntoViewIfNeeded();await f.locator('#regeln').screenshot({path:require('os').tmpdir()+'/stempelzeit-regeln.png'});await f.click('#gan');await f.screenshot({path:require('os').tmpdir()+'/stempelzeit-c.png'});
 await b.close();srv.close();console.log('FERTIG')})().catch(e=>{console.error('FEHLER',e);process.exit(1)});
