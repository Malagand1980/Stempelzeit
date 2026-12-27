// Private Fassung: Übertragung in die Google-Tabellen. Google und der Abgleich zwischen zwei Geräten sind nachgebaut.
// Aufruf: node test/test-google.js (braucht Playwright). Die echte Google-Anmeldung wird nicht geprüft.
const {chromium}=require('playwright'),http=require('http'),fs=require('fs'),path=require('path'),assert=require('assert');
const R=path.join(__dirname,'../');
const srv=http.createServer((q,a)=>{let p=q.url.split(/[?#]/)[0].slice(1)||'index.html';try{const b=fs.readFileSync(R+p);
  a.writeHead(200,{'content-type':{html:'text/html',js:'text/javascript',json:'application/json',png:'image/png'}[p.split('.').pop()]});a.end(b)}catch(e){a.writeHead(404);a.end()}}).listen(8124);
const MN=['Januar','Februar','März','April','Mai','Juni','Juli','August','September','Oktober','November','Dezember'];
const H='H'.repeat(44),M='M'.repeat(44);
const D={},log=[];let popups=0,kaputt=0;
function tabelle(job,von,bis,ueb){const s=[{sheetId:1,title:'Info',cells:{}},{sheetId:2,title:'Übersicht',cells:{},rows:200}];let i=0;
  for(let y=von[0],m=von[1];y<bis[0]||(y===bis[0]&&m<=bis[1]);m===12?(y++,m=1):m++){const t=MN[m-1]+' '+y,vor=s[s.length-1].title,c={};
    (job==='H'?['C4','D4','E4','F4']:['C4','D4','E4']).forEach((z,n)=>c[z]=i?`='${vor}'!${z}`:(job==='H'?[25,.25,7.5,.3]:[25,600,24])[n]);
    s.push({sheetId:100+i,title:t,cells:c});s[1].cells['B'+(ueb+i++)]=t}
  return{s}}
D[H]=tabelle('H',[2026,1],[2027,12],17);D[M]=tabelle('M',[2026,1],[2026,12],26);
const col=c=>c.charCodeAt(0)-64,A=(c,r)=>String.fromCharCode(64+c)+r;
const sh=(d,t)=>{const x=d.s.find(q=>q.title===t);if(!x)throw Error('Blatt '+t);return x};
function rng(d,r){const m=/^'(.+)'!([A-Z])(\d+)(?::([A-Z])(\d*))?$/.exec(r);if(!m)throw Error('Bereich '+r);
  return{s:sh(d,m[1]),c1:col(m[2]),r1:+m[3],c2:col(m[4]||m[2]),r2:m[4]?(m[5]?+m[5]:200):+m[3]}}
function wert(d,s,k){const v=s.cells[k],m=/^='(.+)'!([A-Z]\d+)$/.exec(v||'');return m?wert(d,sh(d,m[1]),m[2]):v}
function google(m,url,body){const u=new URL(url),q=/^\/v4\/spreadsheets\/(\w+)(.*)$/.exec(decodeURIComponent(u.pathname)),d=D[q[1]],w=body?JSON.parse(body):null;log.push(q[2]);
  if(!d)return null;
  if(q[2]==='')return{sheets:d.s.map((s,index)=>({properties:{sheetId:s.sheetId,title:s.title,index,gridProperties:{rowCount:s.rows||1000}}}))};
  if(q[2]==='/values:batchGet')return{valueRanges:u.searchParams.getAll('ranges').map(r=>{const g=rng(d,r),v=[];
    for(let i=g.r1;i<=g.r2;i++){const z=[];for(let c=g.c1;c<=g.c2;c++){const x=wert(d,g.s,A(c,i));z.push(x===undefined?'':x)}while(z.length&&z[z.length-1]==='')z.pop();v.push(z)}
    while(v.length&&!v[v.length-1].length)v.pop();return v.length?{values:v}:{}})};
  if(q[2]==='/values:batchClear'){w.ranges.forEach(r=>{const g=rng(d,r);for(let i=g.r1;i<=g.r2;i++)for(let c=g.c1;c<=g.c2;c++)delete g.s.cells[A(c,i)]});return{}}
  if(q[2]==='/values:batchUpdate'){w.data.forEach(x=>{const g=rng(d,x.range);x.values.forEach((z,i)=>z.forEach((v,j)=>{
    assert(g.c1+j<=g.c2&&g.r1+i<=g.r2);assert(v!==''&&v!==null);if(w.valueInputOption==='RAW')assert(!String(v).startsWith('='));else assert(!/[;,]/.test(v));g.s.cells[A(g.c1+j,g.r1+i)]=v}))});return{}}
  if(q[2]===':batchUpdate'){w.requests.forEach(r=>{
    if(r.duplicateSheet){const y=r.duplicateSheet,o=d.s.find(s=>s.sheetId===y.sourceSheetId);d.s.splice(y.insertSheetIndex,0,{sheetId:y.newSheetId,title:y.newSheetName,cells:{...o.cells}})}
    else if(r.updateCells){const y=r.updateCells,s=d.s.find(s=>s.sheetId===y.start.sheetId);y.rows.forEach((z,i)=>z.values.forEach((v,j)=>{
      const k=A(y.start.columnIndex+1+j,y.start.rowIndex+1+i),e=v.userEnteredValue;if(e)s.cells[k]=Object.values(e)[0];else delete s.cells[k]}))}
    else assert(r.copyPaste||r.updateDimensionProperties)});return{}}
  throw Error('unbekannt '+url)}
const GIS=`window.google={accounts:{oauth2:{hasGrantedAllScopes:()=>true,initTokenClient:c=>({requestAccessToken:()=>{window.popup(JSON.stringify([c.scope,c.login_hint]));setTimeout(()=>c.callback({access_token:'T',expires_in:3600}),20)}})}}}`;
// Abgleich: gemeinsamer Speicher, jede Änderung geht an alle Geräte
const store={},seiten=[];
const schnapp=()=>JSON.stringify(Object.entries(store).map(([id,v])=>[id,v]));
const DB=`(()=>{const q=t=>({metadata:{fromCache:false,hasPendingWrites:false},docs:JSON.parse(t).map(([id,v])=>({id,data:()=>v}))});let cb=()=>{};window.neu=t=>cb(q(t));
 const c={onSnapshot:f=>{cb=f;window.dbLesen().then(t=>f(q(t)));return()=>{}},get:()=>window.dbLesen().then(q),doc:id=>{const w=d=>window.dbSchreiben(id,JSON.stringify(d));return{set:w,update:w}}};
 window.claude={use:n=>Promise.resolve(n==='db'?{collection:()=>c}:n==='user'?{id:()=>Promise.resolve('u1')}:null)}})()`;
const LINK='#tabelle='+Buffer.from(JSON.stringify({h:H,m:M,mail:'test@example.com'})).toString('base64url');
async function geraet(b,sync,link=LINK,extra=''){const c=await b.newContext({viewport:{width:412,height:915},timezoneId:'Europe/Berlin',locale:'de-DE',acceptDownloads:true});
  await c.clock.install({time:new Date('2026-12-27T16:00:00+01:00')});const p=await c.newPage();p.setDefaultTimeout(8000);p.fehler=[];p.on('pageerror',e=>p.fehler.push(e.message));
  await p.exposeFunction('popup',t=>{popups++;assert.deepEqual(JSON.parse(t),['https://www.googleapis.com/auth/spreadsheets','test@example.com'])});
  await p.exposeFunction('dbLesen',()=>schnapp());
  await p.exposeFunction('dbSchreiben',async(id,t)=>{const o=store[id]=store[id]||{i:{}};Object.assign(o.i,JSON.parse(t).i);for(const s of seiten)s.evaluate(t=>window.neu(t),schnapp()).catch(()=>{})});
  if(sync){await c.addInitScript(DB+";localStorage.setItem('marcel-stempelzeit-firebase','{}')");seiten.push(p)}
  if(extra)await c.addInitScript(extra);
  await c.route(u=>!u.href.startsWith('http://localhost'),async r=>{const q=r.request(),u=q.url();
    if(u.includes('gsi/client'))return r.fulfill({contentType:'text/javascript',body:GIS});
    if(!u.includes('sheets.googleapis.com'))return r.abort();
    const h={'access-control-allow-origin':'*','access-control-allow-headers':'*','access-control-allow-methods':'*'};
    if(q.method()==='OPTIONS')return r.fulfill({status:204,headers:h});
    if(kaputt)return r.fulfill({status:kaputt,headers:h,body:'{}'});
    let e;try{e=google(q.method(),u,q.postData())}catch(x){console.log('MOCK',x);p.fehler.push(x.message)}
    r.fulfill({status:e?200:404,headers:h,contentType:'application/json',body:JSON.stringify(e||{})})});
  await p.goto('http://localhost:8124/index.html'+link);return p}
const text=p=>p.textContent('#gtext');
const fertig=async(p,muster=/✓/)=>{await p.waitForTimeout(1700);await p.waitForFunction(()=>!/Wird in/.test(document.getElementById('gtext').textContent),null,{timeout:20000});assert.match(await text(p),muster)};
const zeilen=(f,t)=>{const c=sh(D[f],t).cells,i=f===H?'L':'J',r=[];for(let k=8;k<=47;k++)if(c['B'+k]!==undefined)r.push([c['B'+k],c['C'+k]===undefined?'-':Math.round(c['C'+k]*1440),c['E'+k]||'',c[i+k]||'',c[(f===H?'K':'I')+k]||'']);return r};
const echte=(f,t)=>zeilen(f,t).filter(x=>!/^f/.test(x[3]));
async function eintrag(p,d,a,b){await p.click('#add');await p.fill('#ed',d);await p.fill('#ec',a);await p.fill('#eg',b);await p.click('#esv')}
async function verbinden(p){if(await p.isVisible('#gdlg'))await p.click('#gja');await p.waitForFunction(()=>window.google);await p.click('#gjetzt');await fertig(p)}
(async()=>{const b=await chromium.launch();
  // 1 ohne Link unsichtbar, ungültiger Link
  let p=await geraet(b,false,'');assert(await p.isHidden('#gkarte'));p=await geraet(b,false,'#tabelle=abc');assert(await p.isHidden('#gkarte'));assert.match(await p.textContent('#xmsg'),/ungültig/);
  // 1b Browser ohne Einträge: kein Google-Fenster, kein Zugriff, kein Haken. Mit dem ersten Eintrag geht es normal weiter
  p=await geraet(b,false);await p.click('#gja');await p.waitForFunction(()=>window.google);await p.click('#gjetzt');
  assert.match(await text(p),/keine Einträge/);assert.equal(popups,0);assert(!log.length);
  await p.evaluate(()=>{const k='marcel-stempelzeit-google-v1',g=JSON.parse(localStorage.getItem(k));g.an=true;localStorage.setItem(k,JSON.stringify(g))});
  await p.reload();assert.match(await text(p),/keine Einträge/);assert.deepEqual(p.fehler,[]);
  p=await geraet(b,false);await p.click('#gja');await eintrag(p,'2026-12-01','05:15','17:00');assert.match(await text(p),/Einmal verbinden/);console.log('ok 1');
  // 2 Handy: Einträge, verbinden. Minijob-Bestand von Hand bleibt, auch in alten Monaten
  Object.assign(sh(D[M],'Oktober 2026').cells,{B8:46300,C8:.5,D8:.6,I8:'Einrichtertätigkeit'});Object.assign(sh(D[M],'November 2026').cells,{B9:46340,C9:.5,D9:.6,I9:'von Hand'});
  p=await geraet(b,true);assert(await p.isVisible('#gdlg'));assert(!/tabelle/.test(p.url()));await p.click('#gja');
  await eintrag(p,'2026-12-01','05:15','17:00');await eintrag(p,'2026-11-30','06:00','14:00');
  await p.click('#uadd');await p.fill('#uf','2026-12-28');await p.fill('#ut','2027-01-05').catch(()=>{});await p.click('#usv');
  await verbinden(p);assert.match(await text(p),/\(8 Einträge\)/);
  assert.deepEqual(echte(H,'Dezember 2026').map(x=>x.slice(0,3)),[[46357,315,''],[46384,'-','Urlaub'],[46385,'-','Urlaub'],[46386,'-','Urlaub'],[46387,'-','Urlaub']]);
  assert.deepEqual(zeilen(H,'Januar 2027').map(x=>x[4]||x[2]),['Feiertag: Neujahr','Urlaub','Urlaub','Feiertag: Heilige Drei Könige']);
  assert.equal(sh(D[H],'Dezember 2026').cells.N8,45);assert.match(sh(D[H],'Übersicht').cells.K17,/^=SIGN/);console.log('ok 2');
  // 3 nichts geändert: kein Schreibzugriff
  log.length=0;await p.click('#gjetzt');await fertig(p);assert(!log.some(x=>/batchUpdate|batchClear/.test(x)),log.join());console.log('ok 3');
  // 4 PC: bekommt alles über den Abgleich, trägt ein und löscht einen Tag, den nur das Handy übertragen hat
  const pc=await geraet(b,true);await pc.waitForFunction(()=>S.days.length===2);await verbinden(pc);assert.equal(echte(H,'Dezember 2026').length,5);
  await eintrag(pc,'2026-12-02','06:00','14:00');await fertig(pc);await p.waitForFunction(()=>S.days.length===3);assert.equal(echte(H,'Dezember 2026').length,6);
  const pc2=await geraet(b,true);await pc2.waitForFunction(()=>S.days.length===3);
  await pc2.evaluate(()=>{const x=S.days.find(q=>q.date==='2026-12-02');S.days=S.days.filter(q=>q!==x);save()});await pc2.waitForTimeout(500);await verbinden(pc2);
  assert.equal(echte(H,'Dezember 2026').length,5);console.log('ok 4');
  // 5 Gerät, das einen Eintrag noch nicht kennt, löscht ihn nicht
  const c=sh(D[H],'Dezember 2026').cells,frei=[...Array(40).keys()].map(i=>i+8).find(k=>c['B'+k]===undefined);Object.assign(c,{['B'+frei]:46359,['C'+frei]:.25,['D'+frei]:.5,['L'+frei]:'777'});
  await pc.click('#gjetzt');await fertig(pc);assert(echte(H,'Dezember 2026').some(x=>x[3]==='777'));console.log('ok 5');
  // 6 Eintrag wandert in anderen Monat, Urlaub gelöscht und neu eingetragen: je eine Zeile
  await p.evaluate(()=>{const x=S.days.find(q=>q.date==='2026-11-30');x.date='2026-12-03';const u=S.urlaub.find(q=>q.date==='2026-12-28');u.id=999;save()});await fertig(p);
  assert.equal(echte(H,'November 2026').length,0);assert.equal(echte(H,'Dezember 2026').filter(x=>x[0]===46384).length,1);console.log('ok 6');
  // 7 Minijob: neuer Monat, Bestand bleibt
  await p.click('#mh-mini');await eintrag(p,'2026-12-04','15:00','19:00');await eintrag(p,'2027-01-04','15:00','18:00');await fertig(p);
  assert.equal(echte(M,'Januar 2027').length,1);assert.equal(sh(D[M],'Januar 2027').cells.C4,"='Dezember 2026'!C4");assert.equal(sh(D[M],'Januar 2027').cells.F4,"='Dezember 2026'!H6");
  assert.equal(sh(D[M],'Oktober 2026').cells.I8,'Einrichtertätigkeit');assert.equal(sh(D[M],'November 2026').cells.I9,'von Hand');assert.equal(sh(D[M],'Übersicht').cells.B38,'Januar 2027');console.log('ok 7');
  // 8 Lohn: nur der laufende Monat, zurücknehmen stellt die Formel wieder her
  await p.click('#mh-haupt');await p.fill('#wage','27');await fertig(p);
  for(const f of[H,M]){assert.equal(wert(D[f],sh(D[f],'November 2026'),'C4'),25);assert.equal(sh(D[f],'Dezember 2026').cells.C4,27);assert.equal(wert(D[f],sh(D[f],'Januar 2027'),'C4'),27)}
  await p.fill('#wage','25');await fertig(p);for(const f of[H,M])assert.equal(sh(D[f],'Dezember 2026').cells.C4,"='November 2026'!C4");console.log('ok 8');
  // 9 Kommen/Gehen nach Neuladen: ein Google-Fenster, Datei kommt am PC trotzdem
  await p.reload();await p.waitForFunction(()=>window.google&&window.claude);let vor=popups;await p.click('#in');await p.click('#out');await fertig(p);assert.equal(popups,vor+1);
  assert(echte(H,'Dezember 2026').some(x=>x[0]===46383));
  // 9b Handy mit „Teilen“: solange Google nachfragt, kein Teilen im selben Tipp; mit gültigem Zugang wie bisher
  const q=await geraet(b,false,LINK,"navigator.canShare=()=>true;window.geteilt=0;navigator.share=()=>{window.geteilt++;return Promise.resolve()}");await q.click('#gja');await q.waitForFunction(()=>window.google);
  await q.click('#in');await q.click('#out');assert.equal(await q.evaluate(()=>geteilt),1);
  await q.click('#gjetzt');await fertig(q);await q.reload();await q.waitForFunction(()=>window.google);
  await q.click('#in');await q.click('#out');await fertig(q);assert.equal(await q.evaluate(()=>geteilt),0);assert.match(await q.textContent('#xmsg'),/antippen/);
  await q.click('#in');await q.click('#out');assert.equal(await q.evaluate(()=>geteilt),1);console.log('ok 9');
  // 10 falsches Konto, abgelaufen, noch nicht abgeglichen
  kaputt=403;await p.click('#gjetzt');await fertig(p,/darf die Tabelle nicht/);kaputt=401;await p.click('#gjetzt');await fertig(p,/antippen/);kaputt=0;await p.click('#gjetzt');await fertig(p);
  await p.evaluate(()=>{window.merk=SR;SR=null;log=1});log.length=0;await p.click('#gjetzt');await p.clock.runFor(17000).catch(()=>{});await fertig(p,/noch nicht abgeglichen/);assert(!log.length);console.log('ok 10');
  if(process.argv[2]){await pc.setViewportSize({width:412,height:1500});await pc.screenshot({path:process.argv[2]})}
  for(const x of[p,pc,pc2,q])assert.deepEqual(x.fehler,[]);
  await b.close();srv.close();console.log('alles ok')})().catch(e=>{console.error(e);process.exit(1)});
