/* Stempelzeit zum Weitergeben: Übertragung in eine eigene Google-Tabelle.
   ---------------------------------------------------------------------
   - Jeder meldet sich mit dem eigenen Google-Konto an. Die App legt dort je Job eine Tabelle an (aus vorlagen/*.xlsx)
     und trägt die Zeiten direkt ein. Es gibt keinen Server dazwischen.
   - Berechtigung nur „drive.file“: Die App sieht ausschließlich Dateien, die sie selbst angelegt hat.
   - localStorage bleibt der Arbeitsstand. In die Tabelle geht nur, was sich seit der letzten Übertragung geändert hat (G.done).
   - Der Zugang von Google gilt eine Stunde und wird nicht gespeichert. Danach holt ihn die App beim nächsten „Gehen“
     oder „Jetzt übertragen“ neu, denn Google erlaubt das nur nach einem Fingertipp.
   Einrichtung der Kennung: siehe app/README.md. Ohne Kennung bleibt die Google-Karte unsichtbar. */
var GOOGLE_CLIENT_ID='403946147329-rf7elb297ilviu85lrbhgq217cs8unvj.apps.googleusercontent.com';

(function(){
if(!GOOGLE_CLIENT_ID){document.getElementById('sync').textContent='Einträge sind auf diesem Gerät gespeichert';return}

var GKEY='stempelzeit-app-google-v1',SCOPE='https://www.googleapis.com/auth/drive.file';
var DRIVE='https://www.googleapis.com/drive/v3/',UPLOAD='https://www.googleapis.com/upload/drive/v3/files',SHEETS='https://sheets.googleapis.com/v4/spreadsheets/';
var XLSX='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
var ERSTE=8,LETZTE=47,UEB='Übersicht';
// Hauptjob-Spalte N (versteckt): Pause in Minuten aus der App. Ist sie gefüllt, rechnet die Zeile mit den genauen Zeiten.
// Aufbau der Tabellen wie in excel/vorlagen/build_vorlage_*.py und google-sheets/Stempelzeit.gs
var ART={
  Hauptjob:{id:'L',idx:10,breite:13,ende:'N',rest:'K',vorgaben:['C4','D4','E4','F4'],uebErste:17,
    ueb:[['D','C6'],['E','D6'],['F','E6'],['G','H6'],['H','G6'],['I','J4']]},
  Minijob:{id:'J',idx:8,breite:9,ende:'J',rest:'I',vorgaben:['C4','D4','E4'],uebErste:26,
    ueb:[['D','C6'],['E','F6'],['F','H4'],['G','G6'],['H','H6']]}
};
var JOBS=['Hauptjob','Minijob'];
var G=leer(),token=null,ablauf=0,laeuft=false,nochmal=false,uhr=null;
try{var p=JSON.parse(localStorage.getItem(GKEY)||'null');if(p&&p.jobs)G=p}catch(e){}

function leer(){return {an:false,mail:'',jobs:{Hauptjob:neuerJob(),Minijob:neuerJob()}}}
function neuerJob(){return {datei:'',done:{},set:{},land:null,regeln:''}}
function merken(){try{localStorage.setItem(GKEY,JSON.stringify(G))}catch(e){}}
function el(id){return document.getElementById(id)}
function melden(t){el('sync').textContent=t;el('gtext').textContent=t}
function fehler(code,text){var e=new Error(text||code);e.code=code;return e}

/* ---------- Anmeldung ---------- */
function bibliothek(){
  if(window.google&&google.accounts)return;
  if(el('gis'))el('gis').remove();
  var s=document.createElement('script');s.id='gis';s.src='https://accounts.google.com/gsi/client';s.async=true;document.head.appendChild(s);
}
function gueltig(){return token&&Date.now()<ablauf}
// Muss direkt aus einem Fingertipp heraus aufgerufen werden, sonst blockiert der Browser das Google-Fenster
function anmelden(){
  if(gueltig())return Promise.resolve();
  return new Promise(function(ok,nein){
    if(!(window.google&&google.accounts&&google.accounts.oauth2)){bibliothek();nein(fehler('bibliothek'));return}
    google.accounts.oauth2.initTokenClient({
      client_id:GOOGLE_CLIENT_ID,scope:SCOPE,prompt:'',login_hint:G.mail||undefined,
      callback:function(r){
        if(r.error||!r.access_token){nein(fehler('abgelehnt'));return}
        if(!google.accounts.oauth2.hasGrantedAllScopes(r,SCOPE)){nein(fehler('recht'));return}
        token=r.access_token;ablauf=Date.now()+(+r.expires_in-60)*1000;ok();
      },
      error_callback:function(e){nein(fehler(e&&e.type==='popup_failed_to_open'?'popup':'abgelehnt'))}
    }).requestAccessToken();
  });
}

/* ---------- Google-Schnittstellen ---------- */
function api(methode,url,daten,versuch){
  var opt={method:methode,headers:{Authorization:'Bearer '+token}};
  if(daten instanceof Blob)opt.body=daten;
  else if(daten){opt.body=JSON.stringify(daten);opt.headers['Content-Type']='application/json'}
  return fetch(url,opt).then(function(a){
    if(a.ok)return a.json();
    if(a.status===401){token=null;throw fehler('abgelaufen')}
    if(a.status===404)throw fehler('fehlt');
    // Nur Anfragen wiederholen, die beim zweiten Mal nichts doppelt anlegen
    if((a.status===429||a.status===503)&&!versuch&&!/(\/files\?uploadType|:batchUpdate$)/.test(url.replace('/values:batchUpdate','')))
      return new Promise(function(w){setTimeout(w,3000)}).then(function(){return api(methode,url,daten,1)});
    return a.text().then(function(t){var m='';try{m=JSON.parse(t).error.message}catch(e){}throw fehler('google',a.status+(m?': '+m.slice(0,120):''))});
  },function(){throw fehler('netz')});
}
function blatt(name,bereich){return "'"+name+"'!"+bereich}
function lesen(datei,bereiche){
  return api('GET',SHEETS+datei+'/values:batchGet?valueRenderOption=UNFORMATTED_VALUE&dateTimeRenderOption=SERIAL_NUMBER&'+
    bereiche.map(function(b){return 'ranges='+encodeURIComponent(b)}).join('&')).then(function(r){return r.valueRanges.map(function(v){return v.values||[]})});
}
// Leere Werte nicht schreiben, sondern die Zellen löschen: Mit RAW wird aus '' ein leerer Text, und an dem scheitern
// Formeln wie NETWORKDAYS mit #VALUE!. Erst löschen, dann schreiben, denn eine frei gewordene Zeile kann gleich neu belegt sein.
function schreiben(datei,liste,formeln){
  var weg=[],data=[];
  liste.forEach(function(x){
    var t=/^(.*!)([A-Z])(\d+)/.exec(x[0]),spalte=t[2].charCodeAt(0),zeile=+t[3],voll=false;
    x[1].forEach(function(z,i){z.forEach(function(w,j){
      if(w!==''){voll=true;return}
      if(j&&z[j-1]==='')return;
      var e=j;while(z[e+1]==='')e++;
      weg.push({b:t[1],c:String.fromCharCode(spalte+j),d:String.fromCharCode(spalte+e),von:zeile+i,bis:zeile+i});
    })});
    if(voll)data.push({range:x[0],values:x[1].map(function(z){return z.map(function(w){return w===''?null:w})})});
  });
  // Untereinander liegende Bereiche zusammenfassen
  weg=weg.reduce(function(r,x){var v=r[r.length-1];if(v&&v.b===x.b&&v.c===x.c&&v.d===x.d&&v.bis===x.von-1)v.bis=x.bis;else r.push(x);return r},[]);
  return (weg.length?api('POST',SHEETS+datei+'/values:batchClear',{ranges:weg.map(function(x){return x.b+x.c+x.von+':'+x.d+x.bis})}):Promise.resolve()).then(function(){
    return data.length?api('POST',SHEETS+datei+'/values:batchUpdate',{valueInputOption:formeln?'USER_ENTERED':'RAW',data:data}):null;
  });
}
function umbauen(datei,anfragen){return api('POST',SHEETS+datei+':batchUpdate',{requests:anfragen})}
function suchen(job){
  return api('GET',DRIVE+'files?orderBy=createdTime&fields=files(id,appProperties)&q='+encodeURIComponent(
    "trashed=false and appProperties has { key='stempelzeit' and value='"+job+"' }")).then(function(r){return r.files[0]||null});
}
function anlegen(job){
  return fetch('vorlagen/'+job+'.xlsx').then(function(a){if(!a.ok)throw fehler('netz');return a.blob()},function(){throw fehler('netz')}).then(function(x){
    var g='stempelzeit'+Date.now();
    var kopf={name:'Stempelzeit '+job,mimeType:'application/vnd.google-apps.spreadsheet',appProperties:{stempelzeit:job}};
    return api('POST',UPLOAD+'?uploadType=multipart&fields=id',new Blob(['--'+g+'\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n'+JSON.stringify(kopf)+
      '\r\n--'+g+'\r\nContent-Type: '+XLSX+'\r\n\r\n',x,'\r\n--'+g+'--'],{type:'multipart/related; boundary='+g}));
  }).then(function(d){
    G.jobs[job]=neuerJob();G.jobs[job].datei=d.id;merken();
    return umbauen(d.id,[{updateSpreadsheetProperties:{properties:{locale:'de_DE',timeZone:'Europe/Berlin'},fields:'locale,timeZone'}}]).then(function(){return d.id});
  });
}
// Datei des Jobs finden. Gelöschte oder in den Papierkorb gelegte Tabellen gelten als nicht vorhanden.
function dateiFinden(job){
  var J=G.jobs[job];
  // fund: Zusatzangaben an der Datei, nur für das Übernehmen auf einem neuen Handy
  function neu(){return suchen(job).then(function(d){G.jobs[job]=neuerJob();if(d){G.jobs[job].datei=d.id;fund[job]=d.appProperties||{}}merken();return d?d.id:''})}
  if(!J.datei)return neu();
  return api('GET',DRIVE+'files/'+J.datei+'?fields=id,trashed').then(function(d){return d.trashed?neu():d.id},function(e){if(e.code==='fehlt')return neu();throw e});
}

/* ---------- Monatsblätter ---------- */
function monatName(m){return monthLabel(m)}
function monatAus(name){var t=/^(\S+) (\d{4})$/.exec(name),i=t?MN.indexOf(t[1]):-1;return i<0?'':t[2]+'-'+pad(i+1)}
function blaetter(datei){
  return api('GET',SHEETS+datei+'?fields=sheets.properties(sheetId,title,index,gridProperties.rowCount)').then(function(r){
    var b={monate:{},liste:[],ueb:null};
    r.sheets.forEach(function(s){
      var q=s.properties,m=monatAus(q.title);
      if(m){b.monate[m]=q;b.liste.push(m)}
      if(q.title===UEB)b.ueb=q;
      if(q.title==='Feiertage')b.feiertage=q;
    });
    b.liste.sort();
    if(!b.liste.length)throw fehler('google','In der Tabelle gibt es kein Monatsblatt mehr');
    return b;
  });
}
// Fehlende Monate bis m nacheinander als Kopie des letzten Monats anlegen
function monateBis(datei,job,b,m){
  var letzter=b.liste[b.liste.length-1];
  if(m<=letzter)return Promise.resolve();
  var cfg=ART[job],neu=shiftMonth(letzter,1),alt=monatName(letzter),name=monatName(neu),vor=b.monate[letzter];
  var id=1+Math.floor(Math.random()*2e9),a=neu.split('-');
  return umbauen(datei,[{duplicateSheet:{sourceSheetId:vor.sheetId,insertSheetIndex:vor.index+1,newSheetId:id,newSheetName:name}}]).then(function(){
    return api('POST',SHEETS+datei+'/values:batchClear',{ranges:[blatt(name,'B8:E47'),blatt(name,cfg.rest+'8:'+cfg.id+'47')].concat(cfg.ende!==cfg.id?[blatt(name,cfg.ende+'8:'+cfg.ende+'47')]:[])});
  }).then(function(){
    return schreiben(datei,[[blatt(name,'B4'),[[seriell(a[0]+'-'+a[1]+'-01')]]]]);
  }).then(function(){
    var fl=cfg.vorgaben.map(function(z){return [blatt(name,z),[['='+blatt(alt,z)]]]});
    if(job==='Minijob')fl.push([blatt(name,'F4'),[['='+blatt(alt,'H6')]]]);   // H6 ist nie negativ
    return schreiben(datei,fl,true);
  }).then(function(){return b.ueb?uebersicht(datei,cfg,b.ueb,name):null}).then(function(){
    b.monate[neu]={sheetId:id,title:name,index:vor.index+1};b.liste.push(neu);
    return monateBis(datei,job,b,m);
  });
}
function uebersicht(datei,cfg,u,name){
  return lesen(datei,[blatt(UEB,'B1:B')]).then(function(r){
    var z=Math.max(r[0].length+1,cfg.uebErste),n=cfg.ueb.length+2,an=[];
    if(z>u.gridProperties.rowCount){an.push({appendDimension:{sheetId:u.sheetId,dimension:'ROWS',length:24}});u.gridProperties.rowCount+=24}
    if(z>cfg.uebErste){
      var q=function(zeile){return {sheetId:u.sheetId,startRowIndex:zeile-1,endRowIndex:zeile,startColumnIndex:1,endColumnIndex:1+n}};
      an.push({copyPaste:{source:q(z-1),destination:q(z),pasteType:'PASTE_NORMAL'}});
    }
    return (an.length?umbauen(datei,an):Promise.resolve()).then(function(){return schreiben(datei,[[blatt(UEB,'B'+z),[[name]]]])}).then(function(){
      return schreiben(datei,[[blatt(UEB,'C'+z),[['=YEAR('+blatt(name,'B4')+')']]]].concat(
        cfg.ueb.map(function(p){return [blatt(UEB,p[0]+z),[['='+blatt(name,p[1])]]]})),true);
    });
  });
}

/* Jahresübersicht Hauptjob: Sollstunden und Feiertagslohn zählen erst ab dem Monat des ersten Eintrags und nur für Monate,
   die schon begonnen haben. Spalte K (ausgeblendet) ist 1 ab diesem Monat. Die Monatsblätter bleiben unverändert.
   Formeln ohne Trennzeichen, denn ob Google „;“ oder „,“ erwartet, hängt von der Sprache der Tabelle ab.
   UEB_STAND hochzählen, wenn schon angelegte Tabellen die Formeln neu bekommen sollen */
var UEB_STAND=1;
function uebersichtAb(datei,b){
  if(!b.ueb)return Promise.resolve();
  var e=ART.Hauptjob.uebErste;
  return lesen(datei,[blatt(UEB,'B'+e+':B')]).then(function(r){
    var fl=[],vor='K'+(e-1);
    r[0].forEach(function(q,i){
      var m=monatAus(String(q[0]||'')),z=e+i,n=monatName(m||'2026-01'),da="("+blatt(n,'B4')+'<=TODAY())*K'+z;
      if(!b.monate[m])return;
      fl.push([blatt(UEB,'E'+z+':F'+z),[['='+da+'*'+blatt(n,'D6'),'=D'+z+'-E'+z]]],
        [blatt(UEB,'I'+z),[['='+blatt(n,'J4')+'-'+blatt(n,'H4')+'*(1-'+da+')']]],
        [blatt(UEB,'K'+z),[['=SIGN(N('+vor+')+COUNT('+blatt(n,'C'+ERSTE+':D'+LETZTE)+')+'+blatt(n,'G6')+'+'+blatt(n,'I6')+')']]]);
      vor='K'+z;
    });
    return schreiben(datei,fl,true);
  }).then(function(){
    return umbauen(datei,[{updateDimensionProperties:{range:{sheetId:b.ueb.sheetId,dimension:'COLUMNS',startIndex:10,endIndex:11},properties:{hiddenByUser:true},fields:'hiddenByUser'}}]);
  });
}

/* ---------- Einträge ---------- */
// Tageszahl wie in Google Sheets, unabhängig von Zeitzonen
function seriell(d){var a=d.split('-');return Math.round((Date.UTC(+a[0],+a[1]-1,+a[2])-Date.UTC(1899,11,30))/864e5)}
function ausSeriell(n){return new Date(Date.UTC(1899,11,30)+n*864e5).toISOString().slice(0,10)}
// Soll-Stand eines Jobs: ID -> {m: Monat, z: [Datum, Kommen, Gehen, Art bzw. Pause], p: Pause (nur Hauptjob)}
function soll(job){
  var r={};
  function put(x,c,g,e,p){r[x.id]={m:x.date.slice(0,7),z:[seriell(x.date),c,g,e],p:p}}
  if(job==='Minijob')S.mdays.forEach(function(x){put(x,x.c/1440,x.g%1440/1440,miniInfo(x).abzug||'')});
  else{
    S.days.forEach(function(x){put(x,x.c/1440,x.g%1440/1440,'',x.g-x.c-x.net)});
    S.urlaub.forEach(function(x){put(x,'','','Urlaub','')});
    S.krank.forEach(function(x){put(x,'','','Krank','')});
  }
  return r;
}
function sig(e){return e.m+JSON.stringify([e.z,e.p])}
// Was seit der letzten Übertragung neu, geändert oder gelöscht ist: Monat -> {setzen:[ID], loeschen:[ID]}
function aenderungen(job,s,alles){
  var done=G.jobs[job].done,r={};
  function m(k){return r[k]=r[k]||{setzen:[],loeschen:[]}}
  Object.keys(s).forEach(function(id){
    var d=done[id];
    if(d&&d.slice(0,7)!==s[id].m)m(d.slice(0,7)).loeschen.push(id);
    if(alles||d!==sig(s[id]))m(s[id].m).setzen.push(id);
  });
  Object.keys(done).forEach(function(id){if(!s[id])m(done[id].slice(0,7)).loeschen.push(id)});
  return r;
}
function offen(){
  var n={};
  JOBS.forEach(function(job){var a=aenderungen(job,soll(job));Object.keys(a).forEach(function(m){a[m].setzen.concat(a[m].loeschen).forEach(function(id){n[job+id]=1})})});
  return Object.keys(n).length;
}
function gleich(a,b){
  if(a===undefined||a===null)a='';
  return typeof a==='number'&&typeof b==='number'?Math.abs(a-b)<0.0001:String(a)===String(b);
}
// Feiertage Montag bis Freitag als eigene Zeilen: nur Datum und Name in der Bemerkung. Bezahlt werden sie oben im Blatt (H4),
// deshalb bleibt die Zeile ohne Zeiten und ohne Art. Die ID beginnt mit „f“, damit ein neues Handy sie nicht als Eintrag einliest.
// ZEILEN_STAND hochzählen, wenn die Zeilen in allen Monaten neu geschrieben werden sollen
var ZEILEN_STAND='/1';
function ftId(nr){return /^f\d{8}$/.test(nr)}
function ftZeilen(m){
  var r={},t=feiertage(+m.slice(0,4));
  Object.keys(t).forEach(function(d){
    if(d.slice(0,7)===m&&seriell(d)%7>1)r['f'+d.replace(/-/g,'')]={d:seriell(d),n:'Feiertag: '+t[d]};   // Rest 0 = Samstag, 1 = Sonntag
  });
  return r;
}
/* Ein Monatsblatt an den Soll-Stand anpassen und nach Datum sortieren. Jeder Eintrag hat über die App-ID seine eigene Zeile.
   Zeilen ohne App-ID (von Hand) bleiben stehen, außer sie haben denselben Tag und dieselbe Kommen-Zeit bzw. dieselbe Art.
   Ergebnis: Anfragen für umbauen(). Google führt sie ganz oder gar nicht aus, so geht beim Verschieben keine Zeile verloren. */
function blattAnpassen(job,m,sheetId,zeilen,auf,s,voll){
  var cfg=ART[job],id=cfg.idx,rest=id-1,pn=cfg.ende!==cfg.id?cfg.breite-1:0,z=[],i;
  var gruppen=[[0,1,2,3],[rest,id]].concat(pn?[[pn]]:[]),ft=job==='Hauptjob'?ftZeilen(m):{};
  for(i=0;i<=LETZTE-ERSTE;i++){z[i]=(zeilen[i]||[]).slice();while(z[i].length<cfg.breite)z[i].push('')}
  var alt=z.map(function(q){return q.slice()});
  function finde(f){for(var k=0;k<z.length;k++)if(f(z[k]))return k;return -1}
  function idVon(q){return String(q[id]).trim()}
  function belegt(q){return idVon(q)||q[0]!==''||q[1]!==''||q[2]!==''||q[rest]!==''}
  function frei(){return finde(function(q){return !belegt(q)})}
  function leeren(k){gruppen.forEach(function(g){g.forEach(function(c){z[k][c]=''})})}
  auf.loeschen.forEach(function(nr){var k=finde(function(q){return idVon(q)===nr});if(k>=0)leeren(k)});
  z.forEach(function(q,k){if(ftId(idVon(q))&&!ft[idVon(q)])leeren(k)});
  auf.setzen.forEach(function(nr){
    var e=s[nr].z;
    var k=finde(function(q){return idVon(q)===nr});
    if(k<0)k=finde(function(q){return !idVon(q)&&q[0]===e[0]&&(e[1]===''?q[3]===e[3]:q[1]!==''&&gleich(q[1],e[1]))});
    if(k<0)k=frei();
    if(k<0){k=finde(function(q){return ftId(idVon(q))});if(k>=0)leeren(k)}   // Einträge gehen vor Feiertagszeilen
    if(k<0){voll.push(monatName(m));delete s[nr];return}
    e.forEach(function(w,n){z[k][n]=w});z[k][id]=nr;if(pn)z[k][pn]=s[nr].p;
  });
  Object.keys(ft).forEach(function(nr){
    if(finde(function(q){return idVon(q)===nr})>=0)return;
    var k=frei();if(k<0)return;
    z[k][0]=ft[nr].d;z[k][rest]=ft[nr].n;z[k][id]=nr;
  });
  // Zeilen der App nach Tag und Kommen ordnen, Zeilen von Hand behalten ihren Platz
  function zahl(w){return typeof w==='number'?w:w===''?-1:1e9}
  var app=z.filter(idVon).map(function(q){return q.slice()}).sort(function(a,b){return zahl(a[0])-zahl(b[0])||zahl(a[1])-zahl(b[1])});
  z.forEach(function(q,k){
    if(belegt(q)&&!idVon(q))return;
    var n=app.shift();
    if(n)gruppen.forEach(function(g){g.forEach(function(c){q[c]=n[c]})});else leeren(k);
  });
  var an=[];
  z.forEach(function(q,k){gruppen.forEach(function(g){
    if(g.every(function(c){return gleich(alt[k][c],q[c])}))return;
    an.push({updateCells:{start:{sheetId:sheetId,rowIndex:ERSTE-1+k,columnIndex:1+g[0]},fields:'userEnteredValue',rows:[{values:g.map(function(c){
      return q[c]===''?{}:{userEnteredValue:typeof q[c]==='number'?{numberValue:q[c]}:typeof q[c]==='boolean'?{boolValue:q[c]}:{stringValue:String(q[c])}}})}]}});
  })});
  return an;
}
/* Lohn und Zuschläge: Ein Monatsblatt kennt nur einen Satz Werte. Der erste Monat bekommt die damals gültigen,
   danach nur Monate, in denen sich etwas geändert hat (Stand am Monatsende). Alle anderen übernehmen per Formel. */
function vorgabenWerte(job,m){
  var e=werte(setAm(m+'-31'));
  return job==='Minijob'?[e.mw||e.wage||'']:[e.wage||'',e.ot/100,e.ct,e.uz/100];
}
function vorgaben(job,erster){
  var r={};r[erster]=vorgabenWerte(job,erster);
  Object.keys(S.hist).sort().forEach(function(k){var m=k.slice(0,7);if(m>erster)r[m]=vorgabenWerte(job,m)});
  Object.keys(G.jobs[job].set).forEach(function(m){if(!r[m])r[m]=vorgabenWerte(job,m)});
  return r;
}

// Feiertage des gewählten Bundeslands für zehn Jahre in das Blatt „Feiertage“ (Bereich A2:A200)
// FT_STAND hochzählen, wenn schon angelegte Tabellen das Blatt neu bekommen sollen
var FT_STAND='/2';
function feiertageZellen(){
  var z=[],y,t;
  for(y=2026;y<2036;y++){t=feiertage(y);Object.keys(t).sort().forEach(function(d){z.push([seriell(d),t[d]])})}
  while(z.length<199)z.push(['','']);
  return [["'Feiertage'!B1",[['Feiertag ('+(landName()||'bundesweit')+')']]],["'Feiertage'!A2:B200",z]];
}
// Bundesland, Rundung und Pausen stehen als Zusatzangabe an der Datei, damit ein neues Handy sie wiederfindet (Google: höchstens 124 Zeichen)
function regelnText(){
  var alt=Object.keys(S.hist).sort().slice(-5).map(function(k){var e=werte(S.hist[k]);return k+':'+e.p6+'/'+e.p9+'/'+e.mp});
  return {regeln:[S.set.land,S.set.rd,S.set.p6+'/'+S.set.p9+'/'+S.set.mp].join('|'),pausen:alt.join(',')};
}
var fund={};

/* ---------- Übertragen ---------- */
function jobUebertragen(job,alles){
  var s=soll(job),J=G.jobs[job];
  if(!Object.keys(s).length&&!Object.keys(J.done).length)return Promise.resolve([]);
  return dateiFinden(job).then(function(id){return id||anlegen(job)}).then(function(datei){
    J=G.jobs[job];
    var a=aenderungen(job,s,alles),voll=[],land=J.land,zeilen={},stand=job==='Hauptjob'?S.set.land+ZEILEN_STAND:ZEILEN_STAND;
    return blaetter(datei).then(function(b){
      var erster=b.liste[0],vg=vorgaben(job,erster),neu=Object.keys(vg).filter(function(m){return J.set[m]!==JSON.stringify(vg[m])});
      Object.keys(a).forEach(function(m){if(m<erster){a[m].setzen.forEach(function(nr){delete s[nr]});if(a[m].setzen.length)voll.push(monatName(m)+' (Blatt fehlt)');delete a[m]}});
      var ziel=Object.keys(a).concat(neu).sort().pop();
      if(ziel>b.liste[b.liste.length-1]){J.ueb=0;merken()}   // neue Monate brauchen auch die Formeln der Übersicht
      return (ziel?monateBis(datei,job,b,ziel):Promise.resolve()).then(function(){
        return job==='Hauptjob'&&J.ueb!==UEB_STAND?uebersichtAb(datei,b).then(function(){J.ueb=UEB_STAND;merken()}):null;
      }).then(function(){
        // Monate, in denen die Feiertagszeilen fehlen oder zu einem anderen Bundesland gehören
        b.liste.forEach(function(m){zeilen[m]=stand;if((alles||(J.zeilen||{})[m]!==stand)&&!a[m])a[m]={setzen:[],loeschen:[]}});
        // Gelöschte Zwischenmonate nicht anfassen
        var ms=Object.keys(a).sort().filter(function(m){
          if(b.monate[m])return true;
          a[m].setzen.forEach(function(nr){delete s[nr]});if(a[m].setzen.length)voll.push(monatName(m)+' (Blatt fehlt)');return false;
        });
        if(!ms.length)return null;
        return lesen(datei,ms.map(function(m){return blatt(monatName(m),'B'+ERSTE+':'+ART[job].ende+LETZTE)})).then(function(t){
          var an=ms.reduce(function(d,m,i){return d.concat(blattAnpassen(job,m,b.monate[m].sheetId,t[i],a[m],s,voll))},[]);
          return an.length?umbauen(datei,an):null;
        });
      }).then(function(){
        var data=[];
        neu.forEach(function(m){if(b.monate[m])data.push([blatt(monatName(m),'C4'+(job==='Hauptjob'?':F4':'')),[vg[m]]])});
        if(job==='Hauptjob'&&b.feiertage&&J.land!==S.set.land+FT_STAND){land=S.set.land+FT_STAND;data=data.concat(feiertageZellen())}
        return schreiben(datei,data);
      }).then(function(){
        var q=regelnText(),t=JSON.stringify(q);
        return J.regeln===t?null:api('PATCH',DRIVE+'files/'+datei+'?fields=id',{appProperties:q}).then(function(){J.regeln=t});
      }).then(function(){
        J.land=land;J.zeilen=zeilen;J.done={};Object.keys(s).forEach(function(nr){J.done[nr]=sig(s[nr])});
        // In übersprungenen Monaten bleibt der Eintrag offen und wird beim nächsten Mal wieder versucht
        J.set={};Object.keys(vg).forEach(function(m){J.set[m]=JSON.stringify(vg[m])});
        merken();return voll;
      });
    });
  });
}
function uebertragen(alles){
  clearTimeout(uhr);
  if(laeuft){nochmal=true;return Promise.resolve()}
  laeuft=true;nochmal=false;melden('Wird in deine Google-Tabelle übertragen …');
  return jobUebertragen('Hauptjob',alles).then(function(v){return jobUebertragen('Minijob',alles).then(function(w){return v.concat(w)})}).then(function(voll){
    laeuft=false;zeigen();
    if(voll.length)melden('Kein Platz in der Google-Tabelle: '+voll.filter(function(x,i){return voll.indexOf(x)===i}).join(', ')+'. Die Zeiten bleiben in der App.');
    if(nochmal)return uebertragen();
  },function(e){laeuft=false;zeigen(e)});
}

/* ---------- Vorhandene Tabelle übernehmen (neues Handy) ---------- */
function uebernehmenAusGoogle(){
  var leerVorher=!S.days.length&&!S.mdays.length&&!S.urlaub.length&&!S.krank.length&&!+S.set.wage&&!+S.set.mw,texte=[],lohn={},n=0;
  function job(name){
    return dateiFinden(name).then(function(datei){
      if(!datei)return;
      return blaetter(datei).then(function(b){
        var br=[];b.liste.forEach(function(m){br.push(blatt(monatName(m),'B'+ERSTE+':'+ART[name].ende+LETZTE),blatt(monatName(m),'C4:F4'))});
        return lesen(datei,br).then(function(t){
          var csv=['ID;Datum;Kommen;Gehen;'+(name==='Minijob'?'Pausenabzug':'Art;Pause')];
          b.liste.forEach(function(m,i){
            var v=t[2*i+1][0]||[];(lohn[m]=lohn[m]||{})[name]=v;
            t[2*i].forEach(function(q){
              var nr=String(q[ART[name].idx]||'');if(!/^\d+$/.test(nr)||typeof q[0]!=='number')return;
              var zeit=function(w){return typeof w==='number'?hm(Math.round(w*1440)%1440):''};
              csv.push([nr,csvDatum(ausSeriell(Math.floor(q[0]))),zeit(q[1]),zeit(q[2]),q[3]===undefined?'':q[3],name==='Hauptjob'&&typeof q[12]==='number'?q[12]:''].join(';'));
            });
          });
          texte.push(csv.join('\n'));
        });
      });
    });
  }
  return job('Hauptjob').then(function(){return job('Minijob')}).then(function(){
    if(leerVorher)lohnUebernehmen(lohn);
    texte.forEach(function(t){n+=csvEinlesen(t).neu});
    if(texte.length){lokalSpeichern();felderZeigen();render()}
    return n;
  });
}
// Aus den Monatswerten wieder „gilt ab“-Stände machen
function lohnUebernehmen(lohn){
  var jetzt=realMonth(),vor=null,H=[],P=[];
  function zahl(x,std){return typeof x==='number'?x:std}
  function prozent(x,std){return typeof x==='number'?Math.round(x*10000)/100:std}
  Object.keys(lohn).sort().forEach(function(m){
    if(m>jetzt)return;
    var h=lohn[m].Hauptjob||[],i=lohn[m].Minijob||[],w=werte({wage:zahl(h[0],0),ot:prozent(h[1],25),ct:zahl(h[2],7.5),uz:prozent(h[3],30)});
    if(typeof i[0]==='number'&&i[0]!==w.wage)w.mw=i[0];
    if(!w.wage&&!w.mw)return;
    if(vor&&canon(vor)!==canon(w))H.push([m+'-01',vor]);
    vor=w;
  });
  vor=vor||werte(S.set);
  // Regeln von der Datei
  var a=fund.Hauptjob||fund.Minijob||{},r=/^(\w*)\|([vm])\|(\d+)\/(\d+)(?:\/([01]))?$/.exec(a.regeln||'');
  if(r){S.set.land=LAND[r[1]]?r[1]:'';S.set.rd=r[2];vor.p6=+r[3];vor.p9=+r[4];vor.mp=r[5]==='0'?0:1}
  (a.pausen||'').split(',').forEach(function(t){var q=/^(\d{4}-\d\d-\d\d):(\d+)\/(\d+)(?:\/([01]))?$/.exec(t);if(q)P.push([q[1],{p6:+q[2],p9:+q[3],mp:q[4]==='0'?0:1}])});
  function am(l,k){var x=l.filter(function(q){return q[0]>=k})[0];return x?x[1]:vor}
  H.concat(P).map(function(q){return q[0]}).sort().forEach(function(k){var e=werte(am(H,k)),p=am(P,k);e.p6=p.p6;e.p9=p.p9;e.mp=p.mp;S.hist[k]=e});
  var ks=Object.keys(S.hist).sort();ks.forEach(function(k,i){if(canon(S.hist[k])===canon(i+1<ks.length?S.hist[ks[i+1]]:vor))delete S.hist[k]});
  Object.keys(vor).forEach(function(k){S.set[k]=vor[k]});
}

/* ---------- Oberfläche ---------- */
function grund(e){
  return {bibliothek:'Google ist noch nicht geladen. Bitte gleich noch einmal antippen.',
    popup:'Der Browser hat das Google-Fenster blockiert. Bitte Pop-ups für diese Seite erlauben.',
    abgelehnt:'Die Google-Anmeldung wurde abgebrochen.',
    recht:'Ohne das Häkchen für Google Drive kann die App keine Tabelle anlegen. Bitte noch einmal verbinden und das Häkchen setzen.',
    abgelaufen:'Bitte „Jetzt übertragen“ antippen.',
    netz:'Keine Verbindung zu Google.'}[e.code]||'Google meldet einen Fehler'+(e.message?' ('+e.message+')':'')+'.';
}
function zeigen(e){
  el('gkarte').hidden=false;el('gan').hidden=G.an;el('gjetzt').hidden=!G.an;el('gaus').hidden=!G.an;
  JOBS.forEach(function(j){var a=el('gl-'+j),d=G.jobs[j].datei;a.hidden=!(G.an&&d);if(d)a.href='https://docs.google.com/spreadsheets/d/'+encodeURIComponent(d)+'/edit'});
  if(!G.an){
    el('sync').textContent='Nur auf diesem Gerät gespeichert';
    el('gtext').textContent=(e?grund(e)+' ':'')+'Die App kann deine Zeiten automatisch in eine Tabelle in deinem eigenen Google-Konto eintragen. Das ist freiwillig, sie funktioniert auch ohne.';
    return;
  }
  var n=offen();
  if(e||n)melden((e?grund(e)+' ':'')+(n===1?'1 Änderung ist':n?n+' Änderungen sind':'')+(n?' noch nicht in der Google-Tabelle.':''));
  else if(!JOBS.some(function(j){return G.jobs[j].datei}))melden('Mit Google verbunden. Deine Tabelle entsteht mit dem ersten Eintrag.');
  else{el('sync').textContent='✓ In deiner Google-Tabelle';el('gtext').textContent='Alle Zeiten sind in deiner Google-Tabelle'+(G.mail?' ('+G.mail+')':'')+'.'}
}
function dialog(titel,text,knopf,ja){
  el('gdt').textContent=titel;el('gdh').textContent=text;el('gja').textContent=knopf;el('gdlg').className='dlg on';
  el('gja').onclick=function(){el('gdlg').className='dlg';ja()};
}
el('gno').onclick=function(){el('gdlg').className='dlg'};
el('gan').onclick=function(){
  bibliothek();
  dialog('Mit Google verbinden','Die App legt in deinem Google Drive eine Tabelle an und trägt deine Zeiten dort ein. Sie sieht nur Tabellen, die sie selbst angelegt hat, sonst nichts in deinem Drive. Setze im Google-Fenster das Häkchen für Google Drive, falls es dort steht.','Weiter',function(){
    anmelden().then(function(){
      melden('Verbunden, einen Moment …');
      return api('GET',DRIVE+'about?fields=user(emailAddress)').then(function(r){G.mail=r.user.emailAddress||''});
    }).then(uebernehmenAusGoogle).then(function(n){
      G.an=true;merken();
      return uebertragen(true).then(function(){if(n)el('gtext').textContent+=' '+n+' Einträge aus der vorhandenen Tabelle übernommen.'});
    }).catch(zeigen);
  });
};
el('gjetzt').onclick=function(){anmelden().then(function(){return uebertragen(true)}).catch(zeigen)};
el('gaus').onclick=function(){
  dialog('Verbindung trennen','Die App trägt dann nichts mehr in deine Google-Tabelle ein. Die Tabelle und die Einträge in der App bleiben erhalten.','Trennen',function(){
    if(gueltig()&&window.google)google.accounts.oauth2.revoke(token,function(){});
    token=null;G=leer();merken();zeigen();
  });
};
// Aus der App: nach dem Ausstempeln (Fingertipp, darf Google fragen) und nach jeder anderen Änderung (still)
window.googleStempel=function(){
  if(!G.an)return;
  if(navigator.onLine===false){zeigen(fehler('netz'));return}
  anmelden().then(function(){return uebertragen()}).catch(zeigen);
};
window.googleGeaendert=function(){
  if(!G.an)return;
  if(laeuft){nochmal=true;return}
  clearTimeout(uhr);
  uhr=setTimeout(function(){if(gueltig()&&navigator.onLine!==false)uebertragen();else zeigen()},1500);
};
if(G.an)bibliothek();
window.addEventListener('online',function(){if(G.an){bibliothek();googleGeaendert()}});
zeigen();
})();
