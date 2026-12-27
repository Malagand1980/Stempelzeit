/* Private Fassung: Übertragung in Marcels Google-Tabellen „Hauptjob Zeiterfassung“ und „Minijob Zeiterfassung“.
   -------------------------------------------------------------------------------------------------------
   - Einrichten einmal pro Gerät über …/#tabelle=<Base64 von {"h":ID,"m":ID,"mail":Konto}>. Die Kennungen stehen nur auf dem
     Gerät (GKEY), nicht hier, denn das Repository ist öffentlich. Ohne sie bleibt die Google-Karte unsichtbar.
   - Die Tabellen gibt es schon, die App legt keine an. Deshalb die Berechtigung „spreadsheets“ statt „drive.file“ wie in app/.
   - localStorage bzw. Firebase bleibt maßgeblich. Jede Übertragung liest die Tabelle, vergleicht und schreibt nur Unterschiede.
     So dürfen Handy und PC beide übertragen, ohne dass etwas doppelt ankommt.
   - Aus der Tabelle verschwindet nur, was in der App gelöscht wurde. Zeilen von Hand (ohne App-ID) bleiben stehen.
   - Der Zugang gilt eine Stunde und wird nicht gespeichert. Google erneuert ihn nur nach einem Fingertipp.
   Aufbau der Tabellen: excel/vorlagen/build_vorlage_hauptjob.py (--app) und die bisherige Minijob-Excel. */
(function(){
var CLIENT='403946147329-rf7elb297ilviu85lrbhgq217cs8unvj.apps.googleusercontent.com';
var GKEY='marcel-stempelzeit-google-v1',SCOPE='https://www.googleapis.com/auth/spreadsheets',SHEETS='https://sheets.googleapis.com/v4/spreadsheets/';
var ERSTE=8,LETZTE=47,UEB='Übersicht';
// ab: erster Monat, den die App anfasst. In der Minijob-Tabelle steht davor der Bestand seit 2018.
var ART={
  Hauptjob:{kurz:'h',ab:'2026-01',idx:10,breite:13,ende:'N',lohn:['C4','D4','E4','F4'],leeren:['B8:E47','K8:L47','N8:N47'],
    vorgaben:['C4','D4','E4','F4'],uebErste:17,ueb:[['D','C6'],['E','D6'],['F','E6'],['G','H6'],['H','G6'],['I','J4']]},
  Minijob:{kurz:'m',ab:'2026-11',idx:8,breite:9,ende:'J',lohn:['C4'],leeren:['B8:E47','I8:J47'],
    vorgaben:['C4','D4','E4'],uebErste:26,ueb:[['D','C6'],['E','F6'],['F','H4'],['G','G6'],['H','H6']]}
};
var JOBS=['Hauptjob','Minijob'];
var G=null,token=null,ablauf=0,laeuft=false,nochmal=false,uhr=null;
try{G=pruefen(JSON.parse(localStorage.getItem(GKEY)||'null'))}catch(e){}

function pruefen(c){
  var id=/^[A-Za-z0-9_-]{30,80}$/;
  if(!c||!id.test(c.h)||!id.test(c.m))return null;
  return {h:c.h,m:c.m,mail:/^[^\s@]+@[^\s@]+$/.test(c.mail)?c.mail:'',an:!!c.an,done:c.done||{Hauptjob:{},Minijob:{}},ueb:c.ueb||0};
}
function merken(){try{localStorage.setItem(GKEY,JSON.stringify(G))}catch(e){}}
function el(id){return document.getElementById(id)}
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
      client_id:CLIENT,scope:SCOPE,prompt:'',login_hint:G.mail||undefined,
      callback:function(r){
        if(r.error||!r.access_token){nein(fehler('abgelehnt'));return}
        if(!google.accounts.oauth2.hasGrantedAllScopes(r,SCOPE)){nein(fehler('recht'));return}
        token=r.access_token;ablauf=Date.now()+(+r.expires_in-60)*1000;ok();
      },
      error_callback:function(e){nein(fehler(e&&e.type==='popup_failed_to_open'?'popup':'abgelehnt'))}
    }).requestAccessToken();
  });
}

/* ---------- Google Sheets ---------- */
function api(methode,url,daten,versuch){
  var opt={method:methode,headers:{Authorization:'Bearer '+token}};
  if(daten){opt.body=JSON.stringify(daten);opt.headers['Content-Type']='application/json'}
  return fetch(SHEETS+url,opt).then(function(a){
    if(a.ok)return a.json();
    if(a.status===401){token=null;throw fehler('abgelaufen')}
    if(a.status===403)throw fehler('konto');
    if(a.status===404)throw fehler('fehlt');
    // Nur Anfragen wiederholen, die beim zweiten Mal nichts doppelt anlegen
    if((a.status===429||a.status===503)&&!versuch&&(methode==='GET'||/\/values:/.test(url)))
      return new Promise(function(w){setTimeout(w,3000)}).then(function(){return api(methode,url,daten,1)});
    return a.text().then(function(t){var m='';try{m=JSON.parse(t).error.message}catch(e){}throw fehler('google',a.status+(m?': '+m.slice(0,120):''))});
  },function(){throw fehler('netz')});
}
function blatt(name,bereich){return "'"+name+"'!"+bereich}
function holen(datei,bereiche){
  return api('GET',datei+'/values:batchGet?valueRenderOption=UNFORMATTED_VALUE&dateTimeRenderOption=SERIAL_NUMBER&'+
    bereiche.map(function(b){return 'ranges='+encodeURIComponent(b)}).join('&')).then(function(r){return r.valueRanges.map(function(v){return v.values||[]})});
}
// Nie '' schreiben: Google speichert sonst einen leeren Text, und Formeln melden #VALUE!. Leeren geht über updateCells oder batchClear.
function schreiben(datei,liste,formeln){
  if(!liste.length)return Promise.resolve();
  return api('POST',datei+'/values:batchUpdate',{valueInputOption:formeln?'USER_ENTERED':'RAW',data:liste.map(function(x){return {range:x[0],values:x[1]}})});
}
function umbauen(datei,anfragen){return anfragen.length?api('POST',datei+':batchUpdate',{requests:anfragen}):Promise.resolve()}

/* ---------- Monatsblätter ---------- */
function monatAus(name){var t=/^(\S+) (\d{4})$/.exec(name),i=t?MN.indexOf(t[1]):-1;return i<0?'':t[2]+'-'+pad(i+1)}
function blaetter(datei){
  return api('GET',datei+'?fields=sheets.properties(sheetId,title,index,gridProperties.rowCount)').then(function(r){
    var b={monate:{},liste:[],ueb:null};
    r.sheets.forEach(function(s){
      var q=s.properties,m=monatAus(q.title);
      if(m){b.monate[m]=q;b.liste.push(m)}
      if(q.title===UEB)b.ueb=q;
    });
    b.liste.sort();
    if(!b.liste.length)throw fehler('google','In der Tabelle gibt es kein Monatsblatt mehr');
    return b;
  });
}
// Fehlende Monate bis m nacheinander als Kopie des letzten Monats anlegen
function monateBis(datei,job,b,m){
  var letzter=b.liste[b.liste.length-1];
  if(!m||m<=letzter)return Promise.resolve();
  var cfg=ART[job],neu=shiftMonth(letzter,1),alt=monthLabel(letzter),name=monthLabel(neu),vor=b.monate[letzter];
  var id=1+Math.floor(Math.random()*2e9);
  return umbauen(datei,[{duplicateSheet:{sourceSheetId:vor.sheetId,insertSheetIndex:vor.index+1,newSheetId:id,newSheetName:name}}]).then(function(){
    return api('POST',datei+'/values:batchClear',{ranges:cfg.leeren.map(function(z){return blatt(name,z)})});
  }).then(function(){
    return schreiben(datei,[[blatt(name,'B4'),[[seriell(neu+'-01')]]]]);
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
  return holen(datei,[blatt(UEB,'B1:B')]).then(function(r){
    var z=Math.max(r[0].length+1,cfg.uebErste),n=cfg.ueb.length+2,an=[];
    if(z>u.gridProperties.rowCount){an.push({appendDimension:{sheetId:u.sheetId,dimension:'ROWS',length:24}});u.gridProperties.rowCount+=24}
    if(z>cfg.uebErste){
      var q=function(zeile){return {sheetId:u.sheetId,startRowIndex:zeile-1,endRowIndex:zeile,startColumnIndex:1,endColumnIndex:1+n}};
      an.push({copyPaste:{source:q(z-1),destination:q(z),pasteType:'PASTE_NORMAL'}});
    }
    return umbauen(datei,an).then(function(){return schreiben(datei,[[blatt(UEB,'B'+z),[[name]]]])}).then(function(){
      return schreiben(datei,[[blatt(UEB,'C'+z),[['=YEAR('+blatt(name,'B4')+')']]]].concat(
        cfg.ueb.map(function(p){return [blatt(UEB,p[0]+z),[['='+blatt(name,p[1])]]]})),true);
    });
  });
}
/* Jahresübersicht Hauptjob: Sollstunden und Feiertagslohn zählen erst ab dem Monat des ersten Eintrags und nur für Monate,
   die schon begonnen haben. Spalte K (ausgeblendet) ist 1 ab diesem Monat. Formeln ohne Trennzeichen, denn ob Google „;“ oder „,“
   erwartet, hängt von der Sprache der Tabelle ab. UEB_STAND hochzählen, wenn die Formeln neu geschrieben werden sollen. */
var UEB_STAND=1;
function uebersichtAb(datei,b){
  if(!b.ueb)return Promise.resolve();
  var e=ART.Hauptjob.uebErste;
  return holen(datei,[blatt(UEB,'B'+e+':B')]).then(function(r){
    var fl=[],vor='K'+(e-1);
    r[0].forEach(function(q,i){
      var m=monatAus(String(q[0]||'')),z=e+i;
      if(!b.monate[m])return;
      var n=monthLabel(m),da='('+blatt(n,'B4')+'<=TODAY())*K'+z;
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
/* IDs, die in der App gelöscht wurden: Löschvermerke aus dem Abgleich (x:1) und was dieses Gerät früher übertragen hat und
   nicht mehr kennt. IDs, die dieses Gerät nur noch nicht kennt, zählen nicht dazu. */
function geloescht(job,s){
  var r={},art=job==='Minijob'?/\/m/:/\/[duk]/;
  Object.keys(SB).forEach(function(k){if(k.indexOf('status/')&&art.test(k)){var v=JSON.parse(SB[k]);if(v.x===1&&!s[v.id])r[v.id]=1}});
  Object.keys(G.done[job]).forEach(function(id){if(!s[id])r[id]=1});
  return r;
}
function anzahl(){return JOBS.reduce(function(n,job){return n+Object.keys(soll(job)).length},0)}
// Browser ohne Einträge, z. B. weil der Einrichtungslink nicht dort geöffnet wurde, wo die App sonst läuft
function leer(){return !anzahl()&&JOBS.every(function(job){return !Object.keys(G.done[job]).length})}
function offen(){
  var n=0;
  JOBS.forEach(function(job){
    var s=soll(job),d=G.done[job];
    Object.keys(s).forEach(function(id){if(d[id]!==sig(s[id]))n++});
    Object.keys(d).forEach(function(id){if(!s[id])n++});
  });
  return n;
}
function gleich(a,b){
  if(a===undefined||a===null)a='';
  return typeof a==='number'&&typeof b==='number'?Math.abs(a-b)<0.0001:String(a)===String(b);
}
// Feiertage Montag bis Freitag als eigene Zeilen, nur Datum und Name. Bezahlt werden sie oben im Blatt (H4). Die ID beginnt mit „f“.
function ftId(nr){return /^f\d{8}$/.test(nr)}
function ftZeilen(m){
  var r={},t=feiertage(+m.slice(0,4));
  Object.keys(t).forEach(function(d){
    if(d.slice(0,7)===m&&seriell(d)%7>1)r['f'+d.replace(/-/g,'')]={d:seriell(d),n:'Feiertag: '+t[d]};   // Rest 0 = Samstag, 1 = Sonntag
  });
  return r;
}
/* Ein Monatsblatt an den Soll-Stand anpassen und nach Datum sortieren. Zeilen ohne App-ID (von Hand) bleiben stehen, außer sie
   haben denselben Tag und dieselbe Kommen-Zeit bzw. dieselbe Art. Ergebnis: Anfragen für umbauen(), die Google ganz oder
   gar nicht ausführt. So geht beim Verschieben keine Zeile verloren. */
function blattAnpassen(job,m,sheetId,zeilen,s,weg,voll){
  var cfg=ART[job],id=cfg.idx,rest=id-1,pn=job==='Hauptjob'?cfg.breite-1:0,z=[],i;
  var gruppen=[[0,1,2,3],[rest,id]].concat(pn?[[pn]]:[]),ft=job==='Hauptjob'?ftZeilen(m):{};
  for(i=0;i<=LETZTE-ERSTE;i++){z[i]=(zeilen[i]||[]).slice();while(z[i].length<cfg.breite)z[i].push('')}
  var alt=z.map(function(q){return q.slice()});
  function finde(f){for(var k=0;k<z.length;k++)if(f(z[k]))return k;return -1}
  function idVon(q){return String(q[id]).trim()}
  function belegt(q){return idVon(q)||q[0]!==''||q[1]!==''||q[2]!==''||q[rest]!==''}
  function frei(){return finde(function(q){return !belegt(q)})}
  function leeren(k){gruppen.forEach(function(g){g.forEach(function(c){z[k][c]=''})})}
  z.forEach(function(q,k){
    var nr=idVon(q);
    if(nr&&(weg[nr]||(s[nr]&&s[nr].m!==m)||(ftId(nr)&&!ft[nr])))leeren(k);
  });
  Object.keys(s).forEach(function(nr){
    if(s[nr].m!==m)return;
    var e=s[nr].z,k=finde(function(q){return idVon(q)===nr});
    // Urlaub und Krank gibt es je Tag nur einmal: auch eine Zeile mit älterer ID übernehmen
    if(k<0)k=finde(function(q){return e[1]===''?q[0]===e[0]&&q[3]===e[3]&&!s[idVon(q)]:!idVon(q)&&q[0]===e[0]&&q[1]!==''&&gleich(q[1],e[1])});
    if(k<0)k=frei();
    if(k<0){k=finde(function(q){return ftId(idVon(q))});if(k>=0)leeren(k)}   // Einträge gehen vor Feiertagszeilen
    if(k<0){voll.push(monthLabel(m));delete s[nr];return}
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
/* Lohn und Zuschläge: Ein Monatsblatt kennt nur einen Satz Werte, es gilt der Stand am Monatsende. Geschrieben wird nur dort,
   wo sich etwas ändert, alle anderen Monate übernehmen per Formel vom Vormonat. ist: Monat -> Werte, die gerade im Blatt stehen. */
function lohnAnpassen(job,ms,ist){
  var cfg=ART[job],werteDa=[],formeln=[];
  function soll(m){var e=werte(setAm(m+'-31'));return job==='Minijob'?[e.wage]:[e.wage,e.ot/100,e.ct,e.uz/100]}
  ms.forEach(function(m,i){
    var neu=soll(m),vor=i?soll(ms[i-1]):null;
    cfg.lohn.forEach(function(z,n){
      if(!vor||neu[n]!==vor[n]){if(!gleich(ist[m][n],neu[n]))werteDa.push([blatt(monthLabel(m),z),[[neu[n]]]])}
      else if(!gleich(ist[m][n],ist[ms[i-1]][n]))formeln.push([blatt(monthLabel(m),z),[['='+blatt(monthLabel(ms[i-1]),z)]]]);
    });
  });
  return {werte:werteDa,formeln:formeln};
}

/* ---------- Übertragen ---------- */
function jobUebertragen(job){
  var cfg=ART[job],datei=G[cfg.kurz],s=soll(job),weg=geloescht(job,s),voll=[];
  return blaetter(datei).then(function(b){
    Object.keys(s).forEach(function(nr){if(s[nr].m<cfg.ab||s[nr].m<b.liste[0]){voll.push(monthLabel(s[nr].m)+' (Blatt fehlt)');delete s[nr]}});
    var ziel=Object.keys(s).map(function(nr){return s[nr].m}).sort().pop(),ende=b.liste[b.liste.length-1];
    if(job==='Hauptjob'&&ziel>ende){G.ueb=0;merken()}   // neue Monate brauchen auch die Formeln der Übersicht
    return monateBis(datei,job,b,ziel).then(function(){
      return job==='Hauptjob'&&G.ueb!==UEB_STAND?uebersichtAb(datei,b).then(function(){G.ueb=UEB_STAND;merken()}):null;
    }).then(function(){
      Object.keys(s).forEach(function(nr){if(!b.monate[s[nr].m]){voll.push(monthLabel(s[nr].m)+' (Blatt fehlt)');delete s[nr]}});
      var ms=b.liste.filter(function(m){return m>=cfg.ab}),br=[];
      ms.forEach(function(m){br.push(blatt(monthLabel(m),'B'+ERSTE+':'+cfg.ende+LETZTE),blatt(monthLabel(m),cfg.lohn[0]+':'+cfg.lohn[cfg.lohn.length-1]))});
      return holen(datei,br).then(function(t){
        var an=[],ist={};
        ms.forEach(function(m,i){
          an=an.concat(blattAnpassen(job,m,b.monate[m].sheetId,t[2*i],s,weg,voll));
          ist[m]=t[2*i+1][0]||[];
        });
        var l=lohnAnpassen(job,ms,ist);
        return umbauen(datei,an).then(function(){return schreiben(datei,l.werte)}).then(function(){return schreiben(datei,l.formeln,true)});
      });
    });
  }).then(function(){
    var d={};Object.keys(s).forEach(function(nr){d[nr]=sig(s[nr])});
    G.done[job]=d;merken();return voll;
  });
}
// Erst übertragen, wenn Handy und PC abgeglichen sind, sonst könnte ein veralteter Stand in die Tabelle geraten
function abgeglichen(){
  var bis=Date.now()+15000;
  return new Promise(function(ok,nein){(function pruef(){
    if(syncFertig())ok();else if(Date.now()>bis)nein(fehler('abgleich'));else setTimeout(pruef,200);
  })()});
}
function uebertragen(){
  clearTimeout(uhr);
  if(laeuft){nochmal=true;return Promise.resolve()}
  laeuft=true;nochmal=false;el('gtext').textContent='Wird in deine Google-Tabelle übertragen …';
  return abgeglichen().then(function(){if(leer())throw fehler('leer');return jobUebertragen('Hauptjob')}).then(function(v){return jobUebertragen('Minijob').then(function(w){return v.concat(w)})}).then(function(voll){
    laeuft=false;zeigen();
    if(voll.length)el('gtext').textContent='Kein Platz in der Google-Tabelle: '+voll.filter(function(x,i){return voll.indexOf(x)===i}).join(', ')+'. Die Zeiten bleiben in der App.';
    if(nochmal)return uebertragen();
  },function(e){laeuft=false;zeigen(e)});
}

/* ---------- Oberfläche ---------- */
function meldung(e){
  return {bibliothek:'Google ist noch nicht geladen. Bitte gleich noch einmal antippen.',
    popup:'Der Browser hat das Google-Fenster blockiert. Bitte Pop-ups für diese Seite erlauben.',
    abgelehnt:'Die Google-Anmeldung wurde abgebrochen.',
    recht:'Ohne das Häkchen für Google Tabellen kann die App nichts eintragen. Bitte noch einmal antippen und das Häkchen setzen.',
    abgelaufen:'Bitte „In Google-Tabelle übertragen“ antippen.',
    konto:'Dieses Google-Konto darf die Tabelle nicht bearbeiten. Bitte das Konto wählen, dem die Tabellen gehören'+(G.mail?' ('+G.mail+')':'')+'.',
    fehlt:'Die Google-Tabelle wurde nicht gefunden. Liegt sie im Papierkorb?',
    abgleich:'Handy und PC sind noch nicht abgeglichen. Bitte gleich noch einmal antippen.',
    netz:'Keine Verbindung zu Google.'}[e.code]||'Google meldet einen Fehler'+(e.message?' ('+e.message+')':'')+'.';
}
function zeigen(e){
  el('gkarte').hidden=!G;if(!G)return;
  el('gjetzt').textContent=G.an?'In Google-Tabelle übertragen':'Mit Google verbinden';
  JOBS.forEach(function(j){el('gl-'+j).href='https://docs.google.com/spreadsheets/d/'+encodeURIComponent(G[ART[j].kurz])+'/edit'});
  if((!e||e.code==='leer')&&leer()){
    el('gtext').textContent='In diesem Browser hat die App keine Einträge, deshalb wird nichts übertragen. Bitte den Einrichtungslink dort öffnen, wo du deine Zeiten siehst.';
    return;
  }
  var n=G.an?offen():0,a=anzahl();
  el('gtext').textContent=(e?meldung(e)+' ':'')+(!G.an?'Einmal verbinden, dann trägt die App deine Zeiten in deine Google-Tabellen ein.'
    :n?(n===1?'1 Änderung':n+' Änderungen')+' seit der letzten Übertragung von diesem Gerät.':e?'':'✓ Alles in deinen Google-Tabellen ('+(a===1?'1 Eintrag':a+' Einträge')+').');
}
el('gjetzt').onclick=function(){
  if(leer()&&syncFertig()){zeigen();return}
  anmelden().then(function(){G.an=true;merken();return uebertragen()}).catch(zeigen);
};
/* Nach dem Ausstempeln (Fingertipp, darf Google fragen). true = Google-Fenster geht auf; dann darf der Browser im selben
   Fingertipp kein „Teilen“ mehr öffnen. */
window.googleStempel=function(){
  if(!G||!G.an)return false;
  if(navigator.onLine===false){zeigen(fehler('netz'));return false}
  var fenster=!gueltig()&&!!(window.google&&google.accounts);
  anmelden().then(uebertragen).catch(zeigen);
  return fenster;
};
// Nach jeder anderen Änderung still übertragen, solange der Zugang noch gilt
window.googleGeaendert=function(){
  if(!G)return;
  if(!G.an){zeigen();return}
  if(laeuft){nochmal=true;return}
  clearTimeout(uhr);
  uhr=setTimeout(function(){if(gueltig()&&navigator.onLine!==false)uebertragen();else zeigen()},1500);
};
function einrichten(){
  var m=/^#tabelle=([A-Za-z0-9_-]+)$/.exec(location.hash),neu=null;if(!m)return;
  try{neu=pruefen(JSON.parse(atob(m[1].replace(/-/g,'+').replace(/_/g,'/'))))}catch(e){}
  history.replaceState(null,'',location.pathname+location.search);
  if(!neu){el('xmsg').textContent='Der Einrichtungslink für die Google-Tabelle ist ungültig.';return}
  if(G&&G.h===neu.h&&G.m===neu.m&&G.mail===neu.mail)return;
  el('gkonto').textContent=neu.mail||'deinem Google-Konto';el('gdlg').className='dlg on';
  el('gno').onclick=function(){el('gdlg').className='dlg'};
  el('gja').onclick=function(){el('gdlg').className='dlg';neu.an=false;G=neu;merken();bibliothek();zeigen();el('gkarte').scrollIntoView({block:'center'})};
}
if(G)bibliothek();
window.addEventListener('online',function(){if(G){bibliothek();googleGeaendert()}});
zeigen();einrichten();
})();
