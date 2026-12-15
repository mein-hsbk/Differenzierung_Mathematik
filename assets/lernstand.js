/* Lernstand-Code: Fortschritt kompakt kodieren (für QR-Code) und wieder lesen.
   Format (nur ASCII):  MAK1~Name~Klasse~JJJJMMTT~rw~m1~…~m10~Eingangstest~Abschlusstest
   rw: 0 offen · 1 angefangen · 2 geschafft
   m1…m10: drei Ziffern für Basis, Standard, Vertiefung (0/1/2)
   Eingangstest: Punkte.Max.Empfehlung (E/B/S/V), übersprungen: x.0.B, fehlt: -
   Abschlusstest: Punkte.Max, fehlt: -
   Braucht kurs.js (K). */
(function(){
const K=window.K;
const L=K.LS={};
const MIDS=['m1','m2','m3','m4','m5','m6','m7','m8','m9','m10'];
const ST={offen:0,angefangen:1,geschafft:2};
const enc=s=>encodeURIComponent(String(s||'').trim()).replace(/~/g,'%7E');
const dec=s=>{try{return decodeURIComponent(s)}catch(e){return s}};

/* Microsoft-Forms-Formular der Lehrkraft (vorausgefüllter Link, Feld „Lernstand-Code“).
   Die Antworten landen in der Excel-Tabelle des Formulars. Leer lassen = Button ausblenden. */
L.FORM_URL='https://forms.cloud.microsoft/Pages/ResponsePage.aspx?id=A-9WgARbukSM4xeJyhaH7YWr8tNoxjBGgcluM0pT40BUNjMzRUNESllWWkRJVUhPWFA4V0k3MlI0Mi4u';
L.FORM_FIELD='r057ebd710d2d449893b0cb459b1e7dc1';
L.formLink=code=>L.FORM_URL?`${L.FORM_URL}&${L.FORM_FIELD}=${encodeURIComponent(code)}`:'';

L.me=()=>K.load('me');
L.setMe=(name,klasse)=>K.save('me',{name:String(name||'').trim().slice(0,40),klasse:String(klasse||'').trim().slice(0,12)});

L.encode=()=>{
  const me=L.me(),t=K.load('test'),a=K.load('abschluss');
  const rw=ST[K.rwState().s];
  const mods=MIDS.map(id=>{const st=K.load(id);return ['B','S','V'].map(l=>ST[K.status(st,l)]).join('')});
  const tt=!t.date?'-':t.skipped?`x.0.${t.overall||'B'}`:`${t.score}.${t.max}.${t.overall||'B'}`;
  const aa=!a.date?'-':`${a.score}.${a.max}`;
  return ['MAK1',enc(me.name),enc(me.klasse),K.today().replace(/-/g,''),rw,...mods,tt,aa].join('~');
};

/* Gespeicherten Eintrag (aus decode) wieder als Code schreiben – Datum bleibt erhalten */
L.fromObj=o=>{
  const t=o.test,a=o.abschluss;
  const tt=!t?'-':t.skipped?`x.0.${t.overall||'B'}`:`${t.score}.${t.max}.${t.overall||'B'}`;
  const mods=MIDS.map(id=>{const m=(o.mods||{})[id]||{};return `${m.B||0}${m.S||0}${m.V||0}`});
  return ['MAK1',enc(o.name),enc(o.klasse),String(o.date||'').replace(/-/g,''),o.rw||0,...mods,tt,a?`${a.score}.${a.max}`:'-'].join('~');
};

/* liefert Objekt oder null */
L.decode=code=>{
  const p=String(code||'').trim().split('~');
  if(p[0]!=='MAK1'||p.length!==17)return null;
  const [,n,k,d,rw,...rest]=p;
  const mods={};MIDS.forEach((id,i)=>{const s=rest[i]||'000';mods[id]={B:+s[0]||0,S:+s[1]||0,V:+s[2]||0}});
  const tt=rest[10],aa=rest[11];
  let test=null;if(tt&&tt!=='-'){const [s,m,o]=tt.split('.');test=s==='x'?{skipped:true,overall:o}:{score:+s,max:+m,overall:o}}
  let abschluss=null;if(aa&&aa!=='-'){const [s,m]=aa.split('.');abschluss={score:+s,max:+m}}
  if(!/^\d{8}$/.test(d))return null;
  return {name:dec(n),klasse:dec(k),date:`${d.slice(0,4)}-${d.slice(4,6)}-${d.slice(6,8)}`,rw:+rw||0,mods,test,abschluss};
};

/* QR-Code als SVG (qrcode-generator, Fehlerkorrektur M) */
L.qrSvg=(text,px)=>{
  const q=window.qrcode(0,'M');q.addData(text,'Byte');q.make();
  const n=q.getModuleCount(),m=4,size=n+2*m;let d='';
  for(let r=0;r<n;r++)for(let c=0;c<n;c++)if(q.isDark(r,c))d+=`M${c+m} ${r+m}h1v1h-1z`;
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${size} ${size}" width="${px||280}" height="${px||280}" shape-rendering="crispEdges" role="img" aria-label="QR-Code mit deinem Lernstand"><rect width="${size}" height="${size}" fill="#fff"/><path d="${d}" fill="#000"/></svg>`;
};

/* Bereich „Lernstand an die Lehrkraft“ auf der Fortschrittsseite */
L.mount=host=>{
  if(!host)return;
  const me=L.me();
  host.innerHTML=`<div class="ls-box">
    <div class="ls-form">
      <label>Vorname und erster Buchstabe vom Nachnamen<input id="ls-name" autocomplete="off" maxlength="40" placeholder="z. B. Lena K." value="${(me.name||'').replace(/"/g,'&quot;')}"></label>
      <label>Klasse<input id="ls-klasse" autocomplete="off" maxlength="12" placeholder="z. B. UT25a" value="${(me.klasse||'').replace(/"/g,'&quot;')}"></label>
      <button class="btn" id="ls-show" type="button">QR-Code zeigen</button>
    </div>
    <p class="small ls-msg" hidden>Bitte trage deinen Namen und deine Klasse ein.</p>
    <div class="ls-out" hidden>
      <div class="ls-qr"></div>
      <div class="ls-side">
        <div class="ls-send" hidden>
          <p><strong>Schick deinen Lernstand an deine Lehrkraft.</strong> Es öffnet sich ein Formular, dein Code ist schon eingetragen. Melde dich mit deinem Schulkonto an und klicke auf „Absenden“.</p>
          <div class="row"><a class="btn" id="ls-send" target="_blank" rel="noopener">An Lehrkraft senden</a></div>
          <p class="small">Oder zeig den QR-Code deiner Lehrkraft. Sie scannt ihn mit ihrem Gerät.</p>
        </div>
        <div class="ls-noform">
          <p><strong>Zeig diesen Code deiner Lehrkraft.</strong> Sie scannt ihn mit ihrem Gerät – fertig.</p>
        </div>
        <p class="small">Kein Scanner zur Hand? Kopiere den Text und schick ihn deiner Lehrkraft, zum Beispiel über IServ.</p>
        <code class="ls-code"></code>
        <div class="row"><button class="btn ghost" id="ls-copy" type="button">Text kopieren</button></div>
        <p class="small muted">Im Code stehen nur: Name und Klasse wie oben, Datum, welche Stufen du begonnen oder geschafft hast und deine Testergebnisse.</p>
      </div>
    </div></div>`;
  const $=s=>host.querySelector(s);
  $('#ls-show').onclick=()=>{
    const n=$('#ls-name').value.trim(),k=$('#ls-klasse').value.trim();
    if(!n||!k){$('.ls-msg').hidden=false;return}
    $('.ls-msg').hidden=true;L.setMe(n,k);
    const code=L.encode();
    $('.ls-qr').innerHTML=L.qrSvg(code,300);$('.ls-code').textContent=code;$('.ls-out').hidden=false;
    const link=L.formLink(code);$('.ls-send').hidden=!link;$('.ls-noform').hidden=!!link;if(link)$('#ls-send').href=link;
    $('.ls-out').scrollIntoView({behavior:'smooth',block:'nearest'});
  };
  $('#ls-copy').onclick=()=>{const c=$('.ls-code').textContent;
    const done=()=>{$('#ls-copy').textContent='Kopiert ✓';setTimeout(()=>$('#ls-copy').textContent='Text kopieren',1500)};
    if(navigator.clipboard)navigator.clipboard.writeText(c).then(done,()=>{});else{const r=document.createRange();r.selectNode($('.ls-code'));getSelection().removeAllRanges();getSelection().addRange(r);document.execCommand('copy');done()}};
};
})();
