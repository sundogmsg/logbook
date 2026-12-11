/* Import another pilot's logbook spreadsheet into this app's format.
   Reads any .xlsx or .csv layout, lets the pilot match their columns to ours once,
   converts every flight into the 44-column Logbook layout and opens it as a new logbook.
   Everything runs on the device. Nothing is uploaded. */
(function(){
'use strict';

/* ---------- our columns ---------- */
var HEAD=['Date','Aircraft type','Registration','Pilot in command','Second in command','From','To','Remarks'];
[['SE Day'],['SE Night'],['ME Day'],['ME Night'],['XC Day'],['XC Night']].forEach(function(g){HEAD.push(g[0]+' Dual',g[0]+' PIC',g[0]+' Co-pilot')});
HEAD.push('Landings Day','Landings Night','IMC','Hood','Sim','IFR Approaches','Holds','Instructor','Dual Received','Turbo Prop','Turbo Fan','Extra 1','Extra 2','Time On','Time Off','Total Duty','Flight Hours','Date If IFR');
var INT={27:1,28:1,32:1,33:1};
var ROLE=['Dual','PIC','Co-pilot'];
var GRP=[['SE day',9],['SE night',12],['ME day',15],['ME night',18],['XC day',21],['XC night',24]];
var TARGETS=[
 ['Flight',[['c1','Date'],['c2','Aircraft type'],['c3','Registration'],['c4','Pilot in command (name)'],['c5','Co-pilot or SIC (name)'],['c6','From'],['c7','To'],['c8','Remarks (several columns can go here)']]],
 ['Flight time, any layout',[['tot','Total flight time'],['pic','PIC time'],['sic','Co-pilot or SIC time'],['dual','Dual received time'],['night','Night time'],['xc','Cross-country time'],['se','Single-engine time'],['me','Multi-engine time'],['cls','Engine class (text like SE or ME)'],['rolet','Role (text like PIC, SIC or Dual)']]],
 ['Flight time, this app’s own columns',(function(){var a=[];GRP.forEach(function(g){ROLE.forEach(function(r,i){a.push(['c'+(g[1]+i),g[0]+' · '+r])})});return a})()],
 ['Landings and instrument',[['ldg','Landings (total)'],['c27','Landings day'],['c28','Landings night'],['c29','IMC (actual instrument)'],['c30','Hood (simulated instrument)'],['c31','Simulator'],['c32','IFR approaches'],['c33','Holds']]],
 ['Other',[['c34','Instructor time (given)'],['c35','Dual received (Other column)'],['c36','Turboprop time'],['c37','Turbofan or jet time'],['c38','Extra 1'],['c39','Extra 2']]],
 ['Duty',[['on','Duty start time'],['off','Duty end time']]]
];
var MULTI={c8:1};                 /* targets that may take more than one column */
var LABEL={};TARGETS.forEach(function(g){g[1].forEach(function(t){LABEL[t[0]]=t[1]})});

/* ---------- helpers ---------- */
function esc(s){return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;')}
function unesc(s){return String(s).replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&quot;/g,'"').replace(/&apos;/g,"'")
  .replace(/&#x([0-9a-f]+);/gi,function(m,h){return String.fromCodePoint(parseInt(h,16))}).replace(/&#(\d+);/g,function(m,d){return String.fromCodePoint(+d)}).replace(/&amp;/g,'&')}
function norm(s){return String(s==null?'':s).toLowerCase().replace(/[_\-\/\\.,:()#&+]+/g,' ').replace(/[^a-z0-9 ]+/g,' ').replace(/\s+/g,' ').trim()}
function colLetter(n){var s='';n=n+1;while(n>0){var m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=Math.floor((n-1)/26)}return s}
function colIdx(L){var i=0;for(var k=0;k<L.length;k++)i=i*26+L.charCodeAt(k)-64;return i-1}
function r2(n){return Math.round((n+1e-9)*100)/100}
function serialOf(y,m,d){return Math.round(Date.UTC(y,m-1,d)/86400000)+25569}
function isoOf(s){return new Date(Math.round((s-25569)*86400)*1000).toISOString().slice(0,10)}
function hm(h){var m=Math.round(h*60);return Math.floor(m/60)+':'+String(m%60).padStart(2,'0')}

/* ---------- reading .xlsx ---------- */
function fmtKind(code){
  var c=String(code).replace(/"[^"]*"/g,'').replace(/\\./g,'').replace(/\[(?![hms]+\])[^\]]*\]/gi,'').toLowerCase();
  if(/general/.test(c))return '';
  if(/[yd]/.test(c))return /[hs]/.test(c)?'dt':'date';
  if(/[hs]/.test(c)||/\[m+\]/.test(c))return 'time';
  if(/m/.test(c)&&!/[0#?]/.test(c))return 'date';
  return '';
}
var BUILTIN={14:'date',15:'date',16:'date',17:'date',18:'time',19:'time',20:'time',21:'time',22:'dt',45:'time',46:'time',47:'time'};
[27,28,29,30,31,36,50,51,52,53,54,57,58].forEach(function(i){BUILTIN[i]='date'});
function textOf(x){x=x.replace(/<rPh\b[\s\S]*?<\/rPh>/g,'');var s='',m,re=/<t\b[^>]*>([\s\S]*?)<\/t>/g;while((m=re.exec(x)))s+=m[1];return unesc(s)}
function resolvePath(t){t=String(t).replace(/\\/g,'/');if(t.charAt(0)==='/')return t.slice(1);var p=('xl/'+t).split('/'),o=[];p.forEach(function(x){if(x==='..')o.pop();else if(x&&x!=='.')o.push(x)});return o.join('/')}
async function readXlsx(buf){
  var zip=await JSZip.loadAsync(buf);
  var wbF=zip.file('xl/workbook.xml');if(!wbF)throw new Error('This file does not look like an Excel workbook.');
  var wb=await wbF.async('string');
  var d1904=/<workbookPr\b[^>]*\bdate1904="(1|true)"/.test(wb);
  var rels={};var rf=zip.file('xl/_rels/workbook.xml.rels');
  if(rf){var rx=await rf.async('string'),m,re=/<Relationship\b([^>]*)\/?>/g;while((m=re.exec(rx))){var id=/\bId="([^"]+)"/.exec(m[1]),tg=/\bTarget="([^"]+)"/.exec(m[1]);if(id&&tg)rels[id[1]]=resolvePath(unesc(tg[1]))}}
  var sstF=zip.file('xl/sharedStrings.xml'),sst=[];
  if(sstF){var sx=await sstF.async('string'),sm,sre=/<si>([\s\S]*?)<\/si>/g;while((sm=sre.exec(sx)))sst.push(textOf(sm[1]))}
  var kinds=[];var stF=zip.file('xl/styles.xml');
  if(stF){var stx=await stF.async('string');var custom={},nm,nre=/<numFmt\b[^>]*numFmtId="(\d+)"[^>]*formatCode="([^"]*)"/g;
    while((nm=nre.exec(stx)))custom[nm[1]]=fmtKind(unesc(nm[2]));
    var cx=/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(stx);
    if(cx){var xm,xre=/<xf\b([^>]*)/g;while((xm=xre.exec(cx[1]))){var f=/numFmtId="(\d+)"/.exec(xm[1]);var id2=f?+f[1]:0;kinds.push(custom[id2]!=null?custom[id2]:(BUILTIN[id2]||''))}}}
  var sheets=[],sh,shre=/<sheet\b([^>]*?)\/?>/g;
  while((sh=shre.exec(wb))){
    var name=/\bname="([^"]*)"/.exec(sh[1]),rid=/\b[\w]*:?id="([^"]+)"/.exec(sh[1].replace(/\bsheetId="[^"]*"/,''));
    var path=rid&&rels[rid[1]];if(!path||!zip.file(path))continue;
    var hidden=/\bstate="(hidden|veryHidden)"/.test(sh[1]);
    var g=parseGrid(await zip.file(path).async('string'),sst,kinds,d1904);
    sheets.push({name:name?unesc(name[1]):'Sheet',rows:g.rows,merges:g.merges,hidden:hidden});
  }
  if(!sheets.length)throw new Error('No sheets with data were found in this file.');
  return sheets;
}
function parseGrid(xml,sst,kinds,d1904){
  var rows=[],merges=[],m,rre=/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g,autoR=0;
  while((m=rre.exec(xml))){
    var ra=/\br="(\d+)"/.exec(m[1]);var rn=ra?+ra[1]:autoR+1;autoR=rn;
    var body=m[2]||'';var arr=[],c,cre=/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g,autoC=-1;
    while((c=cre.exec(body))){
      var at=c[1];var rm=/\br="([A-Z]+)\d*"/.exec(at);var ci=rm?colIdx(rm[1]):autoC+1;autoC=ci;
      if(c[2]==null)continue;
      var t=(/\bt="(\w+)"/.exec(at)||[])[1]||'n',s=(/\bs="(\d+)"/.exec(at)||[])[1];var inner=c[2],val=null,k='';
      if(t==='inlineStr')val=textOf(inner);
      else{var vm=/<v>([\s\S]*?)<\/v>/.exec(inner);if(!vm)continue;var raw=vm[1];
        if(t==='s')val=sst[+raw];else if(t==='str')val=unesc(raw);else if(t==='b')val=raw==='1'?'TRUE':'FALSE';
        else if(t==='e')val=null;
        else if(t==='d'){var dd=/^(\d{4})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d))?/.exec(raw);if(dd){val=serialOf(+dd[1],+dd[2],+dd[3])+(dd[4]?(+dd[4]*60+ +dd[5])/1440:0);k=dd[4]?'dt':'date'}}
        else{val=parseFloat(raw);if(isNaN(val))val=null;else{k=s!=null?(kinds[+s]||''):'';if(d1904&&(k==='date'||k==='dt'))val+=1462}}}
      if(typeof val==='string'){val=val.replace(/\s+/g,' ').trim();if(!val)val=null}
      if(val!=null)arr[ci]={v:val,k:k};
    }
    rows[rn-1]=arr;
  }
  var mre=/<mergeCell\b[^>]*ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/g;
  while((m=mre.exec(xml)))merges.push({c1:colIdx(m[1]),r1:+m[2]-1,c2:colIdx(m[3]),r2:+m[4]-1});
  return {rows:rows,merges:merges};
}

/* ---------- reading .csv ---------- */
function decode(buf){
  var b=new Uint8Array(buf);
  if(b[0]===0xFF&&b[1]===0xFE)return new TextDecoder('utf-16le').decode(b.subarray(2));
  if(b[0]===0xFE&&b[1]===0xFF)return new TextDecoder('utf-16be').decode(b.subarray(2));
  try{return new TextDecoder('utf-8',{fatal:true}).decode(b).replace(/^﻿/,'')}catch(e){return new TextDecoder('windows-1252').decode(b)}
}
function readCsv(text){
  var lines=text.split(/\r\n|\n|\r/).slice(0,8),best=',',bn=-1;
  [',',';','\t','|'].forEach(function(d){var n=0;lines.forEach(function(l){var q=false;for(var i=0;i<l.length;i++){var ch=l[i];if(ch==='"')q=!q;else if(!q&&ch===d)n++}});if(n>bn){bn=n;best=d}});
  var rows=[],row=[],f='',q=false,i=0,ch;
  function push(){var v=f.trim();row.push(v?{v:v,k:''}:undefined);f=''}
  for(;i<text.length;i++){ch=text[i];
    if(q){if(ch==='"'){if(text[i+1]==='"'){f+='"';i++}else q=false}else f+=ch}
    else if(ch==='"')q=true;
    else if(ch===best)push();
    else if(ch==='\n'||ch==='\r'){push();rows.push(row);row=[];if(ch==='\r'&&text[i+1]==='\n')i++}
    else f+=ch;}
  if(f||row.length){push();rows.push(row)}
  return [{name:'CSV',rows:rows,merges:[],hidden:false}];
}
async function readFile(buf,name){
  var b=new Uint8Array(buf.slice?buf.slice(0,8):buf);
  if(b[0]===0xD0&&b[1]===0xCF&&b[2]===0x11&&b[3]===0xE0)throw new Error('This is an older Excel file (.xls). Open it in Excel or Numbers, save it as .xlsx or .csv, then choose it again.');
  if(b[0]===0x50&&b[1]===0x4B){
    if(/\.numbers$/i.test(name||''))throw new Error('Numbers files can’t be read directly. In Numbers, use File, Export To, Excel, then choose the .xlsx.');
    if(/\.ods$/i.test(name||''))throw new Error('Save this spreadsheet as .xlsx or .csv, then choose it again.');
    return readXlsx(buf);
  }
  return readCsv(decode(buf));
}

/* ---------- reading cell values ---------- */
var MON={jan:1,feb:2,mar:3,apr:4,may:5,jun:6,jul:7,aug:8,sep:9,sept:9,oct:10,nov:11,dec:12,january:1,february:2,march:3,april:4,june:6,july:7,august:8,september:9,october:10,november:11,december:12};
function okDate(y,m,d){if(y<100)y+=y<50?2000:1900;if(m<1||m>12||d<1||y<1930||y>2100)return null;var dim=new Date(Date.UTC(y,m,0)).getUTCDate();return d>dim?null:serialOf(y,m,d)}
function dateParts(s){/* returns {a,b,y} for d/m/y or m/d/y strings, else null */
  var m=/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2}|\d{4})(?:[ T,].*)?$/.exec(s);return m?{a:+m[1],b:+m[2],y:+m[3]}:null}
function dateStr(s,order){
  s=String(s).trim().replace(/^(mon|tue|tues|wed|thu|thur|thurs|fri|sat|sun)[a-z]*\.?,?\s+/i,'');var m;
  if((m=/^(\d{4})[\/.\-](\d{1,2})[\/.\-](\d{1,2})(?:[ T].*)?$/.exec(s)))return okDate(+m[1],+m[2],+m[3]);
  if((m=/^(\d{4})(\d{2})(\d{2})$/.exec(s)))return okDate(+m[1],+m[2],+m[3]);
  var p=dateParts(s);if(p){if(p.a>12)return okDate(p.y,p.b,p.a);if(p.b>12)return okDate(p.y,p.a,p.b);return order==='mdy'?okDate(p.y,p.a,p.b):okDate(p.y,p.b,p.a)}
  if((m=/^(\d{1,2})(?:st|nd|rd|th)?[\s\/.\-]*([a-z]{3,9})\.?[\s\/.\-,]*(\d{2}|\d{4})$/i.exec(s))&&MON[m[2].toLowerCase()])return okDate(+m[3],MON[m[2].toLowerCase()],+m[1]);
  if((m=/^([a-z]{3,9})\.?[\s\/.\-]*(\d{1,2})(?:st|nd|rd|th)?,?[\s\/.\-]*(\d{2}|\d{4})$/i.exec(s))&&MON[m[1].toLowerCase()])return okDate(+m[3],MON[m[1].toLowerCase()],+m[2]);
  return null;
}
function dateOf(cell,order){
  if(!cell)return null;var v=cell.v;
  if(typeof v==='number'){
    if(v>=19000101&&v<=21001231&&v===Math.floor(v))return dateStr(String(v),order);
    if(v>=10958&&v<=73050)return Math.floor(v+1e-9);  /* 1930 to 2100 as Excel day numbers */
    return null;
  }
  return dateStr(v,order);
}
function isNumStr(s){return /^[-+]?(\d+([.,]\d+)?|[.,]\d+)$/.test(s)}
function hmStr(s){var m=/^(\d{1,4}):(\d{1,2})(?::(\d{1,2}))?$/.exec(s);if(m&&+m[2]<60)return +m[1]+ +m[2]/60;
  m=/^(\d+)\s*h(?:rs?|ours?)?\s*(?:(\d{1,2})\s*(?:m|min|mins)?)?$/i.exec(s);if(m)return +m[1]+(m[2]?+m[2]/60:0);
  m=/^(\d{1,3})\s*m(?:in)?$/i.exec(s);if(m)return +m[1]/60;return null}
var FLAG=/^(y|yes|x|true|✓|✔|☑)$/i;
/* hours in a cell: {h, bad}. flagT gives the value to use for a tick mark like "Y" */
function hoursOf(cell,flagT){
  if(!cell)return {h:0};var v=cell.v;
  if(typeof v==='number'){if(cell.k==='time')return {h:v*24};if(cell.k==='dt')return {h:(v%1)*24};if(cell.k==='date')return {h:0,bad:1};return {h:v}}
  var s=String(v).trim();if(!s||/^[-–—]+$/.test(s)||/^(n\/?a|no|false)$/i.test(s))return {h:0};
  if(isNumStr(s))return {h:parseFloat(s.replace(',','.'))};
  var x=hmStr(s);if(x!=null)return {h:x};
  if(FLAG.test(s)&&flagT!=null)return {h:flagT};
  return {h:0,bad:1};
}
function intOf(cell){var r=hoursOf(cell);return {h:Math.round(r.h),bad:r.bad}}
/* time of day for duty: {serial} when the cell holds a full date and time, else {min} */
function clockOf(cell,order){
  if(!cell)return null;var v=cell.v;
  if(typeof v==='number'){if(v>=1&&(cell.k==='dt'||cell.k==='date'))return {serial:v};if(v>=0&&v<1)return {min:Math.round(v*1440)%1440};
    if(v>=0&&v<=2359&&v===Math.floor(v)&&v%100<60)return {min:Math.floor(v/100)*60+v%100};return null}
  var s=String(v).trim(),m=/^(.+?)[ T](\d{1,2}:?\d{2}(?::\d{2})?\s*(?:[ap]\.?m\.?)?)z?$/i.exec(s);
  if(m){var d=dateStr(m[1],order),t=clockOf({v:m[2],k:''});if(d!=null&&t&&t.min!=null)return {serial:d+t.min/1440}}
  m=/^(\d{1,2}):?(\d{2})(?::\d{2})?\s*([ap])?\.?m?\.?\s*(?:z|utc|l|lt)?$/i.exec(s);
  if(m&&(s.indexOf(':')>=0||s.replace(/\D/g,'').length>=3)){var h=+m[1],mi=+m[2];if(m[3]){h=h%12+(/p/i.test(m[3])?12:0)}if(h<24&&mi<60)return {min:h*60+mi}}
  return null;
}
function disp(cell){if(!cell)return '';var v=cell.v;
  if(typeof v==='number'){if(cell.k==='date')return isoOf(Math.floor(v));if(cell.k==='dt')return isoOf(Math.floor(v))+' '+hm((v%1)*24);if(cell.k==='time')return hm(v*24);return String(Math.round(v*1000)/1000)}
  return String(v)}

/* ---------- finding the header row ---------- */
function kindOf(cell){if(!cell)return '';var v=cell.v;
  if(typeof v==='number')return (cell.k==='date'||cell.k==='dt')?'date':'num';
  var s=String(v).trim();if(isNumStr(s)||hmStr(s)!=null)return 'num';if(dateStr(s,'dmy')!=null)return 'date';return 'text'}
function rowStat(r){var o={n:0,text:0,num:0,date:0};if(!r)return o;for(var i=0;i<r.length;i++){var k=kindOf(r[i]);if(k){o.n++;o[k]++}}return o}
function findHeader(rows){
  var lim=Math.min(rows.length,80),ds=-1;
  for(var i=0;i<lim&&ds<0;i++){var r=rows[i];if(!r||rowStat(r).n<3)continue;
    for(var c=0;c<r.length;c++){if(kindOf(r[c])!=='date')continue;var hits=0;
      for(var j=i+1;j<=i+4&&j<rows.length;j++)if(rows[j]&&kindOf(rows[j][c])==='date')hits++;
      if(hits){ds=i;break}}}
  if(ds>0){for(var h=ds-1;h>=Math.max(0,ds-8);h--){var st=rowStat(rows[h]);if(st.text>=2&&st.date===0)return h}}
  var best=0,bs=-1;for(var k=0;k<Math.min(rows.length,40);k++){var s2=rowStat(rows[k]);if(s2.text>bs&&s2.text>=s2.n*0.6){bs=s2.text;best=k}}
  return best;
}
/* ---------- describing each column ---------- */
function analyze(sheet,hdr){
  var rows=sheet.rows,h=hdr!=null?hdr:findHeader(rows);
  /* labels from the header row and up to two band rows above it */
  var maxC=0;for(var i=h;i<Math.min(rows.length,h+400);i++)if(rows[i])maxC=Math.max(maxC,rows[i].length);
  function filled(ri){var r=(rows[ri]||[]).map(function(x){return x?disp(x):''});
    sheet.merges.forEach(function(m){if(ri>=m.r1&&ri<=m.r2){var top=(rows[m.r1]||[])[m.c1];var t=top?disp(top):'';for(var c=m.c1;c<=m.c2;c++)if(!r[c])r[c]=t}});return r}
  var base=filled(h);var ups=[];
  for(var u=h-1;u>=Math.max(0,h-2);u--){var st=rowStat(rows[u]);if(st.n<2||st.text<2||st.date)break;ups.unshift(u)}
  /* band titles: merged cells cover their columns already; without merges (as in .csv) a title runs right until the next one */
  var upL=ups.map(function(ri){var r=filled(ri),last='';
    var merged=sheet.merges.some(function(m){return ri>=m.r1&&ri<=m.r2&&m.c2>m.c1});
    for(var c=0;c<maxC;c++){if(r[c]){last=(base[c]&&r[c]!==base[c]&&!merged)?r[c]:'';continue}if(last&&base[c])r[c]=last;else last=''}return r});
  var start=h+1,cols=[];
  for(var c=0;c<maxC;c++){
    var parts=[];upL.forEach(function(r){if(r[c]&&parts.indexOf(r[c])<0)parts.push(r[c])});if(base[c]&&parts.indexOf(base[c])<0)parts.push(base[c]);
    var p={n:0,num:0,date:0,text:0,reg:0,flag:0},samples=[];
    for(var ri=start;ri<Math.min(rows.length,start+400);ri++){var cell=(rows[ri]||[])[c];if(!cell)continue;var k=kindOf(cell);p.n++;p[k]++;
      if(k==='text'){if(/^([A-Z]{1,2}-[A-Z0-9]{3,5}|N\d{1,5}[A-Z]{0,2})$/i.test(cell.v))p.reg++;if(FLAG.test(cell.v))p.flag++}
      var dv=disp(cell);if(samples.length<3&&samples.indexOf(dv)<0)samples.push(dv)}
    if(!parts.length&&!p.n)continue;
    cols.push({i:c,label:parts.join(' · ')||('Column '+colLetter(c)),base:base[c]||'',prof:p,samples:samples});
  }
  return {h:h,start:start,cols:cols};
}

/* ---------- first guesses ---------- */
function has(L,re){return re.test(' '+L+' ')}
function matrixKey(L){
  var eng=has(L,/ (single|se|sel|ses|asel) /)?0:has(L,/ (multi|me|mel|mes|amel|twin) /)?1:null;
  var xc=has(L,/ (cross country|x c|xc|xctry|x country) /);
  var dn=has(L,/ night /)?1:has(L,/ day /)?0:null;
  var role=has(L,/ (dual|instruction received) /)?0:has(L,/ (co pilot|copilot|sic|p2|second in command|f o|first officer) /)?2:has(L,/ (pic|p1|pilot in command|captain|command) /)?1:null;
  if(dn==null||role==null)return null;
  if(xc)return 'c'+(21+dn*3+role);
  if(eng==null)return null;
  return 'c'+(9+eng*6+dn*3+role);
}
function guess1(col){
  var L=norm(col.label),P=col.prof,num=P.n===0||(P.num>0&&P.num>=P.text),text=P.text>P.num,date=P.date>0&&P.date>=P.n*0.6;
  if(!L)return date?'c1':'';
  if(has(L,/ date /)&&!has(L,/ ifr /))return 'c1';
  if(has(L,/ (duty|report|reporting|sign on|sign off|signon|signoff|on duty|off duty|release) /)){
    if(has(L,/ (total|hours|hrs|period|length|time total) /)||(has(L,/ time /)&&!has(L,/ (on|off|start|end|report|release|in|out|begin|finish) /)))return '';
    if(has(L,/ (off|end|finish|release|out|sign off|signoff) /))return 'off';
    if(has(L,/ (on|start|begin|report|reporting|in|sign on|signon) /))return 'on';
    return '';}
  if(date)return '';
  if(has(L,/ (land|landing|landings|ldg|ldgs|lndg|ldng|lands) /))return has(L,/ night /)?'c28':has(L,/ day /)?'c27':'ldg';
  if(has(L,/ (approach|approaches|appr|apprs|apps|app|iap|iaps) /))return 'c32';
  if(has(L,/ (hold|holds|holding|holdings) /))return 'c33';
  var mk=matrixKey(L);if(mk&&!text)return mk;
  if(has(L,/ (simulator|ftd|ffs|atd|aatd|bitd|fstd|fnpt|synthetic) /)||(has(L,/ sim /)&&!has(L,/ (simulated|inst|instrument) /)))return 'c31';
  if(has(L,/ (hood|simulated|sim inst|sim instrument|sim ifr) /))return 'c30';
  if(has(L,/ (actual|imc|act inst|actual instrument|instrument|inst|ifr) /)&&!text)return 'c29';
  if(has(L,/ (turbo prop|turboprop|tp) /))return 'c36';
  if(has(L,/ (turbo fan|turbofan|turbojet|jet) /))return 'c37';
  if(has(L,/ (instructor|instructing|dual given|cfi|cfii|as instructor|instruction given|given) /))return num?'c34':text?'c8':'';
  if(/^(out|off|on|in|up|down|start|stop|takeoff|t o|ldg time)$/.test(L)||has(L,/ (time|block|blocks|wheels|chock|chocks) (on|off|out|in|up|down) /)||has(L,/ (on|off|out|in|up|down|takeoff|departure|arrival|start|stop|dep|arr) time /))return '';
  if(text&&has(L,/ (role|capacity|function|position|crew position|seat|duty type|pilot function) /))return 'rolet';
  if(has(L,/ (sic|p2|co pilot|copilot|second in command|first officer|f o|fo) /))return text?'c5':'sic';
  if(has(L,/ (pic|p1|pilot in command|captain|commander|command|capt) /))return text?'c4':'pic';
  if(has(L,/ (dual|dual received|instruction received|training received|dual rcvd|dual rec) /))return num?'dual':'';
  if(has(L,/ night /))return num?'night':'';
  if(has(L,/ (cross country|x c|xc|xctry|x country) /))return (num||P.flag)?'xc':'';
  if(has(L,/ (multi|me|mel|amel|mes|twin) /))return num?'me':'cls';
  if(has(L,/ (single|se|sel|asel|ses) /))return num?'se':'cls';
  if(has(L,/ (engine|engines|class) /)&&text)return 'cls';
  if(has(L,/ (from|departure|depart|dep|origin) /))return 'c6';
  if(has(L,/ (to|arrival|arrive|arr|destination|dest) /))return 'c7';
  if(has(L,/ (route|via) /))return 'c8';
  if(has(L,/ (reg|regn|registration|ident|tail|call sign|callsign|marks|aircraft id|a c id|identification) /))return 'c3';
  if(has(L,/ (type|model|make|aircraft|a c|acft|equipment|airplane|aeroplane) /))return (P.reg>0&&P.reg>=P.text*0.6)?'c3':'c2';
  if(has(L,/ (total|duration|block|flight time|air time|airtime|hours|hrs|time|flight hours) /)&&num)return 'tot';
  if(has(L,/ (remark|remarks|comment|comments|note|notes|detail|details|description|endorsement|endorsements|purpose|mission|flight no|flight number|flt no|exercise|lesson|name) /))return 'c8';
  return '';
}
function guessMap(an){
  var exactN=0,ex={};HEAD.forEach(function(h,i){if(i<41)ex[norm(h)]='c'+(i+1)});
  ex[norm('Time On')]='on';ex[norm('Time Off')]='off';
  an.cols.forEach(function(c){if(ex[norm(c.base)])exactN++});
  var used={},map={};
  var makes=[];
  an.cols.forEach(function(c){
    var k=exactN>=10&&ex[norm(c.base)]?ex[norm(c.base)]:guess1(c);
    if(k==='c2'&&has(norm(c.label),/ (make|manufacturer|mfr) /)&&!has(norm(c.label),/ (type|model) /)){makes.push(c.i);k=''}
    if(k&&used[k]&&!MULTI[k])k='';
    if(k)used[k]=1;map[c.i]=k;
  });
  if(!used.c2&&makes.length){map[makes[0]]='c2';used.c2=1}
  if(!used.c1){var d=an.cols.filter(function(c){return c.prof.date>0&&c.prof.date>=c.prof.n*0.6})[0];if(d)map[d.i]='c1'}
  return map;
}

/* ---------- aircraft types ---------- */
var RX={
  sim:/SIM|FTD|FFS|FNPT|AATD|BITD|FRASCA|REDBIRD|ALSIM|FSTD|PROCEDURESTRAINER/,
  tpme:/^(BE9L|BE9T|BE99|BE10|BE20|BE30|B190|B350|BE1900|KINGAIR|DH8|DHC8|DASH8|Q[234]00|AT4|AT7|ATR|SW[234]|METRO|JS3|J31|J32|J41|JETSTREAM|PA31T|CHEYENNE|MU2|DHC6|DH6|TWINOTTER|C441|CONQUEST|SF34|SAAB340|D228|DO228|E120|BRASILIA|CL415|CL515|L410|C212|CN35|C130|P180|AVANTI|BEECH18T)/,
  jet:/^(CL3|CL6|CRJ|GLEX|GL5T|GL6T|GL7T|GL8T|GLOBAL|CHALLENGER|BD700|BD100|GLF|GULF|G150|G200|G280|G450|G500|G550|G600|G650|G700|G800|GALX|LJ|LEAR|C25[ABCM]|C500|C501|C510|C525|C526|C550|C551|C560|C56X|C650|C680|C68A|C700|C750|CITATION|E50P|E55P|E13|E14|E17|E19|E29|E75|E90|E95|EMB1[3-9]|ERJ|PHENOM|PRAETOR|LEGACY|E35L|E545|E550|BE40|PRM1|PREMIER|H25|HAWKER|HDJT|HONDAJET|EA50|ECLIPSE|PC24|FA\d|F2TH|F900|FALCON|B7\d|A3\d\d|BCS|CS[13]00|MD8|MD9|DC9|F100|F70|F28|BA46|RJ\d|WW24|ASTRA)/,
  tpse:/^(C208|CARAVAN|PC12|PC6|PORTER|TBM|K100|KODIAK|PA46T|M500|M600|MERIDIAN|DHC2T|DH2T|TURBOBEAVER|DHC3T|DH3T|TURBOOTTER|AT5|AT6|AT8|AIRTRACTOR|PC7|PC9|PC21|T6|TEXAN|EPIC|E1000|GA8T)/,
  pme:/^(PA44|PA34|PA23|PA30|PA31|PA39|PA60|BE50|BE55|BE56|BE58|BE60|BE65|BE76|BE95|DA42|DA62|C303|C310|C320|C335|C336|C337|C340|C401|C402|C404|C411|C414|C421|P68|PN68|BN2|ISLANDER|SEMINOLE|SENECA|BARON|AZTEC|NAVAJO|CHIEFTAIN|DUCHESS|TRAVELAIR|APACHE|TWINCOMANCHE|AEROSTAR|P2006|TECNAMP2006|GA7|COUGAR|DC3|C46|CL215|TWINSTAR|CANSO|PBY|MALLARD|GOOSE)/,
  sejet:/^(SF50|VISIONJET)/
};
function guessType(t){
  var u=String(t||'').toUpperCase().replace(/[\s\-_.\/]/g,'');
  if(!u)return {e:'se',p:'pis'};
  if(RX.sim.test(u))return {e:'sim',p:'pis'};
  if(RX.tpme.test(u))return {e:'me',p:'tp'};
  if(RX.sejet.test(u))return {e:'se',p:'jet'};
  if(RX.jet.test(u))return {e:'me',p:'jet'};
  if(RX.tpse.test(u))return {e:'se',p:'tp'};
  if(RX.pme.test(u))return {e:'me',p:'pis'};
  return {e:'se',p:'pis'};
}

/* ---------- converting flights ---------- */
function sameName(a,b){a=norm(a);b=norm(b);return !!a&&a===b}
/* round each share to 0.01 h and put any rounding difference on the largest share */
function settle(v,cells,target){
  var keys=Object.keys(cells).filter(function(k){return cells[k]>0.004});if(!keys.length)return;
  var sum=0,big=keys[0];keys.forEach(function(k){cells[k]=r2(cells[k]);sum+=cells[k];if(cells[k]>cells[big])big=k});
  cells[big]=r2(cells[big]+r2(target)-r2(sum));
  keys.forEach(function(k){if(cells[k]>0)v[k]=r2((v[k]||0)+cells[k])});
}
function dateInfo(sheet,an,map){
  var col=null;for(var k in map)if(map[k]==='c1')col=+k;if(col==null)return {amb:false,auto:null};
  var a12=0,b12=0,n=0;
  for(var ri=an.start;ri<sheet.rows.length;ri++){var c=(sheet.rows[ri]||[])[col];if(!c||typeof c.v!=='string')continue;var p=dateParts(c.v.trim());if(!p)continue;n++;if(p.a>12)a12++;if(p.b>12)b12++}
  if(a12&&!b12)return {amb:false,auto:'dmy'};if(b12&&!a12)return {amb:false,auto:'mdy'};
  return {amb:n>0,auto:null};
}
function convert(sheet,an,map,o){
  o=o||{};var types=o.types||{},order=o.order||'dmy',defRole=o.role!=null?o.role:1,pilot=o.pilot||'';
  var by={},label={};an.cols.forEach(function(c){label[c.i]=c.label});
  Object.keys(map).forEach(function(i){var k=map[i];if(k)(by[k]=by[k]||[]).push(+i)});
  var out=[],st={skip:0,badDate:0,badDateRows:[],badNum:0,over:0,short:0,sumTot:0,sim:0,types:{}};
  var remPlain=(by.c8||[]).filter(function(i){return has(norm(label[i]),/ (remark|remarks|comment|comments|note|notes|detail|details|description) /)});
  for(var ri=an.start;ri<sheet.rows.length;ri++){
    var row=sheet.rows[ri];if(!row)continue;
    var any=false;for(var k in by){for(var j=0;j<by[k].length;j++)if(row[by[k][j]]){any=true;break}if(any)break}
    if(!any)continue;
    var d=by.c1?dateOf(row[by.c1[0]],order):null;
    if(d==null){st.skip++;var dc=by.c1&&row[by.c1[0]];
      var txt=row.map(function(x){return x?String(x.v):''}).join(' ');
      if(dc&&!/total|forward|brought|carried|page|sum/i.test(txt)){st.badDate++;if(st.badDateRows.length<3)st.badDateRows.push(ri+1)}
      continue}
    var v={1:d};
    var H=function(key,flagT){var s=0;(by[key]||[]).forEach(function(i){var r=hoursOf(row[i],flagT);if(r.bad)st.badNum++;s+=r.h});return Math.max(0,s)};
    var I=function(key){var s=0;(by[key]||[]).forEach(function(i){var r=intOf(row[i]);if(r.bad)st.badNum++;s+=r.h});return Math.max(0,s)};
    for(var c=2;c<=8;c++){var parts=[];(by['c'+c]||[]).forEach(function(i){var s=disp(row[i]).trim();if(!s)return;
        if(c===8&&remPlain.indexOf(i)<0)s=label[i].replace(/\s*·\s*/g,' ')+': '+s;parts.push(s)});
      if(parts.length){var t=parts.join(c===8?'; ':' ');if(c===2||c===3||c===6||c===7)t=t.toUpperCase();v[c]=t}}
    if(pilot)[4,5].forEach(function(c){if(v[c]&&/^(self|me|myself)$/i.test(v[c]))v[c]=pilot});
    for(c=9;c<=39;c++){if(!by['c'+c])continue;var x=INT[c]?I('c'+c):r2(H('c'+c));if(x)v[c]=x}
    var mat=0;for(c=9;c<=20;c++)mat+=v[c]||0;
    var ty=v[2]||'',ts=types[ty]||guessType(ty);
    var cls=null;(by.cls||[]).forEach(function(i){if(cls!=null||!row[i])return;var s=' '+norm(row[i].v)+' ';
      if(/ (sim|simulator|ftd|ffs|atd|fnpt) /.test(s))cls='sim';else if(/ (multi|me|mel|mes|amel|twin|2|multi engine) /.test(s))cls=1;else if(/ (single|se|sel|ses|asel|1|single engine) /.test(s))cls=0});
    var rt=null;(by.rolet||[]).forEach(function(i){if(rt!=null||!row[i])return;var s=' '+norm(row[i].v)+' ';
      if(/ (dual|student|stud|put|p u t|instruction|trainee) /.test(s))rt=0;else if(/ (sic|p2|co pilot|copilot|f o|fo|first officer|second|2nd|relief|cruise) /.test(s))rt=2;else if(/ (pic|p1|capt|captain|cmd|command|commander|pic us|picus|p1us|p1 us|instructor|solo) /.test(s))rt=1});
    var T=H('tot'),p=H('pic'),sc=H('sic'),du=H('dual'),se=H('se'),me=H('me');
    if(!T)T=p+sc+du||se+me;
    st.sumTot+=H('tot');
    var isSim=ts.e==='sim'||cls==='sim'||(!mat&&!!v[31]&&!v[3]&&(!T||Math.abs(T-v[31])<0.01));
    if(isSim){st.sim++;if(!v[31]&&T)v[31]=r2(T)}
    else if(!mat&&T>0){
      var roles=[du,p,sc],rs=du+p+sc;
      if(rs<0.005){var ri2=rt!=null?rt:defRole;if(rt==null&&pilot){if(sameName(v[4],pilot))ri2=1;else if(sameName(v[5],pilot))ri2=2}roles=[0,0,0];roles[ri2]=T}
      else if(rs>T+0.01){st.over++;var left=T;roles=roles.map(function(h){var t=Math.min(h,left);left-=t;return t})}
      else if(rs<T-0.01){st.short++;roles[defRole]+=T-rs}
      var nf=Math.min(H('night'),T)/T;
      var mf=se+me>0?me/(se+me):(cls===0||cls===1)?cls:(ts.e==='me'?1:0);
      var xh=H('xc',T),xf=Math.min(xh,T)/T;
      var cells={},xcells={};
      roles.forEach(function(h,r){if(!h)return;
        cells[9+r]=(cells[9+r]||0)+h*(1-nf)*(1-mf);cells[12+r]=(cells[12+r]||0)+h*nf*(1-mf);
        cells[15+r]=(cells[15+r]||0)+h*(1-nf)*mf;cells[18+r]=(cells[18+r]||0)+h*nf*mf;
        if(xf>0){xcells[21+r]=(xcells[21+r]||0)+h*(1-nf)*xf;xcells[24+r]=(xcells[24+r]||0)+h*nf*xf}});
      settle(v,cells,T);if(xf>0)settle(v,xcells,T*xf);
    }
    var fh=0;for(c=9;c<=20;c++)fh+=v[c]||0;fh=r2(fh);
    if(!isSim&&fh&&!by.c36&&!by.c37){if(ts.p==='tp')v[36]=fh;else if(ts.p==='jet')v[37]=fh}
    if(by.ldg){var L=I('ldg');if(L){if(by.c28&&!by.c27)v[27]=Math.max(0,L-(v[28]||0))||undefined;
      else if(!by.c27&&!by.c28){var nh=0;[12,13,14,18,19,20].forEach(function(c2){nh+=v[c2]||0});if(fh&&nh>=fh-0.01)v[28]=L;else v[27]=L}}}
    var on=by.on?clockOf(row[by.on[0]],order):null,off=by.off?clockOf(row[by.off[0]],order):null;
    if(on)v[40]=on.serial!=null?on.serial:d+on.min/1440;
    if(off){var o2=off.serial!=null?off.serial:d+off.min/1440;if(v[40]!=null&&o2<=v[40])o2+=Math.ceil(v[40]-o2+1e-9)||1;v[41]=o2}
    if(v[40]!=null)v[40]=Math.round(v[40]*1440)/1440;if(v[41]!=null)v[41]=Math.round(v[41]*1440)/1440;
    Object.keys(v).forEach(function(k){if(v[k]===undefined||v[k]===0||v[k]==='')delete v[k]});
    if(ty)st.types[ty]=(st.types[ty]||0)+1;
    out.push(v);
  }
  return {rows:out,st:st};
}
/* the logbook owner: the name seen most, ignoring a column where they write "Self" (the names there are other pilots) */
function pilotGuess(sheet,an,map){
  var cnt={},seen={};
  an.cols.forEach(function(c){var k=map[c.i];if(k!=='c4'&&k!=='c5')return;var self=0,names={};
    for(var ri=an.start;ri<sheet.rows.length;ri++){var x=(sheet.rows[ri]||[])[c.i];if(!x||typeof x.v!=='string')continue;var s=x.v.trim();if(!s)continue;
      if(/^(self|me|myself)$/i.test(s)){self++;continue}names[s]=(names[s]||0)+1}
    if(self)return;
    for(var n in names){cnt[n]=(cnt[n]||0)+names[n];seen[n]=(seen[n]||0)+1}});
  var best='',bn=0;for(var k in cnt){var sc=cnt[k]*(seen[k]>1?2:1);if(sc>bn){bn=sc;best=k}}
  return best;
}
/* registrations like N12345 or airports like KSFO suggest month-first dates */
function usHint(sheet,an,map){
  var us=0,other=0;an.cols.forEach(function(c){var k=map[c.i];if(k!=='c3'&&k!=='c6'&&k!=='c7')return;
    for(var ri=an.start;ri<Math.min(sheet.rows.length,an.start+300);ri++){var x=(sheet.rows[ri]||[])[c.i];if(!x||typeof x.v!=='string')continue;var s=x.v.trim().toUpperCase();
      if(k==='c3'?/^N\d/.test(s):/^K[A-Z]{3}$/.test(s))us++;else other++}});
  return us>other;
}

var core={readFile:readFile,analyze:analyze,findHeader:findHeader,guessMap:guessMap,convert:convert,guessType:guessType,dateOf:dateOf,hoursOf:hoursOf,clockOf:clockOf,dateInfo:dateInfo,pilotGuess:pilotGuess,usHint:usHint,HEAD:HEAD};

/* =================================================================
   Screen
   ================================================================= */
var I0=null;/* importer state while the sheet is open */
function $(s){return document.querySelector(s)}
function toast(msg){var h=document.getElementById('toastHost');if(!h)return;h.innerHTML='<div class="toast" role="status">'+esc(msg)+'</div>';clearTimeout(toast.t);toast.t=setTimeout(function(){h.innerHTML=''},4200)}
var CSS='.imp-col{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr);gap:6px 12px;align-items:center;padding:10px 0;border-bottom:1px solid var(--line)}'
 +'.imp-col:last-child{border-bottom:0}.imp-col b{display:block;font-weight:600;font-size:14px;overflow-wrap:anywhere}'
 +'.imp-col .ex{display:block;font-family:var(--mono);font-size:11.5px;color:var(--muted);overflow:hidden;text-overflow:ellipsis;white-space:nowrap}'
 +'.imp-col.on b{color:var(--accent)}.imp-col select{min-height:40px;padding:7px 8px;font-size:14px}'
 +'.imp-ty{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr) minmax(0,1fr);gap:6px 8px;align-items:center;padding:8px 0;border-bottom:1px solid var(--line)}'
 +'.imp-ty:last-child{border-bottom:0}.imp-ty b{font-family:var(--mono);font-weight:500;overflow-wrap:anywhere}.imp-ty b small{display:block;font-family:var(--sans);color:var(--muted);font-weight:400;font-size:11.5px}'
 +'.imp-ty select{min-height:38px;padding:6px;font-size:13.5px}'
 +'.imp-pv{font-size:13px;padding:8px 0;border-bottom:1px solid var(--line)}.imp-pv:last-child{border-bottom:0}.imp-pv .mono{font-size:12.5px}.imp-pv .s{color:var(--muted);font-size:12.5px}'
 +'.imp-sum{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:8px;margin:4px 0 4px}.imp-sum div{background:var(--soft);border-radius:6px;padding:8px}.imp-sum small{display:block;font-size:11px;color:var(--muted);text-transform:uppercase;letter-spacing:.05em}.imp-sum span{font-family:var(--mono);font-size:17px}'
 +'.imp-warn{margin:10px 0 0;padding-left:18px;color:var(--warn);font-size:13px}'
 +'@media (max-width:480px){.imp-col{grid-template-columns:1fr}.imp-ty{grid-template-columns:1fr 1fr}.imp-ty b{grid-column:1/-1}}';
function ensureCss(){if(document.getElementById('impCss'))return;var s=document.createElement('style');s.id='impCss';s.textContent=CSS;document.head.appendChild(s)}

function card(){
  return '<div class="card"><h3>Import another logbook</h3><p>Bring in a logbook kept in a different spreadsheet layout, such as another pilot’s Excel file or a .csv export from a logbook app. '
   +'You match their columns to this app’s once, and it makes a new logbook in this format with all their flights. The file is read on this device only.</p>'
   +'<div class="actions"><label class="btn primary" style="display:inline-block">Choose spreadsheet<input id="imp_file" type="file" accept=".xlsx,.xlsm,.csv,.tsv,.txt,text/csv" hidden></label></div></div>';
}
function optionsHtml(sel){
  var h='<option value="">Don’t import</option>';
  TARGETS.forEach(function(g){h+='<optgroup label="'+esc(g[0])+'">';g[1].forEach(function(t){h+='<option value="'+t[0]+'"'+(t[0]===sel?' selected':'')+'>'+esc(t[1])+'</option>'});h+='</optgroup>'});
  return h;
}
function shortOf(v){/* one-line summary of the time columns for the preview */
  var p=[];for(var c=9;c<=26;c++)if(v[c]){var g=GRP[Math.floor((c-9)/3)];p.push(g[0]+' '+ROLE[(c-9)%3]+' '+v[c])}
  [[27,'Ldg day'],[28,'Ldg night'],[29,'IMC'],[30,'Hood'],[31,'Sim'],[32,'Appr'],[33,'Holds'],[34,'Instr'],[36,'Turboprop'],[37,'Jet']].forEach(function(x){if(v[x[0]])p.push(x[1]+' '+v[x[0]])});
  if(v[40]!=null&&v[41]!=null)p.push('Duty '+hm((v[40]%1)*24)+'–'+hm((v[41]%1)*24));
  return p.join(' · ');
}
function prepare(){
  var sh=I0.sheets[I0.si];
  I0.an=analyze(sh,I0.hdr);I0.hdr=I0.an.h;I0.map=guessMap(I0.an);
  var di=dateInfo(sh,I0.an,I0.map);I0.order=di.auto||(di.amb&&usHint(sh,I0.an,I0.map)?'mdy':'dmy');
  I0.pilot=pilotGuess(sh,I0.an,I0.map);I0.types={};
}
function run(){
  var sh=I0.sheets[I0.si];
  var res=convert(sh,I0.an,I0.map,{types:I0.types,order:I0.order,role:I0.role,pilot:I0.pilot});
  Object.keys(res.st.types).forEach(function(t){if(!I0.types[t])I0.types[t]=guessType(t)});
  return res;
}
function view(){
  var sh=I0.sheets[I0.si],an=I0.an,res=run(),st=res.st;var h='';
  /* source */
  h+='<div class="card"><h3>'+esc(I0.fileName)+'</h3><p>Choose where their flights are. Column titles are usually the row just above the first flight.</p><div class="grid">';
  if(I0.sheets.length>1)h+='<label class="f">Sheet<select id="imp_sheet">'+I0.sheets.map(function(s,i){var n=0;s.rows.forEach(function(r){if(r&&r.length)n++});return '<option value="'+i+'"'+(i===I0.si?' selected':'')+'>'+esc(s.name)+' ('+n+' rows)'+(s.hidden?', hidden':'')+'</option>'}).join('')+'</select></label>';
  var ro='';for(var r=0;r<Math.min(sh.rows.length,40);r++){var cells=(sh.rows[r]||[]).filter(Boolean).slice(0,3).map(disp);if(!cells.length&&r!==an.h)continue;
    ro+='<option value="'+r+'"'+(r===an.h?' selected':'')+'>Row '+(r+1)+': '+esc(cells.join(', ').slice(0,40))+'</option>'}
  h+='<label class="f'+(I0.sheets.length>1?'':' full')+'">Column titles row<select id="imp_hdr">'+ro+'</select></label></div></div>';
  /* columns */
  var nOn=an.cols.filter(function(c){return I0.map[c.i]}).length;
  h+='<fieldset><legend>Match their columns</legend><p class="note" style="margin:0 0 4px">I’ve guessed '+nOn+' of '+an.cols.length+'. Check each one, and pick “Don’t import” for anything you don’t need. Use the “any layout” times when their sheet has one total plus columns like PIC, night or multi-engine. The app splits those into its own columns.</p>';
  an.cols.forEach(function(c){var k=I0.map[c.i]||'';
    h+='<div class="imp-col'+(k?' on':'')+'"><div><b>'+esc(c.label)+'</b><span class="ex">'+(c.samples.length?esc('e.g. '+c.samples.join(' · ')):'empty')+'</span></div>'
     +'<select data-impcol="'+c.i+'" aria-label="Match for '+esc(c.label)+'">'+optionsHtml(k)+'</select></div>'});
  h+='</fieldset>';
  /* settings */
  var di=dateInfo(sh,an,I0.map);
  h+='<fieldset><legend>Settings</legend><div class="grid">'
   +'<label class="f full">Pilot name (printed on the sheets)<input id="imp_pilot" type="text" autocomplete="off" value="'+esc(I0.pilot||'')+'"></label>'
   +'<label class="f full">When a flight shows no PIC, co-pilot or dual time, log it as<select id="imp_role">'
   +['Dual received','Pilot in command','Co-pilot'].map(function(t,i){return '<option value="'+i+'"'+(I0.role===i?' selected':'')+'>'+t+'</option>'}).join('')+'</select></label>';
  if(di.amb)h+='<label class="f full">Dates like 03/04/2024 mean<select id="imp_order"><option value="dmy"'+(I0.order==='dmy'?' selected':'')+'>3 April 2024 (day first)</option><option value="mdy"'+(I0.order==='mdy'?' selected':'')+'>March 4, 2024 (month first)</option></select></label>';
  h+='</div><p class="note" style="margin:8px 0 0">If the pilot’s name is in the PIC column, that flight is logged as PIC. If it’s in the co-pilot column, it’s logged as co-pilot. “Self” is replaced with the pilot name.</p></fieldset>';
  /* aircraft types */
  var tys=Object.keys(st.types).sort(function(a,b){return st.types[b]-st.types[a]||a.localeCompare(b)});
  if(tys.length){
    h+='<fieldset><legend>Aircraft types</legend><p class="note" style="margin:0 0 4px">Used when their sheet doesn’t say single- or multi-engine for a flight, and to fill the turboprop and turbofan columns. I’ve guessed from the type names.</p>';
    tys.forEach(function(t){var g=I0.types[t]||guessType(t);
      h+='<div class="imp-ty"><b>'+esc(t)+'<small>'+st.types[t]+' flight'+(st.types[t]===1?'':'s')+'</small></b>'
       +'<select data-impty="'+esc(t)+'" data-k="e" aria-label="Engines for '+esc(t)+'">'+[['se','Single-engine'],['me','Multi-engine'],['sim','Simulator']].map(function(o){return '<option value="'+o[0]+'"'+(g.e===o[0]?' selected':'')+'>'+o[1]+'</option>'}).join('')+'</select>'
       +'<select data-impty="'+esc(t)+'" data-k="p" aria-label="Power for '+esc(t)+'"'+(g.e==='sim'?' disabled':'')+'>'+[['pis','Piston'],['tp','Turboprop'],['jet','Turbofan or jet']].map(function(o){return '<option value="'+o[0]+'"'+(g.p===o[0]?' selected':'')+'>'+o[1]+'</option>'}).join('')+'</select></div>'});
    h+='</fieldset>';
  }
  /* preview */
  var fhAll=0,simAll=0,first=null,last=null;res.rows.forEach(function(v){for(var c=9;c<=20;c++)fhAll+=v[c]||0;simAll+=v[31]||0;if(first==null||v[1]<first)first=v[1];if(last==null||v[1]>last)last=v[1]});
  h+='<fieldset><legend>Check before importing</legend>';
  h+='<div class="imp-sum"><div><small>Flights</small><span>'+res.rows.length.toLocaleString()+'</span></div><div><small>Flight hours</small><span>'+(Math.round(fhAll*10)/10).toLocaleString()+'</span></div><div><small>Sim hours</small><span>'+(Math.round(simAll*10)/10).toLocaleString()+'</span></div></div>';
  if(first!=null)h+='<p class="note" style="margin:6px 0">From '+isoOf(first)+' to '+isoOf(last)+'.'+(st.sumTot>0?' Their total time column adds up to '+(Math.round(st.sumTot*10)/10).toLocaleString()+' h, including any simulator time in it.':'')+'</p>';
  var pv=res.rows.slice(0,4);if(res.rows.length>6)pv=pv.concat(res.rows.slice(-2));
  pv.forEach(function(v){h+='<div class="imp-pv"><div class="mono">'+isoOf(v[1])+' · '+esc([v[2],v[3]].filter(Boolean).join(' ')||'no aircraft')+(v[6]||v[7]?' · '+esc((v[6]||'')+'–'+(v[7]||'')):'')+'</div><div class="s">'+esc(shortOf(v)||'no times')+(v[8]?' · '+esc(String(v[8]).slice(0,60)):'')+'</div></div>'});
  var w=[];
  if(!an.cols.some(function(c){return I0.map[c.i]==='c1'}))w.push('Match a column to Date. Flights without a date can’t be imported.');
  else if(st.badDate)w.push(st.badDate+' row'+(st.badDate===1?' has a date':'s have dates')+' that couldn’t be read and will be left out (row '+st.badDateRows.join(', ')+(st.badDate>3?' and more':'')+' in their sheet).');
  if(st.badNum)w.push(st.badNum+' time or count value'+(st.badNum===1?'':'s')+' couldn’t be read and were taken as zero.');
  if(st.over)w.push(st.over+' flight'+(st.over===1?' has':'s have')+' PIC, co-pilot and dual time adding up to more than the total. Each was capped at the total, dual first.');
  if(st.short)w.push(st.short+' flight'+(st.short===1?' has':'s have')+' role times adding up to less than the total. The rest was logged with the role chosen in Settings.');
  if(res.rows.length&&!fhAll&&!simAll)w.push('No flight time came through. Match their time columns above.');
  if(w.length)h+='<ul class="imp-warn">'+w.map(function(x){return '<li>'+esc(x)+'</li>'}).join('')+'</ul>';
  var ls=window.__logbookState?window.__logbookState():null;
  if(ls&&ls.loaded&&!ls.sample)h+='<div class="banner">'+(I0.armed?'Tap Import again to replace '+esc(ls.name||'the open logbook')+' in this app with the imported one.':'Importing replaces '+esc(ls.name||'the logbook open in this app')+' on this device.')+(ls.dirty?' It has changes that aren’t exported yet, so export it from the File tab first if you want to keep them.':' Your exported .xlsx files aren’t touched.')+'</div>';
  h+='<div class="actions" style="margin-top:14px;display:flex;gap:8px"><button class="btn primary" id="imp_go2"'+(res.rows.length?'':' disabled')+'>Import '+res.rows.length.toLocaleString()+' flight'+(res.rows.length===1?'':'s')+'</button><button class="btn" id="imp_close2">Cancel</button></div>';
  h+='</fieldset>';
  I0.count=res.rows.length;
  return h;
}
function paint(){
  var host=document.getElementById('impHost');if(!host)return;
  var sc=host.firstChild?host.firstChild.scrollTop:0;
  host.innerHTML='<div class="sheet" role="dialog" aria-label="Import a logbook"><header><button class="btn" id="imp_close">Cancel</button><h2>Import a logbook</h2><button class="btn primary" id="imp_go">Import</button></header><div class="body">'+view()+'</div></div>';
  if(!I0.count)$('#imp_go').disabled=true;
  host.firstChild.scrollTop=sc;
}
function open(sheets,fileName){
  ensureCss();
  var si=0,best=-1;sheets.forEach(function(s,i){var n=0;s.rows.forEach(function(r){if(r&&r.filter(Boolean).length>=3)n++});if(!s.hidden&&n>best){best=n;si=i}});
  I0={sheets:sheets,si:si,hdr:null,fileName:fileName,order:'dmy',role:1,armed:false};
  prepare();
  var host=document.getElementById('impHost');if(!host){host=document.createElement('div');host.id='impHost';document.body.appendChild(host)}
  document.body.style.overflow='hidden';paint();
}
function close(){var host=document.getElementById('impHost');if(host)host.innerHTML='';document.body.style.overflow='';I0=null}
async function doImport(){
  if(!I0)return;var res=run();
  if(!res.rows.length){toast('No flights to import yet. Match a column to Date.');return}
  if(typeof window.__importLogbook!=='function'||typeof window.buildNewLogbook!=='function'){toast('Reload the app to finish updating it, then try again.');return}
  var ls=window.__logbookState?window.__logbookState():null;
  if(ls&&ls.loaded&&!ls.sample&&!I0.armed){I0.armed=true;paint();toast('Tap Import again to replace the open logbook.');return}
  try{
    var blob=await window.buildNewLogbook({name:I0.pilot||''});var buf=await blob.arrayBuffer();
    var nm=(I0.pilot||'').replace(/[^A-Za-z0-9]+/g,'_').replace(/^_|_$/g,'');
    var n=await window.__importLogbook(buf,'Pilot_Logbook_'+(nm||'Imported')+'.xlsx',res.rows);
    close();toast(n.toLocaleString()+' flights imported. Export from the File tab to save the new .xlsx.');
  }catch(e){toast('Could not import: '+((e&&e.message)||e))}
}

if(typeof document!=='undefined'){
  document.addEventListener('change',async function(ev){
    var t=ev.target;
    if(t.id==='imp_file'&&t.files&&t.files[0]){var f=t.files[0];t.value='';
      try{if(typeof JSZip==='undefined')throw new Error('The file reader is still loading. Try again in a moment.');
        var buf=await f.arrayBuffer();var sheets=await readFile(buf,f.name);open(sheets,f.name)}
      catch(e){toast((e&&e.message)||'Could not read that file.')}
      return}
    if(!I0)return;
    if(t.dataset&&t.dataset.impcol!=null){I0.map[t.dataset.impcol]=t.value;
      if(t.value&&!MULTI[t.value])Object.keys(I0.map).forEach(function(k){if(k!==t.dataset.impcol&&I0.map[k]===t.value)I0.map[k]=''});
      if(t.value==='c1'){var di=dateInfo(I0.sheets[I0.si],I0.an,I0.map);if(di.auto)I0.order=di.auto}
      I0.armed=false;paint();return}
    if(t.dataset&&t.dataset.impty!=null){var ty=t.dataset.impty;I0.types[ty]=Object.assign({},I0.types[ty]||guessType(ty));I0.types[ty][t.dataset.k]=t.value;paint();return}
    if(t.id==='imp_sheet'){I0.si=+t.value;I0.hdr=null;prepare();paint();return}
    if(t.id==='imp_hdr'){I0.hdr=+t.value;var keep=I0.pilot;prepare();if(keep)I0.pilot=keep;paint();return}
    if(t.id==='imp_pilot'){I0.pilot=t.value.trim();paint();return}
    if(t.id==='imp_role'){I0.role=+t.value;paint();return}
    if(t.id==='imp_order'){I0.order=t.value;paint();return}
  });
  document.addEventListener('click',function(ev){
    var t=ev.target.closest&&ev.target.closest('button');if(!t||!I0)return;
    if(t.id==='imp_close'||t.id==='imp_close2'){close();return}
    if(t.id==='imp_go'||t.id==='imp_go2'){doImport();return}
  });
}
window.LogImporter={card:card,open:open,_core:core};
})();
