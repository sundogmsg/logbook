/* Builds a brand-new Pilot Logbook .xlsx from scratch (no template needed).
   Sheets: Logbook (the entries table), Dashboard, Reports, Print Page.
   The Logbook sheet keeps the same 44-column layout the editor reads and writes. */
(function(){
'use strict';
var TBL='LogbookTbl';
var NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
function esc(s){return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;')}
function colName(n){var s='';while(n>0){var m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=Math.floor((n-1)/26)}return s}

/* ---- the 44 columns, same order as the editor expects ---- */
var HEAD=['Date','Aircraft type','Registration','Pilot in command','Second in command','From','To','Remarks'];
var GROUPS=[['SE Day',9],['SE Night',12],['ME Day',15],['ME Night',18],['XC Day',21],['XC Night',24]];
GROUPS.forEach(function(g){HEAD.push(g[0]+' Dual',g[0]+' PIC',g[0]+' Co-pilot')});
HEAD.push('Landings Day','Landings Night','IMC','Hood','Sim','IFR Approaches','Holds','Instructor','Dual Received','Turbo Prop','Turbo Fan','Extra 1','Extra 2','Time On','Time Off','Total Duty','Flight Hours','Date If IFR');
var BAND=[[1,8,'FLIGHT'],[9,11,'SINGLE-ENGINE DAY'],[12,14,'SINGLE-ENGINE NIGHT'],[15,17,'MULTI-ENGINE DAY'],[18,20,'MULTI-ENGINE NIGHT'],
 [21,23,'CROSS-COUNTRY DAY'],[24,26,'CROSS-COUNTRY NIGHT'],[27,28,'LANDINGS'],[29,33,'INSTRUMENT'],[34,37,'OTHER'],[38,39,'EXTRA'],[40,44,'DUTY AND FLIGHT TIME']];
function ref(name){return TBL+'['+name+']'}
function sumCols(prefix){return ['SE Day','SE Night','ME Day','ME Night'].map(function(g){return ref(g+' '+prefix)})}

/* ---- styles ---- */
var XF=[]; /* index -> xml */
var S={};
function xf(name,o){
  o=o||{};
  var a='<xf numFmtId="'+(o.fmt||0)+'" fontId="'+(o.font||0)+'" fillId="'+(o.fill||0)+'" borderId="'+(o.border||0)+'" xfId="0"'
   +(o.fmt?' applyNumberFormat="1"':'')+(o.font?' applyFont="1"':'')+(o.fill?' applyFill="1"':'')+(o.border?' applyBorder="1"':'');
  var al=o.align?'<alignment '+o.align+'/>':'';
  a+=(al?' applyAlignment="1">'+al+'</xf>':'/>');
  S[name]=XF.length;XF.push(a);
}
/* fonts: 0 normal, 1 bold, 2 title, 3 white bold, 4 grey italic small, 5 big bold, 6 bold white large */
var FONTS=['<font><sz val="10"/><name val="Calibri"/><family val="2"/></font>',
 '<font><b/><sz val="10"/><name val="Calibri"/><family val="2"/></font>',
 '<font><b/><sz val="18"/><color rgb="FF14425A"/><name val="Calibri"/><family val="2"/></font>',
 '<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font>',
 '<font><i/><sz val="9"/><color rgb="FF5B6770"/><name val="Calibri"/><family val="2"/></font>',
 '<font><b/><sz val="14"/><color rgb="FF14425A"/><name val="Calibri"/><family val="2"/></font>',
 '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font>'];
/* fills: 0 none, 1 gray125, 2 dark blue, 3 light blue-grey, 4 input yellow, 5 totals grey */
var FILLS=['<fill><patternFill patternType="none"/></fill>','<fill><patternFill patternType="gray125"/></fill>',
 '<fill><patternFill patternType="solid"><fgColor rgb="FF14425A"/><bgColor indexed="64"/></patternFill></fill>',
 '<fill><patternFill patternType="solid"><fgColor rgb="FFDCE8EE"/><bgColor indexed="64"/></patternFill></fill>',
 '<fill><patternFill patternType="solid"><fgColor rgb="FFFFF6CC"/><bgColor indexed="64"/></patternFill></fill>',
 '<fill><patternFill patternType="solid"><fgColor rgb="FFEDEFF1"/><bgColor indexed="64"/></patternFill></fill>'];
/* borders: 0 none, 1 thin all, 2 top medium */
var BORDERS=['<border><left/><right/><top/><bottom/><diagonal/></border>',
 '<border><left style="thin"><color rgb="FFB8C2C9"/></left><right style="thin"><color rgb="FFB8C2C9"/></right><top style="thin"><color rgb="FFB8C2C9"/></top><bottom style="thin"><color rgb="FFB8C2C9"/></bottom><diagonal/></border>',
 '<border><left/><right/><top style="medium"><color rgb="FF14425A"/></top><bottom/><diagonal/></border>'];
/* number formats */
var NUMFMTS=[[164,'dd\\-mmm\\-yyyy'],[165,'0.0;\\-0.0;;@'],[166,'0;\\-0;;@'],[167,'dd\\-mmm\\ hh:mm'],[168,'[h]:mm'],[169,'0.0'],[170,'#,##0.0']];
xf('def');
xf('title',{font:2});
xf('sub',{font:4});
xf('band',{font:3,fill:2,border:1,align:'horizontal="center" vertical="center" wrapText="1"'});
xf('head',{font:1,fill:3,border:1,align:'horizontal="center" vertical="center" wrapText="1"'});
xf('text',{border:1});
xf('date',{fmt:164,border:1,align:'horizontal="left"'});
xf('hrs',{fmt:165,border:1});
xf('int',{fmt:166,border:1});
xf('dt',{fmt:167,border:1});
xf('tm',{fmt:168,border:1});
xf('totl',{font:1,fill:5,border:2});
xf('toth',{font:1,fill:5,border:2,fmt:170});
xf('toti',{font:1,fill:5,border:2,fmt:166});
xf('lab',{font:1});
xf('big',{font:5,fmt:170});
xf('inDate',{fill:4,border:1,fmt:164,align:'horizontal="left"'});
xf('inNum',{fill:4,border:1,fmt:169});
xf('inText',{fill:4,border:1});
xf('inInt',{fill:4,border:1,fmt:1});
xf('sect',{font:6,fill:2,align:'vertical="center"'});
xf('dateP',{border:1,fmt:164,align:'horizontal="left"'});
xf('intP',{border:1,fmt:1});
xf('hrsP',{border:1,fmt:170});
xf('note',{font:4,align:'wrapText="1" vertical="top"'});
xf('textW',{border:1,align:'wrapText="1" vertical="top"'});
xf('hrsHead',{font:1,fill:3,border:1,align:'horizontal="center" vertical="center" wrapText="1"'});
xf('textL',{font:1,border:1,fill:5});
xf('yr',{border:1,fmt:1,align:'horizontal="left"'});

/* ---- tiny sheet builder ---- */
function Sheet(){this.rows={};this.merges=[];this.rowH={}}
Sheet.prototype.set=function(c,r,o){ /* o: {v,f,s,t} */
  (this.rows[r]=this.rows[r]||{})[c]=o};
Sheet.prototype.text=function(c,r,t,s){this.set(c,r,{v:t,s:s,t:'inlineStr'})};
Sheet.prototype.num=function(c,r,n,s){this.set(c,r,{v:n,s:s})};
Sheet.prototype.fn=function(c,r,f,s,str){this.set(c,r,{f:f,s:s,str:str})};
Sheet.prototype.blank=function(c,r,s){this.set(c,r,{s:s})};
Sheet.prototype.xml=function(){
  var out='';var rs=Object.keys(this.rows).map(Number).sort(function(a,b){return a-b});
  var self=this;
  rs.forEach(function(r){
    var cs=Object.keys(self.rows[r]).map(Number).sort(function(a,b){return a-b});
    var ht=self.rowH[r]?' ht="'+self.rowH[r]+'" customHeight="1"':'';
    out+='<row r="'+r+'"'+ht+'>';
    cs.forEach(function(c){
      var o=self.rows[r][c];var a=colName(c)+r;var s=o.s!=null?' s="'+S[o.s]+'"':'';
      if(o.f!=null)out+='<c r="'+a+'"'+s+(o.str?' t="str"':'')+'><f>'+esc(o.f)+'</f>'+(o.str?'<v></v>':'')+'</c>';
      else if(o.t==='inlineStr')out+='<c r="'+a+'"'+s+' t="inlineStr"><is><t xml:space="preserve">'+esc(o.v)+'</t></is></c>';
      else if(o.v!=null)out+='<c r="'+a+'"'+s+'><v>'+o.v+'</v></c>';
      else out+='<c r="'+a+'"'+s+'/>';
    });
    out+='</row>';
  });
  return out;
};
function wsOpen(extraPr,dim){return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="'+NS+'" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'+extraPr+(dim?'<dimension ref="'+dim+'"/>':'')}
function mergeXml(m){return m.length?'<mergeCells count="'+m.length+'">'+m.map(function(x){return '<mergeCell ref="'+x+'"/>'}).join('')+'</mergeCells>':''}
function colsXml(widths){return '<cols>'+widths.map(function(w,i){return '<col min="'+(i+1)+'" max="'+(i+1)+'" width="'+w+'" customWidth="1"/>'}).join('')+'</cols>'}

/* ---- sheet 1: Logbook ---- */
function logbookSheet(name){
  var sh=new Sheet();
  sh.text(1,1,'PILOT LOGBOOK','title');
  sh.fn(1,2,'IF(Dashboard!$C$3="","",Dashboard!$C$3)','sub',true);
  sh.rowH[1]=26;
  BAND.forEach(function(b){for(var c=b[0];c<=b[1];c++)sh.blank(c,3,'band');sh.text(b[0],3,b[2],'band');if(b[1]>b[0])sh.merges.push(colName(b[0])+'3:'+colName(b[1])+'3')});
  sh.rowH[3]=20;sh.rowH[4]=44;
  HEAD.forEach(function(h,i){sh.text(i+1,4,h,'head')});
  function dataRow(r,withTotals){
    for(var c=1;c<=44;c++){
      var st=c===1?'date':c<=8?'text':c<=26?'hrs':(c===27||c===28||c===32||c===33)?'int':c<=39?'hrs':(c===40||c===41)?'dt':c===42?'tm':c===43?'hrs':'date';
      /* Total Duty: full length from a date-time pair (past midnight and over 24 h); a time-only pair wraps at midnight. */
      if(c===42)sh.fn(c,r,'IF(OR(AN'+r+'="",AO'+r+'=""),"",IF(AN'+r+'>=1,AO'+r+'-AN'+r+',MOD(AO'+r+'-AN'+r+',1)))',st,true);
      else if(c===43)sh.fn(c,r,'SUM(I'+r+':T'+r+')',st);
      else if(c===44)sh.fn(c,r,'IF(SUM(AC'+r+':AG'+r+')>0,A'+r+',"")',st,true);
      else sh.blank(c,r,st);
    }
  }
  dataRow(5);
  /* totals row 6 */
  for(var c=1;c<=44;c++){
    if(c===3)sh.text(c,6,'TOTAL','totl');
    else if(c>=9&&c<=39&&c!==40)sh.fn(c,6,'SUBTOTAL(109,'+ref(HEAD[c-1])+')',(c===27||c===28||c===32||c===33)?'toti':'toth');
    else if(c===43)sh.fn(c,6,'SUBTOTAL(109,'+ref(HEAD[c-1])+')','toth');
    else sh.blank(c,6,'totl');
  }
  sh.text(1,7,'Add flights with the + button in the app, or type on the first empty row of the table. Totals follow the filter. Duty times are a reference only, not a compliance check.','sub');
  var pane='<sheetViews><sheetView workbookViewId="0" showGridLines="1"><pane xSplit="3" ySplit="4" topLeftCell="D5" activePane="bottomRight" state="frozen"/><selection pane="topRight"/><selection pane="bottomLeft"/><selection pane="bottomRight" activeCell="A5" sqref="A5"/></sheetView></sheetViews>';
  var widths=[12,11,11,18,18,8,8,26];for(var i=9;i<=39;i++)widths.push(7.5);widths.push(13,13,9,9,10);
  var x=wsOpen('<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>','A1:AR7')+pane+'<sheetFormatPr defaultRowHeight="15"/>'+colsXml(widths)
   +'<sheetData>'+sh.xml()+'</sheetData>'+mergeXml(sh.merges)
   +'<pageMargins left="0.4" right="0.4" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>'
   +'<pageSetup orientation="landscape" paperSize="1" fitToWidth="2" fitToHeight="0"/>'
   +'<headerFooter><oddHeader>&amp;L&amp;"-,Bold"Pilot Logbook&amp;R&amp;D</oddHeader><oddFooter>&amp;CPage &amp;P of &amp;N</oddFooter></headerFooter>'
   +'<tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>';
  return x;
}
function tableXml(){
  var cols='';
  HEAD.forEach(function(h,i){
    var c=i+1;var extra='';
    if(c===3)extra=' totalsRowLabel="TOTAL"';
    else if((c>=9&&c<=39&&c!==40)||c===43)extra=' totalsRowFunction="sum"';
    cols+='<tableColumn id="'+c+'" name="'+esc(h)+'"'+extra+'/>';
  });
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<table xmlns="'+NS+'" id="1" name="'+TBL+'" displayName="'+TBL+'" ref="A4:AR6" totalsRowCount="1"><autoFilter ref="A4:AR5"/><tableColumns count="44">'+cols+'</tableColumns><tableStyleInfo name="TableStyleLight1" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>';
}

/* ---- sheet 2: Dashboard ---- */
function dashSheet(o){
  var sh=new Sheet();var d=ref('Date'),fh=ref('Flight Hours');
  sh.text(1,1,'DASHBOARD','title');sh.rowH[1]=26;
  sh.text(1,3,'Pilot','lab');sh.text(3,3,o.name||'','inText');sh.blank(4,3,'inText');sh.merges.push('C3:D3');
  sh.text(1,4,'Licence number','lab');sh.text(3,4,o.licence||'','inText');sh.blank(4,4,'inText');sh.merges.push('C4:D4');
  sh.text(6,3,'Yellow cells are for you to fill in. Everything else is calculated.','note');sh.merges.push('F3:H4');
  function sect(r,t){for(var c=1;c<=8;c++)sh.blank(c,r,'sect');sh.text(1,r,t,'sect');sh.rowH[r]=20}
  /* totals */
  sect(6,'TOTAL TIME');
  var T=[['Total flight time',fh,'hrs'],['Pilot in command',null,'pic'],['Co-pilot',null,'cp'],['Dual received (in aircraft)',null,'dual'],['Night',null,'night'],
   ['IMC',ref('IMC')],['Hood',ref('Hood')],['Simulator',ref('Sim')],['Instructor',ref('Instructor')],['Turbo prop',ref('Turbo Prop')],['Turbo fan',ref('Turbo Fan')],
   ['Landings, day',ref('Landings Day')],['Landings, night',ref('Landings Night')],['IFR approaches',ref('IFR Approaches')]];
  sh.text(2,7,'Logged','head');sh.text(3,7,'Brought forward','head');sh.text(4,7,'Total','head');sh.text(1,7,'','head');sh.rowH[7]=30;
  T.forEach(function(t,i){
    var r=8+i;sh.text(1,r,t[0],'textL');
    var f;
    if(t[2]==='pic')f='SUM('+sumCols('PIC').join(',')+')';
    else if(t[2]==='cp')f='SUM('+sumCols('Co-pilot').join(',')+')';
    else if(t[2]==='dual')f='SUM('+sumCols('Dual').join(',')+')';
    else if(t[2]==='night')f='SUM('+['SE Night','ME Night'].map(function(g){return ref(g+' Dual')+','+ref(g+' PIC')+','+ref(g+' Co-pilot')}).join(',')+')';
    else f='SUM('+t[1]+')';
    sh.fn(2,r,f,'hrsP');
    sh.num(3,r,0,'inNum');
    sh.fn(4,r,'B'+r+'+C'+r,'hrsP');
  });
  /* recent */
  var r0=8+T.length+1; /* 23 */
  sect(r0,'RECENT EXPERIENCE');
  sh.text(1,r0+1,'','head');['Last 30 days','Last 90 days','Last 12 months'].forEach(function(t,i){sh.text(2+i,r0+1,t,'head')});sh.rowH[r0+1]=30;
  var days=[30,90,365];
  [['Flight time',fh],['Landings, day',ref('Landings Day')],['Landings, night',ref('Landings Night')],['IFR approaches',ref('IFR Approaches')],['Holds',ref('Holds')]].forEach(function(row,i){
    var r=r0+2+i;sh.text(1,r,row[0],'textL');
    days.forEach(function(n,j){sh.fn(2+j,r,'SUMIFS('+row[1]+','+d+',">="&(TODAY()-'+n+'),'+d+',"<="&TODAY())','hrsP')});
  });
  /* currency */
  var r1=r0+8;
  sect(r1,'CURRENCY (PLANNING AID, CHECK THE CARS AND YOUR OPERATOR)');
  sh.text(1,r1+1,'','head');sh.text(2,r1+1,'Last 6 months','head');sh.text(3,r1+1,'Needed','head');sh.text(4,r1+1,'Status','head');sh.rowH[r1+1]=30;
  var six='">="&EDATE(TODAY(),-6),'+d+',"<="&TODAY()';
  var cur=[['Takeoffs and landings, day',ref('Landings Day'),5,'Passenger carrying, day (change the number to suit your rules)'],
           ['Takeoffs and landings, night',ref('Landings Night'),5,'Passenger carrying, night'],
           ['IFR approaches',ref('IFR Approaches'),6,'IFR currency approaches'],['Holding',ref('Holds'),1,'IFR currency holding']];
  cur.forEach(function(c,i){
    var r=r1+2+i;sh.text(1,r,c[0],'textL');
    sh.fn(2,r,'SUMIFS('+c[1]+','+d+','+six+')','intP');
    sh.num(3,r,c[2],'inInt');
    sh.fn(4,r,'IF(B'+r+'>=C'+r+',"OK","Below")','text',true);
  });
  var cfOK='<conditionalFormatting sqref="D'+(r1+2)+':D'+(r1+1+cur.length)+'"><cfRule type="cellIs" dxfId="0" priority="1" operator="equal"><formula>"OK"</formula></cfRule><cfRule type="cellIs" dxfId="2" priority="2" operator="equal"><formula>"Below"</formula></cfRule></conditionalFormatting>';
  /* expiries */
  var r2=r1+2+cur.length+1;
  sect(r2,'LICENCES, RATINGS AND CHECKS');
  sh.text(1,r2+1,'Item','head');sh.text(2,r2+1,'Valid until','head');sh.text(3,r2+1,'Days left','head');sh.text(4,r2+1,'Status','head');sh.rowH[r2+1]=24;
  var items=['Medical certificate','Pilot proficiency check (PPC)','Instrument rating (IFR renewal)','Type rating or recurrent training','Emergency procedures / CRM','Other'];
  items.forEach(function(t,i){
    var r=r2+2+i;sh.text(1,r,t,'inText');sh.blank(2,r,'inDate');
    sh.fn(3,r,'IF(B'+r+'="","",B'+r+'-TODAY())','intP',true);
    sh.fn(4,r,'IF(B'+r+'="","",IF(C'+r+'<0,"Expired",IF(C'+r+'<=60,"Due soon","Valid")))','text',true);
  });
  var e0=r2+2,e1=r2+1+items.length;
  var cfExp='<conditionalFormatting sqref="D'+e0+':D'+e1+'"><cfRule type="cellIs" dxfId="0" priority="3" operator="equal"><formula>"Valid"</formula></cfRule><cfRule type="cellIs" dxfId="1" priority="4" operator="equal"><formula>"Due soon"</formula></cfRule><cfRule type="cellIs" dxfId="2" priority="5" operator="equal"><formula>"Expired"</formula></cfRule></conditionalFormatting>';
  var rEnd=e1+2;
  sh.text(1,rEnd,'Brought forward: type hours from an earlier paper logbook into the yellow column and they are added to the totals. This sheet is a record keeping aid, not a compliance check.','note');sh.merges.push('A'+rEnd+':H'+(rEnd+1));
  var last=rEnd+1;
  var x=wsOpen('<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>','A1:H'+last)+'<sheetViews><sheetView workbookViewId="0" showGridLines="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>'
   +colsXml([34,15,15,15,4,16,16,16])+'<sheetData>'+sh.xml()+'</sheetData>'+mergeXml(sh.merges)+cfOK+cfExp
   +'<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/><pageSetup orientation="portrait" paperSize="1" fitToWidth="1" fitToHeight="1"/>'
   +'<headerFooter><oddHeader>&amp;L&amp;"-,Bold"Pilot Logbook, Dashboard&amp;R&amp;D</oddHeader></headerFooter></worksheet>';
  return {xml:x,last:last};
}

/* ---- sheet 3: Reports ---- */
function reportsSheet(){
  var sh=new Sheet();var d=ref('Date'),fh=ref('Flight Hours');
  sh.text(1,1,'REPORTS','title');sh.rowH[1]=26;
  /* by year */
  for(var c=1;c<=9;c++)sh.blank(c,3,'sect');sh.text(1,3,'BY YEAR','sect');sh.rowH[3]=20;
  var H=['Year','Total','PIC','Co-pilot','Dual','Night','IMC','Sim','Landings'];
  H.forEach(function(h,i){sh.text(1+i,4,h,'head')});sh.rowH[4]=22;
  var NIGHTC=['SE Night','ME Night'].map(function(g){return [ref(g+' Dual'),ref(g+' PIC'),ref(g+' Co-pilot')]}).reduce(function(a,b){return a.concat(b)});
  for(var i=0;i<15;i++){
    var r=5+i;
    if(i===0)sh.fn(1,r,'IF(COUNT('+d+')=0,YEAR(TODAY())-14,YEAR(MIN('+d+')))','yr');
    else sh.fn(1,r,'A'+(r-1)+'+1','yr');
    function yr(col){return 'SUMPRODUCT((YEAR('+d+')=$A'+r+')*('+col+'))'}
    function yrs(cols){return cols.map(function(c){return 'SUMPRODUCT((YEAR('+d+')=$A'+r+')*('+c+'))'}).join('+')}
    sh.fn(2,r,yr(fh),'hrsP');
    sh.fn(3,r,yrs(sumCols('PIC')),'hrsP');
    sh.fn(4,r,yrs(sumCols('Co-pilot')),'hrsP');
    sh.fn(5,r,yrs(sumCols('Dual')),'hrsP');
    sh.fn(6,r,yrs(NIGHTC),'hrsP');
    sh.fn(7,r,yr(ref('IMC')),'hrsP');
    sh.fn(8,r,yr(ref('Sim')),'hrsP');
    sh.fn(9,r,yr(ref('Landings Day')+'+'+ref('Landings Night')),'intP');
  }
  sh.text(1,20,'Total','totl');for(var k=2;k<=9;k++)sh.fn(k,20,'SUM('+colName(k)+'5:'+colName(k)+'19)',k===9?'toti':'toth');
  /* by month */
  for(c=1;c<=9;c++)sh.blank(c,22,'sect');sh.text(1,22,'BY MONTH','sect');sh.rowH[22]=20;
  sh.text(1,23,'Year','lab');sh.fn(2,23,'YEAR(TODAY())','inNum');
  ['Month','Total','PIC','Co-pilot','Dual','Night','IMC','Sim','Landings'].forEach(function(h,i){sh.text(1+i,24,h,'head')});
  for(i=0;i<12;i++){
    r=25+i;
    sh.fn(1,r,'TEXT(DATE($B$23,'+(i+1)+',1),"mmmm")','textL',true);
    var rng=d+',">="&DATE($B$23,'+(i+1)+',1),'+d+',"<"&DATE($B$23,'+(i+2)+',1)';
    function mo(col){return 'SUMIFS('+col+','+rng+')'}
    function mos(cols){return cols.map(mo).join('+')}
    sh.fn(2,r,mo(fh),'hrsP');sh.fn(3,r,mos(sumCols('PIC')),'hrsP');sh.fn(4,r,mos(sumCols('Co-pilot')),'hrsP');sh.fn(5,r,mos(sumCols('Dual')),'hrsP');
    sh.fn(6,r,mos(NIGHTC),'hrsP');sh.fn(7,r,mo(ref('IMC')),'hrsP');sh.fn(8,r,mo(ref('Sim')),'hrsP');sh.fn(9,r,mos([ref('Landings Day'),ref('Landings Night')]),'intP');
  }
  sh.text(1,37,'Total','totl');for(k=2;k<=9;k++)sh.fn(k,37,'SUM('+colName(k)+'25:'+colName(k)+'36)',k===9?'toti':'toth');
  /* by type */
  for(c=1;c<=9;c++)sh.blank(c,39,'sect');sh.text(1,39,'BY AIRCRAFT TYPE','sect');sh.rowH[39]=20;
  sh.text(1,40,'Type (fill in)','head');sh.text(2,40,'Total','head');sh.text(3,40,'PIC','head');sh.text(4,40,'Co-pilot','head');sh.text(5,40,'Dual','head');sh.text(6,40,'Last flown','head');
  for(i=0;i<12;i++){
    r=41+i;sh.blank(1,r,'inText');
    var tcrit=ref('Aircraft type')+',$A'+r;
    function ty(col){return 'IF($A'+r+'="","",SUMIFS('+col+','+tcrit+'))'}
    function tys(cols){return 'IF($A'+r+'="","",'+cols.map(function(c){return 'SUMIFS('+c+','+tcrit+')'}).join('+')+')'}
    sh.fn(2,r,ty(fh),'hrsP');sh.fn(3,r,tys(sumCols('PIC')),'hrsP');sh.fn(4,r,tys(sumCols('Co-pilot')),'hrsP');sh.fn(5,r,tys(sumCols('Dual')),'hrsP');
    sh.fn(6,r,'IF($A'+r+'="","",IF(COUNTIFS('+tcrit+')=0,"",_xlfn.MAXIFS('+d+','+tcrit+')))','dateP');
  }
  sh.text(1,54,'Type the aircraft types you want summarised in the yellow cells (for example C208). Change the year in the yellow cell under BY MONTH.','note');sh.merges.push('A54:I55');
  var x=wsOpen('<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>','A1:I55')+'<sheetViews><sheetView workbookViewId="0" showGridLines="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>'
   +colsXml([20,11,11,11,11,11,11,11,11])+'<sheetData>'+sh.xml()+'</sheetData>'+mergeXml(sh.merges)
   +'<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/><pageSetup orientation="portrait" paperSize="1" fitToWidth="1" fitToHeight="0"/>'
   +'<headerFooter><oddHeader>&amp;L&amp;"-,Bold"Pilot Logbook, Reports&amp;R&amp;D</oddHeader><oddFooter>&amp;CPage &amp;P of &amp;N</oddFooter></headerFooter></worksheet>';
  return x;
}

/* ---- sheet 4: Print Page (a paper-style logbook page) ---- */
function printSheet(){
  var sh=new Sheet();var ROWS=30;var n='$C$3';
  sh.text(1,1,'PILOT LOGBOOK','title');sh.rowH[1]=26;
  sh.fn(8,1,'IF(Dashboard!$C$3="","",Dashboard!$C$3)','lab',true);
  sh.text(1,3,'First entry','lab');sh.merges.push('A3:B3');sh.fn(3,3,'MAX(1,ROWS('+ref('Date')+')-'+(ROWS-1)+')','inNum');
  sh.text(4,3,'Type an entry number in the yellow cell to print an earlier page. The default is your latest '+ROWS+' flights.','note');sh.merges.push('D3:L3');
  var H=['No.','Date','Type','Registration','Pilot in command','Second in command','From','To','Remarks','Total','PIC','Co-pilot','Dual','Night','IMC / Hood','Landings'];
  H.forEach(function(h,i){sh.text(1+i,5,h,'head')});sh.rowH[5]=30;
  var NIGHTC=['SE Night','ME Night'].map(function(g){return [ref(g+' Dual'),ref(g+' PIC'),ref(g+' Co-pilot')]}).reduce(function(a,b){return a.concat(b)});
  for(var i=0;i<ROWS;i++){
    var r=6+i;var idx='($A'+r+')';
    sh.fn(1,r,'IF('+n+'+'+i+'<=ROWS('+ref('Date')+'),'+n+'+'+i+',"")','int');
    function pick(name){return 'IF($A'+r+'="","",INDEX('+ref(name)+',$A'+r+'))'}
    function num(cols){return 'IF($A'+r+'="","",'+cols.map(function(c){return 'INDEX('+c+',$A'+r+')'}).join('+')+')'}
    sh.fn(2,r,'IF($A'+r+'="","",IF(INDEX('+ref('Date')+',$A'+r+')=0,"",INDEX('+ref('Date')+',$A'+r+')))','dateP');
    ['Aircraft type','Registration','Pilot in command','Second in command','From','To','Remarks'].forEach(function(nm,k){sh.fn(3+k,r,'IF($A'+r+'="","",INDEX('+ref(nm)+',$A'+r+')&"")','text',true)});
    sh.fn(10,r,num([ref('Flight Hours')]),'hrs');sh.fn(11,r,num(sumCols('PIC')),'hrs');sh.fn(12,r,num(sumCols('Co-pilot')),'hrs');sh.fn(13,r,num(sumCols('Dual')),'hrs');
    sh.fn(14,r,num(NIGHTC),'hrs');sh.fn(15,r,num([ref('IMC'),ref('Hood')]),'hrs');sh.fn(16,r,num([ref('Landings Day'),ref('Landings Night')]),'int');
  }
  var a=6,b=5+ROWS;
  sh.text(9,b+1,'Page total','totl');for(var c=1;c<=8;c++)sh.blank(c,b+1,'totl');
  for(c=10;c<=16;c++)sh.fn(c,b+1,'SUM('+colName(c)+a+':'+colName(c)+b+')',c===16?'toti':'toth');
  sh.text(9,b+2,'Total to date (flight hours)','totl');for(c=1;c<=8;c++)sh.blank(c,b+2,'totl');
  sh.fn(10,b+2,'IF(MAX($A'+a+':$A'+b+')=0,0,SUM(INDEX('+ref('Flight Hours')+',1):INDEX('+ref('Flight Hours')+',MAX($A'+a+':$A'+b+'))))+Dashboard!$C$8','toth');
  for(c=11;c<=16;c++)sh.blank(c,b+2,'totl');
  sh.text(1,b+4,'I certify that the entries on this page are true.','sub');
  sh.text(1,b+6,'Pilot signature: ______________________________','def');sh.text(9,b+6,'Date: ________________','def');
  var x=wsOpen('<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>','A1:P'+(b+6))+'<sheetViews><sheetView workbookViewId="0" showGridLines="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>'
   +colsXml([5,12,9,11,17,17,7,7,24,8,8,8,8,8,10,9])+'<sheetData>'+sh.xml()+'</sheetData>'+mergeXml(sh.merges)
   +'<printOptions horizontalCentered="1"/><pageMargins left="0.35" right="0.35" top="0.6" bottom="0.6" header="0.3" footer="0.3"/><pageSetup orientation="landscape" paperSize="1" fitToWidth="1" fitToHeight="1"/>'
   +'<headerFooter><oddFooter>&amp;CPrinted &amp;D</oddFooter></headerFooter></worksheet>';
  return {xml:x,last:b+6};
}

function stylesXml(){
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="'+NS+'">'
   +'<numFmts count="'+NUMFMTS.length+'">'+NUMFMTS.map(function(n){return '<numFmt numFmtId="'+n[0]+'" formatCode="'+esc(n[1])+'"/>'}).join('')+'</numFmts>'
   +'<fonts count="'+FONTS.length+'">'+FONTS.join('')+'</fonts><fills count="'+FILLS.length+'">'+FILLS.join('')+'</fills><borders count="'+BORDERS.length+'">'+BORDERS.join('')+'</borders>'
   +'<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
   +'<cellXfs count="'+XF.length+'">'+XF.join('')+'</cellXfs>'
   +'<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
   +'<dxfs count="3"><dxf><font><color rgb="FF1E6B3A"/></font><fill><patternFill><bgColor rgb="FFD8F0DF"/></patternFill></fill></dxf>'
   +'<dxf><font><color rgb="FF7A5200"/></font><fill><patternFill><bgColor rgb="FFFFE9A8"/></patternFill></fill></dxf>'
   +'<dxf><font><color rgb="FF9C1C1C"/></font><fill><patternFill><bgColor rgb="FFF8D4D4"/></patternFill></fill></dxf></dxfs>'
   +'<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/></styleSheet>';
}

function build(opts){
  opts=opts||{};
  if(typeof JSZip==='undefined')return Promise.reject(new Error('The file writer is still loading. Try again in a moment.'));
  var zip=new JSZip();
  var dash=dashSheet(opts),pr=printSheet();
  var sheets=[['Logbook',logbookSheet()],['Dashboard',dash.xml],['Reports',reportsSheet()],['Print Page',pr.xml]];
  zip.file('[Content_Types].xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
   +'<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
   +sheets.map(function(s,i){return '<Override PartName="/xl/worksheets/sheet'+(i+1)+'.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'}).join('')
   +'<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>'
   +'<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
   +'<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>');
  zip.file('_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>');
  var now=new Date().toISOString().replace(/\.\d+Z$/,'Z');
  zip.file('docProps/core.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>Pilot Logbook</dc:title><dcterms:created xsi:type="dcterms:W3CDTF">'+now+'</dcterms:created></cp:coreProperties>');
  zip.file('docProps/app.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Pilot Logbook</Application></Properties>');
  zip.file('xl/workbook.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="'+NS+'" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView xWindow="0" yWindow="0" windowWidth="24000" windowHeight="12000" activeTab="0"/></bookViews><sheets>'
   +sheets.map(function(s,i){return '<sheet name="'+s[0]+'" sheetId="'+(i+1)+'" r:id="rId'+(i+1)+'"/>'}).join('')+'</sheets>'
   +'<definedNames><definedName name="_xlnm.Print_Area" localSheetId="1">Dashboard!$A$1:$H$'+dash.last+'</definedName>'
   +'<definedName name="_xlnm.Print_Area" localSheetId="3">\'Print Page\'!$A$1:$P$'+pr.last+'</definedName>'
   +'<definedName name="_xlnm.Print_Titles" localSheetId="0">Logbook!$A:$C,Logbook!$3:$4</definedName></definedNames>'
   +'<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>');
  zip.file('xl/_rels/workbook.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
   +sheets.map(function(s,i){return '<Relationship Id="rId'+(i+1)+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet'+(i+1)+'.xml"/>'}).join('')
   +'<Relationship Id="rId'+(sheets.length+1)+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  sheets.forEach(function(s,i){zip.file('xl/worksheets/sheet'+(i+1)+'.xml',s[1])});
  zip.file('xl/worksheets/_rels/sheet1.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>');
  zip.file('xl/tables/table1.xml',tableXml());
  zip.file('xl/styles.xml',stylesXml());
  return zip.generateAsync({type:'blob',compression:'DEFLATE',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
}
window.buildNewLogbook=build;
})();
