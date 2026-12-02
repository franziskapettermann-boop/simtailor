/* SimTailor · Word-Dateien, Gestaltung 2 (Stand 211): Titelbereich mit Bild, Infokacheln, Abschnittsbänder, Hinweiskästen */
(function(){
"use strict";
var OR="44546A",NAVY="26323D",INK="1F2A33",PEACH="EEF1F4",SKY="EEF1F4",MIST="EEF1F4",GREY="6B7785",SOFT="F5F7F9";
function getDocx(){if(window.docx)return window.docx;var t=document.getElementById("docxsrc");if(t){var s=document.createElement("script");s.textContent=t.textContent;document.head.appendChild(s)}return window.docx}
function txt(s){return String(s==null?"":s).replace(/\s+/g," ").trim()}
var ICON=[[/schloss/i,"🔒"],[/auftrag|aufgabe|so gehen|so spielen/i,"📝"],[/situation|fall|lebenssituation/i,"🏥"],[/akte|stammblatt|pflegebericht|verordnung|stammdaten/i,"📋"],[/ablauf|zeiten|überblick/i,"⏱"],[/material|aufbau|vorbereitung/i,"🧰"],[/fehlerquellen|fehler erfassen|beobacht/i,"🔍"],[/lösung|codes|erwartung/i,"✅"],[/auswert|debriefing|reflexion|mitnehmen|nachbesprech|nachdenken/i,"💬"],[/regel|bevor sie/i,"⚠"],[/quellen/i,"📚"],[/abbau/i,"🧹"],[/rolle|team/i,"👥"],[/karten|gespräch/i,"🗣"],[/lernziel/i,"🎯"],[/nacharbeiten/i,"📎"]];
function icon(s){for(var i=0;i<ICON.length;i++)if(ICON[i][0].test(s))return ICON[i][1];return "▸"}
/* Fieberkurve aus der Vorwerte-Tabelle zeichnen (für Word und PDF) */
function curveURL(el){try{var rows=[].slice.call(el.querySelectorAll("tr")),hd=[].map.call(rows[0].children,function(c){return txt(c.textContent)});
  var ix=function(re){for(var i=0;i<hd.length;i++)if(re.test(hd[i]))return i;return -1},iT=ix(/temp/i),iP=ix(/puls/i),iR=ix(/RR/i),iD=ix(/tag/i),iU=ix(/uhr/i);if(iT<0||iP<0)return null;
  var num=function(s){var n=parseFloat(String(s).replace(",","."));return isNaN(n)?null:n};
  var pts=rows.slice(1).map(function(r){var c=[].map.call(r.children,function(x){return txt(x.textContent)}),rr=iR>=0?c[iR].split("/"):[];return {d:iD>=0?c[iD]:"",u:iU>=0?c[iU]:"",t:num(c[iT]),p:num(c[iP]),s:num(rr[0]),di:num(rr[1])}});
  while(pts.length<8)pts.push({d:"",u:""});
  var Wd=1500,Hh=600,L=150,Rr=30,Tp=96,Bt=40,cv=document.createElement("canvas");cv.width=Wd;cv.height=Hh;var g=cv.getContext("2d");g.fillStyle="#fff";g.fillRect(0,0,Wd,Hh);
  var n=pts.length,cw=(Wd-L-Rr)/n,y=function(p){return Tp+(200-p)/(200-40)*(Hh-Tp-Bt)},x=function(i){return L+cw*(i+.5)},yt=function(tc){return y((tc-33)*20)};
  g.font="bold 22px Calibri,Arial";g.textBaseline="middle";
  for(var v=40;v<=200;v+=10){g.strokeStyle=v%20?"#eef1f4":"#cfd6dc";g.lineWidth=v%20?1:1.5;g.beginPath();g.moveTo(L,y(v));g.lineTo(Wd-Rr,y(v));g.stroke();
   if(v%20===0){g.textAlign="right";g.fillStyle="#c0392b";g.fillText(String(v),L-78,y(v));g.fillStyle="#1f5fa8";g.fillText(String(33+v/20),L-12,y(v))}}
    g.strokeStyle="#7f8a94";g.lineWidth=2;g.setLineDash([8,6]);g.beginPath();g.moveTo(L,yt(37));g.lineTo(Wd-Rr,yt(37));g.stroke();g.setLineDash([]);
  g.textAlign="center";g.fillStyle="#c0392b";g.fillText("Puls / RR",L-100,Tp-62);g.fillStyle="#1f5fa8";g.fillText("Temp.",L-34,Tp-34);
  for(var i=0;i<=n;i++){g.strokeStyle="#cfd6dc";g.lineWidth=1.5;g.beginPath();g.moveTo(L+cw*i,Tp-80);g.lineTo(L+cw*i,Hh-Bt);g.stroke()}
  g.strokeStyle="#9aa6af";g.strokeRect(L,Tp-80,Wd-L-Rr,Hh-Bt-Tp+80);g.beginPath();g.moveTo(L,Tp);g.lineTo(Wd-Rr,Tp);g.stroke();
  pts.forEach(function(p,i){g.fillStyle="#0c3c5d";g.font="bold 21px Calibri,Arial";g.fillText(p.d||"",x(i),Tp-56);g.font="20px Calibri,Arial";g.fillStyle="#5b6b77";g.fillText(p.u||"",x(i),Tp-24)});
  var path=function(k,col,fn){g.strokeStyle=col;g.lineWidth=3.5;g.beginPath();var st=false;pts.forEach(function(p,i){if(p[k]==null)return;var yy=fn(p[k]);if(st)g.lineTo(x(i),yy);else{g.moveTo(x(i),yy);st=true}});g.stroke()};
  path("t","#1f5fa8",yt);path("p","#c0392b",y);
  pts.forEach(function(p,i){if(p.t!=null){g.fillStyle="#1f5fa8";g.beginPath();g.arc(x(i),yt(p.t),9,0,6.3);g.fill()}
   if(p.p!=null){g.fillStyle="#c0392b";g.fillRect(x(i)-8,y(p.p)-8,16,16)}
   if(p.s!=null&&p.di!=null){g.strokeStyle="#333";g.lineWidth=3;var xs=x(i)+cw*.28;g.beginPath();g.moveTo(xs,y(p.s));g.lineTo(xs,y(p.di));g.moveTo(xs-9,y(p.s)-10);g.lineTo(xs,y(p.s));g.lineTo(xs+9,y(p.s)-10);g.moveTo(xs-9,y(p.di)+10);g.lineTo(xs,y(p.di));g.lineTo(xs+9,y(p.di)+10);g.stroke()}});
  return {url:cv.toDataURL("image/png"),w:Wd,h:Hh}}catch(e){return null}}
var LEG='<span style="color:#1f5fa8;font-weight:700">● Temperatur</span> &nbsp; <span style="color:#c0392b;font-weight:700">■ Puls</span> &nbsp; <b>∨∧ Blutdruck</b> &nbsp; <span style="color:#6b7785">- - 37 °C &nbsp; Tragen Sie Ihre Werte in die freien Spalten ein.</span>';
function addCurve(html){try{if(!/Temp/.test(html)||/kurve211/.test(html))return html;var d=new DOMParser().parseFromString(html,"text/html"),ok=false;
 [].forEach.call(d.querySelectorAll("table"),function(tb){if(!tb.querySelector("th")||!/temp/i.test(tb.textContent)||!/puls/i.test(tb.textContent))return;var c=curveURL(tb);if(!c)return;var x=d.createElement("div");x.className="kurve211";x.setAttribute("style","break-inside:avoid;page-break-inside:avoid;margin:4px 0 8px;text-align:center");x.innerHTML='<img src="'+c.url+'" alt="Kurve" style="width:100%;max-width:680px;height:auto;display:block;margin:0 auto"><div style="font-size:8.5pt;margin-top:3px">'+LEG+'</div>';tb.parentNode.insertBefore(x,tb);ok=true});
 return ok?d.body.innerHTML:html}catch(e){return html}}
/* Rotationsplan: Word-Export in derselben neutralen Gestaltung (Calibri Light, Schiefergrau) */
function patchRot(f){var w;try{w=f.contentWindow;if(!w||w.__r211||typeof w.mkWord!=="function")return;w.__r211=1;
 var HX='const hx=c=>{let s=String(c).replace("#","").toUpperCase();if(!/^[0-9A-F]{6}$/.test(s))return s;const v=[0,2,4].map(i=>parseInt(s.substr(i,2),16)),mx=Math.max(...v),mn=Math.min(...v);if(mx-mn<70)return s;const g=[91,103,117];return v.map((x,i)=>Math.round(x*.5+g[i]*.5).toString(16).padStart(2,"0")).join("").toUpperCase()};';
 var RP=[['const F="Arial"','const F="Calibri Light"'],['const hx=c=>String(c).replace("#","").toUpperCase();',HX],['"1E7F74"','"44546A"'],['"263238"','"44546A"'],['"3C4650"','"44546A"'],
  ['margins:{top:o.mt??70,bottom:o.mb??70,','margins:{top:o.mt??35,bottom:o.mb??35,'],['{w:28,fill:col,mt:180,mb:180}','{w:28,fill:col,mt:80,mb:80}'],['{w:72,ml:280,mt:180,mb:180,','{w:72,ml:220,mt:80,mb:80,'],
  ['R(bigText,{size:36,','R(bigText,{size:28,'],['P(R(title,{size:28,bold:true})','P(R(title,{size:24,bold:true})'],['gap(160)','gap(60)'],['before:160','before:70'],['before:o.before??220','before:o.before??140'],['mt:80,mb:80})','mt:45,mb:45})'],['mt:70,mb:70,borders:nb}','mt:40,mb:40,borders:nb}']];
 ["mkWord","wordStudents","wordTeachers"].forEach(function(n){if(typeof w[n]!=="function")return;var s=w[n].toString(),s2=s;RP.forEach(function(r){s2=s2.split(r[0]).join(r[1])});if(s2!==s)inject(w,n+"="+s2+";")})}catch(e){}}
function patchPdf(f){var w;try{w=f.contentWindow;if(!w||w.__k211||typeof w.printDoc!=="function")return;w.__k211=1;var o=w.printDoc;w.printDoc=function(k){return addCurve(o(k))}}catch(e){}}
function build(html,meta){
 var D=getDocx();if(!D)throw new Error("docx");
 var P=D.Paragraph,R=D.TextRun,T=D.Table,TR=D.TableRow,TC=D.TableCell,W=D.WidthType,B=D.BorderStyle,S=D.ShadingType,A=D.AlignmentType,V=D.VerticalAlign;
 var doc=new DOMParser().parseFromString("<div id='r'>"+html+"</div>","text/html");
 var root=doc.getElementById("r").querySelector(".pdoc")||doc.getElementById("r");
 var cur=[],footText="",secNo=0;
 var none={style:B.NONE,size:0,color:"FFFFFF"},NB={top:none,bottom:none,left:none,right:none,insideHorizontal:none,insideVertical:none};
 var fill=function(c){return {type:S.CLEAR,color:"auto",fill:c}};
 var line=function(c,s){return {style:B.SINGLE,size:s||4,color:c}};
 var white=line("FFFFFF",24);
 function push(x){cur.push(x)}
 function nested(fn){var save=cur;cur=[];fn();var r=cur;cur=save;if(!r.length||!(r[r.length-1] instanceof P))r.push(new P({text:"",spacing:{after:0}}));return r}
 function runs(el,base){var a=[];base=base||{};
  (function walk(n,st){
   if(n.nodeType===3){var t=n.nodeValue.replace(/\s+/g," ");if(t)a.push(new R(Object.assign({text:t},st)));return}
   if(n.nodeType!==1)return;var tg=n.tagName,s=Object.assign({},st),cl=n.classList;
   if(tg==="BR"){a.push(new R({text:"",break:1}));return}
   if(tg==="IMG"||tg==="STYLE")return;
   if(tg==="B"&&n.parentNode&&n.parentNode.classList&&n.parentNode.classList.contains("opt")&&txt(n.textContent).length<=2){a.push(new R({text:(txt(n.textContent)||"○")+"\t",bold:true,color:OR,size:24}));return}
   if(tg==="B"||tg==="STRONG")s.bold=true;
   if(tg==="I"&&!txt(n.textContent)){a.push(new R(Object.assign({},st,{text:"☐ ",color:OR,size:26})));return}
   if(tg==="I"&&n.parentNode&&n.parentNode.classList&&n.parentNode.classList.contains("ladder")){a.push(new R({text:" "+txt(n.textContent)+" ",bold:true,color:NAVY,shading:fill(SKY)}));a.push(new R({text:" "}));return}
   if(tg==="I"||tg==="EM")s.italics=true;
   if(cl&&cl.contains("tag")){var g=cl.contains("g"),r=cl.contains("r");a.push(new R({text:" "+txt(n.textContent)+" ",bold:true,size:18,color:g?"1D6B3A":r?"A11D1D":"2F3B48",shading:fill(g?"E3F3E8":r?"FBE4E4":PEACH)}));a.push(new R({text:"  "}));return}
   if(cl&&cl.contains("no")){a.push(new R({text:" "+txt(n.textContent)+" ",bold:true,color:"FFFFFF",shading:fill(NAVY)}));a.push(new R({text:"  "}));return}
   for(var c=n.firstChild;c;c=c.nextSibling)walk(c,s)})(el,base);
  return a}
 function isInline(el){return [].every.call(el.childNodes,function(c){return c.nodeType===3||/^(B|STRONG|I|EM|SPAN|BR|A|SMALL|U)$/.test(c.tagName)})}
 function content(el){if(isInline(el)){var r=runs(el);return [new P({children:r.length?r:[new R("")],spacing:{after:0}})]}return nested(function(){[].forEach.call(el.childNodes,block)})}
 function cellParas(el,run){var bl=el.querySelectorAll(":scope > div, :scope > p, :scope > ul > li, :scope > ol > li");
  if(bl.length>1){var ps=[];[].forEach.call(bl,function(b){var r=runs(b,run);if(r.length)ps.push(new P({children:r,spacing:{after:40}}))});if(ps.length)return ps}
  var r=runs(el,run);return [new P({children:r.length?r:[new R("")]})]}
 function gap(n){push(new P({text:"",spacing:{after:n||80}}))}
 function table(el){var rows=[].slice.call(el.querySelectorAll("tr"));if(!rows.length)return;
  var cols=Math.max.apply(null,rows.map(function(r){return r.children.length})),z=0;
  var hl=line("E1E5E9",4);
  push(new T({width:{size:100,type:W.PERCENTAGE},borders:{top:none,left:none,right:none,insideVertical:none,bottom:line(OR,8),insideHorizontal:hl},rows:rows.map(function(r){var head=r.querySelector("th")&&!r.querySelector("td");if(!head)z++;
   var cells=[].slice.call(r.children).map(function(c){return new TC({children:cellParas(c,head?{bold:true,color:"FFFFFF"}:{}),shading:fill(head?OR:(z%2?"FFFFFF":"F7F8FA")),margins:{top:40,bottom:40,left:100,right:100},verticalAlign:V.CENTER})});
   while(cells.length<cols)cells.push(new TC({children:[new P("")]}));return new TR({children:cells,tableHeader:head,cantSplit:true})})}));gap(50)}
 function callout(el,ico,bg,accent){push(new T({width:{size:100,type:W.PERCENTAGE},borders:NB,rows:[new TR({children:[new TC({shading:fill(bg),borders:{top:none,bottom:none,right:none,left:line(accent,24)},margins:{top:70,bottom:70,left:180,right:160},children:content(el)})]})]}));gap(50)}
 function card(el,color,bg){var b=line(color,8);push(new T({width:{size:100,type:W.PERCENTAGE},borders:{top:b,bottom:b,right:b,left:line(color,36),insideHorizontal:none,insideVertical:none},rows:[new TR({children:[new TC({shading:bg?fill(bg):undefined,margins:{top:60,bottom:60,left:160,right:140},children:content(el)})]})]}));gap(40)}
 function kv(el){var k=[].slice.call(el.children),rows=[];for(var i=0;i<k.length;i+=2){rows.push(new TR({cantSplit:true,children:[new TC({width:{size:27,type:W.PERCENTAGE},shading:fill(SOFT),margins:{top:30,bottom:30,left:100,right:100},children:[new P({children:runs(k[i],{bold:true,color:"2F3B48"})})]}),new TC({width:{size:73,type:W.PERCENTAGE},margins:{top:30,bottom:30,left:100,right:100},children:[new P({children:k[i+1]?runs(k[i+1]):[new R("")]})]})]}))}
  if(rows.length)push(new T({width:{size:100,type:W.PERCENTAGE},rows:rows,borders:{top:line("D9DEE3"),bottom:line("D9DEE3"),left:none,right:none,insideVertical:none,insideHorizontal:line("D9DEE3")}}));gap(50)}
 function two(el){var k=[].slice.call(el.children);if(!k.length)return;push(new T({width:{size:100,type:W.PERCENTAGE},borders:NB,rows:[new TR({children:k.slice(0,2).map(function(c){return new TC({width:{size:50,type:W.PERCENTAGE},borders:NB,margins:{right:160},children:content(c)})})})]}));k.slice(2).forEach(block)}
 function list(el,ordered){var n=0;[].slice.call(el.children).forEach(function(li){n++;var r=runs(li);if(!r.length)return;r.unshift(ordered?new R({text:" "+n+" ",bold:true,color:"FFFFFF",shading:fill(OR)}):new R({text:"●",color:OR,size:16}),new R({text:"\t"}));push(new P({children:r,indent:{left:480,hanging:480},tabStops:[{type:D.TabStopType.LEFT,position:480}],spacing:{after:40}}))})}
 function lines(k){for(var i=0;i<k;i++)push(new P({text:"",spacing:{after:250},border:{bottom:{style:B.DOTTED,size:8,color:"9AA6AF",space:1}}}))}
 function head2(el){var t=txt(el.textContent);push(new P({keepNext:true,spacing:{before:200,after:70},border:{bottom:{style:B.SINGLE,size:6,color:OR,space:2}},children:[new R({text:icon(t)+"  ",size:21}),new R({text:t,bold:true,color:NAVY,size:24,font:"Calibri"})]}))}
 function head3(el){var t=txt(el.textContent);push(new P({keepNext:true,spacing:{before:110,after:40},children:[new R({text:t,bold:true,color:OR,size:21,font:"Calibri"})]}))}
 function hero(el){var ey=el.querySelector(".ey"),h1=el.querySelector("h1"),sub=el.querySelector(".sub"),kind=el.querySelector(".kind");
  var parts=(ey?txt(ey.textContent):"").split("·").map(txt).filter(Boolean),art=meta.art||parts[0]||"";
  var left=[new P({spacing:{after:60},children:[new R({text:("Station ___  ·  "+art).toUpperCase(),bold:true,color:OR,size:18,characterSpacing:30})]}),
   new P({spacing:{after:80},children:[new R({text:h1?txt(h1.textContent):"",bold:true,color:NAVY,size:42,font:"Calibri"})]})];
  if(sub)left.push(new P({spacing:{after:100},children:[new R({text:txt(sub.textContent),color:GREY,size:20})]}));
  var info=["SIM-Tag: ______",parts[1]||"",parts.slice(2).join(" · "),kind?txt(kind.textContent):""].filter(Boolean),ir=[];
  info.forEach(function(x,i){if(i)ir.push(new R({text:"   |   ",color:"C9CED3"}));ir.push(new R({text:x,bold:true,color:OR,size:20}))});
  left.push(new P({spacing:{after:0},children:ir}));
  var cells=[new TC({width:{size:meta.img?64:100,type:W.PERCENTAGE},verticalAlign:V.CENTER,borders:NB,margins:{top:60,bottom:60,right:200},children:left})];
  if(meta.img)cells.push(new TC({width:{size:36,type:W.PERCENTAGE},verticalAlign:V.CENTER,borders:NB,children:[new P({alignment:A.RIGHT,children:[meta.img]})]}));
  push(new T({width:{size:100,type:W.PERCENTAGE},borders:NB,rows:[new TR({children:cells})]}));gap(40)}
 function chart(el){var c=curveURL(el);if(!c)return;var bin=atob(c.url.split(",")[1]),u8=new Uint8Array(bin.length);for(var k=0;k<bin.length;k++)u8[k]=bin.charCodeAt(k);var Wd=c.w,Hh=c.h;
  push(new P({alignment:A.CENTER,spacing:{after:40},children:[new D.ImageRun({data:u8,type:"png",transformation:{width:640,height:Math.round(640*Hh/Wd)}})]}));
  push(new P({alignment:A.CENTER,spacing:{after:70},children:[new R({text:"● Temperatur",color:"1F5FA8",bold:true,size:18}),new R({text:"     ■ Puls",color:"C0392B",bold:true,size:18}),new R({text:"     ∨∧ Blutdruck",bold:true,size:18}),new R({text:"     - - 37 °C     Tragen Sie Ihre Werte in die freien Spalten ein.",color:GREY,size:18})]}))}
 var firstBox=true;
 function block(el){if(el.nodeType===3){var s=txt(el.nodeValue);if(s)push(new P({text:s,spacing:{after:100}}));return}if(el.nodeType!==1)return;
  var tg=el.tagName,cl=el.classList;
  if(tg==="STYLE"||tg==="SCRIPT"||tg==="IMG")return;
  if(cl.contains("kurve211"))return;
  if(cl.contains("ft")){footText=txt(el.textContent);return}
  if(cl.contains("ph")){hero(el);return}
  if(cl.contains("pb")&&cur.length)push(new P({pageBreakBefore:true,spacing:{after:0},children:[]}));
  if(tg==="H1"){push(new P({children:[new R({text:txt(el.textContent),bold:true,size:36,color:NAVY})]}));return}
  if(tg==="H2"){head2(el);return}
  if(tg==="H3"||tg==="H4"){head3(el);return}
  if(tg==="P"){var r=runs(el);if(r.length)push(new P({children:r,spacing:{after:60}}));return}
  if(tg==="UL"||tg==="OL"){list(el,tg==="OL");return}
  if(tg==="TABLE"){if(/temp/i.test(el.textContent)&&/puls/i.test(el.textContent)&&el.querySelector("th"))chart(el);table(el);return}
  if(cl.contains("box")){if(cl.contains("or"))callout(el,"",SOFT,"8A959D");else{callout(el,firstBox?"🏥":"ℹ",SKY,NAVY)}firstBox=false;return}
  if(cl.contains("kv")){kv(el);return}
  if(cl.contains("two")){two(el);return}
  if(cl.contains("lines")){lines(Math.max(2,Math.round((parseInt(el.style.height)||46)/22)));return}
  if(cl.contains("say")){var rs=runs(el,{bold:true,color:NAVY,size:24});push(new P({children:rs,shading:fill(SKY),spacing:{before:80,after:120},border:{left:{style:B.SINGLE,size:36,color:NAVY,space:8}}}));return}
  if(cl.contains("chk")){var e1=el.cloneNode(true);[].forEach.call(e1.querySelectorAll("i"),function(x){if(!txt(x.textContent))x.remove()});var r1=runs(e1);r1.unshift(new R({text:"☐\t",color:OR,size:28}));push(new P({children:r1,spacing:{after:45},indent:{left:440,hanging:440},tabStops:[{type:D.TabStopType.LEFT,position:440}]}));return}
  if(cl.contains("opt")){var r2=runs(el);push(new P({children:r2,indent:{left:520,hanging:380},tabStops:[{type:D.TabStopType.LEFT,position:520}],spacing:{after:35},border:{bottom:{style:B.DOTTED,size:4,color:"D5DBE0",space:1}}}));return}
  if(cl.contains("gk")){card(el,NAVY,null);return}
  if(cl.contains("card")){card(el,"C9CED3",null);return}
  if(isInline(el)){var r3=runs(el);if(r3.length)push(new P({children:r3,spacing:{after:100}}));return}
  [].forEach.call(el.childNodes,block)}
 [].forEach.call(root.childNodes,block);
 var small=function(t,o){return new P({children:[new R(Object.assign({text:t,size:15,color:GREY},o||{}))]})};
 var head=new D.Header({children:[new T({width:{size:100,type:W.PERCENTAGE},borders:{top:none,left:none,right:none,insideHorizontal:none,insideVertical:none,bottom:line(OR,12)},rows:[new TR({children:[
   new TC({width:{size:50,type:W.PERCENTAGE},borders:{top:none,left:none,right:none,bottom:line(OR,12)},verticalAlign:V.CENTER,margins:{bottom:80},children:[new P({children:[new R({text:"[ Hier Ihr Logo einfügen ]",color:"A6A6A6",size:20,bold:true})]}),new P({children:[new R({text:"Name Ihrer Schule",color:OR,size:24,bold:true,font:"Calibri"})]})]}),
   new TC({width:{size:50,type:W.PERCENTAGE},borders:{top:none,left:none,right:none,bottom:line(OR,12)},verticalAlign:V.CENTER,margins:{bottom:80},children:[new P({alignment:A.RIGHT,children:[new R({text:meta.docname||"",size:18,color:"404040"})]}),new P({alignment:A.RIGHT,children:[new R({text:"Bildungsgang eintragen",italics:true,size:18,color:GREY})]})]})]})]}),new P({text:"",spacing:{after:80}})]});
 var fc=function(l,v,w){return new TC({width:{size:w,type:W.PERCENTAGE},borders:NB,children:[small(l),small(v,{color:"262626"})]})};
 var foot=new D.Footer({children:[new T({width:{size:100,type:W.PERCENTAGE},borders:{top:line("C9CED3",4),bottom:none,left:none,right:none,insideHorizontal:none,insideVertical:none},rows:[new TR({children:[
   fc("Dokumentenname:",meta.docname||"",34),fc("Version:","1.0",11),fc("Erstellt:"," ",15),fc("Freigabe:"," ",14),fc("Einsatzbereich:"," ",16),
   new TC({width:{size:10,type:W.PERCENTAGE},borders:NB,children:[new P({alignment:A.RIGHT,children:[new R({text:"Seite:",size:15,color:GREY})]}),new P({alignment:A.RIGHT,children:[new R({children:[D.PageNumber.CURRENT],size:15,color:"262626",bold:true})]})]})]})]}),
   new P({spacing:{before:60},children:[new R({text:footText||"Erstellt mit SimTailor · © 2026 Franziska Pettermann",color:"A6A6A6",size:13})]})]});
 return new D.Document({creator:"SimTailor",title:meta.docname||"SimTag",
  styles:{default:{document:{run:{font:"Calibri Light",size:20,color:INK}}}},
  sections:[{properties:{page:{size:{width:11906,height:16838},margin:{top:1450,bottom:1150,left:900,right:900,header:420,footer:340}}},headers:{default:head},footers:{default:foot},children:cur}]})}
function toPng(src){return new Promise(function(res){if(!src)return res(null);var im=new Image();im.onload=function(){try{var s=Math.min(1,700/Math.max(im.width,im.height));var c=document.createElement("canvas");c.width=Math.round(im.width*s)||400;c.height=Math.round(im.height*s)||400;var g=c.getContext("2d");g.fillStyle="#fff";g.fillRect(0,0,c.width,c.height);g.drawImage(im,0,0,c.width,c.height);c.toBlob(function(b){if(!b)return res(null);b.arrayBuffer().then(function(ab){res({data:new Uint8Array(ab),w:c.width,h:c.height})})},"image/png")}catch(e){res(null)}};im.onerror=function(){res(null)};im.src=src})}
/* Brücke in den Baustein ohne eval (in der Online-Ansicht ist eval gesperrt) */
function inject(w,code){try{var d=w.document,s=d.createElement("script");s.textContent=code;(d.head||d.body).appendChild(s);s.remove();return true}catch(e){return false}}
function bridge(w){if(!w.__sp211)inject(w,"window.__sp211={data:function(){return typeof DATA!=='undefined'?DATA:null},invalid:function(){return typeof INVALID!=='undefined'&&!!INVALID},pd:function(){return (typeof K!=='undefined'&&K.printDoc)?K.printDoc:(typeof printDoc==='function'?printDoc:null)},name:function(){return typeof pdfName==='function'?pdfName:null},dl:function(){return typeof DL!=='undefined'?DL:null}};");return w.__sp211||null}
function ev(w,key){var b=bridge(w);try{return b?b[key]():null}catch(e){return null}}
function msg(f,t){try{var w=f.contentWindow;if(typeof w.toast==="function")w.toast(t);else alert(t)}catch(e){}}
function make(f,kind,btn,label){var w=f.contentWindow;
 var data=ev(w,"data");if(!data){msg(f,"Bitte erst einen Datenblock einfügen oder das Beispiel laden");return}
 if(ev(w,"invalid")){msg(f,"Bitte erst die rot markierten Angaben ergänzen");return}
 var pd=ev(w,"pd");if(!pd){msg(f,"Word ist hier noch nicht möglich");return}
 var name=ev(w,"name"),old=btn.textContent;btn.disabled=true;btn.textContent="Word-Datei wird erstellt …";
 var html,art;Promise.resolve().then(function(){html=pd(kind);var d0=new DOMParser().parseFromString(html,"text/html");var im=d0.querySelector(".ph img");art=String(data.eyebrow||"").split("·")[0].trim()||String(f.title||"").trim();return toPng(im&&im.getAttribute("src"))}).then(function(png){
  var D=getDocx();var meta={art:art,docname:[art,label,data.anrede||data.titel||""].filter(Boolean).join(" · ")};
  if(png){var s=Math.min(150/png.w,112/png.h);meta.img=new D.ImageRun({data:png.data,type:"png",transformation:{width:Math.round(png.w*s),height:Math.round(png.h*s)}})}
  return D.Packer.toBlob(build(html,meta))}).then(function(blob){
  var fn=(name?name(kind):"SimPlanck_"+kind)+".docx";var DL=ev(w,"dl");
  if(DL)return blob.arrayBuffer().then(function(ab){return DL.save({filename:fn,data:new Uint8Array(ab)})}).then(function(){msg(f,"Gespeichert: "+fn)},function(e){var c=e&&e.code;if(c!=="declined")msg(f,"Speichern nicht möglich ("+(c||"Fehler")+")")});
  var a=w.document.createElement("a");a.href=URL.createObjectURL(blob);a.download=fn;w.document.body.appendChild(a);a.click();a.remove();setTimeout(function(){URL.revokeObjectURL(a.href)},4000);msg(f,"Gespeichert: "+fn)})
 .catch(function(e){msg(f,"Word-Datei konnte nicht erstellt werden");try{console.error(e)}catch(_){}})
 .then(function(){btn.disabled=false;btn.textContent=old})}
/* ersetzt die Word-Knöpfe aus Stand 210 durch die neue Gestaltung */
function upgrade(f){var d;try{d=f.contentDocument}catch(e){return}if(!d||!d.body||!d.__w210||d.__w211)return;
 var pdf=[].slice.call(d.querySelectorAll("[data-pdf]")),wb=[].slice.call(d.querySelectorAll("button")).filter(function(b){return /als Word$/.test(b.textContent)});
 if(!wb.length||wb.length!==pdf.length)return;d.__w211=1;
 wb.forEach(function(b,i){var x=b.cloneNode(true);b.parentNode.replaceChild(x,b);var lab=pdf[i].textContent.replace(/als PDF/i,"").trim();x.addEventListener("click",function(){make(f,pdf[i].dataset.pdf,x,lab)})})}
/* Rotationsplan: Word als Bytes übergeben (Blob scheitert in der App) */
/* Escape Room: kein Lernenden-Blatt zum Ausdrucken (wird nur digital gespielt) */
function patchEsc(f){var d;try{d=f.contentDocument}catch(e){return}if(!d||!d.body)return;var bs=[].slice.call(d.querySelectorAll("button"));
 if(!bs.some(function(b){return /^\s*Codes als (PDF|Word)/.test(b.textContent)}))return;
 bs.forEach(function(b){if(/^\s*Lernenden-Blatt als (PDF|Word)/.test(b.textContent)&&b.style.display!=="none")b.style.display="none"})}
/* Word-Bibliothek an die Bausteine weitergeben (liegt jetzt als eigene Datei docx.js) */
function shareDocx(f){try{var w=f.contentWindow;if(!w)return;if(window.docx&&!w.docx)w.docx=window.docx}catch(e){}}
function patchDl(f){var w;try{w=f.contentWindow;if(!w||w.__d211||typeof w.exportWord!=="function"||typeof w.download!=="function")return;w.__d211=1;
 inject(w,"download=async function(name,data){if(!downloads){try{var a=document.createElement('a');a.href=URL.createObjectURL(data&&typeof data.arrayBuffer==='function'?data:new Blob([data],{type:name.endsWith('.csv')?'text/csv':'text/html'}));a.download=name;document.body.appendChild(a);a.click();a.remove()}catch(e){}var n=$('#dlNote');if(n)n.textContent='Falls kein Download startet: „Text kopieren“ nutzen.';return}try{if(data&&typeof data.arrayBuffer==='function')data=new Uint8Array(await data.arrayBuffer());await downloads.save({filename:name,data:data});toast('Gespeichert')}catch(e){var c=e&&e.code;if(c!=='declined')toast(c==='rate_limited'?'Bitte kurz warten und noch einmal':'Speichern hier nicht möglich ('+(c||'Fehler')+')')}};")}catch(e){}}
setInterval(function(){[].forEach.call(document.querySelectorAll("iframe.frame"),function(f){upgrade(f);patchPdf(f);patchRot(f);patchDl(f);patchEsc(f);shareDocx(f)})},900);
window.SPWORD211={build:build};
})();
