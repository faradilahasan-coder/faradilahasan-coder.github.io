(async()=>{
var ID='rs_btn_panel';var old=document.getElementById(ID);if(old){if(window.__rsT)clearTimeout(window.__rsT);old.remove();return;}
var P=String.fromCharCode(37);
var G='#22c55e',R='#ef4444',Y='#eab308';
var box=document.createElement('div');box.id=ID;
box.style.cssText='position:fixed;top:12px;right:12px;z-index:2147483647;width:340px;background:#0f172a;color:#e2e8f0;font:14px/1.4 Arial,sans-serif;border-radius:10px;box-shadow:0 8px 30px rgba(0,0,0,.5);padding:14px;';
document.body.appendChild(box);
var stop=false;
function close(){stop=true;if(window.__rsT)clearTimeout(window.__rsT);box.remove();}
function f1(x){return x==null||isNaN(x)?'-':(x>0?'+':'')+x.toFixed(1)+P;}
function hdr(t){return '<div style="display:flex;justify-content:space-between;align-items:center"><b style="font-size:15px">RETAIL SALES '+t+'</b><span id="rsx" style="cursor:pointer;font-size:18px;padding:0 4px">x</span></div>';}
function paint(h){box.innerHTML=h;var x=document.getElementById('rsx');if(x)x.onclick=close;}
var MO=['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
var FC=window.__RSFC||null;
if(!FC){try{FC=await (await fetch('https://faradilahasan-coder.github.io/retail/forecast.json?t='+Date.now(),{cache:'no-store'})).json();}catch(e){FC=null;}}
if(!FC){paint(hdr('')+'<div style="color:'+R+'">forecast.json gagal dibaca</div>');return;}
var target=FC.ref_month.slice(0,3);
async function unzip(url){
var b=new Uint8Array(await (await fetch(url+'?t='+Date.now(),{cache:'no-store'})).arrayBuffer());
var dv=new DataView(b.buffer),files={},i=0;
while(i<b.length-30){if(dv.getUint32(i,true)==0x04034b50){var m=dv.getUint16(i+8,true),cs=dv.getUint32(i+18,true),nl=dv.getUint16(i+26,true),el=dv.getUint16(i+28,true);var nm=new TextDecoder().decode(b.slice(i+30,i+30+nl));var st=i+30+nl+el;files[nm]={m:m,cs:cs,st:st};i=st+cs;}else i++;}
async function rd(n){var f=files[n];var d=b.slice(f.st,f.st+f.cs);if(f.m==0)return new TextDecoder().decode(d);var s=new Blob([d]).stream().pipeThrough(new DecompressionStream('deflate-raw'));return await new Response(s).text();}
return [await rd('xl/sharedStrings.xml'),await rd('xl/worksheets/sheet1.xml')];}
async function getX(){
var z=await unzip('/retail/marts/www/marts_current.xlsx');
var strs=[];z[0].replace(/<si>([\s\S]*?)<\/si>/g,function(a,s){strs.push(s.replace(/<[^>]+>/g,''));});
var rows=[];z[1].replace(/<row[^>]*>([\s\S]*?)<\/row>/g,function(a,r){var o={};r.replace(/<c r="([A-Z]+)\d+"([^>]*?)>(?:<f>[^<]*<\/f>)?<v>([^<]*)<\/v><\/c>/g,function(q,col,at,v){o[col]=/t="s"/.test(at)?strs[+v]:+v;});rows.push(o);});
var mon=null,d={},pend='';
rows.forEach(function(o){
if(!mon&&typeof o.J=='string'&&/^[A-Z][a-z]{2}/.test(o.J)&&typeof o.K=='string')mon=o.J.slice(0,3);
var bl=String(o.B||'').trim(),a=String(o.A||'').trim();
if(typeof o.J!='number'||typeof o.K!='number'){if(a)pend=a;return;}
if(!a){a=pend;}pend='';
var v=[o.J,o.K,o.L];
if(!d.tot&&/^total/i.test(bl))d.tot=v;
else if(!d.exmv&&/excl\. motor vehicle/i.test(bl))d.exmv=v;
else if(!d.exmg&&/^gasoline stations\)/i.test(bl))d.exmg=v;
else if(!d.ret&&/^Retail/.test(bl))d.ret=v;
else if(a=='441')d.c441=v;else if(a=='444')d.c444=v;else if(a=='447')d.c447=v;});
function mm(v,k){return v?Math.round((v[k]/v[k+1]-1)*1000)/10:null;}
var ctl=null,ctlp=null;
if(d.ret&&d.c441&&d.c444&&d.c447){var c=[0,1,2].map(function(k){return d.ret[k]-d.c441[k]-d.c444[k]-d.c447[k];});ctl=mm(c,0);ctlp=mm(c,1);}
return {mon:mon,rs:mm(d.tot,0),core:mm(d.exmv,0),exag:mm(d.exmg,0),ctl:ctl,rsRev:mm(d.tot,1),coreRev:mm(d.exmv,1)};}
async function getH(){
var h=await (await fetch('/retail/sales.html?t='+Date.now(),{cache:'no-store'})).text();
var t=h.replace(/<[^>]+>/g,' ').replace(/\s+/g,' ');
var m=t.match(/services sales for ([A-Z][a-z]+) (\d{4}).{0,200}?were \$([\d.,]+) billion, (virtually unchanged|up|down)[^\d]*?([\d.]+)?/);
if(!m)return null;var v=m[4]=='virtually unchanged'?0:(m[4]=='down'?-1:1)*parseFloat(m[5]);
return {mon:m[1].slice(0,3),rs:v};}
function row(l,a,f){var c=(a==null||f==null)?'#e2e8f0':(a>f?G:(a<f?R:'#e2e8f0'));return '<tr><td style="padding:2px 0">'+l+'</td><td style="text-align:right;color:'+c+'"><b>'+f1(a)+'</b></td><td style="text-align:right;color:#94a3b8">'+f1(f)+'</td></tr>';}
function tbl(x){return '<table style="width:312px;border-collapse:collapse;margin-top:8px;font-size:13px"><tr style="color:#94a3b8"><td></td><td style="text-align:right">Aktual</td><td style="text-align:right">Forecast</td></tr>'+row('Retail Sales MoM',x.rs,FC.rs_mom)+row('Core (ex auto) MoM',x.core,FC.core_mom)+row('Ex auto &amp; gas MoM',x.exag,FC.exag_mom)+row('Control group MoM',x.ctl,FC.control_mom)+'</table>';}
function verdict(x){
var g=x.rs-FC.rs_mom,dir=0,tb=false;g=Math.round(g*100)/100;
if(g>0)dir=1;else if(g<0)dir=-1;else{tb=true;var s=0;
if(x.core!=null&&FC.core_mom!=null)s+=2*Math.sign(Math.round((x.core-FC.core_mom)*100));
if(x.ctl!=null&&FC.control_mom!=null)s+=Math.sign(Math.round((x.ctl-FC.control_mom)*100));
if(x.exag!=null&&FC.exag_mom!=null)s+=Math.sign(Math.round((x.exag-FC.exag_mom)*100));
dir=Math.sign(s);}
var ag=Math.abs(g),st=tb?'LEMAH':(ag>=0.3?'KUAT':(ag>=0.1?'SEDANG':'LEMAH'));
if(dir==0)return '<div style="margin-top:10px;padding:10px;border-radius:8px;background:#1e293b;text-align:center"><div style="font-size:22px;font-weight:bold;color:'+Y+'">NETRAL</div><div>Sesuai forecast, tunggu arah DXY/yield</div></div>';
var hot=dir>0;
return '<div style="margin-top:10px;padding:10px;border-radius:8px;background:#1e293b;text-align:center"><div style="font-size:24px;font-weight:bold;color:'+(hot?R:'#38bdf8')+'">'+(hot?'PANAS':'DINGIN')+' ['+st+']</div>'+
'<div style="font-size:20px;font-weight:bold;margin-top:4px"><span style="color:'+(hot?G:R)+'">USD '+(hot?'BUY':'SELL')+'</span> &nbsp; <span style="color:'+(hot?R:G)+'">XAU '+(hot?'SELL':'BUY')+'</span></div>'+
'<div style="font-size:12px;color:#94a3b8;margin-top:4px">'+(tb?'Headline = forecast, arah dari tie-break (Core x2, Control x1, Ex auto&amp;gas x1)':'Selisih headline vs forecast '+f1(g))+'</div></div>';}
function revLine(x){if(x.rsRev==null||!FC.prev)return '';var p=FC.prev.rs_mom,c=x.rsRev==p?'#e2e8f0':(x.rsRev>p?G:R);return '<div style="font-size:12px;margin-top:6px">Revisi '+FC.prev.ref_month+': '+f1(p)+' &rarr; <b style="color:'+c+'">'+f1(x.rsRev)+'</b></div>';}
var last=null,n=0,hShown=false;
async function waitView(){try{last=await getX();}catch(e){}
var h=hdr(FC.ref_month.toUpperCase()+' '+FC.year)+'<div style="color:'+Y+';margin-top:6px">Menunggu rilis '+FC.release_date+' '+FC.release_time_wita+' WITA ... <span id="rsn"></span></div>';
if(last&&last.mon){h+='<div style="margin-top:10px;font-size:12px;color:#94a3b8">DATA BULAN LALU ('+last.mon+')</div><table style="width:312px;font-size:13px">'+
'<tr><td>Retail Sales MoM</td><td style="text-align:right">'+f1(last.rs)+'</td></tr><tr><td>Core (ex auto)</td><td style="text-align:right">'+f1(last.core)+'</td></tr><tr><td>Ex auto &amp; gas</td><td style="text-align:right">'+f1(last.exag)+'</td></tr><tr><td>Control group</td><td style="text-align:right">'+f1(last.ctl)+'</td></tr></table>';}
h+='<div style="margin-top:10px;font-size:12px;color:#94a3b8">FORECAST '+FC.ref_month.toUpperCase()+'</div><table style="width:312px;font-size:13px"><tr><td>Retail Sales MoM</td><td style="text-align:right">'+f1(FC.rs_mom)+'</td></tr><tr><td>Core (ex auto)</td><td style="text-align:right">'+f1(FC.core_mom)+'</td></tr></table>';
paint(h);}
function done(x,partial){paint(hdr(FC.ref_month.toUpperCase()+' '+FC.year)+verdict(x)+tbl(x)+(partial?'<div style="color:'+Y+';font-size:12px;margin-top:6px">Rincian Core/Control menyusul...</div>':revLine(x)));}
await waitView();
if(last&&last.mon==target){done(last,false);return;}
async function tick(){if(stop)return;n++;var sp=document.getElementById('rsn');if(sp)sp.textContent='#'+n;
try{if(n&1){var x=await getX();if(x.mon==target&&x.rs!=null){done(x,false);return;}}
else if(!hShown){var hh=await getH();if(hh&&hh.mon==target){hShown=true;done({rs:hh.rs,core:null,exag:null,ctl:null},true);}}}catch(e){}
window.__rsT=setTimeout(tick,300);}
tick();
})();
