// TradingView Lightweight Charts page (loaded from CDN at runtime) shown inside a WebView.
// Zones are drawn as shaded bands (DOM overlay kept in sync with the price/time scales);
// tap the small tag on a band to open the full zone analysis.
const String chartHtml = r'''
<!doctype html><html><head>
<meta name="viewport" content="width=device-width,initial-scale=1,maximum-scale=1,user-scalable=no">
<script src="https://unpkg.com/lightweight-charts@4.1.3/dist/lightweight-charts.standalone.production.js"></script>
<style>
html,body{margin:0;height:100%;background:#0B0F14;color:#cfd8dc;font-family:sans-serif;overflow:hidden}
#c{position:absolute;left:0;top:0;right:0;bottom:0}
#ov{position:absolute;left:0;top:0;right:0;bottom:0;pointer-events:none;overflow:hidden}
.z{position:absolute;box-sizing:border-box}
.tag{position:absolute;left:4px;top:1px;font-size:10px;padding:1px 5px;border-radius:4px;pointer-events:auto;color:#fff}
#info{position:absolute;left:8px;top:4px;z-index:5;font-size:11px;pointer-events:none;text-shadow:0 0 3px #000}
#err{position:absolute;left:10px;top:40px;right:10px;color:#ef9a9a;font-size:13px}
</style></head><body>
<div id="c"></div><div id="ov"></div><div id="info"></div><div id="err"></div>
<script>
var chart=null,cs=null,vs=null,e20=null,e50=null,zones=[],lines=[],els=[],cmpLine=null;
function post(m){ try{ ZoneTap.postMessage(m); }catch(e){} }
function init(){
  if(typeof LightweightCharts==='undefined'){
    document.getElementById('err').textContent='Chart library could not load (check phone internet).'; return false; }
  chart=LightweightCharts.createChart(document.getElementById('c'),{
    autoSize:true,
    layout:{background:{color:'#0B0F14'},textColor:'#c8d0d8'},
    grid:{vertLines:{color:'#18202a'},horzLines:{color:'#18202a'}},
    rightPriceScale:{borderColor:'#2a3440'},
    timeScale:{borderColor:'#2a3440',rightOffset:6},
    crosshair:{mode:0}});
  cs=chart.addCandlestickSeries({upColor:'#26a69a',downColor:'#ef5350',borderVisible:false,
    wickUpColor:'#26a69a',wickDownColor:'#ef5350'});
  vs=chart.addHistogramSeries({priceFormat:{type:'volume'},priceScaleId:'vol'});
  chart.priceScale('vol').applyOptions({scaleMargins:{top:0.84,bottom:0}});
  e20=chart.addLineSeries({color:'#ffb300',lineWidth:1,priceLineVisible:false,lastValueVisible:false});
  e50=chart.addLineSeries({color:'#42a5f5',lineWidth:1,priceLineVisible:false,lastValueVisible:false});
  requestAnimationFrame(loop);
  return true;
}
function setData(p){
  if(!chart && !init()) return;
  document.getElementById('err').textContent='';
  cs.setData(p.candles); vs.setData(p.volume); e20.setData(p.ema20); e50.setData(p.ema50);
  lines.forEach(function(l){ try{cs.removePriceLine(l);}catch(e){} }); lines=[];
  if(cmpLine){ try{cs.removePriceLine(cmpLine);}catch(e){} }
  cmpLine=cs.createPriceLine({price:p.cmp,color:'#ffffff',lineWidth:1,lineStyle:2,axisLabelVisible:true,title:'CMP'});
  zones=p.zones||[];
  zones.forEach(function(z){
    var col=z.side==='DEMAND'?'#26a69a':'#ef5350';
    // proximal = nearest edge to price: demand -> high, supply -> low
    var prox=z.side==='DEMAND'?z.high:z.low, dist=z.side==='DEMAND'?z.low:z.high;
    lines.push(cs.createPriceLine({price:prox,color:col,lineWidth:1,lineStyle:0,axisLabelVisible:false,title:''}));
    lines.push(cs.createPriceLine({price:dist,color:col,lineWidth:1,lineStyle:3,axisLabelVisible:false,title:''}));
  });
  els.forEach(function(e){ e.remove(); }); els=[];
  var ov=document.getElementById('ov');
  zones.forEach(function(z){
    var d=document.createElement('div'); d.className='z';
    var col=z.side==='DEMAND'?'38,166,154':'239,83,80';
    var fresh=String(z.fresh||'').indexOf('Fresh')===0;
    d.style.background='rgba('+col+','+(fresh?0.20:0.10)+')';
    d.style.borderTop='1px '+(fresh?'solid':'dashed')+' rgba('+col+',0.9)';
    d.style.borderBottom=d.style.borderTop;
    var t=document.createElement('div'); t.className='tag';
    t.style.background='rgba('+col+',0.85)';
    t.textContent=(z.side==='DEMAND'?'D ':'S ')+z.tf+(z.grade?' '+z.grade:'')+(fresh?'':' tested');
    t.onclick=function(){ post(z.id); };
    d.appendChild(t); ov.appendChild(d); els.push(d); z._el=d;
  });
  document.getElementById('info').innerHTML='CMP '+p.cmp+' &nbsp; <span style="color:#ffb300">EMA20</span> <span style="color:#42a5f5">EMA50</span> &nbsp; '+p.tf;
  chart.timeScale().fitContent();
}
function loop(){
  try{
    var W=document.getElementById('c').clientWidth, pw=50;
    try{ pw=chart.priceScale('right').width(); }catch(e){}
    zones.forEach(function(z){
      var y1=cs.priceToCoordinate(z.high), y2=cs.priceToCoordinate(z.low), el=z._el;
      if(!el) return;
      if(y1===null||y2===null){ el.style.display='none'; return; }
      var left=0;
      if(z.from){ var x=chart.timeScale().timeToCoordinate(z.from); if(x!==null && x>0) left=x; }
      var top=Math.min(y1,y2), h=Math.max(Math.abs(y2-y1),2);
      el.style.display='block'; el.style.left=left+'px'; el.style.top=top+'px';
      el.style.width=Math.max(W-pw-left,0)+'px'; el.style.height=h+'px';
    });
  }catch(e){}
  requestAnimationFrame(loop);
}
init();
</script></body></html>
''';
