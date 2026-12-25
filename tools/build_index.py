#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
生成单文件离线检索页 index.html。

交付约束：下载即用、断网可开 —— 数据以 gzip + base64 内嵌，页面运行时解压渲染，
不依赖任何外部 CDN、字体或脚本。

输出：index.html
"""
import base64
import gzip
import json
import os

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(BASE, "data", "nilson_pos_2024_2026.json")

with open(DATA, "rb") as f:
    raw = f.read()
# mtime=0：去掉 gzip 头里的构建时间戳，保证同样数据每次构建产出逐字节一致
packed = base64.b64encode(gzip.compress(raw, 9, mtime=0)).decode("ascii")

HTML = """<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>《尼尔森报告》POS 终端出货量年度报告 · 三期梳理</title>
<style>
:root{
  --bg:#f6f7f9; --card:#fff; --line:#e3e6ec; --ink:#151a21; --sub:#5b6472;
  --brand:#153a4b; --brand2:#63bdc2; --a:#1a7f5a; --b:#8a5a00; --c:#5b6472;
  --warn:#b3261e; --warnbg:#fdf1f0; --chip:#eef1f5;
}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--ink);
  font:14px/1.65 -apple-system,BlinkMacSystemFont,"PingFang SC","Microsoft YaHei",sans-serif}
header{background:linear-gradient(135deg,#153a4b,#1d5568);color:#fff;padding:26px 22px 22px}
header h1{margin:0 0 6px;font-size:20px;letter-spacing:.3px}
header .meta{font-size:12.5px;opacity:.9;line-height:1.9}
header .meta code{background:rgba(255,255,255,.14);padding:1px 6px;border-radius:4px}
.wrap{max-width:1180px;margin:0 auto;padding:18px 16px 60px}
.tabs{display:flex;gap:6px;margin:16px 0 14px;flex-wrap:wrap}
.tabs button{border:1px solid var(--line);background:var(--card);color:var(--sub);
  padding:8px 16px;border-radius:8px;cursor:pointer;font-size:13.5px;font-family:inherit}
.tabs button.on{background:var(--brand);color:#fff;border-color:var(--brand)}
.card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:16px 18px;margin-bottom:14px}
.filters{display:flex;gap:10px;flex-wrap:wrap;align-items:center}
.filters select,.filters input{border:1px solid var(--line);border-radius:8px;padding:7px 10px;
  font-size:13px;font-family:inherit;background:#fff;color:var(--ink)}
.filters input{flex:1;min-width:190px}
.count{font-size:12.5px;color:var(--sub);margin-left:auto}
h2.sec{font-size:15px;margin:22px 0 10px;padding-left:9px;border-left:3px solid var(--brand2)}
table{width:100%;border-collapse:collapse;font-size:13px}
th,td{border:1px solid var(--line);padding:8px 9px;text-align:left;vertical-align:top}
th{background:#f0f3f7;font-weight:600;color:var(--brand)}
td.num{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
tr.best td{background:#f3faf7}
.entry{border:1px solid var(--line);border-radius:10px;padding:12px 14px;margin-bottom:9px;background:#fff}
.entry .top{display:flex;gap:9px;align-items:baseline;flex-wrap:wrap}
.entry .m{font-weight:600;font-size:14px}
.entry .v{font-size:14px;color:var(--brand);font-variant-numeric:tabular-nums}
.entry .sub{color:var(--sub);font-size:12.5px;margin-top:5px}
.badge{display:inline-block;font-size:11px;padding:1px 7px;border-radius:20px;border:1px solid transparent;white-space:nowrap}
.b1{background:#eaf5ef;color:var(--a);border-color:#c9e6d8}
.b3{background:#eef2f7;color:#2c4f6b;border-color:#d6e0ec}
.gA{background:#eaf5ef;color:var(--a);border-color:#c9e6d8}
.gB{background:#fdf3e2;color:var(--b);border-color:#f0dcb5}
.gC{background:#f0f2f5;color:var(--c);border-color:#dde1e8}
.ed{background:#eaf3f6;color:var(--brand);border-color:#cfe1e8}
.st{background:#f2f3f6;color:var(--sub);border-color:#dfe2e8}
.st.warn{background:var(--warnbg);color:var(--warn);border-color:#f3cfcc}
.entry a{color:#1a5fa8;text-decoration:none;word-break:break-all}
.entry a:hover{text-decoration:underline}
.entry .notes{margin-top:6px;font-size:12.5px;color:var(--sub);border-left:2px solid var(--line);padding-left:9px}
.entry .xcheck{margin-top:6px;font-size:12px;color:var(--a);background:#f4faf7;border:1px solid #dcefe5;
  border-radius:6px;padding:6px 9px}
.risk{border-left:4px solid var(--warn);background:var(--warnbg);border-radius:8px;padding:12px 14px;margin-bottom:10px}
.risk .lv{font-weight:700;color:var(--warn);font-size:12.5px}
.risk .tp{font-weight:600;font-size:14px;margin:2px 0 6px}
.risk .dt{font-size:13px}
.risk .ac{font-size:12.5px;color:var(--sub);margin-top:6px}
.lvtag{display:inline-block;font-size:11px;padding:1px 7px;border-radius:20px;background:var(--warn);color:#fff;margin-right:8px}
.lim{background:#fbf7ec;border:1px solid #ecdfbe;border-radius:8px;padding:11px 14px;font-size:13px}
.lim li{margin:4px 0}
.foot{color:var(--sub);font-size:12px;text-align:center;margin-top:26px}
.legend{display:flex;gap:14px;flex-wrap:wrap;font-size:12.5px;color:var(--sub);margin:8px 0 0}
@media(max-width:640px){.wrap{padding:12px 10px 40px}th,td{font-size:12px;padding:6px}}
</style>
</head>
<body>
<header>
  <h1>《尼尔森报告》POS 终端出货量年度报告 · 2024 / 2025 / 2026 三期梳理</h1>
  <div class="meta">
    出版方：The Nilson Report（<a href="https://nilsonreport.com" style="color:#9fe0e4" target="_blank" rel="noopener">nilsonreport.com</a>）· 中文行业通称《尼尔森报告》，与 Nielsen / NielsenIQ 无关<br>
    基准日 REF = 2026-12-25 · 口径：<code>①</code> 报告原文 / <code>②</code> 重建版 / <code>③</code> 本机构测算 · 分级：<code>A</code> 出版方原文 / <code>B</code> 厂商与权威媒体一手 / <code>C</code> 第三方聚合<br>
    单文件离线页，数据内嵌，断网可开；完整排名表位于出版方付费墙内，本页仅收录官网免费公开正文。
  </div>
</header>

<div class="wrap">
  <div class="tabs">
    <button class="on" data-tab="entries">条目库</button>
    <button data-tab="compare">三期对照</button>
    <button data-tab="risk">口径风险与缺口</button>
    <button data-tab="cover">栏目与期号</button>
  </div>

  <div id="tab-entries">
    <div class="card">
      <div class="filters">
        <select id="f-ed"></select>
        <select id="f-sec"></select>
        <select id="f-cal"></select>
        <select id="f-grade"></select>
        <select id="f-st"></select>
        <input id="f-q" type="search" placeholder="搜索指标 / 厂商 / 数值…">
        <span class="count" id="count"></span>
      </div>
    </div>
    <div id="list"></div>
  </div>

  <div id="tab-compare" style="display:none">
    <div class="card" id="cmp"></div>
    <div class="card">
      <h2 class="sec" style="margin-top:0">三年走势（台数口径，百万台）</h2>
      <div id="trend"></div>
    </div>
  </div>

  <div id="tab-risk" style="display:none">
    <div class="card">
      <h2 class="sec" style="margin-top:0">口径冲突与披露风险</h2>
      <div id="risks"></div>
    </div>
    <div class="card">
      <h2 class="sec" style="margin-top:0">本库边界</h2>
      <ul class="lim" id="limits"></ul>
    </div>
  </div>

  <div id="tab-cover" style="display:none">
    <div class="card" id="cover"></div>
  </div>

  <div class="foot">
    数据文件：data/nilson_pos_2024_2026.json · 原文抓取：raw/ · 生成脚本：tools/<br>
    本页由 tools/build_index.py 生成，勿手工改 HTML；改数据后重跑脚本即可。
  </div>
</div>

<script id="payload" type="application/octet-stream">__PAYLOAD__</script>
<script>
(function(){
  var b64 = document.getElementById('payload').textContent.trim();
  function fail(msg){
    document.getElementById('list').innerHTML =
      '<div class="lim"><b>数据解压失败：</b>'+msg+
      '<br>若浏览器不支持 DecompressionStream，请直接读取仓库中的 data/nilson_pos_2024_2026.json。</div>';
    return null;
  }
  function decode(b){
    var bin = atob(b), arr = new Uint8Array(bin.length);
    for (var i=0;i<bin.length;i++) arr[i]=bin.charCodeAt(i);
    return arr;
  }
  if (typeof DecompressionStream === 'undefined') {
    fail('当前浏览器不支持 DecompressionStream。');
    return;
  }
  var ds = new DecompressionStream('gzip');
  var stream = new Blob([decode(b64)]).stream().pipeThrough(ds);
  new Response(stream).text().then(function(t){
    D = JSON.parse(t);      // 写入全局 D（render() 读取该变量），不要用 IIFE 局部变量
    render();
  }).catch(function(e){ fail(String(e)); });
})();
</script>
<script>
var D=null, F={ed:'',sec:'',cal:'',grade:'',st:'',q:''};

function esc(s){return String(s==null?'':s).replace(/[&<>"']/g,function(c){
  return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c];});}

function badgeCal(c){
  var m={'①':'b1','②':'b3','③':'b3'};
  var t={'①':'① 报告原文','②':'② 重建版','③':'③ 本机构测算'};
  return '<span class="badge '+(m[c]||'')+'">'+(t[c]||esc(c))+'</span>';
}
function badgeGrade(g){
  var t={A:'A 出版方原文',B:'B 厂商/媒体一手',C:'C 第三方聚合'};
  return '<span class="badge g'+esc(g)+'">'+(t[g]||esc(g))+'</span>';
}
function badgeEd(e){return '<span class="badge ed">'+esc(e)+' 版 · 载 '+esc(D.edMap[e]?D.edMap[e].data_year:'—')+' 年数据</span>';}

function fillSelects(){
  var defs=[['f-ed','全部期次',['']],['f-sec','全部分类',['']],['f-cal','全部口径',['']],
            ['f-grade','全部分级',['']],['f-st','全部状态',['']]];
  var vals={
    'f-ed':[''].concat(D.editions.map(function(x){return [x.edition,x.edition_label];})),
    'f-sec':[''].concat(unique(D.entries.map(function(e){return e.section;})).map(function(s){return [s,s];})),
    'f-cal':[''].concat(unique(D.entries.map(function(e){return e.caliber;})).map(function(s){return [s,s+' '+(D.meta.caliber_legend[s]||'')];})),
    'f-grade':[''].concat(unique(D.entries.map(function(e){return e.grade;})).map(function(s){return [s,s+' 级'];})),
    'f-st':[''].concat(unique(D.entries.map(function(e){return e.status;})).map(function(s){return [s,s];}))
  };
  defs.forEach(function(d){
    var el=document.getElementById(d[0]);
    vals[d[0]].forEach(function(p){
      var o=document.createElement('option'); o.value=p[0]; o.textContent=p[1]; el.appendChild(o);
    });
    el.addEventListener('change',function(){F[d[0].slice(2)]=el.value;renderList();});
  });
  var q=document.getElementById('f-q');
  q.addEventListener('input',function(){F.q=q.value.toLowerCase();renderList();});
}
function unique(a){var s={},r=[];a.forEach(function(x){if(!s[x]){s[x]=1;r.push(x);}});return r;}

function renderList(){
  var rows=D.entries.filter(function(e){
    if(F.ed && e.edition!==F.ed) return false;
    if(F.sec && e.section!==F.sec) return false;
    if(F.cal && e.caliber!==F.cal) return false;
    if(F.grade && e.grade!==F.grade) return false;
    if(F.st && e.status!==F.st) return false;
    if(F.q){
      var hay=(e.metric+' '+e.value_text+' '+(e.vendor||'')+' '+e.notes+' '+(e.source_type||'')).toLowerCase();
      if(hay.indexOf(F.q)<0) return false;
    }
    return true;
  });
  document.getElementById('count').textContent='命中 '+rows.length+' / 共 '+D.entries.length+' 条';
  var html='';
  rows.forEach(function(e){
    html+='<div class="entry">'
      +'<div class="top"><span class="m">'+esc(e.metric)+'</span>'
      +(e.vendor?'<span class="m" style="color:#5b6472;font-weight:500">'+esc(e.vendor)+'</span>':'')
      +'<span class="v">'+esc(e.value_text)+'</span>'+badgeCal(e.caliber)+badgeGrade(e.grade)+badgeEd(e.edition)
      +(e.status!=='已核'?'<span class="badge st warn">'+esc(e.status)+'</span>':'')
      +'</div>'
      +'<div class="sub">分类：'+esc(e.section)+' · 期号：'+esc(e.issue||'待补')+' · 数据年：'+esc(e.data_year)
      +' · 来源：'+esc(e.source_type)+'（'+esc(e.source_published)+'）</div>'
      +'<div class="sub"><a href="'+esc(e.source_url)+'" target="_blank" rel="noopener">'+esc(e.source_url)+'</a>'
      +(e.local_raw?' · 原文存档：'+esc(e.local_raw):'')+'</div>';
    if(e.notes) html+='<div class="notes">'+esc(e.notes)+'</div>';
    (e.cross_check||[]).forEach(function(x){
      html+='<div class="xcheck">交叉验证（'+esc(x.grade)+' 级 · '+esc(x.source_type)+'）：'+esc(x.note)
            +' <a href="'+esc(x.source_url)+'" target="_blank" rel="noopener">来源</a></div>';
    });
    html+='</div>';
  });
  document.getElementById('list').innerHTML = html || '<div class="card">无命中条目。</div>';
}

function renderCompare(){
  function pick(ed,id){for(var i=0;i<D.entries.length;i++){if(D.entries[i].edition===ed&&D.entries[i].id===id)return D.entries[i];}return null;}
  var rows=[
    ['期号（主文 / Part 2）',function(e){return e.issue_main+' / '+e.issue_p2;}],
    ['正文发布日期',function(e){return e.published_main+' / '+e.published_p2;}],
    ['载数据年',function(e){return e.data_year;}],
    ['全球 PCI 认证终端（百万台）',function(e){var x=pick(e.edition,e.edition+'-global-total');return x?x.value_text:'待补';}],
    ['Android 智能 POS（百万台 / 占比）',function(e){var x=pick(e.edition,e.edition+'-global-android');return x?x.value_text:'待补';}],
    ['非 Android（百万台 / 占比）',function(e){var x=pick(e.edition,e.edition+'-global-nonandroid');return x?x.value_text:'待补';}],
    ['亚太 APAC（百万台 / 占比）',function(e){var x=pick(e.edition,e.edition+'-region-apac');return x?x.value_text:'待补';}],
    ['非 PCI 设备（百万台）',function(e){var x=pick(e.edition,e.edition+'-p2-total');return x?x.value_text:'待补';}],
    ['全球厂商（官网公开文披露）',function(e){
      var names=[];
      for(var i=0;i<D.entries.length;i++){
        var x=D.entries[i];
        if(x.edition===e.edition && x.section==='厂商排名' && x.metric.indexOf('全球第')===0){
          names.push(x.metric.replace('全球','').replace('：',' ')+'｜'+x.vendor+'（'+x.grade+' 级'+(x.status!=='已核'?'·'+x.status:'')+'）');
        }
      }
      return names.length?names.join('<br>'):'待补：本期官网公开文未披露全球排序';
    }],
    ['一期说明',function(e){return e.note;}]
  ];
  var h='<h2 class="sec" style="margin-top:0">三期速览</h2><table><thead><tr><th style="width:26%">指标</th>'
    +D.editions.map(function(e){return '<th>'+esc(e.edition_label)+'</th>';}).join('')+'</tr></thead><tbody>';
  rows.forEach(function(r){
    h+='<tr><th>'+esc(r[0])+'</th>'+D.editions.map(function(e){
      var v=r[1](e); return '<td'+(r[0].indexOf('前三')>=0?'':' class="num"')+'>'+v+'</td>';}).join('')+'</tr>';
  });
  h+='</tbody></table><div class="legend"><span>前三行数据均为出版方官网原文（A 级 · ① 报告原文）。</span></div>';
  document.getElementById('cmp').innerHTML=h;

  var t='<table><thead><tr><th>数据年</th><th>全球 PCI 终端</th><th>Android</th><th>非 Android</th><th>亚太</th><th>非 PCI 设备</th><th>安卓占比（③ 测算）</th></tr></thead><tbody>';
  var yr=[[2023,'2024'],[2024,'2025'],[2025,'2026']];
  yr.forEach(function(p){
    function v(ed,id){var x=pick(ed,id);return x&&x.value!=null?x.value:'—';}
    var g=v(p[1],p[1]+'-global-total'), a=v(p[1],p[1]+'-global-android'), na=v(p[1],p[1]+'-global-nonandroid'),
        ap=v(p[1],p[1]+'-region-apac'), d2=v(p[1],p[1]+'-p2-total');
    var sh=(a!=='—'&&g!=='—')?(a/g*100).toFixed(2)+'%':'—';
    t+='<tr><td><b>'+p[0]+'</b></td><td class="num">'+g+'</td><td class="num">'+a+'</td><td class="num">'+na
      +'</td><td class="num">'+ap+'</td><td class="num">'+d2+'</td><td class="num">'+sh+'</td></tr>';
  });
  t+='</tbody></table><div class="legend"><span>安卓占比一列为本机构按两期原文数值测算（③），仅作趋势参考，跨期基数可能随样本变化。</span></div>';
  document.getElementById('trend').innerHTML=t;
}

function renderRisks(){
  var h='';
  D.conflicts.forEach(function(c){
    h+='<div class="risk"><span class="lvtag">'+esc(c.level)+'风险</span><span class="lv">'+esc(c.topic)+'</span>'
      +'<div class="dt">'+esc(c.detail)+'</div><div class="ac">处置建议：'+esc(c.action)+'</div></div>';
  });
  document.getElementById('risks').innerHTML=h;
  var l='<li>'+D.meta.limits.map(function(x){return esc(x);}).join('</li><li>')+'</li>';
  document.getElementById('limits').innerHTML=l;
}

function renderCover(){
  var h='';
  D.coverage.forEach(function(c){
    h+='<h2 class="sec">'+esc(c.edition)+' 版 · 期号 '+esc(c.issue_main)+' / '+esc(c.issue_p2)+'</h2>'
      +'<table><thead><tr><th style="width:52%">栏目</th><th>期号</th><th>发布日</th><th>可得性</th><th>链接</th></tr></thead><tbody>';
    c.coverage.forEach(function(a){
      h+='<tr><td>'+esc(a.article)+'</td><td>'+esc(a.issue)+'</td><td>'+esc(a.published)+'</td><td>'+esc(a.status)
        +'</td><td><a href="'+esc(a.url)+'" target="_blank" rel="noopener">原文</a></td></tr>';
    });
    h+='</tbody></table><div class="lim" style="margin-top:8px">同刊其他栏目：'+esc(c.other_topics)+'</div>';
  });
  document.getElementById('cover').innerHTML=h;
}

function render(){
  D.edMap={};
  D.editions.forEach(function(e){D.edMap[e.edition]=e;});
  fillSelects();
  renderList();
  renderCompare();
  renderRisks();
  renderCover();
  var tabs=document.querySelectorAll('.tabs button');
  Array.prototype.forEach.call(tabs,function(b){
    b.addEventListener('click',function(){
      Array.prototype.forEach.call(tabs,function(x){x.classList.remove('on');});
      b.classList.add('on');
      ['entries','compare','risk','cover'].forEach(function(id){
        document.getElementById('tab-'+id).style.display=(id===b.getAttribute('data-tab'))?'':'none';
      });
    });
  });
}
</script>
</body>
</html>
"""

out = os.path.join(BASE, "index.html")
with open(out, "w", encoding="utf-8") as f:
    f.write(HTML.replace("__PAYLOAD__", packed))

print(f"written: {out}")
print(f"raw json {len(raw)/1024:.1f} KB -> gzip+base64 {len(packed)/1024:.1f} KB")
