# -*- coding: utf-8 -*-
"""
读取「9月棉羽top200.xlsx」，按首图 URL 聚类同款，生成单文件网页 index.html
- 同一张首图 = 同一款，聚合其在各区域的出现位置
- 直接区分：多区域通用款 / 单区域独有款
- 单文件交付：CSS/JS/数据全部内联，无任何外部依赖
"""
import json
import os
from collections import Counter, defaultdict

import openpyxl

SRC = "8c03fb8b-e11e-41f5-90b9-1ffed9d36fa3/files/9月棉羽top200 .xlsx"
OUT = "index.html"

REGIONS = ["glo", "eu", "us"]
LABEL = {"glo": "glo 区", "eu": "eu 区", "us": "us 区"}


def load_data():
    wb = openpyxl.load_workbook(SRC)
    data = {}
    for ws in wb.worksheets:
        key = ws.title.strip()
        urls = []
        for r in ws.iter_rows(min_row=2, values_only=True):
            v = r[0]
            if v and str(v).strip():
                urls.append(str(v).strip())
        data[key] = urls
    return data


def build(data):
    # 聚类：url -> {region: [行号, ...]}（按原始行序）
    groups = defaultdict(lambda: defaultdict(list))
    for reg, urls in data.items():
        for idx, u in enumerate(urls, 1):
            groups[u][reg].append(idx)

    region_meta = []
    for reg in REGIONS:
        if reg not in data:
            continue
        urls = data[reg]
        uniq = len(set(urls))
        region_meta.append({
            "key": reg,
            "label": LABEL[reg],
            "count": len(urls),
            "unique": uniq,
            "dup": len(urls) - uniq,          # 区域内重复出现次数
        })

    # 组装款式（按 覆盖区域数 降序 → 出现次数 降序 → 区域行序）
    order = {r: i for i, r in enumerate(REGIONS)}
    items = []
    for u, occ in groups.items():
        rows = [[r, occ[r]] for r in REGIONS if r in occ]
        rows.sort(key=lambda x: order.get(x[0], 99))
        total = sum(len(v) for v in occ.values())
        items.append({
            "u": u,
            "occ": rows,                                   # [[区域key, [行号...]], ...]
            "n": len(rows),                                # 覆盖区域数
            "rows": total,                                 # 全表出现总条数
            "inner": sum(1 for r in rows if len(r[1]) > 1),  # 存在区域内重复的区域数
        })
    items.sort(key=lambda x: (
        -x["n"],
        -x["rows"],
        order.get(x["occ"][0][0], 99),
        x["occ"][0][1][0],
    ))

    cat = {3: [], 2: [], 1: []}
    for it in items:
        cat[min(it["n"], 3)].append(it)

    # 两两重合
    overlaps = []
    keys = [r["key"] for r in region_meta]
    for a in range(len(keys)):
        for b in range(a + 1, len(keys)):
            ka, kb = keys[a], keys[b]
            n = len(set(data[ka]) & set(data[kb]))
            overlaps.append({"a": LABEL[ka], "b": LABEL[kb], "ka": ka, "kb": kb, "n": n})

    total_rows = sum(m["count"] for m in region_meta)
    uniq_total = len(items)

    # 三区域通用款在两两区域中的表现
    tri = cat[3]
    tri_overlap = []
    if tri:
        for ov in overlaps:
            same = sum(1 for it in tri if ov["ka"] in dict((r, 1) for r, _ in it["occ"])
                       and ov["kb"] in dict((r, 1) for r, _ in it["occ"]))
            tri_overlap.append((ov["a"], ov["b"], same))

    top_pair = max(overlaps, key=lambda o: o["n"]) if overlaps else None
    dup_regions = [m for m in region_meta if m["dup"] > 0]
    insights = [
        "共 <b>%d</b> 条首图记录，按首图链接聚类后得到 <b>%d</b> 个款式，其中 <b>%d</b> 条为重复记录，"
        "即跨区域或同区域反复使用同一张首图的款。" % (total_rows, uniq_total, total_rows - uniq_total),
        "三区域通用款 <b>%d</b> 个、两区域重合款 <b>%d</b> 个、<b>%d</b> 个款仅出现在单一区域，"
        "约 <b>%.0f%%</b> 的款式仍是区域独有，跨区域共识款集中在少数款上。"
        % (len(cat[3]), len(cat[2]), len(cat[1]), len(cat[1]) * 100.0 / max(uniq_total, 1)),
        "区域两两重合：" + "、".join("%s 与 %s 重合 <b>%d</b> 款" % (o["a"], o["b"], o["n"]) for o in overlaps)
        + ("；其中 %s 与 %s 重合最多（<b>%d</b> 款），重合数已包含三区域通用款。" % (top_pair["a"], top_pair["b"], top_pair["n"])
           if top_pair else "。"),
        ("区域内复用：" + "、".join("%s 出现 <b>%d</b> 次" % (m["label"], m["dup"]) for m in dup_regions)
         + "，即同一首图在同一工作表内重复出现；其余区域无同区域重复记录。") if dup_regions
        else "三个区域内部均无同一首图重复出现的记录，重复全部来自跨区域复用。",
    ]

    return {
        "regions": region_meta,
        "groups": items,
        "overlaps": overlaps,
        "total_rows": total_rows,
        "total_unique": uniq_total,
        "cat_counts": {"3": len(cat[3]), "2": len(cat[2]), "1": len(cat[1])},
        "insights": insights,
    }


def render(payload):
    return HTML_TEMPLATE.replace("/*__DATA__*/", json.dumps(payload, ensure_ascii=False, separators=(",", ":")))


HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>9月棉羽 Top200 · 同款跨区域聚类</title>
<style>
  *{ box-sizing:border-box; }
  :root{
    --org:#ff6a00; --org-2:#ff8f3d; --org-soft:#fff2e6; --org-line:#ffe0c7;
    --ink:#241d17; --ink-2:#6b5b4d; --bg:#fffaf5; --card:#ffffff; --line:#f0e4d8;
    --shadow:0 6px 20px rgba(255,106,0,.08),0 2px 6px rgba(0,0,0,.04);
    --glo:#ff6a00; --eu:#2f80ed; --us:#17a673;
  }
  body{ margin:0; background:var(--bg); color:var(--ink);
    font-family:"PingFang SC","Microsoft YaHei","Helvetica Neue",Arial,sans-serif;
    -webkit-font-smoothing:antialiased; }
  .wrap{ max-width:1440px; margin:0 auto; padding:28px 24px 60px; }

  .hero{ background:linear-gradient(120deg,#fff3e7 0%,#fff9f2 55%,#fff 100%);
    border:1px solid var(--org-line); border-radius:20px; padding:26px 28px; position:relative; overflow:hidden; }
  .hero::after{ content:""; position:absolute; right:-70px; top:-70px; width:230px; height:230px;
    background:radial-gradient(circle,rgba(255,106,0,.16),rgba(255,106,0,0) 70%); border-radius:50%; }
  .hero h1{ margin:0 0 8px; font-size:26px; letter-spacing:.5px; }
  .hero h1 span{ color:var(--org); }
  .hero p{ margin:0; color:var(--ink-2); font-size:14px; line-height:1.7; position:relative; }

  .stats{ display:grid; grid-template-columns:repeat(auto-fit,minmax(158px,1fr)); gap:14px; margin:20px 0 6px; }
  .stat{ background:var(--card); border:1px solid var(--line); border-radius:14px; padding:16px 18px; box-shadow:var(--shadow); }
  .stat.hl{ border-color:var(--org-line); background:linear-gradient(140deg,#fff6ee,#fff); }
  .stat .k{ font-size:12px; color:var(--ink-2); margin-bottom:6px; }
  .stat .v{ font-size:26px; font-weight:700; color:var(--org); line-height:1.1; }
  .stat .s{ font-size:12px; color:var(--ink-2); margin-top:6px; }

  .insight{ margin-top:18px; background:var(--card); border:1px solid var(--line);
    border-radius:16px; padding:18px 20px; box-shadow:var(--shadow); }
  .insight h2{ margin:0 0 12px; font-size:16px; }
  .insight h2 i{ display:inline-block; width:8px; height:8px; border-radius:50%; background:var(--org); margin-right:8px; }
  .insight ul{ margin:0; padding-left:18px; color:var(--ink-2); font-size:13px; line-height:2; }
  .insight b{ color:var(--org); }

  .toolbar{ position:sticky; top:0; z-index:30; margin:22px 0 6px; padding:12px 14px;
    background:rgba(255,250,245,.93); backdrop-filter:blur(8px);
    border:1px solid var(--line); border-radius:16px; display:flex; flex-wrap:wrap; gap:10px; align-items:center; }
  .tabs{ display:flex; gap:8px; flex-wrap:wrap; }
  .tab{ border:1px solid var(--org-line); background:#fff; color:var(--ink);
    padding:8px 16px; border-radius:999px; cursor:pointer; font-size:14px; transition:.18s; white-space:nowrap; }
  .tab:hover{ border-color:var(--org); color:var(--org); }
  .tab.active{ background:linear-gradient(120deg,var(--org),var(--org-2)); color:#fff;
    border-color:transparent; box-shadow:0 4px 12px rgba(255,106,0,.28); }
  .tab small{ opacity:.75; font-size:12px; margin-left:4px; }
  .tab.sep{ background:#f7f2ec; border-color:var(--line); color:var(--ink-2); cursor:default; }
  .tab.sep:hover{ border-color:var(--line); color:var(--ink-2); }
  .tab.rg{ border-style:dashed; }
  .search{ margin-left:auto; display:flex; align-items:center; gap:8px; flex-wrap:wrap; }
  .search input{ border:1px solid var(--line); background:#fff; border-radius:10px; padding:9px 12px;
    font-size:14px; width:230px; outline:none; color:var(--ink); }
  .search input:focus{ border-color:var(--org); box-shadow:0 0 0 3px rgba(255,106,0,.12); }
  .search button{ border:1px solid var(--org-line); background:#fff; color:var(--org);
    border-radius:10px; padding:9px 14px; cursor:pointer; font-size:14px; }
  .search button:hover{ background:var(--org-soft); }
  .hint{ font-size:12px; color:var(--ink-2); }

  .sec{ margin-top:26px; }
  .sec-head{ display:flex; align-items:baseline; gap:10px; flex-wrap:wrap;
    padding:12px 16px; border-radius:14px; background:#fff; border:1px solid var(--line); box-shadow:var(--shadow); }
  .sec-head h3{ margin:0; font-size:16px; }
  .sec-head .n{ color:var(--org); font-weight:700; }
  .sec-head .note{ font-size:12px; color:var(--ink-2); }
  .sec.c3 .sec-head{ border-left:4px solid var(--org); }
  .sec.c2 .sec-head{ border-left:4px solid #f2b705; }
  .sec.c1 .sec-head{ border-left:4px solid #c9bcae; }

  .grid{ display:grid; gap:16px; margin-top:16px;
    grid-template-columns:repeat(auto-fill,minmax(200px,1fr)); }
  .card{ background:var(--card); border:1px solid var(--line); border-radius:14px; overflow:hidden;
    box-shadow:var(--shadow); cursor:zoom-in; transition:.18s; display:flex; flex-direction:column; }
  .card:hover{ transform:translateY(-3px); box-shadow:0 12px 26px rgba(255,106,0,.16); }
  .card.c3{ border-color:#ffd6b3; }
  .card.c2{ border-color:#ffe6a8; }
  .thumb{ position:relative; width:100%; aspect-ratio:3/4; background:linear-gradient(135deg,#fff6ee,#fdeee1);
    display:flex; align-items:center; justify-content:center; overflow:hidden; }
  .thumb img{ width:100%; height:100%; object-fit:cover; display:block; opacity:0; transition:opacity .35s; }
  .thumb img.loaded{ opacity:1; }
  .thumb .ph{ position:absolute; inset:0; display:flex; align-items:center; justify-content:center;
    flex-direction:column; gap:6px; color:#c3a68f; font-size:12px; }
  .thumb .ph::before{ content:""; width:32px; height:32px; border-radius:50%;
    border:3px solid var(--org-line); border-top-color:var(--org); animation:spin 1s linear infinite; }
  @keyframes spin{ to{ transform:rotate(360deg); } }
  .thumb.failed .ph::before{ animation:none; border:0; width:auto; height:auto; content:"图片加载失败"; }
  .thumb.failed .ph::after{ content:"源链接暂时不可访问"; font-size:11px; color:#cbb6a4; }
  .tag{ position:absolute; left:8px; top:8px; z-index:2; font-size:11px; padding:3px 9px;
    border-radius:999px; color:#fff; background:var(--org); box-shadow:0 2px 6px rgba(0,0,0,.15); }
  .tag.t2{ background:#f2b705; } .tag.t1{ background:rgba(36,29,23,.6); }
  .tag.inner{ right:8px; left:auto; background:#e23c3c; }
  .meta{ padding:10px 11px 11px; border-top:1px solid var(--line); margin-top:auto; }
  .chips{ display:flex; flex-wrap:wrap; gap:5px; }
  .chip{ font-size:11px; padding:2px 7px; border-radius:6px; background:#f7f2ec; color:var(--ink-2); white-space:nowrap; }
  .chip.glo{ background:rgba(255,106,0,.12); color:#b34a00; }
  .chip.eu{ background:rgba(47,128,237,.12); color:#1b5fbf; }
  .chip.us{ background:rgba(23,166,115,.12); color:#0f7a54; }
  .chip em{ font-style:normal; font-weight:600; }
  .counter{ font-size:11px; color:var(--ink-2); margin-top:7px; display:flex; justify-content:space-between; }
  .empty{ text-align:center; color:var(--ink-2); padding:60px 0; font-size:14px; display:none; }

  .lb{ position:fixed; inset:0; z-index:100; background:rgba(28,22,17,.86); display:none;
    align-items:center; justify-content:center; padding:32px; }
  .lb.show{ display:flex; }
  .lb-box{ background:#fff; border-radius:18px; max-width:min(940px,92vw); max-height:92vh; overflow:auto;
    box-shadow:0 24px 60px rgba(0,0,0,.4); display:flex; flex-direction:column; }
  .lb-head{ display:flex; align-items:center; justify-content:space-between; gap:12px; padding:14px 18px;
    border-bottom:1px solid var(--line); position:sticky; top:0; background:#fff; z-index:2; }
  .lb-head .t{ font-size:15px; font-weight:600; }
  .lb-head .t span{ color:var(--org); }
  .lb-close{ border:1px solid var(--org-line); background:#fff; color:var(--org); cursor:pointer;
    border-radius:10px; padding:6px 12px; font-size:13px; }
  .lb-close:hover{ background:var(--org-soft); }
  .lb-body{ padding:18px; display:flex; gap:18px; flex-wrap:wrap; }
  .lb-body img{ flex:1 1 360px; max-width:500px; width:100%; border-radius:12px; background:#fdf3ea;
    object-fit:contain; max-height:60vh; }
  .lb-info{ flex:1 1 280px; font-size:13px; color:var(--ink-2); line-height:1.95; }
  .lb-info .lab{ color:#a79a8d; font-size:12px; display:block; margin-top:10px; }
  .occ-list{ margin:6px 0 0; padding:0; list-style:none; }
  .occ-list li{ display:flex; align-items:center; gap:8px; padding:5px 0; border-bottom:1px dashed var(--line); }
  .occ-list li:last-child{ border-bottom:0; }
  .occ-list .rl{ font-size:12px; padding:2px 8px; border-radius:6px; }
  .occ-list .glo{ background:rgba(255,106,0,.12); color:#b34a00; }
  .occ-list .eu{ background:rgba(47,128,237,.12); color:#1b5fbf; }
  .occ-list .us{ background:rgba(23,166,115,.12); color:#0f7a54; }
  .lb-info code{ display:block; word-break:break-all; background:var(--org-soft); border:1px solid var(--org-line);
    color:#a1470a; padding:8px 10px; border-radius:8px; font-size:12px; line-height:1.6; margin-top:4px; }
  .lb-info a{ color:var(--org); }
  .nav-btn{ position:absolute; top:50%; transform:translateY(-50%); z-index:101; width:44px; height:44px;
    border-radius:50%; border:0; cursor:pointer; background:rgba(255,255,255,.92); color:var(--org);
    font-size:20px; line-height:1; box-shadow:0 6px 18px rgba(0,0,0,.25); }
  .nav-btn.prev{ left:18px; } .nav-btn.next{ right:18px; }
  .back-top{ position:fixed; right:22px; bottom:22px; z-index:60; border:1px solid var(--org-line);
    background:#fff; color:var(--org); border-radius:50%; width:44px; height:44px; cursor:pointer;
    font-size:18px; box-shadow:var(--shadow); display:none; }
  .back-top.show{ display:block; }

  footer{ margin-top:38px; padding-top:18px; border-top:1px dashed var(--org-line);
    color:#a79a8d; font-size:12px; line-height:1.9; text-align:center; }
  @media (max-width:640px){
    .wrap{ padding:18px 14px 46px; }
    .hero h1{ font-size:21px; }
    .search{ margin-left:0; width:100%; }
    .search input{ width:100%; }
    .grid{ grid-template-columns:repeat(auto-fill,minmax(150px,1fr)); gap:12px; }
    .nav-btn{ display:none; }
  }
</style>
</head>
<body>
<div class="wrap">

  <div class="hero">
    <h1>9月 <span>棉羽</span> Top200 · 同款跨区域聚类</h1>
    <p>数据来源：上传表格「9月棉羽top200.xlsx」（glo / eu / us 三个工作表，字段「首图url」）。以首图链接为款式唯一标识，把同一张首图在各区域的出现位置聚成一款，直接区分<b>多区域通用款</b>与<b>单区域独有款</b>；卡片上标注每个区域对应的表格行号，点击可放大查看。</p>
  </div>

  <div class="stats" id="stats"></div>

  <div class="insight">
    <h2><i></i>核心发现</h2>
    <ul id="insightList"></ul>
  </div>

  <div class="toolbar">
    <div class="tabs" id="tabs"></div>
    <div class="search">
      <input id="q" type="text" placeholder="输入行号 / 区域 / 链接关键词筛选">
      <button id="clearBtn" type="button">清空</button>
      <span class="hint" id="hint"></span>
    </div>
  </div>

  <div id="sections"></div>
  <div class="empty" id="empty">没有匹配的结果，换个关键词试试</div>

  <footer>
    <div>「同一张首图」视为同一款；行号指该款首图在对应工作表内的第 N 条记录（不含表头）。</div>
    <div>以上图案参考来源网络，实际开发请安全延改，避免侵权。</div>
  </footer>
</div>

<button class="back-top" id="backTop" title="回到顶部">↑</button>

<div class="lb" id="lb">
  <button class="nav-btn prev" id="prevBtn">‹</button>
  <button class="nav-btn next" id="nextBtn">›</button>
  <div class="lb-box">
    <div class="lb-head">
      <div class="t" id="lbTitle"></div>
      <button class="lb-close" id="lbClose">关闭 ✕</button>
    </div>
    <div class="lb-body">
      <img id="lbImg" alt="">
      <div class="lb-info">
        <span class="lab">覆盖区域</span><div id="lbCover"></div>
        <span class="lab">出现位置（区域 · 表格行号）</span>
        <ul class="occ-list" id="lbOcc"></ul>
        <span class="lab">全部出现条数</span><div id="lbRows"></div>
        <span class="lab">首图链接</span><code id="lbUrl"></code>
        <div style="margin-top:10px"><a id="lbOpen" href="#" target="_blank" rel="noopener">在新标签页打开原图 ↗</a></div>
      </div>
    </div>
  </div>
</div>

<script>
const DATA = /*__DATA__*/;
const LABEL = {glo:'glo 区', eu:'eu 区', us:'us 区'};

/* ---------- 头部统计 ---------- */
(function(){
  const c = DATA.cat_counts;
  const cards = [
    {k:'三区域通用款', v:c['3'], s:'三个区域都用同一张首图', hl:true},
    {k:'两区域重合款', v:c['2'], s:'在两个区域同时出现'},
    {k:'单区域独有款', v:c['1'], s:'只在一个区域出现'},
    {k:'去重款式总数', v:DATA.total_unique, s:'原始记录共 '+DATA.total_rows+' 条'}
  ];
  DATA.regions.forEach(r=>{
    cards.push({k:r.label+' 首图条数', v:r.count, s:'去重后 '+r.unique+' 款 · 区内重复 '+r.dup+' 次'});
  });
  document.getElementById('stats').innerHTML = cards.map(x=>
    '<div class="stat'+(x.hl?' hl':'')+'"><div class="k">'+x.k+'</div><div class="v">'+x.v+'</div><div class="s">'+x.s+'</div></div>'
  ).join('');
})();

/* ---------- 核心发现 ---------- */
(function(){
  document.getElementById('insightList').innerHTML = DATA.insights.map(t=>'<li>'+t+'</li>').join('');
})();

/* ---------- Tab 定义 ---------- */
const VIEWS = [
  {key:'all',  label:'全部款式', count:DATA.total_unique},
  {key:'c3',   label:'三区域通用', count:DATA.cat_counts['3']},
  {key:'c2',   label:'两区域重合', count:DATA.cat_counts['2']},
  {key:'c1',   label:'单区域独有', count:DATA.cat_counts['1']},
  {key:'rg',   label:'按区域查看', sep:true}
];
DATA.regions.forEach(r=> VIEWS.push({key:'reg:'+r.key, label:r.label, count:r.count, region:r.key}));

let current = 'all', keyword = '';
let flat = [];   // 当前视图下按顺序展平的条目（供灯箱翻页）

document.getElementById('tabs').innerHTML = VIEWS.map(v=>
  '<button class="tab'+(v.sep?' sep':'')+(v.region?' rg':'')+'"'+(v.sep?' disabled':'')+
  ' data-key="'+v.key+'">'+v.label+(v.sep?'':'<small>'+v.count+'</small>')+'</button>'
).join('');

document.getElementById('tabs').addEventListener('click', e=>{
  const btn = e.target.closest('.tab'); if(!btn || btn.disabled || btn.classList.contains('sep')) return;
  current = btn.dataset.key;
  document.getElementById('q').value=''; keyword='';
  render();
});

/* ---------- 数据切分 ---------- */
function groupsFor(viewKey){
  if(viewKey === 'all') return DATA.groups.slice();
  if(viewKey === 'c3')  return DATA.groups.filter(g=>g.n===3);
  if(viewKey === 'c2')  return DATA.groups.filter(g=>g.n===2);
  if(viewKey === 'c1')  return DATA.groups.filter(g=>g.n===1);
  return [];
}

function hit(item, kw){
  if(!kw) return true;
  if(item.hay.indexOf(kw) >= 0) return true;
  return false;
}

function groupHay(g){
  let s = g.u.toLowerCase() + ' ' + g.occ.map(o=> o[0] + ' ' + o[1].join(',')).join(' ');
  return s;
}

/* ---------- 渲染 ---------- */
function cardGroup(g, pos){
  const tags = [];
  if(g.n === 3) tags.push('<span class="tag">3 区域通用</span>');
  else if(g.n === 2) tags.push('<span class="tag t2">2 区域重合</span>');
  else tags.push('<span class="tag t1">仅 '+LABEL[g.occ[0][0]]+'</span>');
  if(g.inner > 0) tags.push('<span class="tag inner">区域内重复</span>');

  const chips = g.occ.map(o=>{
    const marks = o[1].map(i=>'#'+i).join(' ');
    return '<span class="chip '+o[0]+'">'+LABEL[o[0]]+' <em>'+marks+'</em></span>';
  }).join('');

  return '<div class="card c'+g.n+'" data-pos="'+pos+'">'
    + '<div class="thumb"><div class="ph"></div>'+tags.join('')
    +   '<img loading="lazy" src="'+g.u+'" alt="同款首图" referrerpolicy="no-referrer">'
    + '</div>'
    + '<div class="meta"><div class="chips">'+chips+'</div>'
    +   '<div class="counter"><span>覆盖 '+g.n+' 个区域</span><span>共 '+g.rows+' 条</span></div>'
    + '</div></div>';
}

function cardRegion(occ){
  // occ: {u, i, n, regs, dup}
  const tags = [];
  if(occ.n === 3) tags.push('<span class="tag">3 区域通用</span>');
  else if(occ.n === 2) tags.push('<span class="tag t2">2 区域重合</span>');
  else tags.push('<span class="tag t1">单区域独有</span>');
  if(occ.dup) tags.push('<span class="tag inner">本区域重复</span>');

  const chips = occ.others.map(r=>'<span class="chip '+r+'">'+LABEL[r]+'</span>').join('')
      + '<span class="chip">'+LABEL[occ.reg]+' <em>#'+occ.i+'</em></span>';

  return '<div class="card c'+occ.n+'" data-pos="'+occ.pos+'">'
    + '<div class="thumb"><div class="ph"></div>'+tags.join('')
    +   '<img loading="lazy" src="'+occ.u+'" alt="同款首图" referrerpolicy="no-referrer">'
    + '</div>'
    + '<div class="meta"><div class="chips">'+chips+'</div>'
    +   '<div class="counter"><span>覆盖 '+occ.n+' 个区域</span><span>'+LABEL[occ.reg]+' 第 '+occ.i+' 条</span></div>'
    + '</div></div>';
}

function render(){
  document.querySelectorAll('.tab').forEach(t=>t.classList.toggle('active', t.dataset.key===current));
  const kw = keyword.toLowerCase().trim();
  const host = document.getElementById('sections');
  let html = '', total = 0;
  flat = [];

  if(current.indexOf('reg:') === 0){
    const reg = current.slice(4);
    const occs = [];
    DATA.groups.forEach(g=>{
      const o = g.occ.filter(x=>x[0]===reg)[0];
      if(!o) return;
      occs.push({
        u:g.u, reg:reg, i:o[1][0], allRows:o[1], n:g.n, rows:g.rows,
        dup:o[1].length>1, others:g.occ.filter(x=>x[0]!==reg).map(x=>x[0]),
        occ:g.occ, hay:g.hay
      });
    });
    const list = occs.filter(o=>hit(o, kw)).map((o,idx)=>{
      o.pos = idx; flat.push(packOcc(o)); return cardRegion(o);
    });
    total = list.length;
    html = '<div class="sec"><div class="sec-head"><h3>'+LABEL[reg]+' 首图清单</h3>'
      + '<span class="note">共 <span class="n">'+occs.length+'</span> 条记录 · 按覆盖区域数降序排列，标签显示该款在其它区域的出现情况</span></div>'
      + '<div class="grid">'+list.join('')+'</div></div>';
  } else {
    const plans = current==='all'
      ? [['3','三区域通用款','三个区域都使用同一张首图，属于跨区域共识爆款'],
         ['2','两区域重合款','在两个区域同时出现，区域口径存在重叠'],
         ['1','单区域独有款','仅在一个区域出现，属于区域特色款']]
      : current==='c3'  ? [['3','三区域通用款','三个区域都使用同一张首图，属于跨区域共识爆款']]
      : current==='c2'  ? [['2','两区域重合款','在两个区域同时出现，区域口径存在重叠']]
      :                   [['1','单区域独有款','仅在一个区域出现，属于区域特色款']];

    plans.forEach(p=>{
      const gs = groupsFor('c'+p[0]).filter(g=>hit({hay:g.hay}, kw));
      if(gs.length === 0 && current !== 'all'){ /* 仍展示空状态 */ }
      const cards = gs.map(g=>{
        const pos = flat.length;
        flat.push(packGroup(g));
        return cardGroup(g, pos);
      });
      total += gs.length;
      if(gs.length === 0 && current==='all') return;
      html += '<div class="sec c'+p[0]+'"><div class="sec-head"><h3>'+p[1]+'</h3>'
        + '<span class="n">'+gs.length+' 款</span><span class="note">'+p[2]+'</span></div>'
        + (gs.length ? '<div class="grid">'+cards.join('')+'</div>'
                     : '<div class="empty" style="display:block">未找到匹配的款式</div>')
        + '</div>';
    });
  }

  host.innerHTML = html;
  document.getElementById('empty').style.display = (total===0 && current!=='all') ? 'block' : 'none';
  document.getElementById('hint').textContent = '当前显示 ' + total + ' 款';

  host.querySelectorAll('img').forEach(img=>{
    const done = ()=>{ img.classList.add('loaded'); };
    const fail = ()=>{ img.parentElement.classList.add('failed'); img.style.display='none'; };
    img.addEventListener('load', done);
    img.addEventListener('error', fail);
    if(img.complete){ img.naturalWidth ? done() : fail(); }
  });
}

function packGroup(g){
  return {kind:'group', u:g.u, n:g.n, rows:g.rows, occ:g.occ, hay:g.hay};
}
function packOcc(o){
  return {kind:'occ', u:o.u, n:o.n, rows:o.rows, occ:o.occ, reg:o.reg, i:o.i, allRows:o.allRows,
          dup:o.dup, others:o.others, hay:o.hay};
}

/* 预计算检索用的隐藏串 */
DATA.groups.forEach(g=>{ g.hay = groupHay(g); });

/* ---------- 灯箱 ---------- */
let lbPos = -1;
const lb = document.getElementById('lb');

function openLb(pos){
  if(pos<0 || pos>=flat.length) return;
  lbPos = pos;
  const it = flat[pos];
  const coverText = it.n===3 ? '三个区域通用' : (it.n===2 ? '两个区域重合' : '单区域独有');
  document.getElementById('lbTitle').innerHTML = '<span>覆盖 '+it.n+' 个区域</span> · '+coverText;
  document.getElementById('lbImg').src = it.u;
  document.getElementById('lbCover').innerHTML = (it.kind==='occ'
      ? '当前视图：'+LABEL[it.reg] : '') + '共覆盖 ' + it.n + ' 个区域，全表出现 ' + it.rows + ' 条';
  document.getElementById('lbOcc').innerHTML = it.occ.map(o=>{
    const rows = o[1].map(i=>'#'+i).join('、');
    const extra = o[1].length>1 ? '（本区域重复 '+o[1].length+' 次）' : '';
    return '<li><span class="rl '+o[0]+'">'+LABEL[o[0]]+'</span><span>第 '+rows+' 条'+extra+'</span></li>';
  }).join('');
  document.getElementById('lbRows').textContent = it.rows + ' 条';
  document.getElementById('lbUrl').textContent = it.u;
  document.getElementById('lbOpen').href = it.u;
  lb.classList.add('show');
}
function closeLb(){ lb.classList.remove('show'); document.getElementById('lbImg').src=''; lbPos=-1; }
document.getElementById('sections').addEventListener('click', e=>{
  const card = e.target.closest('.card'); if(!card) return;
  openLb(parseInt(card.dataset.pos,10));
});
document.getElementById('lbClose').addEventListener('click', closeLb);
lb.addEventListener('click', e=>{ if(e.target===lb) closeLb(); });
document.getElementById('prevBtn').addEventListener('click', ()=> openLb(lbPos-1));
document.getElementById('nextBtn').addEventListener('click', ()=> openLb(lbPos+1));
document.addEventListener('keydown', e=>{
  if(!lb.classList.contains('show')) return;
  if(e.key==='Escape') closeLb();
  if(e.key==='ArrowLeft') openLb(lbPos-1);
  if(e.key==='ArrowRight') openLb(lbPos+1);
});

/* ---------- 检索 ---------- */
document.getElementById('q').addEventListener('input', e=>{ keyword = e.target.value; render(); });
document.getElementById('clearBtn').addEventListener('click', ()=>{
  document.getElementById('q').value=''; keyword=''; render();
});

/* ---------- 回到顶部 ---------- */
const bt = document.getElementById('backTop');
window.addEventListener('scroll', ()=>{ bt.classList.toggle('show', window.scrollY>420); });
bt.addEventListener('click', ()=> window.scrollTo({top:0, behavior:'smooth'}));

render();
</script>
</body>
</html>
"""


if __name__ == "__main__":
    payload = build(load_data())
    with open(OUT, "w", encoding="utf-8") as f:
        f.write(render(payload))
    print("regions:", [(m["key"], m["count"], m["unique"], m["dup"]) for m in payload["regions"]])
    print("total_rows:", payload["total_rows"], "unique:", payload["total_unique"], "cat:", payload["cat_counts"])
    print("overlaps:", [(o["a"], o["b"], o["n"]) for o in payload["overlaps"]])
    print("out:", OUT, "%.1f KB" % (os.path.getsize(OUT) / 1024))