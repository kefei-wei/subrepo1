"""Standalone, easy-to-read HTML report of your email threads (opens in a browser).

Self-contained: no external fonts, scripts or images, so it works offline and
nothing is fetched or sent anywhere. All email-derived text is HTML-escaped.
"""
from __future__ import annotations

import datetime as dt
from html import escape

from digest import categorize

URGENCY_LABEL = {5: "Critical", 4: "High", 3: "This week", 2: "Low", 1: "None"}


def _parse_deadline(s: str) -> dt.datetime | None:
    for fmt in ("%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            d = dt.datetime.strptime(s.strip()[:16], fmt)
            return d if fmt.endswith("%M") else d.replace(hour=23, minute=59)
        except ValueError:
            continue
    return None


def _when(s: str) -> str:
    d = dt.datetime.strptime(s[:16], "%Y-%m-%d %H:%M")
    return d.strftime("%a %b %d, %I:%M %p").replace(" 0", " ")


def _deadline_text(d: dt.datetime, raw: str) -> str:
    if len(raw.strip()) <= 10:  # date only
        return d.strftime("%a %b %d").replace(" 0", " ") + ", end of day"
    return d.strftime("%a %b %d, %I:%M %p").replace(" 0", " ")


def _due_class(d: dt.datetime | None, now: dt.datetime) -> tuple[str, str]:
    if d is None:
        return "due-none", ""
    if d < now:
        return "due-overdue", "Overdue"
    if d.date() == now.date():
        return "due-today", "Today"
    if d - now <= dt.timedelta(hours=48):
        return "due-soon", "Next 48h"
    return "due-later", ""


def _card(t: dict, now: dt.datetime) -> str:
    a = t["analysis"]
    u = a["urgency"]
    meta = [f"Last from <b>{escape(t['last_sender'] or '?')}</b>", escape(_when(t["newest"]))]
    if t.get("folders"):
        meta.append(escape(t["folders"]))
    tags = []
    if t.get("vip"):
        tags.append('<span class="tag tag-vip">VIP</span>')
    if t.get("high_importance"):
        tags.append('<span class="tag">High importance</span>')
    if t.get("to_me"):
        tags.append('<span class="tag">To you</span>')
    items = ""
    if a["action_items"]:
        lis = []
        for it in a["action_items"]:
            d = _parse_deadline(it["deadline"]) if it["deadline"] else None
            cls, label = _due_class(d, now)
            due = ""
            if it["deadline"]:
                due = f'<span class="due {cls}">due {escape(it["deadline"])}{" · " + label if label else ""}</span>'
            by = f'<span class="by">from {escape(it["requested_by"])}</span>' if it["requested_by"] else ""
            lis.append(f'<li><span class="box"></span><span class="task">{escape(it["task"])}</span>{due}{by}</li>')
        items = f'<ul class="actions">{"".join(lis)}</ul>'
    reason = f'<div class="reason">Why: {escape(a["urgency_reason"])}</div>' if a["urgency_reason"] else ""
    return (
        f'<article class="card u{u}" data-u="{u}">'
        f'<div class="card-head"><span class="pill p{u}">U{u} · {URGENCY_LABEL[u]}</span>'
        f'<h3>{escape(t["topic"] or "(no subject)")}</h3>{"".join(tags)}</div>'
        f'<div class="meta">{" · ".join(meta)}</div>'
        f'<p class="summary">{escape(a["summary"])}</p>{items}{reason}</article>'
    )


def _section(key: str, title: str, hint: str, threads: list[dict], now: dt.datetime, collapsed=False) -> str:
    if not threads:
        return ""
    cards = "".join(_card(t, now) for t in threads)
    open_attr = "" if collapsed else " open"
    return (
        f'<details class="section sec-{key}" data-sec{open_attr}>'
        f'<summary><span class="sec-title">{title}</span><span class="count">{len(threads)}</span>'
        f'<span class="hint">{hint}</span></summary><div class="cards">{cards}</div></details>'
    )


def build_report(threads: list[dict], counts: list[tuple[str, int, int]], new_since: str,
                 now: dt.datetime, my_name: str = "") -> str:
    c = categorize(threads, new_since)
    open_threads = c["urgent"] + c["actions"] + c["still_open"]

    deadlines = []
    for t in open_threads:
        for it in t["analysis"]["action_items"]:
            d = _parse_deadline(it["deadline"]) if it["deadline"] else None
            deadlines.append((d, it, t))
    n_items = len(deadlines)
    dated = sorted((x for x in deadlines if x[0]), key=lambda x: x[0])
    due_48 = sum(1 for d, _, _ in dated if d - now <= dt.timedelta(hours=48))

    rows = []
    for d, it, t in dated:
        cls, label = _due_class(d, now)
        rows.append(
            f'<tr class="row-{cls}"><td class="when">{escape(_deadline_text(d, it["deadline"]))}'
            f'{"<br><span class=lbl>" + label + "</span>" if label else ""}</td>'
            f'<td><b>{escape(it["task"])}</b><div class="meta">{escape(t["topic"] or "")}'
            f'{" · from " + escape(it["requested_by"]) if it["requested_by"] else ""}</div></td></tr>'
        )
    undated = len(deadlines) - len(dated)
    deadline_html = ""
    if rows:
        deadline_html = (
            '<section class="panel"><h2>Deadlines</h2><table class="deadlines">' + "".join(rows) + "</table>"
            + (f'<p class="meta">{undated} more action item(s) have no stated deadline.</p>' if undated else "")
            + "</section>"
        )

    tiles = [
        ("Urgent", len(c["urgent"]), "t-red"),
        ("Action items", n_items, "t-blue"),
        ("Due within 48h", due_48, "t-orange"),
        ("Waiting on others", len(c["waiting"]), "t-gray"),
        ("FYI", len(c["fyi"]), "t-gray"),
    ]
    tiles_html = "".join(
        f'<div class="tile {cls}"><div class="num">{n}</div><div class="lbl">{label}</div></div>'
        for label, n, cls in tiles
    )

    sections = "".join([
        _section("urgent", "Needs attention now", "urgency 4–5", c["urgent"], now),
        _section("actions", "Your action items", "new activity", c["actions"], now),
        _section("open", "Still open from earlier", "no new activity, not done yet", c["still_open"], now),
        _section("waiting", "Waiting on others", "you're waiting for a reply", c["waiting"], now),
        _section("fyi", "FYI", "no action needed", c["fyi"], now, collapsed=True),
    ]) or '<p class="empty">Nothing needs your attention right now.</p>'

    counts_html = ""
    if counts:
        lis = "".join(
            f"<li><b>{escape(f)}</b>: {n} message(s)" + (f", {h} marked high importance" if h else "") + "</li>"
            for f, n, h in counts
        )
        counts_html = f'<section class="panel"><h2>Count-only folders</h2><ul class="plain">{lis}</ul></section>'

    since = _when(new_since)
    who = f" for {escape(my_name)}" if my_name else ""
    return f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Email report · {now:%a %b %d %I:%M %p}</title>
<style>{CSS}</style></head>
<body>
<header>
  <div><h1>Email report{who}</h1>
  <div class="sub">Generated {escape(now.strftime("%A %B %d, %I:%M %p").replace(" 0", " "))} ·
  "New" means activity since {escape(since)}</div></div>
  <div class="tools">
    <input id="q" type="search" placeholder="Search subject, person, task…" aria-label="Search">
    <div class="seg" role="group" aria-label="Minimum urgency">
      <button data-min="1" class="on">All</button><button data-min="3">U3+</button><button data-min="4">U4+</button>
    </div>
    <button id="toggle" class="ghost">Expand all</button>
  </div>
</header>
<main>
  <div class="tiles">{tiles_html}</div>
  <div class="layout">
    <div class="col-main">{sections}</div>
    <aside class="col-side">{deadline_html}{counts_html}
      <section class="panel legend"><h2>Urgency</h2><ul class="plain">
      <li><span class="pill p5">U5</span> within hours</li><li><span class="pill p4">U4</span> today / tomorrow</li>
      <li><span class="pill p3">U3</span> this week</li><li><span class="pill p2">U2</span> no time pressure</li></ul>
      <p class="meta">Summaries are AI-generated. Check the original email before acting.</p></section>
    </aside>
  </div>
</main>
<script>{JS}</script>
</body></html>"""


CSS = """
:root{--bg:#f5f6f8;--card:#fff;--text:#1d2330;--muted:#667085;--line:#e3e6eb;
--red:#c62828;--orange:#e67700;--yellow:#b08800;--blue:#1f6feb;--gray:#8a94a6;--chip:#eef1f5}
@media (prefers-color-scheme:dark){:root{--bg:#12151b;--card:#1b2029;--text:#e6e9ef;--muted:#9aa4b5;
--line:#2a313d;--chip:#262d39}}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--text);font:15px/1.5 "Segoe UI",system-ui,-apple-system,Arial,sans-serif}
header{position:sticky;top:0;z-index:5;display:flex;flex-wrap:wrap;gap:12px;align-items:center;justify-content:space-between;
padding:14px 28px;background:var(--card);border-bottom:1px solid var(--line)}
h1{margin:0;font-size:22px}
.sub{color:var(--muted);font-size:13px}
.tools{display:flex;gap:8px;align-items:center;flex-wrap:wrap}
#q{width:260px;padding:7px 10px;border:1px solid var(--line);border-radius:8px;background:var(--bg);color:var(--text);font:inherit}
.seg{display:inline-flex;border:1px solid var(--line);border-radius:8px;overflow:hidden}
button{font:inherit;font-size:13px;padding:6px 11px;border:0;background:var(--card);color:var(--text);cursor:pointer}
.seg button+button{border-left:1px solid var(--line)}
.seg button.on{background:var(--blue);color:#fff}
.ghost{border:1px solid var(--line);border-radius:8px}
main{max-width:1280px;margin:0 auto;padding:20px 28px 40px}
.tiles{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:12px;margin-bottom:20px}
.tile{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:14px 16px;border-top:4px solid var(--gray)}
.tile .num{font-size:30px;font-weight:700;line-height:1.1}
.tile .lbl{color:var(--muted);font-size:13px}
.t-red{border-top-color:var(--red)}.t-red .num{color:var(--red)}
.t-blue{border-top-color:var(--blue)}.t-orange{border-top-color:var(--orange)}
.layout{display:grid;grid-template-columns:minmax(0,1fr) 360px;gap:20px;align-items:start}
.section{margin-bottom:16px}
.section>summary{list-style:none;cursor:pointer;display:flex;align-items:baseline;gap:10px;padding:6px 2px;
border-bottom:2px solid var(--line);margin-bottom:10px}
.section>summary::-webkit-details-marker{display:none}
.section>summary::before{content:"▸";color:var(--muted);transition:transform .15s}
.section[open]>summary::before{transform:rotate(90deg)}
.sec-title{font-size:18px;font-weight:650}
.count{background:var(--chip);border-radius:10px;padding:0 8px;font-size:13px;font-weight:600}
.hint{color:var(--muted);font-size:13px}
.sec-urgent .sec-title{color:var(--red)}
.cards{display:grid;gap:10px}
.card{background:var(--card);border:1px solid var(--line);border-left:5px solid var(--gray);border-radius:10px;padding:12px 16px}
.card.u5{border-left-color:var(--red)}.card.u4{border-left-color:var(--orange)}.card.u3{border-left-color:var(--yellow)}
.card-head{display:flex;flex-wrap:wrap;align-items:center;gap:8px}
.card h3{margin:0;font-size:16px;flex:1 1 300px}
.pill{display:inline-block;font-size:12px;font-weight:600;color:#fff;border-radius:6px;padding:1px 8px;white-space:nowrap;background:var(--gray)}
.p5{background:var(--red)}.p4{background:var(--orange)}.p3{background:var(--yellow)}
.tag{font-size:11px;background:var(--chip);border-radius:6px;padding:1px 7px;color:var(--muted)}
.tag-vip{background:#fde7c8;color:#8a4b00}
.meta{color:var(--muted);font-size:13px}
.summary{margin:6px 0 4px}
.actions{list-style:none;margin:6px 0 0;padding:0}
.actions li{display:flex;flex-wrap:wrap;align-items:baseline;gap:8px;padding:4px 0;border-top:1px dashed var(--line)}
.box{width:12px;height:12px;border:2px solid var(--blue);border-radius:3px;flex:none;position:relative;top:1px}
.task{font-weight:600}
.by{color:var(--muted);font-size:13px}
.due{font-size:12px;font-weight:600;border-radius:6px;padding:0 7px;background:var(--chip)}
.due-overdue{background:var(--red);color:#fff}.due-today{background:var(--orange);color:#fff}.due-soon{background:#ffe8a3;color:#5c4400}
.reason{color:var(--muted);font-size:12px;margin-top:6px}
.panel{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:14px 16px;margin-bottom:16px}
.panel h2{font-size:15px;margin:0 0 8px}
.deadlines{width:100%;border-collapse:collapse;font-size:14px}
.deadlines td{padding:7px 4px;border-top:1px solid var(--line);vertical-align:top}
.deadlines .when{white-space:nowrap;width:1%;padding-right:10px;font-size:13px}
.deadlines .lbl{font-size:11px;font-weight:700;text-transform:uppercase}
tr.row-due-overdue .when{color:var(--red)}tr.row-due-today .when{color:var(--orange)}
.plain{list-style:none;padding:0;margin:0}.plain li{padding:3px 0}
.legend .pill{min-width:34px;text-align:center;margin-right:6px}
.empty{font-size:16px;color:var(--muted);padding:30px;text-align:center;background:var(--card);border-radius:12px}
.hidden{display:none!important}
@media (max-width:960px){.layout{grid-template-columns:1fr}.tiles{grid-template-columns:repeat(2,1fr)}#q{width:100%}}
@media print{header{position:static}.tools{display:none}.section{break-inside:avoid}details>*{display:block}
body{background:#fff}.card,.panel,.tile{break-inside:avoid}}
"""

JS = """
(function(){
  var q=document.getElementById('q'), min=1;
  function apply(){
    var t=(q.value||'').toLowerCase();
    document.querySelectorAll('.card').forEach(function(c){
      var ok=c.textContent.toLowerCase().indexOf(t)>=0 && (+c.dataset.u)>=min;
      c.classList.toggle('hidden',!ok);
    });
    document.querySelectorAll('[data-sec]').forEach(function(s){
      var vis=s.querySelectorAll('.card:not(.hidden)').length;
      s.classList.toggle('hidden',vis===0);
      if(t||min>1){ if(vis) s.open=true; }
    });
  }
  q.addEventListener('input',apply);
  document.querySelectorAll('[data-min]').forEach(function(b){
    b.addEventListener('click',function(){
      document.querySelectorAll('[data-min]').forEach(function(x){x.classList.remove('on')});
      b.classList.add('on'); min=+b.dataset.min; apply();
    });
  });
  var tg=document.getElementById('toggle');
  tg.addEventListener('click',function(){
    var all=document.querySelectorAll('[data-sec]'), anyClosed=[].some.call(all,function(s){return !s.open});
    all.forEach(function(s){s.open=anyClosed}); tg.textContent=anyClosed?'Collapse all':'Expand all';
  });
  window.addEventListener('beforeprint',function(){document.querySelectorAll('[data-sec]').forEach(function(s){s.open=true})});
})();
"""
