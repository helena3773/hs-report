"""data/YYYY-MM-DD.json → 단일 HTML 리포트. PPTX와 같은 HS Report 디자인(A4 세로, 남색, Pretendard)을 따릅니다.

외부 의존은 Pretendard 웹폰트 CSS 하나뿐이고, 차트는 인라인 SVG라 파일 하나로 열립니다.
"""
from __future__ import annotations

import html
import math
import re
from datetime import date

WEEKDAYS = "월화수목금토일"
FONT_CSS = "https://cdn.jsdelivr.net/gh/orioncactus/pretendard@v1.3.9/dist/web/static/pretendard.min.css"

CSS = """
:root{--navy:#002060;--navy-mid:#4A6EB0;--navy-tint:#DCE3F0;--text:#1A1A19;--muted:#555555;
--panel:#F2F2F2;--rule:#D9D9D9;--gray:#7F7F7F;--grid:#E6E6E6}
*{box-sizing:border-box;margin:0;padding:0}
html{background:#e9ebef}
body{font-family:Pretendard,"Pretendard Variable",-apple-system,"Apple SD Gothic Neo","Malgun Gothic",sans-serif;
color:var(--text);-webkit-font-smoothing:antialiased;padding:24px 0}
a{color:inherit;text-decoration:none}
a:hover{text-decoration:underline}
.page{width:8.27in;height:11.69in;margin:0 auto 24px;background:#fff;position:relative;overflow:hidden;
box-shadow:0 2px 12px rgba(0,0,0,.12)}
.content{padding:0.30in 0.35in 0}
.pg-head{display:flex;justify-content:space-between;align-items:flex-end;height:0.45in;
border-bottom:0.75pt solid var(--navy);width:7.27in;padding-bottom:4pt}
.pg-head .section{font-size:19pt;font-weight:700}
.pgnum{position:absolute;right:0.30in;top:0.62in;font-size:9pt;color:var(--muted)}
.headline{margin-top:0.20in;font-size:15.5pt;font-weight:700;color:var(--navy);text-align:center;line-height:1.35}
.sub{margin-top:3pt;font-size:9.5pt;color:var(--muted);text-align:center}
.footer{position:absolute;left:0.35in;right:0.30in;bottom:0.22in;border-top:0.75pt solid var(--navy);
padding-top:5pt;text-align:right;font-size:9pt;color:var(--navy)}
.caption{font-size:10pt;color:var(--navy);border-bottom:0.75pt solid var(--navy);padding-bottom:4pt;
margin:12pt 0 7pt}
.em{font-weight:700;text-decoration:underline;text-underline-offset:2px}
.kpis{display:grid;grid-template-columns:repeat(3,1fr);gap:0.10in}
.kpi{background:var(--panel);height:1.12in;padding:0.10in 0.12in;display:flex;flex-direction:column;justify-content:space-between}
.kpi .l{font-size:9pt;font-weight:700;color:var(--muted)}
.kpi .v{font-size:22pt;font-weight:700;color:var(--navy);line-height:1.1}
.kpi .n{font-size:8.5pt;color:var(--muted)}
.row{display:grid;grid-template-columns:1.35in 1fr;column-gap:0.15in;margin-bottom:9pt}
.row .lab{font-size:10.5pt;font-weight:700;text-align:center;line-height:1.25}
.row .body{font-size:10.3pt;line-height:1.3;text-align:justify}
table{width:100%;border-collapse:collapse;font-size:9.2pt}
table.sm{font-size:8.8pt}
th{background:var(--navy);color:#fff;font-weight:700;text-align:left;padding:5pt 4pt;height:0.32in}
td{padding:4pt 4pt;border-bottom:0.75pt solid var(--rule);line-height:1.3;vertical-align:middle}
td:first-child{font-weight:700}
.r{text-align:right}.c{text-align:center}
td a{text-decoration:none}td a:hover{text-decoration:underline}
.two{display:grid;grid-template-columns:1fr 1fr;column-gap:0.30in}
.source{font-size:7.5pt;color:var(--muted);line-height:1.35;margin-top:5pt}
.nodes{display:flex;align-items:stretch}
.node{flex:1;min-width:0}
.node .h{border-top:1pt solid var(--navy);border-bottom:0.75pt solid var(--navy);height:0.33in;display:flex;
align-items:center;justify-content:center;color:var(--navy);font-weight:700;font-size:10pt;text-align:center}
.node .b{background:var(--panel);margin-top:3pt;display:flex;align-items:center;justify-content:center;
text-align:center;font-size:9.4pt;line-height:1.25;padding:0 6pt}
.gap{width:0.12in;flex:none}
.arrow{width:0.30in;flex:none;display:flex;align-items:flex-end;justify-content:center;padding-bottom:0.13in}
.arrow svg{width:0.16in;height:0.30in}
.bottomline{background:var(--navy);color:#fff;padding:0.15in 0.25in 0.17in;margin-top:10pt}
.bottomline h4{font-size:12pt;margin-bottom:6pt}
.bottomline p{font-size:10pt;line-height:1.35;text-align:justify}
svg text{font-family:inherit}
/* cover */
.cover{display:grid;grid-template-columns:2.52in 5.10in;column-gap:0.22in;padding-left:0.18in}
.panel-top{background:var(--navy);color:#fff;height:2.72in;padding:0.43in 0.18in 0.2in;display:flex;
flex-direction:column;justify-content:space-between}
.kicker{font-size:9.5pt;font-weight:700}
.brand{font-size:17pt;font-weight:700;margin-top:3pt}
.cdate{font-size:12.5pt;font-weight:700}
.panel{background:var(--panel);height:8.97in;padding-top:0.20in}
.keyword{border-top:0.75pt solid var(--navy);border-bottom:0.75pt solid var(--navy);height:0.75in;display:flex;
align-items:center;justify-content:center;font-size:22pt;font-weight:700;color:var(--navy)}
.csub{text-align:center;font-size:12pt;margin-top:0.14in}
.tagline{text-align:center;font-size:10.5pt;line-height:1.25;margin:0.12in 0.12in 0}
.snap{margin-top:0.24in}
.snap .t{background:var(--navy);color:#fff;font-weight:700;font-size:10pt;height:0.25in;display:flex;
align-items:center;padding-left:0.10in}
.snap .kv{display:flex;justify-content:space-between;font-size:8.8pt;padding:0 0.10in;height:0.33in;align-items:center}
.snap .kv b{font-weight:700}
.snap .end{border-bottom:0.5pt solid var(--rule);margin-top:2pt}
.right{padding-top:0.08in}
.ctitle{font-size:26pt;font-weight:700;height:0.70in;display:flex;align-items:flex-end}
.csubtitle{font-size:13pt;font-weight:700;padding:6pt 0 8pt;border-bottom:0.75pt solid var(--navy)}
.lead{font-size:10.5pt;line-height:1.35;text-align:justify;margin-top:0.16in}
.lead p{margin-bottom:8pt}
.lead .tag{font-weight:700}
.chead{font-size:11pt;font-weight:700;border-bottom:0.75pt solid var(--navy);padding-bottom:4pt;margin:12pt 0 8pt}
.note{font-size:7.5pt;color:var(--muted);border-top:0.5pt solid var(--rule);padding-top:3pt;margin-top:2pt}
.srclist{font-size:8.6pt;line-height:1.45;columns:1;padding-left:1.1em}
.srclist li{margin-bottom:2pt}
@media print{html{background:#fff}body{padding:0}.page{margin:0;box-shadow:none;page-break-after:always}}
@page{size:A4;margin:0}
"""


def esc(text) -> str:
    return html.escape(str(text))


def rich(text: str, underline: bool = True) -> str:
    """**강조** → 굵게(+밑줄). 줄바꿈은 <br>."""
    out = esc(text).replace("\n", "<br>")
    cls = "em" if underline else ""
    return re.sub(r"\*\*(.+?)\*\*", lambda m: f'<b class="{cls}">{m.group(1)}</b>' if cls else f"<b>{m.group(1)}</b>", out)


def link(text: str, url: str | None, underline=False) -> str:
    body = rich(text, underline)
    return f'<a href="{esc(url)}" target="_blank" rel="noopener">{body}</a>' if url else body


# ── SVG 차트 ───────────────────────────────────────────────────────────

def _axis(values):
    low, high = min(values + [0]), max(values + [0])
    span = (high - low) or 1
    unit = 0.5 if span <= 3 else 1.0 if span <= 8 else float(math.ceil(span / 6))
    lo = math.floor((low - span * 0.3) / unit) * unit if low < 0 else 0
    hi = math.ceil((high + span * 0.18) / unit) * unit if high > 0 else 0
    ticks, t = [], lo
    while t <= hi + 1e-9:
        ticks.append(round(t, 6))
        t += unit
    return lo, hi, ticks


def _num(value, fmt):
    if fmt == "pct":
        return f"{value:+.2f}"
    return f"{value:+,.0f}" if value else "0"


def bar_chart(categories, values, w_in, h_in, horizontal=False, fmt="pct") -> str:
    W, H = w_in * 96, h_in * 96
    lo, hi, ticks = _axis(values)
    parts = [f'<svg viewBox="0 0 {W:.0f} {H:.0f}" style="width:100%;display:block" role="img">']
    if horizontal:
        left, right, top, bottom = 92, 16, 18, 6
        pw, ph = W - left - right, H - top - bottom
        x = lambda v: left + (v - lo) / (hi - lo) * pw
        for t in ticks:
            parts.append(f'<line x1="{x(t):.1f}" y1="{top}" x2="{x(t):.1f}" y2="{top+ph:.1f}" stroke="var(--grid)" stroke-width="0.8"/>'
                         f'<text x="{x(t):.1f}" y="{top-6}" font-size="9.5" fill="var(--muted)" text-anchor="middle">{t:+.2f}</text>')
        slot = ph / len(values)
        parts.append(f'<line x1="{x(0):.1f}" y1="{top}" x2="{x(0):.1f}" y2="{top+ph:.1f}" stroke="#BFBFBF" stroke-width="1"/>')
        for i, (c, v) in enumerate(zip(categories, values)):
            cy, bh = top + slot * i + slot * 0.2, slot * 0.6
            x0, x1 = sorted((x(0), x(v)))
            color = "var(--navy)" if v >= 0 else "var(--gray)"
            anchor, lx = ("start", x1 + 4) if v >= 0 else ("end", x0 - 4)
            parts.append(f'<text x="{left-8}" y="{cy+bh/2+3.5:.1f}" font-size="10" fill="var(--muted)" text-anchor="end">{esc(c)}</text>'
                         f'<rect x="{x0:.1f}" y="{cy:.1f}" width="{max(x1-x0,0.5):.1f}" height="{bh:.1f}" fill="{color}"/>'
                         f'<text x="{lx:.1f}" y="{cy+bh/2+3.5:.1f}" font-size="10" fill="var(--text)" text-anchor="{anchor}">{_num(v, fmt)}</text>')
    else:
        left, right, top, bottom = 40, 8, 10, 24
        pw, ph = W - left - right, H - top - bottom
        y = lambda v: top + (hi - v) / (hi - lo) * ph
        for t in ticks:
            parts.append(f'<line x1="{left}" y1="{y(t):.1f}" x2="{left+pw:.1f}" y2="{y(t):.1f}" stroke="var(--grid)" stroke-width="0.8"/>'
                         f'<text x="{left-6}" y="{y(t)+3.5:.1f}" font-size="9.5" fill="var(--muted)" text-anchor="end">{t:+.2f}</text>')
        parts.append(f'<line x1="{left}" y1="{y(0):.1f}" x2="{left+pw:.1f}" y2="{y(0):.1f}" stroke="#BFBFBF" stroke-width="1"/>')
        slot = pw / len(values)
        for i, (c, v) in enumerate(zip(categories, values)):
            bx, bw = left + slot * i + slot * 0.21, slot * 0.58
            y0, y1 = sorted((y(0), y(v)))
            color = "var(--navy)" if v >= 0 else "var(--gray)"
            ly = y1 - 5 if v < 0 else y0 - 5
            if v < 0:
                ly = y1 + 13
            parts.append(f'<rect x="{bx:.1f}" y="{y0:.1f}" width="{bw:.1f}" height="{max(y1-y0,0.5):.1f}" fill="{color}"/>'
                         f'<text x="{bx+bw/2:.1f}" y="{ly:.1f}" font-size="10" fill="var(--text)" text-anchor="middle">{_num(v, fmt)}</text>'
                         f'<text x="{bx+bw/2:.1f}" y="{H-8:.1f}" font-size="10" fill="var(--muted)" text-anchor="middle">{esc(c)}</text>')
    return "".join(parts) + "</svg>"


def clustered_chart(categories, series: dict, w_in, h_in) -> str:
    W, H = w_in * 96, h_in * 96
    every = [v for vals in series.values() for v in vals]
    low, high = min(every + [0]), max(every + [0])
    span = (high - low) or 1
    raw = span / 5
    mag = 10 ** math.floor(math.log10(raw))
    unit = next(m * mag for m in (1, 2, 2.5, 5, 10) if m * mag >= raw)
    lo = math.floor((low - span * 0.08) / unit) * unit
    hi = math.ceil((high + span * 0.12) / unit) * unit
    left, right, top, bottom = 52, 8, 26, 24
    pw, ph = W - left - right, H - top - bottom
    y = lambda v: top + (hi - v) / (hi - lo) * ph
    colors = ["var(--navy)", "var(--navy-mid)", "var(--gray)"]
    parts = [f'<svg viewBox="0 0 {W:.0f} {H:.0f}" style="width:100%;display:block" role="img">']
    lx = W / 2 - 60 * len(series) / 2
    for k, name in enumerate(series):
        parts.append(f'<rect x="{lx + k*70:.1f}" y="6" width="9" height="9" fill="{colors[k]}"/>'
                     f'<text x="{lx + k*70 + 13:.1f}" y="14.5" font-size="10" fill="var(--muted)">{esc(name)}</text>')
    t = lo
    while t <= hi + 1e-9:
        parts.append(f'<line x1="{left}" y1="{y(t):.1f}" x2="{left+pw:.1f}" y2="{y(t):.1f}" stroke="var(--grid)" stroke-width="0.8"/>'
                     f'<text x="{left-6}" y="{y(t)+3.5:.1f}" font-size="9.5" fill="var(--muted)" text-anchor="end">{t:+,.0f}</text>')
        t += unit
    parts.append(f'<line x1="{left}" y1="{y(0):.1f}" x2="{left+pw:.1f}" y2="{y(0):.1f}" stroke="#BFBFBF" stroke-width="1"/>')
    slot = pw / len(categories)
    n = len(series)
    for i, c in enumerate(categories):
        group_w = slot * 0.7
        bw = group_w / n
        for k, vals in enumerate(series.values()):
            v = vals[i]
            bx = left + slot * i + slot * 0.15 + k * bw
            y0, y1 = sorted((y(0), y(v)))
            ly = y0 - 4 if v >= 0 else y1 + 12
            parts.append(f'<rect x="{bx+1:.1f}" y="{y0:.1f}" width="{bw-2:.1f}" height="{max(y1-y0,0.5):.1f}" fill="{colors[k]}"/>'
                         f'<text x="{bx+bw/2:.1f}" y="{ly:.1f}" font-size="9" fill="var(--text)" text-anchor="middle">{_num(v, "int")}</text>')
        parts.append(f'<text x="{left + slot*i + slot/2:.1f}" y="{H-7:.1f}" font-size="10" fill="var(--muted)" text-anchor="middle">{esc(c)}</text>')
    return "".join(parts) + "</svg>"


# ── 구성 요소 ──────────────────────────────────────────────────────────

ARROW = ('<div class="arrow"><svg viewBox="0 0 16 30"><path d="M3 2 L13 15 L3 28 L7 28 L16 15 L7 2 Z" '
         'fill="var(--navy)"/></svg></div>')


def caption(text):
    return f'<div class="caption">{esc(text)}</div>'


def source(text):
    return f'<div class="source">{esc(text)}</div>'


def rows(items):
    return "".join(f'<div class="row"><div class="lab">{rich(r["label"], False)}</div>'
                   f'<div class="body">{rich(r["body"])}</div></div>' for r in items)


def table(header, body_rows, widths, aligns=None, small=False):
    aligns = aligns or ["l"] * len(header)
    cls = {"l": "", "r": ' class="r"', "c": ' class="c"'}
    cols = "".join(f'<col style="width:{w}%">' for w in widths)
    head = "".join(f"<th{cls[a]}>{esc(h)}</th>" for h, a in zip(header, aligns))
    trs = "".join("<tr>" + "".join(f"<td{cls[a]}>{cell}</td>" for cell, a in zip(r, aligns)) + "</tr>"
                  for r in body_rows)
    return f'<table class="{"sm" if small else ""}"><colgroup>{cols}</colgroup><thead><tr>{head}</tr></thead><tbody>{trs}</tbody></table>'


def nodes(items, body_h=0.72, arrows=False, size=9.4):
    parts = []
    for i, item in enumerate(items):
        if i:
            parts.append(ARROW if arrows else '<div class="gap"></div>')
        parts.append(f'<div class="node"><div class="h">{rich(item["head"], False)}</div>'
                     f'<div class="b" style="height:{body_h}in;font-size:{size}pt">{rich(item["text"], False)}</div></div>')
    return f'<div class="nodes">{"".join(parts)}</div>'


def content_page(number, section, headline, sub, inner):
    return (f'<section class="page content"><div class="pg-head"><div class="section">{esc(section)}</div></div>'
            f'<div class="pgnum">{number}</div><h2 class="headline">{rich(headline, False)}</h2>'
            f'<p class="sub">{esc(sub)}</p>{inner}<div class="footer">HS Report</div></section>')


def pct(v):
    return f"{v:+.2f}%"


# ── 페이지 ─────────────────────────────────────────────────────────────

def cover(d):
    day = date.fromisoformat(d["date"])
    c = d["cover"]

    def snap(title, items):
        kv = "".join(f'<div class="kv"><span>{esc(k)}</span><b>{esc(v)}</b></div>' for k, v in items)
        return f'<div class="snap"><div class="t">{esc(title)}</div>{kv}<div class="end"></div></div>'

    lead = [f"<p>{rich(c['lead'], False)}</p>"]
    for m in c["messages"]:
        lead.append(f'<p><span class="tag">{esc(m["tag"])}</span>&nbsp; {esc(m["title"])}<br>{rich(m["body"], False)}</p>')
    moves = c["asset_moves"]
    return f"""<section class="page"><div class="cover">
<div><div class="panel-top"><div><div class="kicker">DAILY · {day.month}월 {day.day}일({WEEKDAYS[day.weekday()]})</div>
<div class="brand">HS Report</div></div><div class="cdate">{day:%Y. %m. %d}</div></div>
<div class="panel"><div class="keyword">{esc(c["keyword"])}</div><div class="csub">{esc(c["sub"])}</div>
<div class="tagline">{rich(c["tagline"], False)}</div>
{snap("Korea Snapshot", [(x["name"], x["value"]) for x in c["korea_snapshot"]])}
{snap("Global Snapshot", [(x["name"], x["value"]) for x in c["global_snapshot"]])}
{snap("Coverage", [("정보 마감", d["cutoff_kst"][5:].replace("-", ".")), ("작성", d["generated_at_kst"][5:].replace("-", "."))])}
</div></div>
<div class="right"><div class="ctitle">{day.month}월 {day.day}일 시장 동향</div>
<div class="csubtitle">경제 · 금융시장 일간 리포트 | Daily Market Report</div>
<div class="lead" style="height:5.25in">{"".join(lead)}</div>
<div class="chead">Transmission Chain</div>{nodes(c["chain"], body_h=0.55, arrows=True, size=9)}
<div class="chead">Daily Asset Moves</div>
{bar_chart([x["name"] for x in moves], [x["change_pct"] for x in moves], 5.1, 2.05, horizontal=True)}
<div class="note">주: 전일 종가 대비 등락률(%). 관측일이 다른 지표는 본문 표에 날짜를 표기.</div>
</div></div></section>"""


def summary(d):
    s = d["summary"]
    kpis = "".join(f'<div class="kpi"><div class="l">{esc(k["label"])}</div><div class="v">{esc(k["value"])}</div>'
                   f'<div class="n">{esc(k.get("note", ""))}</div></div>' for k in d["kpis"])
    inner = (caption("자료 1. 오늘의 핵심 지표") + f'<div class="kpis">{kpis}</div>'
             + caption("자료 2. 3대 핵심 메시지")
             + rows([{"label": f"{m['tag']}\n{m['title']}", "body": m["body"]} for m in d["cover"]["messages"]])
             + caption("자료 3. 오늘의 키워드와 시장 함의")
             + table(["키워드", "오늘 확인된 사실", "시장 함의"],
                     [[esc(k["keyword"]), rich(k["fact"], False), esc(k["implication"])] for k in s["keywords"]],
                     [25, 51, 24]))
    return content_page(2, "오늘의 요약", s["headline"], "핵심 지표 · 3대 메시지 · 키워드", inner)


def global_market(d):
    g = d["global"]
    left = (caption(f"자료 1. 美 주요 지수 등락률 ({g['index_date']}, %)")
            + bar_chart([x["name"] for x in g["indices"]], [x["change_pct"] for x in g["indices"]], 3.66, 2.45))
    right = (caption("자료 2. 금리 · 환율 · 원자재")
             + table(["지표", "수준", "변화"], [[esc(r["name"]), esc(r["value"]), esc(r["change"])] for r in g["rates_fx"]],
                     [41, 30, 29], ["l", "r", "r"]))
    inner = rows(g["analysis"]) + f'<div class="two"><div>{left}</div><div>{right}</div></div>' + source(g["source"])
    if g.get("watch"):
        inner += caption("자료 3. 해외 주요 종목") + nodes(g["watch"], body_h=0.80)
    return content_page(3, "해외 시장", g["headline"], g["sub"], inner)


def korea_market(d):
    k = d["korea"]
    flows = k["flows"]
    left = (caption(f"자료 2. 투자자별 순매수 ({flows['unit']})")
            + clustered_chart(["개인", "외국인", "기관"],
                              {m["market"]: [m["individual"], m["foreign"], m["institution"]] for m in flows["markets"]},
                              3.66, 2.5))
    right = (caption("자료 3. 주요 등락 종목")
             + table(["종목", "등락률", "배경"], [[esc(m["name"]), pct(m["change_pct"]), esc(m["reason"])] for m in k["movers"]],
                     [29, 21, 50], ["l", "r", "l"], small=True))
    inner = (caption(f"자료 1. 국내 증시 마감 ({k['date']})")
             + table(["지수", "종가", "등락률", "주요 요인"],
                     [[esc(r["name"]), f"{r['close']:,.2f}", pct(r["change_pct"]), esc(r["driver"])] for r in k["indices"]],
                     [14, 15, 12, 59], ["l", "r", "r", "l"])
             + f'<div class="two" style="margin-top:4pt"><div>{left}</div><div>{right}</div></div>'
             + source(k["source"]) + '<div style="height:10pt"></div>' + rows(k["analysis"]))
    return content_page(4, "국내 시장 · 수급", k["headline"], k["sub"], inner)


def news(d):
    n = d["news"]
    body = [[esc(i["category"]), f'{link("**" + i["title"] + "**", i["url"])} — {esc(i["summary"])}', esc(i["source"])]
            for i in n["items"]]
    inner = (caption("자료 1. 오늘의 주요 뉴스") + table(["분야", "핵심 내용", "출처"], body, [13, 71, 16])
             + source("제목을 누르면 기사 원문이 열립니다.")
             + caption("자료 2. 뉴스가 시장에 주는 함의") + rows(n["analysis"]))
    return content_page(5, "주요 뉴스", n["headline"], n["sub"], inner)


def disclosures(d):
    x = d["dart"]
    body = [[esc(f["time"]), esc(f["company"]), link(f["title"], f["url"]), esc(f["point"])] for f in x["filings"]]
    inner = (caption(f"자료 1. 주요 공시 ({x['date']} 접수)")
             + table(["시각", "회사", "공시", "핵심 내용"], body, [8, 17, 29, 46], ["c", "l", "l", "l"], small=True)
             + source(x["source"].replace("원문 링크는 같은 날짜 Markdown 요약에 있음.", "공시명을 누르면 DART 원문이 열립니다."))
             + caption("자료 2. 공시 해석") + rows(x["analysis"]))
    return content_page(6, "DART 공시", x["headline"], x["sub"], inner)


def outlook(d):
    o = d["outlook"]
    inner = (caption("자료 1. 핵심 일정 (한국 시간)")
             + nodes([{"head": t["date"], "text": t["event"]} for t in o["timeline"]], body_h=0.70, size=9)
             + caption("자료 2. 향후 경제 일정")
             + table(["일시(KST)", "국가", "이벤트", "체크 포인트"],
                     [[esc(e["when"]), esc(e["country"]), esc(e["event"]), esc(e["note"])] for e in o["events"]],
                     [15, 8, 36, 41], ["l", "c", "l", "l"], small=True)
             + source(o["source"])
             + caption("자료 3. 내일의 체크포인트") + nodes(o["checkpoints"], body_h=0.80, size=9)
             + f'<div class="bottomline"><h4>Bottom Line</h4><p>{rich(o["bottom_line"])}</p></div>')
    return content_page(7, "일정 · 전망", o["headline"], o["sub"], inner)


def sources_page(d):
    items = "".join(f'<li>{link(s["title"], s["url"])}</li>' for s in d["sources"])
    inner = (caption("자료. 이 리포트에 사용한 출처") + f'<ol class="srclist">{items}</ol>'
             + source("리포트는 공개 보도와 공시를 정리한 참고 자료이며 투자 권유가 아닙니다. 수치는 각 출처 기준입니다."))
    return content_page(8, "출처", "출처와 원문 링크", f"정보 마감 {d['cutoff_kst']} KST · 작성 {d['generated_at_kst']} KST", inner)


def render(d: dict) -> str:
    day = date.fromisoformat(d["date"])
    pages = "".join(page(d) for page in (cover, summary, global_market, korea_market, news, disclosures, outlook,
                                          sources_page))
    title = f"HS Report Daily · {day:%Y-%m-%d}({WEEKDAYS[day.weekday()]})"
    desc = esc(re.sub(r"\*\*", "", d["cover"]["lead"]))
    return f"""<!DOCTYPE html>
<html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>{esc(title)}</title><meta name="description" content="{desc}">
<link rel="stylesheet" href="{FONT_CSS}"><style>{CSS}</style></head>
<body>{pages}</body></html>
"""
