"""data/YYYY-MM-DD.json → reports/YYYY/MM/YYYY-MM-DD_HS_Daily.html (+ 같은 이름의 .pptx, .md 요약).

사용법: python -m hsreport.build data/2026-12-01.json
"""
from __future__ import annotations

import argparse
import json
import sys
from datetime import date
from pathlib import Path

from pptx import Presentation
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

from hsreport import components as ui
from hsreport import html as html_report
from hsreport.schema import validate

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "templates" / "hs_template.pptx"
WEEKDAYS = "월화수목금토일"


def pct(value) -> str:
    return f"{value:+.2f}%"


def fmt_flow(value) -> str:
    return f"{value:+,.0f}"


def content_slide(prs, section, headline, sub):
    slide = prs.slides.add_slide(prs.slide_layouts.get_by_name("CONTENT"))
    ui.header(slide, section, headline, sub)
    return slide


# ── 1. 표지 ────────────────────────────────────────────────────────────

def cover(prs, d):
    slide = prs.slides.add_slide(prs.slide_layouts.get_by_name("COVER"))
    day = date.fromisoformat(d["date"])
    c = d["cover"]
    ui.rect(slide, 0.18, 0, 2.52, 2.72, color=ui.ACCENT, prefix="cover-panel-top")
    ui.rect(slide, 0.18, 2.72, 2.52, 8.72, color=ui.PANEL, prefix="cover-panel")
    ui.textbox(slide, 0.36, 0.43, 2.10, 0.62, [f"DAILY · {day.month}월 {day.day}일({WEEKDAYS[day.weekday()]})", "**HS Report**"],
               size=9.5, color=ui.WHITE, bold=True, spacing=1.2, prefix="cover-kicker")
    slide.shapes[-1].text_frame.paragraphs[1].runs[0].font.size = ui.Pt(17)
    ui.textbox(slide, 0.36, 2.16, 2.10, 0.36, f"{day:%Y. %m. %d}", size=12.5, color=ui.WHITE, bold=True,
               anchor=MSO_ANCHOR.MIDDLE, prefix="cover-date")
    ui.rule(slide, 0.18, 2.95, 2.52)
    ui.textbox(slide, 0.18, 3.02, 2.52, 0.62, c["keyword"], size=22, color=ui.ACCENT, bold=True,
               align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, prefix="cover-keyword")
    ui.rule(slide, 0.18, 3.70, 2.52)
    ui.textbox(slide, 0.18, 3.85, 2.52, 0.34, c["sub"], size=12, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
               prefix="cover-sub")
    ui.textbox(slide, 0.30, 4.30, 2.28, 0.62, c["tagline"].split("\n"), size=10.5, align=PP_ALIGN.CENTER,
               spacing=1.25, prefix="cover-tagline")

    def snapshot(y, title, rows):
        ui.rect(slide, 0.18, y, 2.52, 0.25, color=ui.ACCENT, prefix="snaphead")
        ui.textbox(slide, 0.28, y, 2.32, 0.25, title, size=10, color=ui.WHITE, bold=True, anchor=MSO_ANCHOR.MIDDLE,
                   prefix="snaptitle")
        y += 0.31
        for key, value in rows:
            ui.textbox(slide, 0.28, y, 1.35, 0.30, key, size=8.8, anchor=MSO_ANCHOR.MIDDLE, prefix="snapk")
            ui.textbox(slide, 1.50, y, 1.10, 0.30, value, size=8.8, bold=True, align=PP_ALIGN.RIGHT,
                       anchor=MSO_ANCHOR.MIDDLE, prefix="snapv")
            y += 0.33
        ui.rule(slide, 0.18, y + 0.04, 2.52, weight=0.5, color=ui.RULE_GRAY)
        return y + 0.22

    y = snapshot(5.15, "Korea Snapshot", [(x["name"], x["value"]) for x in c["korea_snapshot"]])
    y = snapshot(y, "Global Snapshot", [(x["name"], x["value"]) for x in c["global_snapshot"]])
    snapshot(y, "Coverage", [("정보 마감", d["cutoff_kst"][5:].replace("-", ".")),
                             ("작성", d["generated_at_kst"][5:].replace("-", "."))])

    ui.textbox(slide, 2.92, 0.08, 5.20, 0.70, f"{day.month}월 {day.day}일 시장 동향", size=26, bold=True,
               anchor=MSO_ANCHOR.BOTTOM, prefix="cover-title")
    ui.textbox(slide, 2.94, 0.78, 5.10, 0.40, "경제 · 금융시장 일간 리포트 | Daily Market Report", size=13, bold=True,
               anchor=MSO_ANCHOR.MIDDLE, prefix="cover-subtitle")
    ui.rule(slide, 2.97, 1.26, 5.00)
    paragraphs = [c["lead"], ""]
    for message in c["messages"]:
        paragraphs += [f"**{message['tag']}**  {message['title']}", message["body"], ""]
    body = ui.textbox(slide, 2.97, 1.45, 5.00, 5.25, paragraphs[:-1], size=10.5, spacing=1.35,
                      align=PP_ALIGN.JUSTIFY, prefix="cover-body")
    # 메시지 제목 줄은 밑줄 없이 굵게만.
    for paragraph in body.text_frame.paragraphs:
        for run in paragraph.runs:
            run.font.underline = False
    ui.textbox(slide, 2.97, 6.86, 5.00, 0.30, "Transmission Chain", size=11, bold=True, prefix="text")
    ui.rule(slide, 2.97, 7.20, 5.00)
    ui.nodes(slide, 7.32, c["chain"], x=2.97, w=5.00, body_h=0.55, arrows=True, size=9)
    ui.textbox(slide, 2.97, 8.50, 5.00, 0.30, "Daily Asset Moves", size=11, bold=True, prefix="text")
    ui.rule(slide, 2.97, 8.84, 5.00)
    moves = c["asset_moves"]
    ui.bar_chart(slide, 2.90, 8.90, 5.15, 2.15, [x["name"] for x in moves], [x["change_pct"] for x in moves],
                 horizontal=True)
    ui.rule(slide, 2.97, 11.10, 5.00, weight=0.5, color=ui.RULE_GRAY)
    ui.textbox(slide, 2.97, 11.15, 5.00, 0.22, "주: 전일 종가 대비 등락률(%). 관측일이 다른 지표는 본문 표에 날짜를 표기.",
               size=7.5, color=ui.MUTED, prefix="source")


# ── 2. 오늘의 요약 ─────────────────────────────────────────────────────

def summary(prs, d):
    s = d["summary"]
    slide = content_slide(prs, "오늘의 요약", s["headline"], "핵심 지표 · 3대 메시지 · 키워드")
    y = ui.caption(slide, 1.80, "자료 1. 오늘의 핵심 지표")
    y = ui.kpi_grid(slide, y, d["kpis"])
    y = ui.caption(slide, y + 0.12, "자료 2. 3대 핵심 메시지")
    y = ui.label_rows(slide, y, [{"label": f"{m['tag']}\n{m['title']}", "body": m["body"]}
                                 for m in d["cover"]["messages"]])
    y = ui.caption(slide, y + 0.05, "자료 3. 오늘의 키워드와 시장 함의")
    ui.table(slide, y, ["키워드", "오늘 확인된 사실", "시장 함의"],
             [[k["keyword"], k["fact"], k["implication"]] for k in s["keywords"]], [1.9, 3.9, 1.8])


# ── 3. 해외 시장 ───────────────────────────────────────────────────────

def global_market(prs, d):
    g = d["global"]
    slide = content_slide(prs, "해외 시장", g["headline"], g["sub"])
    y = ui.label_rows(slide, 1.86, g["analysis"])
    half = (ui.WIDTH - 0.3) / 2
    right = ui.LEFT + half + 0.3
    top = y + 0.05
    ui.caption(slide, top, f"자료 1. 美 주요 지수 등락률 ({g['index_date']}, %)", w=half)
    ui.bar_chart(slide, ui.LEFT - 0.05, top + 0.40, half + 0.1, 2.45, [x["name"] for x in g["indices"]],
                 [x["change_pct"] for x in g["indices"]])
    ui.caption(slide, top, "자료 2. 금리 · 환율 · 원자재", x=right, w=half)
    ty = ui.table(slide, top + 0.40, ["지표", "수준", "변화"],
                  [[r["name"], r["value"], r["change"]] for r in g["rates_fx"]], [1.5, 1.1, 1.06],
                  x=right, w=half, aligns=["l", "r", "r"])
    y = max(top + 0.40 + 2.45, ty) + 0.05
    y = ui.source(slide, y, g["source"])
    if g.get("watch"):
        y = ui.caption(slide, y + 0.1, "자료 3. 해외 주요 종목")
        ui.nodes(slide, y + 0.05, g["watch"], body_h=0.80)


# ── 4. 국내 시장 · 수급 ─────────────────────────────────────────────────

def korea_market(prs, d):
    k = d["korea"]
    slide = content_slide(prs, "국내 시장 · 수급", k["headline"], k["sub"])
    y = ui.caption(slide, 1.80, f"자료 1. 국내 증시 마감 ({k['date']})")
    y = ui.table(slide, y, ["지수", "종가", "등락률", "주요 요인"],
                 [[r["name"], f"{r['close']:,.2f}", pct(r["change_pct"]), r["driver"]] for r in k["indices"]],
                 [1.1, 1.1, 0.9, 4.5], aligns=["l", "r", "r", "l"])
    half = (ui.WIDTH - 0.3) / 2
    right = ui.LEFT + half + 0.3
    top = y + 0.12
    flows = k["flows"]
    ui.caption(slide, top, f"자료 2. 투자자별 순매수 ({flows['unit']})", w=half)
    ui.clustered_chart(slide, ui.LEFT - 0.05, top + 0.40, half + 0.1, 2.5, ["개인", "외국인", "기관"],
                       {m["market"]: [m["individual"], m["foreign"], m["institution"]] for m in flows["markets"]},
                       number_format='+#,##0;-#,##0;0')
    ui.caption(slide, top, "자료 3. 주요 등락 종목", x=right, w=half)
    ty = ui.table(slide, top + 0.40, ["종목", "등락률", "배경"],
                  [[m["name"], pct(m["change_pct"]), m["reason"]] for m in k["movers"]], [1.05, 0.75, 1.86],
                  x=right, w=half, size=8.8, aligns=["l", "r", "l"])
    y = max(top + 0.40 + 2.5, ty) + 0.05
    y = ui.source(slide, y, k["source"])
    ui.label_rows(slide, y + 0.1, k["analysis"])


# ── 5. 주요 뉴스 ───────────────────────────────────────────────────────

def news(prs, d):
    n = d["news"]
    slide = content_slide(prs, "주요 뉴스", n["headline"], n["sub"])
    y = ui.caption(slide, 1.80, "자료 1. 오늘의 주요 뉴스")
    y = ui.table(slide, y, ["분야", "핵심 내용", "출처"],
                 [[i["category"], f"**{i['title']}** — {i['summary']}", i["source"]] for i in n["items"]],
                 [1.0, 5.4, 1.2], size=9)
    y = ui.source(slide, y, "출처별 원문 링크는 같은 날짜의 Markdown 요약(reports/…/.md)에 있습니다.")
    y = ui.caption(slide, y + 0.1, "자료 2. 뉴스가 시장에 주는 함의")
    ui.label_rows(slide, y, n["analysis"])


# ── 6. DART 공시 ───────────────────────────────────────────────────────

def disclosures(prs, d):
    x = d["dart"]
    slide = content_slide(prs, "DART 공시", x["headline"], x["sub"])
    y = ui.caption(slide, 1.80, f"자료 1. 주요 공시 ({x['date']} 접수)")
    y = ui.table(slide, y, ["시각", "회사", "공시", "핵심 내용"],
                 [[f["time"], f["company"], f["title"], f["point"]] for f in x["filings"]],
                 [0.6, 1.3, 2.2, 3.5], size=8.8, aligns=["c", "l", "l", "l"])
    y = ui.source(slide, y, x["source"])
    y = ui.caption(slide, y + 0.1, "자료 2. 공시 해석")
    ui.label_rows(slide, y, x["analysis"])


# ── 7. 일정 · 결론 ─────────────────────────────────────────────────────

def outlook(prs, d):
    o = d["outlook"]
    slide = content_slide(prs, "일정 · 전망", o["headline"], o["sub"])
    y = ui.caption(slide, 1.80, "자료 1. 핵심 일정 (한국 시간)")
    y = ui.nodes(slide, y + 0.05, [{"head": t["date"], "text": t["event"]} for t in o["timeline"]],
                 body_h=0.70, arrows=False, size=9)
    y = ui.caption(slide, y, "자료 2. 향후 경제 일정")
    y = ui.table(slide, y, ["일시(KST)", "국가", "이벤트", "체크 포인트"],
                 [[e["when"], e["country"], e["event"], e["note"]] for e in o["events"]],
                 [1.15, 0.6, 2.75, 3.1], size=8.8, aligns=["l", "c", "l", "l"])
    y = ui.source(slide, y, o["source"])
    y = ui.caption(slide, y + 0.05, "자료 3. 내일의 체크포인트")
    y = ui.nodes(slide, y + 0.05, o["checkpoints"], body_h=0.80, size=9)
    ui.bottom_line(slide, y + 0.05, "Bottom Line", o["bottom_line"])


# ── Markdown 요약 (GitHub에서 바로 읽기 + 원문 링크 보존) ─────────────────

def markdown(d) -> str:
    day = date.fromisoformat(d["date"])
    lines = [f"# HS Report Daily · {day:%Y-%m-%d}({WEEKDAYS[day.weekday()]})", "",
             f"- 정보 마감: {d['cutoff_kst']} KST", f"- 생성: {d['generated_at_kst']} KST", "",
             f"> {d['cover']['lead']}", "", "## 핵심 지표", "", "| 지표 | 값 | 비고 |", "|---|---:|---|"]
    lines += [f"| {k['label']} | {k['value']} | {k.get('note', '')} |" for k in d["kpis"]]
    lines += ["", "## 3대 메시지", ""]
    lines += [f"- **{m['tag']} · {m['title']}** {m['body'].replace('**', '')}" for m in d["cover"]["messages"]]
    lines += ["", "## 주요 뉴스", ""]
    lines += [f"- [{i['category']}] [{i['title']}]({i['url']}) — {i['summary']} ({i['source']})" for i in d["news"]["items"]]
    lines += ["", "## DART 공시", ""]
    lines += [f"- {f['time']} [{f['company']} — {f['title']}]({f['url']}) · {f['point']}" for f in d["dart"]["filings"]]
    lines += ["", "## 향후 일정", ""]
    lines += [f"- {e['when']} · {e['country']} · {e['event']} — {e['note']}" for e in d["outlook"]["events"]]
    lines += ["", "## Bottom Line", "", d["outlook"]["bottom_line"].replace("**", ""), "", "## 출처", ""]
    lines += [f"- [{s['title']}]({s['url']})" for s in d["sources"]]
    return "\n".join(lines) + "\n"


def build(data_path: Path, out_dir: Path | None = None) -> tuple[Path, Path, Path]:
    d = json.loads(data_path.read_text(encoding="utf-8"))
    problems = validate(d)
    if problems:
        raise SystemExit("데이터 검사 실패:\n- " + "\n- ".join(problems))
    day = date.fromisoformat(d["date"])
    out_dir = out_dir or ROOT / "reports" / f"{day:%Y}" / f"{day:%m}"
    out_dir.mkdir(parents=True, exist_ok=True)
    prs = Presentation(str(TEMPLATE))
    for page in (cover, summary, global_market, korea_market, news, disclosures, outlook):
        page(prs, d)
    prs.core_properties.title = f"HS Report Daily {d['date']}"
    prs.core_properties.author = "HS Report"
    pptx_path = out_dir / f"{d['date']}_HS_Daily.pptx"
    prs.save(str(pptx_path))
    md_path = out_dir / f"{d['date']}_HS_Daily.md"
    md_path.write_text(markdown(d), encoding="utf-8")
    html_path = out_dir / f"{d['date']}_HS_Daily.html"
    html_path.write_text(html_report.render(d), encoding="utf-8")
    return html_path, pptx_path, md_path


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("data", type=Path)
    parser.add_argument("--out-dir", type=Path)
    args = parser.parse_args()
    for path in build(args.data, args.out_dir):
        print(path)


if __name__ == "__main__":
    sys.exit(main())
