"""reports/ 아래 리포트로 README '최근 리포트' 표, Pages 첫 화면(index.html), 최신호 바로가기(latest.html)를 다시 씁니다."""
from __future__ import annotations

import html
import re
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
PAGES = "https://helena3773.github.io/hs-report/"
START, END = "<!-- reports:start -->", "<!-- reports:end -->"
WEEKDAYS = "월화수목금토일"


def collect():
    items = []
    for page in sorted((ROOT / "reports").glob("*/*/*_HS_Daily.html"), reverse=True):
        md = page.with_suffix(".md")
        lead = ""
        if md.exists():
            lead = next((line[2:].strip() for line in md.read_text(encoding="utf-8").splitlines()
                         if line.startswith("> ")), "")
        items.append({"day": page.name[:10], "html": page.relative_to(ROOT).as_posix(),
                      "pptx": page.with_suffix(".pptx").relative_to(ROOT).as_posix(), "lead": lead})
    return items


def write_readme(items):
    rows = []
    for item in items[:20]:
        lead = item["lead"] if len(item["lead"]) <= 90 else item["lead"][:89] + "…"
        rows.append(f"| {item['day']} | [HTML 보기]({PAGES}{item['html']}) · [PPTX]({item['pptx']}) | {lead} |")
    block = "\n".join([START, "", "| 날짜 | 리포트 | 한 줄 요약 |", "|---|---|---|", *rows, "", END])
    readme = ROOT / "README.md"
    text = readme.read_text(encoding="utf-8")
    readme.write_text(re.sub(re.escape(START) + r".*?" + re.escape(END), block, text, flags=re.S), encoding="utf-8")


def write_index(items):
    cards = []
    for item in items:
        day = date.fromisoformat(item["day"])
        cards.append(f'<a class="card" href="{html.escape(item["html"])}"><div class="d">{day:%Y. %m. %d}'
                     f' <span>({WEEKDAYS[day.weekday()]})</span></div><p>{html.escape(item["lead"])}</p></a>')
    latest = f'<a class="cta" href="{html.escape(items[0]["html"])}">최신 리포트 열기</a>' if items else ""
    page = f"""<!DOCTYPE html>
<html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>HS Report Daily</title>
<link rel="stylesheet" href="https://cdn.jsdelivr.net/gh/orioncactus/pretendard@v1.3.9/dist/web/static/pretendard.min.css">
<style>
:root{{--navy:#002060;--panel:#F2F2F2;--muted:#555;--rule:#D9D9D9}}
*{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:Pretendard,-apple-system,"Apple SD Gothic Neo","Malgun Gothic",sans-serif;color:#1A1A19;background:#fff}}
header{{background:var(--navy);color:#fff;padding:48px 24px 40px}}
.wrap{{max-width:820px;margin:0 auto}}
.k{{font-size:13px;font-weight:700;letter-spacing:.04em;opacity:.85}}
h1{{font-size:34px;margin:6px 0 10px}}
header p{{font-size:15px;opacity:.9;line-height:1.5}}
.cta{{display:inline-block;margin-top:20px;background:#fff;color:var(--navy);font-weight:700;padding:10px 18px;text-decoration:none}}
main{{padding:28px 24px 60px}}
h2{{font-size:15px;color:var(--navy);border-bottom:1px solid var(--navy);padding-bottom:6px;margin-bottom:14px}}
.card{{display:block;background:var(--panel);padding:16px 18px;margin-bottom:10px;color:inherit;text-decoration:none}}
.card:hover{{outline:1px solid var(--navy)}}
.d{{font-weight:700;color:var(--navy);font-size:16px}}.d span{{font-weight:400;color:var(--muted)}}
.card p{{font-size:14px;line-height:1.5;margin-top:6px;color:#333}}
footer{{font-size:12px;color:var(--muted);border-top:1px solid var(--rule);padding-top:10px;margin-top:24px}}
</style></head><body>
<header><div class="wrap"><div class="k">DAILY MARKET REPORT</div><h1>HS Report Daily</h1>
<p>국내외 경제 일정 · 뉴스 · 시장 지표 · DART 공시를 매 평일 장 마감 후 정리합니다.</p>{latest}</div></header>
<main class="wrap"><h2>리포트 목록</h2>{"".join(cards) or "<p>아직 리포트가 없습니다.</p>"}
<footer>공개 보도와 공시를 정리한 참고 자료이며 투자 권유가 아닙니다.</footer></main></body></html>
"""
    (ROOT / "index.html").write_text(page, encoding="utf-8")


def write_latest(items):
    """https://helena3773.github.io/hs-report/latest.html → 가장 최근 리포트로 이동."""
    if not items:
        return
    target = html.escape(items[0]["html"])
    (ROOT / "latest.html").write_text(
        f'<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8"><title>HS Report Daily 최신호</title>'
        f'<meta http-equiv="refresh" content="0; url={target}"><link rel="canonical" href="{target}"></head>'
        f'<body><a href="{target}">최신 리포트로 이동</a></body></html>\n', encoding="utf-8")


def main() -> None:
    items = collect()
    write_readme(items)
    write_index(items)
    write_latest(items)
    print(f"README and index.html updated with {len(items)} reports")


if __name__ == "__main__":
    main()
