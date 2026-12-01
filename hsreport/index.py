"""README의 '최근 리포트' 구간을 reports/ 아래 파일 목록으로 다시 씁니다."""
from __future__ import annotations

import re
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
START, END = "<!-- reports:start -->", "<!-- reports:end -->"


def main() -> None:
    readme = ROOT / "README.md"
    rows = []
    for md in sorted((ROOT / "reports").glob("*/*/*_HS_Daily.md"), reverse=True)[:20]:
        day = md.name[:10]
        lead = next((line[2:].strip() for line in md.read_text(encoding="utf-8").splitlines()
                     if line.startswith("> ")), "")
        lead = lead if len(lead) <= 90 else lead[:89] + "…"
        pptx = md.with_suffix(".pptx").relative_to(ROOT).as_posix()
        rows.append(f"| {day} | [요약]({md.relative_to(ROOT).as_posix()}) · [PPTX]({pptx}) | {lead} |")
    block = "\n".join([START, "", "| 날짜 | 파일 | 한 줄 요약 |", "|---|---|---|", *rows, "", END])
    text = readme.read_text(encoding="utf-8")
    text = re.sub(re.escape(START) + r".*?" + re.escape(END), block, text, flags=re.S)
    readme.write_text(text, encoding="utf-8")
    print(f"README updated with {len(rows)} reports")


if __name__ == "__main__":
    main()
