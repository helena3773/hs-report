"""리포트 데이터 검사. 레이아웃이 넘치지 않도록 항목 수와 글자 수 상한을 둡니다.

검사에 걸리면 생성기는 파일을 만들지 않고 이유를 출력합니다. 그때는 데이터를 줄여 다시 실행합니다.
"""
from __future__ import annotations

import re
from datetime import date

# 경로: (최소 개수, 최대 개수) 또는 글자 수 상한
COUNTS = {
    "cover.messages": (3, 3), "cover.chain": (3, 3), "cover.asset_moves": (4, 7),
    "cover.korea_snapshot": (4, 4), "cover.global_snapshot": (4, 4),
    "kpis": (6, 6), "summary.keywords": (4, 6),
    "global.analysis": (2, 3), "global.indices": (3, 5), "global.rates_fx": (4, 7), "global.watch": (0, 4),
    "korea.indices": (2, 2), "korea.flows.markets": (1, 2), "korea.movers": (3, 6), "korea.analysis": (2, 2),
    "news.items": (4, 7), "news.analysis": (2, 3),
    "dart.filings": (3, 10), "dart.analysis": (1, 2),
    "outlook.timeline": (3, 5), "outlook.events": (4, 8), "outlook.checkpoints": (4, 4),
    "sources": (3, 40),
}
LIMITS = {
    "cover.keyword": 14, "cover.sub": 24, "cover.tagline": 34, "cover.lead": 230,
    "cover.messages.tag": 8, "cover.messages.title": 22, "cover.messages.body": 150,
    "cover.chain.head": 16, "cover.chain.text": 28,
    "cover.korea_snapshot.name": 14, "cover.korea_snapshot.value": 14,
    "cover.global_snapshot.name": 14, "cover.global_snapshot.value": 14,
    "cover.asset_moves.name": 12,
    "kpis.label": 18, "kpis.value": 10, "kpis.note": 24,
    "summary.headline": 42, "summary.keywords.keyword": 14, "summary.keywords.fact": 48,
    "summary.keywords.implication": 20,
    "global.headline": 42, "global.sub": 60, "global.analysis.label": 8, "global.analysis.body": 220,
    "global.indices.name": 10, "global.rates_fx.name": 12, "global.rates_fx.value": 10,
    "global.rates_fx.change": 10, "global.watch.head": 14, "global.watch.text": 40, "global.source": 160,
    "korea.headline": 42, "korea.sub": 60, "korea.indices.driver": 60, "korea.movers.name": 10,
    "korea.movers.reason": 30, "korea.analysis.label": 8, "korea.analysis.body": 200, "korea.source": 160,
    "news.headline": 42, "news.sub": 60, "news.items.category": 8, "news.items.title": 40,
    "news.items.summary": 110, "news.items.source": 14, "news.analysis.label": 8, "news.analysis.body": 180,
    "dart.headline": 42, "dart.sub": 60, "dart.filings.company": 12, "dart.filings.title": 30,
    "dart.filings.point": 60, "dart.analysis.label": 8, "dart.analysis.body": 200, "dart.source": 160,
    "outlook.headline": 42, "outlook.sub": 60, "outlook.timeline.date": 12, "outlook.timeline.event": 30,
    "outlook.events.when": 16, "outlook.events.event": 32, "outlook.events.note": 40,
    "outlook.checkpoints.head": 12, "outlook.checkpoints.text": 44, "outlook.bottom_line": 300,
    "outlook.source": 160,
}
URL_LISTS = ("news.items", "dart.filings", "sources")
NUMBERS = ("cover.asset_moves.change_pct", "global.indices.change_pct", "korea.indices.close",
           "korea.indices.change_pct", "korea.movers.change_pct", "korea.flows.markets.individual",
           "korea.flows.markets.foreign", "korea.flows.markets.institution")


def _get(data, path):
    """'a.b.c' 경로 값 목록. 중간에 리스트가 있으면 펼칩니다."""
    values = [data]
    for key in path.split("."):
        nxt = []
        for value in values:
            if isinstance(value, list):
                nxt += [item.get(key) for item in value if isinstance(item, dict)]
            elif isinstance(value, dict):
                nxt.append(value.get(key))
        values = nxt
    flat = []
    for value in values:
        flat += value if isinstance(value, list) else [value]
    return flat


def validate(data: dict) -> list[str]:
    problems = []
    try:
        date.fromisoformat(data.get("date", ""))
    except ValueError:
        problems.append("date는 YYYY-MM-DD 형식이어야 합니다")
    for key in ("cutoff_kst", "generated_at_kst"):
        if not re.fullmatch(r"\d{4}-\d\d-\d\d \d\d:\d\d", str(data.get(key, ""))):
            problems.append(f"{key}는 'YYYY-MM-DD HH:MM' 형식이어야 합니다")
    for path, (low, high) in COUNTS.items():
        parent, _, leaf = path.rpartition(".")
        containers = _get(data, parent) if parent else [data]
        for container in containers:
            items = container.get(leaf) if isinstance(container, dict) else None
            if items is None and low == 0:
                continue
            if not isinstance(items, list) or not low <= len(items) <= high:
                count = len(items) if isinstance(items, list) else "없음"
                problems.append(f"{path}: {low}~{high}개 필요 (현재 {count})")
    for path, limit in LIMITS.items():
        for value in _get(data, path):
            if value is None:
                if not path.startswith("global.watch"):
                    problems.append(f"{path}: 값이 없습니다")
                continue
            text = re.sub(r"\*\*", "", str(value))
            if len(text) > limit:
                problems.append(f"{path}: {len(text)}자 → {limit}자 이하로 줄이세요 ('{text[:20]}…')")
    for path in URL_LISTS:
        for url in _get(data, path + ".url"):
            if not isinstance(url, str) or not url.startswith("https://"):
                problems.append(f"{path}.url: https 원문 링크가 필요합니다 ({url})")
    for path in NUMBERS:
        for value in _get(data, path):
            if not isinstance(value, (int, float)) or isinstance(value, bool):
                problems.append(f"{path}: 숫자여야 합니다 ({value!r})")
    return problems
