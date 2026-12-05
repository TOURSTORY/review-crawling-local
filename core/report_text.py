"""메신저에 바로 붙여넣는 텍스트 보고서 (ReviewCrawler_v25 의 '전체 Copy' / '지사 Copy').

지사 → 날짜 → 가이드/투어 순서로 예약별 리뷰 결과를 정리한다.
  ✓ 좋은 리뷰(4~5점)   ▲ 낮은 평점(1~3점)   ✗ 리뷰 없음   · 수집 제외(미지원/오류)

언어 (한국어 / English) 는 결과 Excel 과 같은 지사별 설정을 따른다.
  지사 텍스트 = 그 지사 언어, 전체 텍스트 = 지사 언어가 모두 같으면 그 언어, 섞이면 '통합 파일' 언어.
"""
from __future__ import annotations

from typing import Callable

import pandas as pd

from collectors.config import CHANNEL_DISPLAY, SUPPORTED_CHANNELS

LINE = "=" * 60

TEXT = {
    "ko": {
        "weekdays": "월화수목금토일",
        "teams": "{n:,}팀",
        "people": " {n:,}명",
        "total_bookings": "👥 총 예약: {teams}",
        "eligible": "   └ 리뷰 조회대상(L/KK/GG/TPC/MRT, 수집 성공): {n:,}팀",
        "good": "✓ 좋은리뷰(4-5점): {good:,}팀  ({good:,}/{elig:,} · {rate})",
        "bad": "▲ 낮은평점(1-3점): {n:,}팀",
        "avg": "⭐ 평균 별점: {avg:.2f}점",
        "avg_na": "⭐ 평균 별점: N/A",
        "by_channel": "[채널별]",
        "channel_row": "  {name:<15} 리뷰 {rev:>3} / 예약 {book:>3}{avg}",
        "channel_avg": " · 평균 {avg:.2f}",
        "others": "  조회 제외 에이전시: {parts}  (개별 확인 필요)",
        "area_head": "🏢 [지사: {area}]  예약 {teams} · 리뷰 {rev} · 좋은리뷰 {good}",
        "area_avg": " · 평균 {avg:.2f}",
        "unassigned": "(미지정)",
        "tour_line": "  • {guide} / {tour}  ▶ {teams} · 리뷰 {rev} · 좋은리뷰 {good}",
        "tour_avg": " · 평균 {avg:.1f}",
        "full_title": "전체 요약  [{period} · {areas}]",
        "area_title": "{area} 요약  [{period}]",
        "legend": "✓ 좋은리뷰(4-5)  ▲ 낮은평점(1-3)  ✗ 리뷰 없음  · 수집 제외(미지원/오류)",
        "empty": "선택 조건에 예약이 없습니다.",
    },
    "en": {
        "weekdays": ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"],
        "teams": "{n:,} bookings",
        "people": " · {n:,} pax",
        "total_bookings": "👥 Total bookings: {teams}",
        "eligible": "   └ Reviewable (L/KK/GG/TPC/MRT, collected): {n:,} bookings",
        "good": "✓ Good reviews (4-5★): {good:,}  ({good:,}/{elig:,} · {rate})",
        "bad": "▲ Low ratings (1-3★): {n:,}",
        "avg": "⭐ Average rating: {avg:.2f}",
        "avg_na": "⭐ Average rating: N/A",
        "by_channel": "[By channel]",
        "channel_row": "  {name:<15} reviews {rev:>3} / bookings {book:>3}{avg}",
        "channel_avg": " · avg {avg:.2f}",
        "others": "  Agencies not collected: {parts}  (check separately)",
        "area_head": "🏢 [Branch: {area}]  {teams} · reviews {rev} · good {good}",
        "area_avg": " · avg {avg:.2f}",
        "unassigned": "(unassigned)",
        "tour_line": "  • {guide} / {tour}  ▶ {teams} · reviews {rev} · good {good}",
        "tour_avg": " · avg {avg:.1f}",
        "full_title": "Overall summary  [{period} · {areas}]",
        "area_title": "{area} summary  [{period}]",
        "legend": "✓ Good (4-5★)  ▲ Low (1-3★)  ✗ No review  · Not collected (unsupported/error)",
        "empty": "No bookings for the selected conditions.",
    },
}


def _t(lang: str, key: str) -> str:
    return TEXT.get(lang, TEXT["ko"])[key]


def _people(df: pd.DataFrame) -> int:
    if "People" not in df.columns:
        return 0
    return int(pd.to_numeric(df["People"], errors="coerce").fillna(0).sum())


def _team_text(df: pd.DataFrame, lang: str = "ko") -> str:
    p = _people(df)
    return _t(lang, "teams").format(n=len(df)) + (_t(lang, "people").format(n=p) if p else "")


def _rating(df: pd.DataFrame) -> pd.Series:
    return pd.to_numeric(df["Rating"], errors="coerce")


def _summary_block(df: pd.DataFrame, title: str, lang: str = "ko") -> list[str]:
    found = df["Review Found"].fillna(False).astype(bool)
    eligible = df[df["Collection Status"].astype(str).eq("SUCCESS")]
    r = _rating(df[found])
    good = int((r >= 4).sum())
    bad = int((r <= 3).sum())
    lines = [LINE, f"📈 {title}", LINE]
    lines.append(_t(lang, "total_bookings").format(teams=_team_text(df, lang)))
    lines.append(_t(lang, "eligible").format(n=len(eligible)))
    rate = f"{good / len(eligible) * 100:.1f}%" if len(eligible) else "-"
    lines.append(_t(lang, "good").format(good=good, elig=len(eligible), rate=rate))
    lines.append(_t(lang, "bad").format(n=bad))
    lines.append(_t(lang, "avg").format(avg=r.mean()) if len(r) else _t(lang, "avg_na"))
    lines.append("")
    lines.append(_t(lang, "by_channel"))
    for ch in SUPPORTED_CHANNELS:
        sub = df[df["Agency"].astype(str).str.upper().eq(ch)]
        if sub.empty:
            continue
        rr = _rating(sub[sub["Review Found"].fillna(False).astype(bool)])
        avg = _t(lang, "channel_avg").format(avg=rr.mean()) if len(rr) else ""
        lines.append(_t(lang, "channel_row").format(name=CHANNEL_DISPLAY.get(ch, ch), rev=len(rr),
                                                    book=len(sub), avg=avg))
    others = df[~df["Agency"].astype(str).str.upper().isin(SUPPORTED_CHANNELS)]
    if not others.empty:
        parts = [f"{a} {n}" for a, n in others.groupby("Agency").size().sort_values(ascending=False).items()]
        lines.append(_t(lang, "others").format(parts=", ".join(parts)))
    return lines


def _mark(row) -> str:
    status = str(row.get("Collection Status", ""))
    if status != "SUCCESS":
        return "·"
    if not bool(row.get("Review Found")):
        return "✗"
    try:
        return "✓" if float(row.get("Rating")) >= 4 else "▲"
    except (TypeError, ValueError):
        return "✗"


def _area_block(df: pd.DataFrame, area: str, lang: str = "ko") -> list[str]:
    sub = df[df["Area"].astype(str).eq(area)]
    found = sub["Review Found"].fillna(False).astype(bool)
    r = _rating(sub[found])
    good = int((r >= 4).sum())
    head = _t(lang, "area_head").format(area=area, teams=_team_text(sub, lang), rev=int(found.sum()), good=good)
    lines = ["", "#" * 60, head + (_t(lang, "area_avg").format(avg=r.mean()) if len(r) else ""), "#" * 60]
    sub = sub.copy()
    sub["__d"] = pd.to_datetime(sub["Date"], errors="coerce").dt.normalize()
    guides = sub.get("Main Guide", pd.Series("", index=sub.index)).fillna("").astype(str).str.strip()
    sub["__g"] = guides.replace("", _t(lang, "unassigned"))
    weekdays = _t(lang, "weekdays")
    for day, dg in sub.groupby("__d", sort=True):
        lines.append(f"\n  ── {day:%Y-%m-%d} ({weekdays[day.weekday()]}) ──")
        for (guide, tour), tg in dg.groupby(["__g", "Product Normalized"], sort=True):
            tf = tg["Review Found"].fillna(False).astype(bool)
            rt = _rating(tg[tf])
            tgood = int((rt >= 4).sum())
            lines.append(_t(lang, "tour_line").format(guide=guide, tour=tour, teams=_team_text(tg, lang),
                                                      rev=int(tf.sum()), good=tgood)
                         + (_t(lang, "tour_avg").format(avg=rt.mean()) if len(rt) else ""))
            for _, row in tg.sort_values(["Agency", "Agency Code"]).iterrows():
                mark = _mark(row)
                star = f" ★{float(row['Rating']):g}" if mark in ("✓", "▲") else ""
                ag = CHANNEL_DISPLAY.get(str(row["Agency"]).upper(), str(row["Agency"]))
                lines.append(f"      {mark} [{ag}] {row['Agency Code']}{star}")
    return lines


def build_report_text(master: pd.DataFrame, start, end, areas,
                      lang_for_area: Callable[[str], str] | None = None,
                      mixed_lang: str = "ko") -> tuple[str, dict[str, str]]:
    """(전체 텍스트, {지사: 지사 텍스트}).

    lang_for_area(area) → 'ko' / 'en'. 없으면 모두 한국어.
    전체 텍스트는 지사 언어가 모두 같으면 그 언어, 섞이면 mixed_lang.
    """
    lang_of = lang_for_area or (lambda a: "ko")
    if master is None or master.empty:
        return _t(mixed_lang, "empty"), {}
    period = f"{pd.Timestamp(start):%Y-%m-%d} ~ {pd.Timestamp(end):%Y-%m-%d}"
    present = [a for a in areas if a in set(master["Area"].astype(str))] or sorted(master["Area"].astype(str).unique())
    langs = {lang_of(a) for a in present}
    full_lang = langs.pop() if len(langs) == 1 else mixed_lang
    full = _summary_block(master, _t(full_lang, "full_title").format(period=period, areas=", ".join(present)), full_lang)
    per_area: dict[str, str] = {}
    for area in present:
        sub = master[master["Area"].astype(str).eq(area)]
        full += _area_block(master, area, full_lang)
        lang = lang_of(area)
        per_area[area] = "\n".join(
            _summary_block(sub, _t(lang, "area_title").format(area=area, period=period), lang)
            + _area_block(master, area, lang) + ["", _t(lang, "legend")])
    full += ["", _t(full_lang, "legend")]
    return "\n".join(full), per_area
