"""결과 Excel 문구 (한국어 / English).

지사마다 결과 Excel 언어를 고를 수 있다 (예: 호주 · 영국 = English).
언어 선택 자체는 core/browser_profiles.py 의 출력 언어 설정이 정한다.
"""
from __future__ import annotations

LANGS = ("ko", "en")
LANG_LABELS = {"ko": "한국어", "en": "English"}

TEXT = {
    "ko": {
        "sheet_summary": "지사 요약",
        "sheet_incentive": "성과제",
        "sheet_reviews": "투어별 리뷰 총정리",
        "period_line": "기간: {start} ~ {end} · Area: {areas}",
        "date_fmt": "%Y.%m.%d",
        "weekdays": "월화수목금토일",
        "summary_title": {"week": "지사 요약 (주간)", "month": "지사 요약 (월간)", "range": "지사 요약"},
        "tour_label": {"week": "이번 주 투어", "month": "이번 달 투어", "range": "기간 내 투어"},
        "kpi_labels": ["예약", "에이전시", "가이드", "총 리뷰"],
        "kpi_units": ["건", "개", "곳", "명", "개"],
        "all": "전체",
        "by_tour": "투어별 예약 수",
        "summary_headers": ["투어 이름", "운행 횟수", "예약 수", "리뷰 수"],
        "no_bookings": "선택 기간에 예약이 없습니다.",
        "total": "합계",
        "incentive_title": {"week": "성과제 (주간)", "month": "성과제 (월간)", "range": "성과제"},
        "incentive_headers": ["순위", "가이드 이름", "투어명", "투어 날짜", "팀 (예약)", "인원", "5점 개수",
                              "3점 이하 (제외)", "실제 지급 수량", "리뷰율"],
        "team_fmt": '#,##0"팀"',
        "people_fmt": '#,##0"명"',
        "no_incentive": "리뷰 없음 · 선택 기간에 5점 리뷰를 받은 가이드가 없습니다.",
        "incentive_notes": [
            "※ 5점 리뷰를 받은 가이드만 표시 · 실제 지급 = 5점 − 3점 이하",
            "※ 한 줄 = 가이드 + 투어 + 투어 날짜. 팀 · 인원은 그날 그 가이드 투어의 전체 예약(미지원 에이전시 포함)",
            "※ 리뷰율 = 리뷰 수 ÷ 리뷰 수집 대상 팀 (Klook · KKday · GYG · Trip.com · MRT 중 수집 성공한 예약)",
        ],
        "unassigned_note": "※ 가이드 미지정 5점 리뷰 {n}개는 제외됨",
        "guide_title": {"week": "가이드별 주간 리뷰율 · 평균 평점", "month": "가이드별 월간 리뷰율 · 평균 평점",
                        "range": "가이드별 기간 리뷰율 · 평균 평점"},
        "guide_headers": ["번호", "가이드 이름", "운행 횟수", "팀 (예약)", "인원", "수집 대상 팀", "리뷰 수"],
        "guide_rate": {"week": "주간 리뷰율", "month": "월간 리뷰율", "range": "기간 리뷰율"},
        "guide_avg": {"week": "주간 평균 평점", "month": "월간 평균 평점", "range": "기간 평균 평점"},
        "runs_fmt": '#,##0"회"',
        "no_guides": "선택 기간에 가이드가 지정된 예약이 없습니다.",
        "guide_note": "※ 가이드 전원 표시 · 평균 평점은 해당 기간 투어에 달린 리뷰 별점의 평균 (리뷰가 없으면 -)",
        "reviews_title": "투어별 리뷰 총정리 (AI 분석용)",
        "reviews_hint": "오른쪽 B열 셀 하나를 복사해 AI에 붙여넣으면 됩니다. 첫 줄에 투어 / 날짜 / 가이드가 들어 있습니다.",
        "reviews_headers": ["투어 정보", "리뷰 전체 (복붙용)"],
        "no_reviews": "리뷰 없음 · 선택 기간에 수집된 리뷰가 없습니다.",
        "head_guide": "가이드",
        "info_date": "날짜",
        "info_guide": "가이드",
        "info_reviews": "리뷰 {n}건 · 평균 ★ {avg}",
        "continued": "(이어서 {i}/{n})",
        "unassigned": "(미지정)",
        "empty_review": "(본문 없음)",
        "status_note": ("Collected = 이 계정에서 가져온 리뷰(예약코드 기준) · "
                        "Matched = 이번 분석 범위 예약과 연결된 수 · Outside Scope = 범위 밖 예약의 리뷰"),
        "kind": {"week": "주간", "month": "월간", "range": "기간"},
    },
    "en": {
        "sheet_summary": "Branch Summary",
        "sheet_incentive": "Guide Incentive",
        "sheet_reviews": "Reviews by Tour",
        "period_line": "Period: {start} ~ {end} · Area: {areas}",
        "date_fmt": "%Y-%m-%d",
        "weekdays": ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"],
        "summary_title": {"week": "Branch Summary (Weekly)", "month": "Branch Summary (Monthly)",
                          "range": "Branch Summary"},
        "tour_label": {"week": "Tours this week", "month": "Tours this month", "range": "Tours in period"},
        "kpi_labels": ["Bookings", "Agencies", "Guides", "Total reviews"],
        "kpi_units": ["", "", "", "", ""],
        "all": "All",
        "by_tour": "Bookings by tour",
        "summary_headers": ["Tour", "Departures", "Bookings", "Reviews"],
        "no_bookings": "No bookings in the selected period.",
        "total": "Total",
        "incentive_title": {"week": "Guide Incentive (Weekly)", "month": "Guide Incentive (Monthly)",
                            "range": "Guide Incentive"},
        "incentive_headers": ["Rank", "Guide", "Tour", "Tour date", "Bookings", "Pax", "5★ reviews",
                              "≤3★ (deducted)", "Payable", "Review rate"],
        "team_fmt": "#,##0",
        "people_fmt": "#,##0",
        "no_incentive": "No reviews · No guide received a 5★ review in the selected period.",
        "incentive_notes": [
            "※ Only guides with at least one 5★ review · Payable = 5★ reviews − reviews of 3★ or lower",
            "※ One row = guide + tour + tour date. Bookings / Pax = all bookings on that guide's tour that day "
            "(including agencies whose reviews are not collected)",
            "※ Review rate = reviews ÷ reviewable bookings (Klook · KKday · GYG · Trip.com · MRT bookings "
            "collected successfully)",
        ],
        "unassigned_note": "※ {n} 5★ reviews without an assigned guide are excluded",
        "guide_title": {"week": "Weekly review rate & average rating by guide",
                        "month": "Monthly review rate & average rating by guide",
                        "range": "Review rate & average rating by guide"},
        "guide_headers": ["No.", "Guide", "Departures", "Bookings", "Pax", "Reviewable", "Reviews"],
        "guide_rate": {"week": "Weekly review rate", "month": "Monthly review rate", "range": "Review rate"},
        "guide_avg": {"week": "Weekly avg ★", "month": "Monthly avg ★", "range": "Avg ★"},
        "runs_fmt": "#,##0",
        "no_guides": "No bookings with an assigned guide in the selected period.",
        "guide_note": "※ All guides are listed · Avg ★ is the mean rating of the reviews on that guide's tours "
                      "in the period (- if none)",
        "reviews_title": "Reviews by Tour (for AI analysis)",
        "reviews_hint": "Copy one cell in column B and paste it into an AI tool. "
                        "The first line shows tour / date / guide.",
        "reviews_headers": ["Tour info", "All reviews (copy & paste)"],
        "no_reviews": "No reviews · No reviews were collected in the selected period.",
        "head_guide": "Guide",
        "info_date": "Date",
        "info_guide": "Guide",
        "info_reviews": "{n} reviews · avg ★ {avg}",
        "continued": "(cont. {i}/{n})",
        "unassigned": "(unassigned)",
        "empty_review": "(no text)",
        "status_note": ("Collected = reviews fetched with this account (by booking code) · "
                        "Matched = reviews linked to bookings in this run · "
                        "Outside Scope = reviews of bookings outside this run"),
        "kind": {"week": "Weekly", "month": "Monthly", "range": "Period"},
    },
}


def norm_lang(lang) -> str:
    lang = str(lang or "ko").strip().lower()
    return lang if lang in LANGS else "ko"


def tr(lang, key):
    return TEXT[norm_lang(lang)][key]
