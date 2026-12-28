# -*- coding: utf-8 -*-
"""결과 Excel 언어 (한국어 / English) 시험.

- 호주 · 영국 지사는 기본으로 English, 한국 · 일본은 한국어
- 국가별 / 지역별로 나누면 파일마다 그 지사 언어
- 언어가 섞인 통합 파일은 '통합 파일 언어' 설정
- Area 별 지정이 국가 기본값보다 우선
- 설정 화면(결과 Excel 언어 탭)에서 바꾸고 저장
"""
import re
import sys
import tempfile
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import pandas as pd
from openpyxl import load_workbook

from core import pipeline
from core.browser_profiles import BrowserProfileManager

FAIL = []
HANGUL = re.compile("[가-힣]")


def ck(n, ok, d=""):
    print(f"  {'OK  ' if ok else '★FAIL'} {n}" + (f"   [{d}]" if d else ""))
    if not ok:
        FAIL.append(n)


TMP = Path(tempfile.mkdtemp())
rows = []
for d in pd.date_range("2026-11-16", "2026-11-22"):
    for area, ag, tour, guide in [("Seoul", "L", "DMZ 반일 투어", "김민준"), ("Busan", "KK", "부산 시티 투어", "박지훈"),
                                  ("Sydney", "L", "Blue Mountains Day Tour", "James"),
                                  ("Sydney", "GG", "Blue Mountains Day Tour", "James"),
                                  ("Sydney", "VI", "Blue Mountains Day Tour", "James"),
                                  ("London", "GG", "Stonehenge & Bath", "Emma"),
                                  ("London", "L", "Cotswolds Day Trip", "")]:
        rows.append({"Date": d, "Agency": ag, "Agency Code": f"{ag}{d:%m%d}{area[:3]}", "Area": area,
                     "Product": tour, "Main Guide": guide, "People": 2})
SRC = pd.DataFrame(rows)
XL = TMP / "bookings.xlsx"
SRC.to_excel(XL, index=False)


class FakeBrowser:
    def __init__(self, debug_address=""):
        pass

    def connect(self):
        pass


def fake(ch):
    def collect(ctx, a, b):
        sub = SRC[(SRC.Agency == ch) & (SRC.Date >= a) & (SRC.Date <= b)]
        out = {}
        for i, c in enumerate(sub["Agency Code"]):
            area = sub.iloc[i]["Area"]
            text = "Great tour, lovely guide" if area in ("Sydney", "London") else "좋았어요"
            out[c] = {"rating": str([5, 5, 4, 2][i % 4]), "content": "" if i % 5 == 0 else text, "review_date": a}
        return out
    return collect


pipeline.BrowserSession = FakeBrowser
pipeline.COLLECTORS = {ch: fake(ch) for ch in pipeline.COLLECTORS}
mgr = BrowserProfileManager(config_path=TMP / "routing.json")
mgr.ensure_profile = lambda *a, **k: (False, True)
mgr.set_region_route("UK", "GG", "UK")
ALL = ["Seoul", "Busan", "Sydney", "London"]


def run(split, areas=ALL, out="o", combined=True):
    return pipeline.run_phase1(str(XL), "2026-11-16", "2026-11-22", areas=areas, browser_manager=mgr,
                               log=lambda m: None, output_dir=str(TMP / out), split_by=split,
                               include_combined=combined)


def files(r):
    return {lab: Path(p) for lab, p in r.output_files}


def report_strings(path, sheets):
    wb = load_workbook(path)
    out = []
    for name in sheets:
        for row in wb[name].iter_rows():
            for c in row:
                if c.value is not None:
                    out.append(str(c.value))
                if c.number_format and HANGUL.search(c.number_format):
                    out.append("FORMAT:" + c.number_format)
    return out


print("[1] 기본 설정: 한국 · 일본 = 한국어, 호주 · 영국 = English")
ck("Seoul ko / Sydney en / London en", [mgr.language_for_area(a) for a in ("Seoul", "Sydney", "London")] == ["ko", "en", "en"])

print("\n[2] 국가별로 나누기 (통합 + 한국 · 호주 · 영국)")
r = run("country")
f = files(r)
labels = list(f)
ck("파일 4개", len(f) == 4, labels)
au = next(p for lab, p in f.items() if lab.startswith("호주"))
uk = next(p for lab, p in f.items() if lab.startswith("영국"))
kr = next(p for lab, p in f.items() if lab.startswith("한국"))
ck("호주 파일 이름 English", au.name == "Review Crawler Weekly 2026-11-16_2026-11-22 Australia.xlsx", au.name)
ck("영국 파일 이름 English", uk.name.startswith("Review Crawler Weekly") and uk.name.endswith("UK.xlsx"), uk.name)
ck("한국 파일 이름 한국어", kr.name.startswith("Review Crawler 주간"), kr.name)
ck("통합(언어 섞임) = 한국어", f["통합"].name.startswith("Review Crawler 주간"), f["통합"].name)
wb = load_workbook(au)
ck("호주 시트 이름", wb.sheetnames[:3] == ["Branch Summary", "Guide Incentive", "Reviews by Tour"], wb.sheetnames[:3])
ck("호주 첫 시트 선택", wb.active.title == "Branch Summary")
ws = wb["Branch Summary"]
ck("호주 제목 · 기간", ws["A1"].value == "Branch Summary (Weekly)" and ws["A2"].value.startswith("Period: 2026-11-16 ~ 2026-11-22"),
   (ws["A1"].value, ws["A2"].value))
ck("호주 KPI 라벨", [ws.cell(5, c).value for c in range(1, 6)] == ["Tours this week", "Bookings", "Agencies", "Guides", "Total reviews"],
   [ws.cell(5, c).value for c in range(1, 6)])
inc = wb["Guide Incentive"]
ck("호주 성과제 머리글", [inc.cell(4, c).value for c in range(1, 11)] == [
    "Rank", "Guide", "Tour", "Tour date", "Bookings", "Pax", "5★ reviews", "≤3★ (deducted)", "Payable", "Review rate"],
   [inc.cell(4, c).value for c in range(1, 11)])
ck("호주 투어 날짜 요일 영어", str(inc.cell(5, 4).value).endswith(("(Mon)", "(Tue)", "(Wed)", "(Thu)", "(Fri)", "(Sat)", "(Sun)")),
   inc.cell(5, 4).value)
ck("호주 팀 · 인원 서식에 한글 단위 없음", not HANGUL.search(inc.cell(5, 5).number_format + inc.cell(5, 6).number_format))
ck("호주 가이드별 표 영어",
   any(inc.cell(i, 1).value == "Weekly review rate & average rating by guide" for i in range(1, inc.max_row + 1)))
rv = wb["Reviews by Tour"]
ck("호주 리뷰 시트 머리글", [rv.cell(5, 1).value, rv.cell(5, 2).value] == ["Tour info", "All reviews (copy & paste)"])
ck("호주 리뷰 첫 줄 Guide", "/ Guide James]" in str(rv.cell(6, 2).value), str(rv.cell(6, 2).value)[:60])
ck("본문 없는 리뷰 = (no text)", any("(no text)" in str(rv.cell(i, 2).value) for i in range(6, rv.max_row + 1)))
st = pd.read_excel(au, sheet_name="Collection Status")
ck("호주 수집 상태 안내 영어", all(not HANGUL.search(str(x)) for x in st["Note"].dropna()), st["Note"].dropna().iloc[0][:60])
bad = [s for s in report_strings(au, ["Branch Summary", "Guide Incentive", "Reviews by Tour"]) if HANGUL.search(s)]
ck("호주 보고 시트 3개에 한글 0", not bad, bad[:3])
bad = [s for s in report_strings(uk, ["Branch Summary", "Guide Incentive", "Reviews by Tour"]) if HANGUL.search(s)]
ck("영국 보고 시트 3개에 한글 0", not bad, bad[:3])
ck("영국 가이드 미지정 문구 영어", any("without an assigned guide" in s or "(unassigned)" in s
                               for s in report_strings(uk, ["Guide Incentive", "Reviews by Tour"])))
wbk = load_workbook(kr)
ck("한국 파일은 그대로 한국어", wbk.sheetnames[:3] == ["지사 요약", "성과제", "투어별 리뷰 총정리"], wbk.sheetnames[:3])

print("\n[3] 통합 파일 언어 = English 로 바꾸면")
mgr.set_mixed_language("en")
r = run("none", out="o2")
ck("통합 파일 English", Path(r.output_path).name.startswith("Review Crawler Weekly") and
   load_workbook(r.output_path).sheetnames[0] == "Branch Summary", Path(r.output_path).name)
mgr.set_mixed_language("ko")

print("\n[4] 호주만 고르면 언어가 하나 → English (통합 설정과 무관)")
r = run("none", areas=["Sydney"], out="o3")
ck("Sydney 만 = English", load_workbook(r.output_path).sheetnames[0] == "Branch Summary")

print("\n[5] Area 별 지정이 국가 기본값보다 우선 (Busan → English, 지역별 나누기)")
mgr.set_area_language("Busan", "en")
r = run("area", out="o4", combined=False)
f = files(r)
ck("Busan English · Seoul 한국어", load_workbook(f["Busan"]).sheetnames[0] == "Branch Summary"
   and load_workbook(f["Seoul"]).sheetnames[0] == "지사 요약")
ck("Busan 파일 이름 Weekly", f["Busan"].name.startswith("Review Crawler Weekly"), f["Busan"].name)
mgr.set_area_language("Busan", None)
ck("지정 해제 → 한국어", mgr.language_for_area("Busan") == "ko")

print("\n[6] 새 지사 (설정 파일 다시 읽어도 유지)")
mgr.set_area_language("Melbourne", "en")
mgr.set_area_language("Paris", "en")
m2 = BrowserProfileManager(config_path=TMP / "routing.json")
ck("Melbourne en · Paris en · Tokyo ko", [m2.language_for_area(a) for a in ("Melbourne", "paris", "Tokyo")] == ["en", "en", "ko"])

print("\n[6b] 지사 보고 텍스트 (메신저 복사)")
from core.report_text import build_report_text
r = run("none", out="o5")
full, per = build_report_text(r.master, "2026-11-16", "2026-11-22", ALL, mgr.language_for_area, mgr.mixed_language())
syd_kor = [l for l in per["Sydney"].splitlines() if HANGUL.search(l)]
ck("Sydney 텍스트 영어 (한글 0줄)", not syd_kor, syd_kor[:2])
ck("Sydney 텍스트 문구", "Sydney summary" in per["Sydney"] and "[Branch: Sydney]" in per["Sydney"]
   and "(Mon)" in per["Sydney"] and "✓ Good (4-5★)" in per["Sydney"])
ck("London 미지정 가이드 = (unassigned)", "(unassigned)" in per["London"])
ck("Seoul 텍스트 한국어", "Seoul 요약" in per["Seoul"] and "[지사: Seoul]" in per["Seoul"])
ck("전체(언어 섞임) = 통합 언어 한국어", "전체 요약" in full and "[지사: Sydney]" in full)
full_au, per_au = build_report_text(r.master, "2026-11-16", "2026-11-22", ["Sydney", "London"],
                                    mgr.language_for_area, mgr.mixed_language())
ck("호주 + 영국만 = 전체도 영어", "Overall summary" in full_au and not any(HANGUL.search(l) for l in full_au.splitlines()
                                                                         if "Branch" in l or "summary" in l))

print("\n[7] 설정 화면: 결과 Excel 언어 탭")
from tkinter import messagebox
for n in ("showinfo", "showwarning", "showerror"):
    setattr(messagebox, n, lambda *a, **k: None)
from ui.app import App
app = App(manager=mgr)
app.root.withdraw()
cp = app.pages["chrome"]
app.pages["collect"].choose_file(str(XL))
cp.load_languages()
rowsv = {cp.lang_tree.item(i, "values")[0]: cp.lang_tree.item(i, "values") for i in cp.lang_tree.get_children()}
ck("Area 표에 예약 파일 Area + 지정 Area", {"Seoul", "Busan", "Sydney", "London", "Melbourne", "Paris"} <= set(rowsv), list(rowsv))
ck("Sydney 적용 English", rowsv["Sydney"][4] == "English", rowsv["Sydney"])
cp.region_lang_vars["AUSTRALIA"].set("한국어")
cp.save_languages()
ck("호주 → 한국어 저장", mgr.region_language("AUSTRALIA") == "ko" and mgr.language_for_area("Sydney") == "ko")
ck("Melbourne 은 Area 지정이라 그대로 English", mgr.language_for_area("Melbourne") == "en")
cl = app.pages["collect"]
cl.split_var.set("country")
cl.update_preview()
ck("수집 화면 미리보기에 언어 표시", "[KO]" in cl.files_var.get() and "영국 (London) [EN]" in cl.files_var.get(), cl.files_var.get())
cp.region_lang_vars["AUSTRALIA"].set("English")
cp.save_languages()
res = run("none", out="o6")
app.set_result(res)
rp = app.pages["results"]
ck("결과 화면 Sydney 보고 텍스트 영어", "Sydney summary" in rp._texts[1]["Sydney"])
btns = []
def walk(w):
    for c in w.winfo_children():
        if c.winfo_class() == "TButton":
            btns.append(str(c.cget("text")))
        walk(c)
walk(rp)
ck("복사 버튼에 (EN) 표시", "Sydney 복사 (EN)" in btns and "Seoul 복사" in btns, [b for b in btns if "복사" in b])
app.root.destroy()

print("\n" + ("전부 통과" if not FAIL else f"실패 {len(FAIL)}건"))
for x in FAIL:
    print("  -", x)
sys.exit(1 if FAIL else 0)
