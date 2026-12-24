@echo off & chcp 65001 >nul & (py -3.15 --version >nul 2>nul || (echo. & echo [X] Python 3.15 is not installed. & echo     Install it first, then run this file again: & echo       winget install 9NQ7512CXL7T & echo       py install 3.15 & echo. & pause & exit /b)) & py -3.15 -P -x "%~f0" %* & echo. & pause & goto :eof
# 업데이트: TU 판매를 재고 사이트에 올리기 → 금액 고정 → 단가·재고 → 단가 변경 기록
# 판매관리 엑셀을 연 채로 아무 때나 실행 (여러 번 눌러도 중복 없음)
import contextlib
import datetime as dt
import io
import glob
import importlib.metadata
import json
import os
import re
import shutil
import subprocess
import sys
import unicodedata
import uuid
from collections import defaultdict
from urllib.parse import urlsplit
from pathlib import Path
from typing import NamedTuple, NoReturn

# 검은 창(콘솔)에서 한글이 깨지지 않게
if isinstance(sys.stdout, io.TextIOWrapper):
    sys.stdout.reconfigure(encoding="utf-8")


# 설정 — 엑셀 구조나 재고 사이트 주소가 바뀌면 여기만 고치면 됨
BASE = "https://firstcard.tradinguniversekorea.com"  # 재고 사이트 주소
API = f"{BASE}/api/inventory"  # 재고 사이트 데이터 주소
OWNER = "tuk"  # 재고 사이트의 '우리 소유 재고' (Firstcard 직접 매입 재고는 안 건드림)
APP_DIR = Path.home() / ".fcs_erp"  # 로그인 상태·엑셀·재고 사이트 백업 폴더
OLD_APP_DIR = Path.home() / ".store_sync"  # 예전 이름. 처음 실행할 때 옮김

FCS_ITEMS = "FCS 품목"  # 시트 이름
TU_ITEMS = "TU 품목"
PRICE_LOG = "단가 변경"

FIRST, LAST = 4, 203  # 날짜 시트 판매 표 행 범위 (200줄)
# 판매 표 열 (품목·수량·금액·결제): 왼쪽 FCS, 오른쪽 TU
FCS = dict(item="B", qty="C", amt="D", pay="E")
TU = dict(item="L", qty="M", amt="N", pay="O")

# TU 품목: B 분류·C 품목명·D 단가·E 특가·F 재고·G 품목코드 (3~202행)
# 특가가 숫자면 날짜 시트 금액은 '수량 × 특가' (프로그램은 특가를 안 바꿈)
TU_HEADER = ["분류", "품목명", "단가", "특가", "재고", "품목코드"]  # 2행
# 단가 변경: B 일시·C 품목·D 이전·E 새 단가 (최신이 위)
M_FIRST, M_LAST = 3, 202  # FCS·TU 품목 200줄
LOG_FIRST, LOG_LAST = 3, 2002
M_ROWS = M_LAST - M_FIRST + 1  # FCS·TU 품목 칸 수
LOG_ROWS = LOG_LAST - LOG_FIRST + 1  # 단가 변경 칸 수

# 엑셀 결제 → 재고 사이트 판매유형 (재고 사이트에 현금 칸이 없어 현금은 퍼카결제). 위탁('반품처리')은 안 건드림
KIND = {"카드": "카드결제", "이체": "계좌이체", "현금": "퍼카결제"}
# 퍼카결제는 재고 사이트에서 손으로 넣기도 해서 재고 사이트가 많아도 줄이지 않고 경고만
FCARD = KIND["현금"]
# 이 날짜부터만 재고 사이트 판매를 올림 (프로그램을 쓰기 전 11월 기록은 절대 안 바꿈)
WEB_EDIT_FROM = dt.date(2026, 12, 1)
WEB_LOCKED_UNTIL = WEB_EDIT_FROM - dt.timedelta(days=1)  # 11월 30일
MAX_PRODUCTS_PER_SAVE = 50  # 재고 사이트 간편입력은 한 번에 품목 50개까지
BIG_QTY = 100  # 한 줄 수량이 이보다 크면 오타일 수 있어 경고
EXTRA_ROWS = 100  # 표 아래에 잘못 적은 줄을 찾아볼 행 수

# 패키지 버전 고정 (올릴 땐 여기만 고침)
PACKAGES = {"xlwings": "0.37.8", "playwright": "1.64.1"}

# TU 품목 이름은 괄호 없이 '파동시커 슈링크', 'FB01 슈링크', 'OP18' (매장에서 치기 편하게)
# 재고 사이트 이름 앞에서 떼는 시리즈 이름 (긴 것부터)
SERIES_PREFIXES = ["일판 드래곤볼 ", "드래곤볼 ", "원피스 "]
# 재고 사이트 시리즈 이름이 바뀌어도 같은 분류로 {재고 사이트: 엑셀}
SERIES_ALIASES = {"일판 드래곤볼": "드래곤볼", "일판 원피스": "원피스"}
# 북미는 슈링크뿐이라 상태 생략 (이름은 시트에서 한글로 고쳐 씀)
NO_CONDITION = ["북미 포켓몬"]
SHRINK = "슈링크"
NON_SHRINK = "논슈링크"
TAPE = "테이프"
TAPE_CUT = "테이프컷"
# 논슈링크는 일판 포켓몬에만 있음. 그 밖의 논슈링크·테이프컷·낱팩은 안 다룸
NON_SHRINK_SERIES = "일판 포켓몬"
# 논슈링크 단가 = 슈링크 단가 − 할인액
NON_SHRINK_DISCOUNT = 5000
# 재고 사이트에 있어도 엑셀에 안 넣는 품목코드 (재고 사이트에서 지울 수 없는 잘못 등록된 품목)
SKIP_CODES = {
    "TU-47e95b10-c525-42de-b599-817cf61a9df8",  # 드래곤볼 FB01 슈링크 (실제로는 테이프만 있음)
}

# TU 품목 정렬: 분류 → 이름 → 상태 (재고와 상관없이 고정, 슈링크·논슈링크는 붙어 있음)
GROUPS = ["일판 포켓몬", "북미 포켓몬", "원피스", "드래곤볼"]
CONDITIONS = [SHRINK, NON_SHRINK]
# FCS 품목 정렬: 분류 순서(없는 분류는 맨 뒤) → 품목명
FCS_GROUPS = ["오리파", "일판 포켓몬", "중판 포켓몬", "한판 포켓몬", "북미 포켓몬", "기타 박스", "용품", "직접입력"]


# 작은 도구 함수들
# 출력 모양 통일: 완료 · 확인 · 멈춤 · 안내 · y/N 질문
if os.environ.get("WT_SESSION"):  # Windows Terminal(윈도 11 기본 창): 색 있는 이모지
    OK, WARN, STOP, NOTE, ASK = "✅", "⚠️", "❌", "👉", "❓"
else:  # 옛날 검은 창: 이모지가 깨져서 기호에 색 코드를 입힘 (초록·노랑·빨강·파랑)
    OK, WARN, STOP, NOTE, ASK = (
        f"\033[{c}m{sym}\033[0m" for c, sym in ((32, "✔"), (33, "⚠"), (31, "✖"), (36, "▶"), (36, "?"))
    )


def ok(msg: str) -> None:
    print(f"{OK} {msg}")


def warn(msg: str) -> None:
    print(f"{WARN} {msg}")


def info(msg: str) -> None:
    print(f"{NOTE} {msg}")


def die(msg: str) -> NoReturn:
    print(f"\n{STOP} {msg}")
    sys.exit(1)


def text(v) -> str:
    # 엑셀 칸 값을 비교용 문자열로 (빈칸 → '', 3.0 → '3')
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def is_number(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def num(v) -> int | float:
    return v if is_number(v) else 0


def is_formula(v) -> bool:
    return isinstance(v, str) and v.startswith("=")


def order_of(x, names: list) -> int:
    return names.index(x) if x in names else len(names)


def ask_yes(prompt: str) -> bool:
    # y를 눌러야만 진행 (엔터는 아니오)
    return input(f"{ASK} {prompt}").strip().lower() in ("y", "yes", "ㅛ")


def md(d: dt.date) -> str:
    # 날짜 → '11월 18일'
    return f"{d.month}월 {d.day}일"


def width(s: str) -> int:
    # 검은 창에서 보이는 폭 (한글 2칸)
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in s)


def pad(s: str, w: int) -> str:
    return s + " " * max(0, w - width(s))


def stamp() -> str:
    return dt.datetime.now().strftime("%Y%m%d-%H%M%S")


def keep_recent(folder: Path, pattern: str, n: int = 30) -> None:
    for f in sorted(folder.glob(pattern))[:-n]:
        f.unlink(missing_ok=True)


def col_index(col: str) -> int:
    # 열 글자 → B:O 줄 안 위치 (B → 0)
    return ord(col) - ord("B")


def sheet_date(title: str | None, today: dt.date) -> dt.date | None:
    # 시트 이름 → 날짜 ('10월30일' → 2026-10-30). 연도가 없어서 오늘과 가장 가까운 해로 봄
    m = re.fullmatch(r"\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일\s*", title or "")
    if not m:
        return None
    month, day = map(int, m.groups())
    dates = []
    for year in (today.year - 1, today.year, today.year + 1):
        try:
            dates.append(dt.date(year, month, day))
        except ValueError:  # 13월, 2월30일 같은 없는 날짜
            pass
    return min(dates, key=lambda d: abs(d - today), default=None)


# 시트 보호 허용 항목 (보호를 잠깐 풀었다 다시 걸 때 그대로 살림)
PROTECT_ALLOW = [
    f"Allow{n}"
    for n in (
        "FormattingCells",
        "FormattingColumns",
        "FormattingRows",
        "InsertingColumns",
        "InsertingRows",
        "InsertingHyperlinks",
        "DeletingColumns",
        "DeletingRows",
        "Sorting",
        "Filtering",
        "UsingPivotTables",
    )
]


# 엑셀 연결 (xlwings): 열려 있는 판매관리 파일을 찾아서 읽고 쓰기
class ExcelBook:
    def __init__(self) -> None:
        import xlwings as xw

        cands = [b for app in xw.apps for b in app.books if TU_ITEMS in [s.name for s in b.sheets]]
        if not cands:
            die("판매관리 엑셀이 열려 있지 않아요. 파일을 열고 다시 실행해 주세요.")
        if len(cands) > 1:
            die("판매관리 엑셀이 여러 개 열려 있어요. 하나만 열어 두고 다시 실행해 주세요.")
        self.wb = cands[0]
        self.path = Path(self.wb.fullname)
        # 시트 객체는 한 번만 가져옴 (엑셀 왕복 줄이기)
        self.sheets = {s.name: s for s in self.wb.sheets}
        ok(f"엑셀 연결: {self.wb.name}")

    def active_name(self) -> str:
        return self.wb.sheets.active.name

    def sheet_names(self) -> list[str]:
        return list(self.sheets)

    def read(self, sheet: str, addr: str) -> list[list]:
        # 값 읽기 (수식 칸은 결과), 항상 [[행], ...] 모양
        return self.sheets[sheet].range(addr).options(ndim=2).value

    def formulas(self, sheet: str, addr: str) -> list[list]:
        # 수식 읽기 (수식이 아닌 칸은 값이 글자로)
        return self.sheets[sheet].range(addr).options(ndim=2).formula

    @contextlib.contextmanager
    def manual_calc(self):
        # 작업 중엔 자동 계산을 꺼서 빠르게. 계산 방식은 파일에 저장되니 저장 전에 꼭 되돌림
        app = self.wb.app
        before = app.calculation
        app.calculation = "manual"
        try:
            yield
        finally:
            try:
                app.calculation = before
                app.calculate()
            except Exception:
                warn("엑셀 계산을 자동으로 되돌리지 못했어요. 엑셀 [수식] → [계산 옵션] → [자동]을 눌러 주세요.")

    @contextlib.contextmanager
    def _unlocked(self, sheet: str, strict: bool = True):
        # 보호된 시트는 잠깐 풀고 쓴 뒤 다시 잠금. strict=False면 못 풀어도 오류만 냄 (표시 형식 등)
        api = self.sheets[sheet].api
        try:
            locked = bool(api.ProtectContents)
        except Exception:  # 윈도우 엑셀이 아니면 확인 못 함 → 그냥 씀
            locked = False
        opts = {}
        if locked:
            try:
                opts = {
                    "DrawingObjects": bool(api.ProtectDrawingObjects),
                    "Scenarios": bool(api.ProtectScenarios),
                    **{n: bool(getattr(api.Protection, n)) for n in PROTECT_ALLOW},
                }
            except Exception:
                opts = {}
            try:
                api.Unprotect()
                if api.ProtectContents:  # 암호 창을 취소한 경우 등
                    raise RuntimeError("still protected")
            except Exception as e:
                if not strict:
                    raise RuntimeError(f"'{sheet}' 보호 해제 실패") from e
                die(
                    f"'{sheet}' 시트 보호를 풀지 못했어요. 암호를 걸었다면 풀고, "
                    "칸을 입력하는 중이면 Enter나 Esc를 누르고 다시 실행해 주세요."
                )
        try:
            yield
        finally:
            if locked:
                try:
                    api.Protect(Contents=True, **opts)
                except Exception:  # 옵션을 못 넘기는 엑셀이면 기본 설정으로라도 다시 잠금
                    try:
                        api.Protect()
                    except Exception:
                        warn(f"'{sheet}' 시트 보호가 풀린 채예요. 검토 → 시트 보호로 다시 잠가 주세요.")

    def write(self, sheet: str, addr: str, rows: list[list]) -> None:
        with self._unlocked(sheet):
            self.sheets[sheet].range(addr).value = rows

    def date_format(self, sheet: str, addr: str, fmt: str) -> None:
        try:
            with self._unlocked(sheet, strict=False):
                self.sheets[sheet].range(addr).number_format = fmt
        except Exception:
            pass

    def backup(self) -> None:
        # 마지막 저장본을 '.fcs_erp\excel-backup'에 복사 (최근 30개)
        bdir = APP_DIR / "excel-backup"
        bdir.mkdir(parents=True, exist_ok=True)
        stem, ext = self.path.stem, self.path.suffix
        try:
            shutil.copy2(self.path, bdir / f"{stem}_{stamp()}{ext}")
        except Exception as e:
            # 원드라이브 파일·디스크 꽉 참 등. 백업 없이 바꾸면 되돌릴 수 없음
            warn(f"엑셀 백업이 안 됐어요: {e}")
            if not ask_yes("백업 없이 계속할까요? (y/N) "):
                die("백업이 안 돼서 멈췄어요. 파일을 PC에 저장한 뒤 다시 실행해 주세요.")
        digit = "[0-9]"
        keep_recent(bdir, f"{glob.escape(stem)}_{digit * 8}-{digit * 6}{glob.escape(ext)}")

    def save(self) -> None:
        # 저장이 실패해도 값은 엑셀에 있으니 Ctrl+S 안내
        try:
            self.wb.save()
            ok(f"엑셀 저장: {self.wb.name}")
        except Exception:
            warn(
                "엑셀 자동 저장이 안 됐어요. 값은 다 들어가 있으니 엑셀에서 Ctrl+S로 직접 저장해 주세요 "
                "(읽기 전용·보호된 보기이거나, 다운로드·메일에서 바로 연 파일이면 저장이 막혀요)."
            )


# 1) 판매 읽기: 날짜 시트 TU 표를 (품목코드, 재고 사이트 판매유형)별로 합산
# 이상해서 건너뛴 줄이 있으면 unsure=True (빠진 합계라 재고 사이트를 줄이면 안 됨)
def read_tu_sales(
    book: ExcelBook, sheet: str, codes: dict[str, str]
) -> tuple[dict[tuple[str, str], int], list[str], bool]:
    # L:O = 품목·수량·금액·결제
    # 표 아래에 잘못 적은 줄도 읽어서 알려줌
    rows = book.read(sheet, f"{TU['item']}{FIRST}:{TU['pay']}{LAST + EXTRA_ROWS}")
    totals, problems, unsure = defaultdict(int), [], False
    for i, (item, qty, amt, pay) in enumerate(rows):
        item, pay, x = text(item), text(pay), FIRST + i
        if not item:
            continue  # 빈 줄
        if x > LAST:
            problems.append(f"{x}행 '{item}': 표({LAST}행) 아래에 있어요 → 표 안으로 옮겨 주세요")
            unsure = True
            continue
        code = codes.get(item)
        if not code:  # 이름 오타·재고 사이트에 없는 품목 (엑셀에서도 빨간색)
            problems.append(f"{x}행 '{item}': TU 품목에 없거나 품목코드가 없어요 → 재고 사이트에 안 올려요")
            unsure = True  # 이 판매가 빠진 합계라 재고 사이트를 줄이면 안 됨
            continue
        if not pay and is_number(amt) and amt == 0:
            continue  # 0원 서비스 (결제 없음) → 재고 사이트에 안 올림
        if pay not in KIND:
            problems.append(f"{x}행 '{item}': 결제 '{pay}' → 건너뛰어요")
            unsure = True
            continue
        if qty == 0:
            continue  # 수량 0 = 판매 취소 (재고 사이트에서도 빠짐)
        if not is_number(qty) or qty < 0 or qty != int(qty):
            problems.append(f"{x}행 '{item}': 수량 '{qty}' → 건너뛰어요")
            unsure = True
            continue
        if qty > BIG_QTY:
            problems.append(f"{x}행 '{item}': 수량 {int(qty)} → 오타가 아닌지 확인해 주세요")
        totals[(code, KIND[pay])] += int(qty)
    return dict(totals), problems, unsure


# 2) 재고 사이트 판매를 엑셀과 같게: 엑셀이 많으면 추가, 적으면 줄임 (y를 눌러야만)
def is_closed(q: dict) -> bool:
    return bool(q.get("monthClosed") or (q.get("closing") or {}).get("closed"))


def quantities(q: dict) -> dict[tuple[str, str], int]:
    # 재고 사이트 간편입력 → {(품목코드, 판매유형): 수량} (0인 칸은 뺌)
    out = defaultdict(int)
    for i in q.get("items", []):
        out[(i["productId"], i["kind"])] += int(i["quantity"])
    return {k: v for k, v in out.items() if v}


def push_sales(
    web: "Web",  # 아래쪽에 정의된 클래스라 이름을 따옴표로
    d: dt.date,
    excel: dict[tuple[str, str], int],
    names: dict[str, str],
    unsure: bool = False,
) -> None:
    def label(pid: str) -> str:
        return names.get(pid, pid)

    q = web.quick_sheet(d)
    if q.get("monthClosed"):
        warn("이번 달이 재고 사이트에서 마감돼 판매는 올리지 않아요.")
        return
    if (q.get("closing") or {}).get("closed"):
        warn(f"{md(d)}은 재고 사이트에서 이미 마감돼 판매는 올리지 않아요.")
        return
    before = quantities(q)  # 모든 판매유형 (저장 후 확인용)
    webq = {k: v for k, v in before.items() if k[1] in KIND.values()}

    # 재고 사이트를 엑셀 수량으로 맞춤 (하루 총수량이라 다시 눌러도 중복 없음)
    # 건너뛴 줄이 있거나 TU 표가 비어 있으면 줄이지 않고 '확인 필요'만
    can_reduce = not unsure and bool(excel)
    ups, cut_rows, fc_more, adds, checks, same = [], [], [], 0, 0, 0
    keys = sorted(set(excel) | set(webq), key=lambda k: (label(k[0]), k[1]))
    nw = max([width("품목")] + [width(label(k[0])) for k in keys])
    print(f"\n[재고 사이트 판매 비교] {d}")
    if keys:
        print(f"{pad('품목', nw)}  {pad('결제', 8)}  엑셀  사이트")
    for k in keys:
        e, w = excel.get(k, 0), webq.get(k, 0)
        row = f"{pad(label(k[0]), nw)}  {pad(k[1], 8)}  {e:>4}  {w:>6}"
        if e == w:
            same += 1
            print(row + f" {OK} 완료")
        elif e < w and k[1] == FCARD:  # 재고 사이트에서 손으로 넣은 퍼카결제일 수 있음
            fc_more.append(f"{label(k[0])} 엑셀 현금 {e}·재고 사이트 퍼카결제 {w}")
            print(row + f" {WARN} 재고 사이트가 많음")
        elif e < w and not (can_reduce and k[0] in names):
            # TU 품목에 없는 재고 사이트 품목은 엑셀에 적을 수 없으니 줄이지 않음
            checks += 1
            print(row + f" {WARN} 확인 필요")
        else:
            ups.append({"productId": k[0], "kind": k[1], "quantity": e})
            if e > w:
                adds += 1
                print(row + " → 추가")
            else:
                cut_rows.append(f"{label(k[0])} {k[1]} {w}→{e}")
                print(row + " → 줄임")
    print(f"완료 {same} · 추가 {adds} · 줄임 {len(cut_rows)} · 확인 필요 {checks}")
    if fc_more:
        warn(
            f"재고 사이트 퍼카결제가 엑셀 현금보다 많아 줄이지 않았어요 ({', '.join(fc_more)}). "
            "재고 사이트에서 손으로 넣은 게 맞는지, 엑셀에 현금 판매를 빠뜨리지 않았는지 확인하세요."
        )
    if checks:
        if unsure:
            why = "위 건너뛴 줄"
        elif not excel:
            why = "이 시트 TU 표가 비어 있음"
        else:
            why = "TU 품목 시트에 없는 재고 사이트 품목"
        warn(f"{why} 때문에 '확인 필요' 줄은 재고 사이트에 저장하지 않았어요. 엑셀을 고치고 다시 실행하세요.")
    if not ups:
        return
    if d > dt.date.today():  # 연도가 잘못 잡힌 시트 (예: 내년에 남아 있는 '11월17일')
        warn(f"{md(d)}은 아직 안 온 날짜라 재고 사이트에 올리지 않아요.")
        return
    if d < WEB_EDIT_FROM:  # 비교표만 보여주고 저장은 안 함
        warn(
            f"재고 사이트 판매는 {md(WEB_EDIT_FROM)}부터 올려요. "
            f"{md(WEB_LOCKED_UNTIL)}까지 기록은 바꾸지 않아요 (재고 사이트에서 직접 확인)."
        )
        return

    if cut_rows:  # 실수로 y를 누르지 않게 줄어드는 판매를 한 번 더 보여줌
        warn("재고 사이트에서 줄어드는 판매: " + ", ".join(cut_rows))
    if not ask_yes(f"재고 사이트에 {len(ups)}건 저장할까요? (추가 {adds} · 줄임 {len(cut_rows)}) (y/N) "):
        warn("판매 저장은 건너뛰었어요.")
        return

    # 저장 전 재고 사이트 상태를 파일로 남김 (문제가 생기면 보고 되돌림)
    snap = save_web_snapshot(d, q)
    ok(f"저장 전 재고 사이트 상태 백업: {snap}")

    # 바뀐 칸만 50개씩 저장. 재고 사이트는 품목·결제별로 덮어써서 안 보낸 칸은 그대로 (0이면 비워짐)
    chunks, cur, ids = [], [], set()
    for it in ups:
        if it["productId"] not in ids and len(ids) >= MAX_PRODUCTS_PER_SAVE:
            chunks.append(cur)
            cur, ids = [], set()
        cur.append(it)
        ids.add(it["productId"])
    chunks.append(cur)
    expect = dict(before)  # 저장하면서 재고 사이트가 이렇게 돼 있어야 함
    for i, chunk in enumerate(chunks, 1):
        if len(chunks) > 1:
            # 중간에 멈춰도 다시 실행하면 나머지만 올라감
            info(f"저장 중 {i}/{len(chunks)} (중간에 멈추면 다시 실행)")
        # y를 기다리는 동안 재고 사이트가 바뀌었거나 마감됐으면 덮어쓰지 않고 멈춤
        q = web.quick_sheet(d)
        if is_closed(q):
            die(f"그사이 재고 사이트에서 {md(d)}이 마감됐어요. 판매 저장을 멈췄어요.")
        if quantities(q) != expect:
            die("비교한 뒤에 재고 사이트 판매가 바뀌었어요 (다른 사람이 수정 중). 덮어쓰지 않고 멈췄어요. 다시 실행해 주세요.")
        web.post(
            "quick-sheet",
            {
                "id": str(uuid.uuid4()),
                "owner": OWNER,
                "revision": q.get("revision"),
                "closingRevision": (q.get("closing") or {}).get("revision", 0),
                "date": d.isoformat(),
                "note": "엑셀 자동 입력",
                "items": chunk,
            },
        )
        expect.update({(it["productId"], it["kind"]): it["quantity"] for it in chunk})
        expect = {k: v for k, v in expect.items() if v}  # 0인 칸은 재고 사이트에서 없어짐

    # 저장 후 다시 불러와서 정말 들어갔는지 확인
    after = quantities(web.quick_sheet(d))
    bad = [it for it in ups if after.get((it["productId"], it["kind"]), 0) != it["quantity"]]
    if bad:
        die(f"저장 후 확인해 보니 {len(bad)}건이 반영되지 않았어요: {bad}")
    # 안 보낸 칸(반품처리·입고)이 그대로인지도 확인 (재고 사이트 저장 방식이 바뀌면 여기서 잡힘)
    sent = {(it["productId"], it["kind"]) for it in ups}
    lost = [
        f"{label(k[0])} {k[1]} {before.get(k, 0)}→{after.get(k, 0)}"
        for k in sorted(set(before) | set(after))
        if k not in sent and after.get(k, 0) != before.get(k, 0)
    ]
    if lost:
        die(f"저장 후 재고 사이트에서 보내지 않은 {len(lost)}건이 바뀌었어요: {', '.join(lost)}\n  저장 전 상태: {snap}")
    ok(f"재고 사이트에 {len(ups)}건 저장 확인 (추가 {adds} · 줄임 {len(cut_rows)}, 나머지는 그대로예요)")


def save_web_snapshot(d: dt.date, q: dict) -> Path:
    bdir = APP_DIR / "web-backup"
    bdir.mkdir(parents=True, exist_ok=True)
    path = bdir / f"quick-sheet_{stamp()}_{d.isoformat()}.json"
    path.write_text(json.dumps(q, ensure_ascii=False, indent=2), "utf-8")
    keep_recent(bdir, "quick-sheet_*.json")
    return path


# 3) FCS 품목 정렬·검사
def sort_fcs_items(book: ExcelBook, raw: list[list]) -> list[list]:
    def key(r: list) -> tuple:
        cat = text(r[0])
        group = order_of(cat, FCS_GROUPS)
        return group, text(r[1]).casefold()

    rows = sorted((r for r in raw if any(text(v) for v in r)), key=key)
    rows += [[None] * 3] * (M_ROWS - len(rows))
    if rows != raw:
        book.write(FCS_ITEMS, f"B{M_FIRST}:D{M_LAST}", rows)
        ok(f"{FCS_ITEMS}: 분류·품목명 순으로 정렬했어요")
    return rows


def price_table(rows) -> dict[str, int | float]:
    return {text(n): num(p) for n, p in rows if text(n)}


def check_fcs_rows(book: ExcelBook, sheet: str, prices: dict) -> list[str]:
    rows = book.read(sheet, f"{FCS['item']}{FIRST}:{FCS['pay']}{LAST}")
    problems = []
    for i, (item, _qty, amt, pay) in enumerate(rows):
        item, pay, x = text(item), text(pay), FIRST + i
        if not item:
            continue
        if item not in prices:
            problems.append(f"{x}행 '{item}': FCS 품목에 없어요 → 금액 0으로 잡혀요")
        if not pay and num(amt) != 0:  # 0원 서비스는 결제 없어도 됨
            problems.append(f"{x}행 '{item}': 결제가 비어 있어요 → 카드·현금·이체 합계에서 빠져요")
    return problems


# 금액 고정: 품목이 적힌 줄의 금액 수식을 숫자로 바꿈 (판 시점 가격으로 남기기)
# 직접 쓴 금액(싱글카드·할인·서비스)과 빈 줄은 그대로. 수량을 고칠 땐 금액도 직접 고치기
def freeze_amounts(book: ExcelBook, sheet: str, prices: dict[str, dict]) -> int:
    # 고정한 줄 수를 돌려줌. 이미 고정된 시트는 수식 읽기 한 번으로 끝남
    forms = book.formulas(sheet, f"B{FIRST}:O{LAST}")
    cols_ia = [(col_index(c["item"]), col_index(c["amt"])) for c in (FCS, TU)]
    if not any(text(rf[ii]) and is_formula(rf[ia]) for rf in forms for ii, ia in cols_ia):
        return 0
    vals = book.read(sheet, f"B{FIRST}:O{LAST}")
    total = 0
    for table, cols in (("FCS", FCS), ("TU", TU)):
        ii, iq, ia = (col_index(cols[k]) for k in ("item", "qty", "amt"))
        out, n = [], 0
        for rv, rf in zip(vals, forms, strict=True):
            item, qty, v, fm = text(rv[ii]), rv[iq], rv[ia], rf[ia]
            is_f = is_formula(fm)
            # 목록에 없는 품목·수량 빈칸은 0으로 굳으면 나중에 못 고쳐서 수식 그대로
            if is_f and item in prices[table] and num(qty) > 0:
                if not is_number(v):
                    v = num(qty) * prices[table][item]
                out.append([v])
                n += 1
            else:  # 빈 줄·위 경우의 수식, 직접 쓴 숫자, 빈칸은 그대로
                out.append([fm if is_f else v])
        if n:
            col = cols["amt"]
            book.write(sheet, f"{col}{FIRST}:{col}{LAST}", out)
        total += n
    return total


# 4) TU 품목 갱신: 재고 사이트 단가·재고 반영, 신상품 추가, 분류·이름순 정렬
def handled(p: dict) -> bool:
    # 신상품으로 추가할지: SKIP_CODES, 북미 낱팩(영어 'pack'으로 끝남), 테이프컷, 일판 포켓몬 외 논슈링크는 안 함
    cond = p.get("condition", "")
    if p.get("id") in SKIP_CODES or str(p.get("name", "")).casefold().endswith("pack") or cond == TAPE_CUT:
        return False
    return cond != NON_SHRINK or category(p) == NON_SHRINK_SERIES


def display_name(p: dict) -> str:
    # 재고 사이트 품목 → TU 품목 이름 ('원피스 OP17' 테이프 → 'OP17', 'fb03' → 'FB03')
    name, series, cond = p["name"], p.get("series", ""), p.get("condition", "")
    name = re.sub(r"\bfb(?=\d)", "FB", name)
    for prefix in SERIES_PREFIXES:
        if name.startswith(prefix):
            name = name.removeprefix(prefix)
            break
    return name if not cond or series in NO_CONDITION or cond == TAPE else f"{name} {cond}"


def category(p: dict) -> str:
    s = p.get("series", "")
    return SERIES_ALIASES.get(s) or s


def product_key(r: dict) -> tuple:
    base, _, cond = r["name"].rpartition(" ")
    if cond not in CONDITIONS:  # 상태가 안 붙은 이름 (북미·테이프)
        base, cond = r["name"], ""
    # 대소문자 무시, 숫자는 크기순 (OP9 < OP10)
    base = re.sub(r"\d+", lambda m: m.group().zfill(6), base.casefold())
    group = order_of(r["cat"], GROUPS)
    rank = order_of(cond, CONDITIONS)
    return group, base, rank


def base_name(name: str) -> str | None:
    # 논슈링크면 짝 슈링크 품목 이름, 아니면 None (예: '151 논슈링크' → '151 슈링크')
    if name.endswith(f" {NON_SHRINK}"):
        return name.removesuffix(NON_SHRINK) + SHRINK
    return None


def clean_products(state: dict) -> tuple[list[dict], list[str]]:
    # 재고 사이트 품목 검사: = + - @ 로 시작하면 엑셀이 수식으로 읽어서 건너뜀. 단가·재고가 숫자가 아니면 없음·0
    def bad_text(v) -> bool:
        v = "" if v is None else str(v)
        return v[:1] in ("=", "+", "-", "@") or any(ord(c) < 32 for c in v)

    products, skipped = [], []
    for p in state.get("products", []):
        texts = [p.get(k) for k in ("id", "name", "series", "condition")]
        if not p.get("id") or not p.get("name") or any(map(bad_text, texts)):
            skipped.append(repr(p.get("name"))[:40])
            continue
        p = dict(p)
        if not is_number(p.get("priceGross")):
            p["priceGross"] = None
        if not is_number(p.get("currentStock")):
            p["currentStock"] = 0
        products.append(p)
    return products, skipped


class TuPlan(NamedTuple):
    rows: list[dict]  # 새 TU 품목 줄 (정렬 끝남)
    changed: list[tuple]  # 단가 바뀐 품목 (이름, 이전 단가, 새 단가)
    added: list[str]  # 신상품 이름
    gone: list[str]  # 재고 사이트에서 없어진 품목 이름
    new_items: list[tuple]  # 단가 변경에 기록할 신상품 (이름, 단가)


def plan_tu_items(raw: list[list], products: list[dict]) -> TuPlan:
    rows: list[dict] = [
        dict(cat=text(b), name=text(c), price=d, stock=e, special=sp, code=text(g))
        for b, c, d, sp, e, g in raw
        if text(c)
    ]
    by_code = {r["code"]: r for r in rows if r["code"]}
    # 코드 없이 직접 적은 줄 (같은 이름의 재고 사이트 품목이 나오면 코드만 붙임)
    no_code = {r["name"]: r for r in rows if not r["code"]}
    # 재고 사이트에서 '제거됨' 품목은 없는 것으로 봄
    active = {p["id"]: p for p in products if not p.get("archivedAt")}
    used = {r["name"] for r in rows}

    changed, added = [], []
    r: dict | None
    for code, p in active.items():
        name = display_name(p)
        r = by_code.get(code) or no_code.pop(name, None)
        is_new = r is None
        if r is None:  # 엑셀에 없는 재고 사이트 품목 → 신상품으로 추가
            if not handled(p) or (p.get("priceGross") is None and not p.get("currentStock")):
                continue  # 안 다루는 품목, 단가도 재고도 없는 품목은 추가 안 함
            if name in used:  # 이름이 겹치면 판매가 엉뚱한 품목으로 가니 코드를 붙여 구분 (시트에서 고쳐 씀)
                name = f"{name} {code}"
            r = {"cat": category(p), "name": name, "price": None, "special": None}
            rows.append(r)
            used.add(name)
            added.append(r["name"])
        r["code"] = code
        g = p.get("priceGross")  # 재고 사이트 단가 (부가세 포함)
        # 논슈링크는 제외 (슈링크 단가에서 계산)
        if g is not None and base_name(r["name"]) is None:
            if not is_new and g != r["price"]:
                changed.append((r["name"], r["price"], g))
            r["price"] = g

    # 재고는 재고 사이트 값. 재고 사이트에서 없어진 품목은 줄은 남기고 재고 0
    gone = []
    for r in rows:
        if r["code"] in active:
            r["stock"] = active[r["code"]].get("currentStock") or 0
        elif r["code"]:
            r["stock"] = 0
            gone.append(r["name"])

    price_by_name = {r["name"]: r["price"] for r in rows}
    for r in rows:
        pair = base_name(r["name"])
        if pair and is_number(price_by_name.get(pair)):
            r["price"] = price_by_name[pair] - NON_SHRINK_DISCOUNT

    if len(rows) > M_ROWS:
        die(f"TU 품목이 {len(rows)}개라 {M_ROWS}줄을 넘어요.")
    rows.sort(key=lambda r: (*product_key(r), r["name"]))
    # 단가 변경에 기록할 신상품 (논슈링크·단가 없는 것 제외)
    new_items = [(n, price_by_name[n]) for n in added if base_name(n) is None and is_number(price_by_name[n])]
    return TuPlan(rows, changed, added, gone, new_items)


def write_tu_items(book: ExcelBook, plan: TuPlan, before: list[list]) -> None:
    rows, changed, added = plan.rows, plan.changed, plan.added
    # B:G에 쓰기. 특가는 직원이 쓴 값 그대로 (품목을 따라감)
    out = [[r["cat"], r["name"], r["price"], r["special"], r["stock"], r["code"]] for r in rows]
    out += [[None] * 6] * (M_ROWS - len(out))
    if out != before:  # 바뀐 게 없으면 안 씀 (쓰면 날짜 시트 금액 수식이 전부 다시 계산됨)
        book.write(TU_ITEMS, f"B{M_FIRST}:G{M_LAST}", out)

    # 갱신 시각 (E1:F1이 합쳐져 있어 시간까지 보임)
    now = dt.datetime.now().replace(second=0, microsecond=0)
    for sh in (TU_ITEMS, PRICE_LOG):
        book.write(sh, "E1", [[now]])  # 한 칸도 [[값]] 모양으로
        book.date_format(sh, "E1", "yyyy-mm-dd hh:mm")

    in_stock = sum(1 for r in rows if num(r["stock"]) > 0)
    print(f"\n[TU 품목] 재고 있는 품목 {in_stock}개 · 전체 {len(rows)}개")
    nw = max(map(width, [n for n, *_ in changed] + added), default=0)
    for n, o, g in changed:
        old = f"{o:,.0f}" if is_number(o) else "-"
        print(f"단가 변경    {pad(n, nw)}  {old:>10} → {g:>10,.0f}")
    for n in added:
        print(f"신상품 추가  {n}")
    if plan.gone:
        warn(f"재고 사이트에서 없어진 품목은 엑셀에 남겨 뒀어요: {', '.join(plan.gone)}")

    order = {r["name"]: i for i, r in enumerate(rows)}
    log_price_changes(book, changed, plan.new_items, order, now)


# 5) 단가 변경 기록: 이번 변경을 기존 기록 위에 (최신이 위, 일시는 분까지)
def log_price_changes(
    book: ExcelBook,
    changed: list[tuple],
    new_items: list[tuple],
    order: dict[str, int],
    now: dt.datetime,
) -> None:
    if not changed and not new_items:
        return
    new = [[now, n, o, g] for n, o, g in changed] + [[now, n, None, g] for n, g in new_items]
    new.sort(key=lambda r: order.get(r[1], len(order)))
    old = [r for r in book.read(PRICE_LOG, f"B{LOG_FIRST}:E{LOG_LAST}") if any(text(v) for v in r)]
    rows = (new + old)[:LOG_ROWS]
    rows += [[None] * 4] * (LOG_ROWS - len(rows))
    book.write(PRICE_LOG, f"B{LOG_FIRST}:E{LOG_LAST}", rows)
    book.date_format(PRICE_LOG, f"B{LOG_FIRST}:B{LOG_LAST}", "mm-dd hh:mm")
    ok(f"{PRICE_LOG}: {len(new)}건 기록")


# 재고 사이트 접속: 전용 브라우저에 로그인 상태를 저장해 두고 API 호출
class Web:
    def __enter__(self) -> "Web":
        # Mac에는 playwright가 없어 VS Code가 못 찾는다고 표시함 (매장 PC에는 설치됨)
        from playwright.sync_api import sync_playwright  # pyright: ignore[reportMissingImports]

        self.pw = sync_playwright().start()
        self._launch(headless=True)  # 화면 없이 시작
        # 인터넷이 끊겼으면 바로 알리고, 로그인 안 돼 있으면 창을 띄워 로그인
        status = self._session()
        if status is None:
            die("재고 사이트에 연결할 수 없어요. 인터넷 연결을 확인하고 다시 실행해 주세요.")
        if not status:
            self.ctx.close()
            self._launch(headless=False)
            page = self._page()
            page.goto(BASE)
            info("열린 브라우저 창에서 로그인해 주세요. 로그인되면 자동으로 계속돼요 (최대 5분).")
            try:
                for _ in range(150):
                    page.wait_for_timeout(2000)
                    if self._session():
                        break
                else:
                    die("로그인을 확인하지 못했어요.")
            except Exception:
                die("로그인 창이 닫혔어요. 다시 실행해서 로그인해 주세요.")
            # 창을 닫으면 로그인이 풀리는 사이트도 있어 이 창으로 계속 (다음부턴 창 없이)
            ok("로그인 확인. 창은 작업이 끝나면 자동으로 닫혀요.")
        return self

    def _launch(self, headless: bool) -> None:
        # 로그인 상태가 저장되는 전용 크롬 창 (평소 쓰는 크롬과 따로)
        prof = APP_DIR / "browser-profile"
        prof.mkdir(parents=True, exist_ok=True)
        # 샌드박스를 켠 채 실행 ('--no-sandbox' 경고 안 뜸)
        self.ctx = self.pw.chromium.launch_persistent_context(
            str(prof), channel="chrome", headless=headless, chromium_sandbox=True
        )

    def _page(self):
        return self.ctx.pages[0] if self.ctx.pages else self.ctx.new_page()

    def _session(self) -> bool | None:
        # 로그인 상태: True 로그인됨 · False 로그인 안 됨 · None 연결 안 됨
        try:
            r = self.ctx.request.get(f"{API}/session")
        except Exception:  # 응답 자체가 없음 = 인터넷·사이트 문제 (로그인 문제 아님)
            return None
        if r.status in (401, 403):
            return False
        if not r.ok:  # 점검 중(503) 같은 사이트 문제
            return None
        try:
            return bool((r.json() or {}).get("name"))
        except Exception:  # JSON 대신 로그인 페이지가 옴
            return False

    def get(self, path: str, params: dict | None = None):
        try:
            r = self.ctx.request.get(
                f"{API}/{path}",
                params=params,
                headers={"Cache-Control": "no-store"},
            )
        except Exception:
            die("재고 사이트 연결이 끊겼어요. 다시 실행해 주세요.")
        if not r.ok:
            die(f"재고 사이트 조회 실패 ({r.status}): {path}")
        try:
            return r.json()
        except Exception:  # 로그인 풀림·점검 중이면 JSON 대신 웹페이지가 옴
            die(f"재고 사이트 응답을 읽지 못했어요: {path} — 다시 실행해서 로그인해 주세요.")

    def quick_sheet(self, d: dt.date) -> dict:
        return self.get("quick-sheet", {"date": d.isoformat(), "owner": OWNER})

    def post(self, path: str, body: dict) -> dict:
        # 저장: 사이트 화면 안에서 보내야 받아줌. 잠금 날짜 이전은 여기서 한 번 더 막음
        try:
            bd = dt.date.fromisoformat(body["date"])
        except (KeyError, TypeError, ValueError):
            bd = None
        if bd is None or bd < WEB_EDIT_FROM:
            die(f"{md(WEB_LOCKED_UNTIL)}까지 재고 사이트 기록은 바꾸지 않아요.")
        js = (
            "async ([url, body]) => {"
            " const r = await fetch(url, {"
            "  method: 'POST', credentials: 'same-origin',"
            "  headers: {'Content-Type': 'application/json'}, body});"
            " return {status: r.status, ok: r.ok, text: await r.text()};"
            "}"
        )
        try:
            page = self._page()
            u, b = urlsplit(page.url), urlsplit(BASE)
            if (u.scheme, u.netloc) != (b.scheme, b.netloc):  # 사이트 탭이 아니면 이동
                # 같은 주소 요청이면 되니 화면 뼈대까지만 기다림
                page.goto(BASE, wait_until="domcontentloaded")
            r = page.evaluate(
                js,
                [
                    f"{API}/{path}",
                    json.dumps(body, ensure_ascii=False),
                ],
            )
        except Exception:
            die("저장 중에 재고 사이트 연결이 끊겼어요. 다시 실행하면 이미 저장된 건 '완료'로 나오고 남은 것만 올라가요.")
        try:
            data = json.loads(r["text"])
        except Exception:
            data = {}
        if not isinstance(data, dict):  # 글자만 온 응답
            data = {}
        if not r["ok"]:
            msg = str(data.get("error") or data.get("message") or r["status"])
            if r["status"] == 409:
                msg += (
                    " — 다른 사람이 동시에 고쳤거나, 그날 기준 재고 사이트 재고가 모자라요. "
                    "다시 실행해 보고, 또 나오면 재고 사이트 재고를 확인해 주세요."
                )
            die(f"재고 사이트 저장 실패 ({r['status']}): {msg}")
        return data

    def __exit__(self, *exc) -> None:
        self.ctx.close()
        self.pw.stop()


# 전체 순서 (아무 때나 실행해도 됨)
def dated_sheets(book: ExcelBook, today: dt.date) -> dict[str, dt.date]:
    return {name: d for name in book.sheet_names() if (d := sheet_date(name, today)) is not None}


def pick_sheet(book: ExcelBook, dated: dict[str, dt.date], today: dt.date) -> tuple[str, dt.date] | tuple[None, None]:
    # 대상 시트: 보고 있는 날짜 시트(오늘이 아니면 물어봄) → 오늘 시트 → None
    name = book.active_name()
    if name in dated:
        if dated[name] == today:
            return name, dated[name]
        if ask_yes(
            f"오늘은 {md(today)}인데 '{name}' 시트가 열려 있어요. '{name}' 시트에 올릴까요? (y: {name} / N: 오늘 시트) "
        ):
            return name, dated[name]
    for name, d in dated.items():
        if d == today:
            return name, d
    return None, None


def run_update(book: ExcelBook) -> None:
    today = dt.date.today()
    dated = dated_sheets(book, today)
    name, d = pick_sheet(book, dated, today)
    if name:
        ok(f"대상 시트: {name}")
    else:
        warn("날짜 시트가 없어서 판매는 건너뛰고 단가·재고만 갱신해요.")

    # 칸 순서가 다른 양식이면 특가·재고·코드가 섞이니 멈춤
    header = [text(v) for v in book.read(TU_ITEMS, "B2:G2")[0]]
    if header != TU_HEADER:
        die(
            f"'{TU_ITEMS}' 2행 제목이 {TU_HEADER} 와 달라요. "
            "특가 칸이 있는 새 엑셀 양식인지(단가·특가·재고 순) 확인해 주세요."
        )

    tu_raw = book.read(TU_ITEMS, f"B{M_FIRST}:G{M_LAST}")
    fcs_raw = sort_fcs_items(book, book.read(FCS_ITEMS, f"B{M_FIRST}:D{M_LAST}"))
    prices = {
        "FCS": price_table((c, p) for _b, c, p in fcs_raw),
        # 금액 고정용 단가: 특가가 있으면 특가 (엑셀 수식과 같게)
        "TU": price_table((c, sp if is_number(sp) else p) for _b, c, p, sp, _e, _g in tu_raw),
    }

    codes = {text(c): text(g) for _b, c, _p, _sp, _e, g in tu_raw if text(c) and text(g)}
    excel: dict[tuple[str, str], int] = {}
    unsure = False
    if name:
        # 같은 날짜 시트가 둘이면 어느 쪽인지 몰라 멈춤
        same_day = [s for s, sd in dated.items() if sd == d]
        if len(same_day) > 1:
            die(f"{d} 날짜 시트가 여러 개예요: {', '.join(same_day)}. 하나만 남기고 다시 실행해 주세요.")
        excel, problems, unsure = read_tu_sales(book, name, codes)
        # TU 박스를 FCS 표(왼쪽)에 적었으면 그 판매가 빠진 합계라 재고 사이트를 줄이면 안 됨
        fcs_items = [text(r[0]) for r in book.read(name, f"{FCS['item']}{FIRST}:{FCS['item']}{LAST}")]
        for x, item in enumerate(fcs_items, FIRST):
            if item in codes:
                problems.append(f"FCS {x}행 '{item}': TU 품목이에요 → 오른쪽 TU 표에 적어 주세요")
                unsure = True
        for p in problems:
            warn(p)

    # 재고 사이트: 판매 올리기 → 최신 단가·재고 받기
    with Web() as web:
        if name and d:  # (d는 name이 있으면 항상 있음. 타입 검사용)
            push_sales(web, d, excel, {c: n for n, c in codes.items()}, unsure)
        # 단가·재고는 항상 이번 달 기준
        state = web.get("state", {"month": today.strftime("%Y-%m")})
    products, skipped = clean_products(state if isinstance(state, dict) else {})
    if skipped:
        warn(f"재고 사이트 품목 값이 이상해서 건너뛰었어요: {', '.join(skipped)}")

    if name:
        # FCS 표 확인 (엑셀에서도 빨간색, 금액을 0으로 고친 서비스는 제외)
        for p in check_fcs_rows(book, name, prices["FCS"]):
            warn(f"FCS {p}")

    # 금액 고정은 단가 갱신 '전에' (판 시점 가격). 대상 시트 + 최근 40일 시트
    since = today - dt.timedelta(days=40)
    past = [s for s, sd in dated.items() if since <= sd < today and s != name]
    for sheet in ([name] if name else []) + past:
        n = freeze_amounts(book, sheet, prices)
        if n:
            ok(f"금액 고정: {sheet} 시트 {n}줄을 숫자로 바꿨어요")

    # 저장을 묻는 동안 특가 등을 고쳤을 수 있어 다시 읽음
    tu_raw = book.read(TU_ITEMS, f"B{M_FIRST}:G{M_LAST}")
    write_tu_items(book, plan_tu_items(tu_raw, products), tu_raw)
    ok("모든 작업 완료")
    info("TU 품목 시트 재고와 진열대 실셈을 맞춰 보세요.")


# 실행 준비: 크롬 확인, 패키지(xlwings·playwright)가 없거나 버전이 다르면 설치
def chrome_installed() -> bool:
    bases = [
        os.environ.get("ProgramFiles"),
        os.environ.get("ProgramFiles(x86)"),
        os.environ.get("LOCALAPPDATA"),
    ]
    return any((Path(base) / "Google" / "Chrome" / "Application" / "chrome.exe").exists() for base in bases if base)


def installed(pkg: str) -> str | None:
    try:
        return importlib.metadata.version(pkg)
    except importlib.metadata.PackageNotFoundError:
        return None


def prepare() -> None:
    if not chrome_installed():
        die("크롬을 설치해 주세요.")
    missing = [f"{m}=={v}" for m, v in PACKAGES.items() if installed(m) != v]
    if not missing:
        return
    if os.environ.get("STORE_SYNC_RESTARTED"):  # 다시 시작했는데도 없으면 멈춤
        die(f"패키지 설치를 확인하지 못했어요: {', '.join(missing)}")
    info(f"필요한 패키지를 설치해요 (1~2분): {', '.join(missing)}")
    cmd = [sys.executable, "-m", "pip", "install", *missing]
    if subprocess.run(cmd).returncode != 0:
        die("패키지 설치가 안 됐어요. 인터넷 연결을 확인하고 다시 실행해 주세요.")
    # 새로 설치한 패키지(pywin32 등)는 파이썬을 새로 켜야 잡혀서 한 번 다시 실행
    ok("패키지 설치 완료. 다시 시작해요.")
    env = os.environ | {"STORE_SYNC_RESTARTED": "1"}
    sys.exit(subprocess.run([sys.executable, *sys.orig_argv[1:]], env=env).returncode)


def main() -> None:
    if os.name == "nt":
        os.system("")  # 옛날 검은 창에서도 색 코드가 보이게 켜는 방법
    prepare()  # 크롬·패키지 확인
    if OLD_APP_DIR.exists() and not APP_DIR.exists():
        OLD_APP_DIR.rename(APP_DIR)  # 로그인·백업 그대로 이어서 씀
    try:
        book = ExcelBook()
        book.backup()  # 바꾸기 전에 백업
        with book.manual_calc():
            run_update(book)
        book.save()  # 엑셀 저장
    except Exception as e:
        # 칸을 입력하는 중이면 엑셀이 프로그램 요청을 거절함 (com_error)
        if "com_error" not in type(e).__name__:
            raise
        die(f"엑셀이 응답하지 않아요 ({e}). 칸을 입력하는 중이면 Enter나 Esc를 누르고 다시 실행해 주세요.")


if __name__ == "__main__":
    main()
