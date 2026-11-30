@echo off & chcp 65001 >nul & (py -3.15 --version >nul 2>nul || (echo. & echo [X] Python 3.15 is not installed. & echo     Install it first, then run this file again: & echo       winget install 9NQ7512CXL7T & echo       py install 3.15 & echo. & pause & exit /b)) & py -3.15 -P -x "%~f0" %* & echo. & pause & goto :eof
# 업데이트: TU 판매 웹 올리기 → 금액 고정 → 단가·재고 → 단가 변경 기록
# 판매관리 엑셀을 연 채로 아무 때나 실행 (여러 번 눌러도 중복 없음)
# 처음 실행 때 필요한 패키지를 알아서 설치함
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


# 설정 — 엑셀 구조나 웹 주소가 바뀌면 여기만 고치면 됨
BASE = "https://firstcard.tradinguniversekorea.com"  # 재고 사이트 주소
API = f"{BASE}/api/inventory"  # 재고 사이트 데이터 주소
OWNER = "tuk"  # 웹의 '우리 소유 재고' (Firstcard 직접 매입 재고는 안 건드림)
APP_DIR = Path.home() / ".store_sync"  # 로그인 상태·엑셀 백업 저장 폴더

FCS_ITEMS = "FCS 품목"  # 시트 이름
TU_ITEMS = "TU 품목"
PRICE_LOG = "단가 변경"

FIRST, LAST = 4, 203  # 날짜 시트 판매 표 행 범위 (200줄)
# 판매 표 열 (품목·수량·금액·결제): 왼쪽 FCS, 오른쪽 TU
FCS = dict(item="B", qty="C", amt="D", pay="E")
TU = dict(item="L", qty="M", amt="N", pay="O")

# TU 품목: B 분류·C 품목명·D 단가·E 특가·F 재고·G 품목코드 (3~202행), E1 갱신
# 특가에 숫자가 있으면 날짜 시트 금액이 '수량 × 특가' (프로그램은 특가를 안 바꿈)
TU_HEADER = ["분류", "품목명", "단가", "특가", "재고", "품목코드"]  # 2행
# 단가 변경: B 일시·C 품목·D 이전·E 새 단가 (3~2002행, 최신이 위), E1 갱신
M_FIRST, M_LAST = 3, 202  # FCS·TU 품목 200줄
LOG_FIRST, LOG_LAST = 3, 2002
M_ROWS = M_LAST - M_FIRST + 1  # FCS·TU 품목 칸 수
LOG_ROWS = LOG_LAST - LOG_FIRST + 1  # 단가 변경 칸 수

# 엑셀 결제 → 웹 판매유형 (웹에 현금 칸이 없어 현금은 퍼카결제로)
# 위탁(웹 화면 이름 '반품처리')은 안 쓰고, 웹에 있어도 건드리지 않음
KIND = {"카드": "카드결제", "이체": "계좌이체", "현금": "퍼카결제"}
# 퍼카결제는 웹에서 손으로 넣는 경우가 있어 웹이 많아도 줄이지 않고 경고만
FCARD = KIND["현금"]
# 웹 판매는 이 날짜(12월 1일 포함)부터만 올림. 프로그램을 쓰기 전인 11월까지 기록은 절대 안 바꿈
WEB_EDIT_FROM = dt.date(2026, 12, 1)
WEB_LOCKED_UNTIL = WEB_EDIT_FROM - dt.timedelta(days=1)  # 11월 30일
MAX_PRODUCTS_PER_SAVE = 50  # 웹 간편입력은 한 번에 품목 50개까지
BIG_QTY = 100  # 한 줄 수량이 이보다 크면 오타일 수 있어 경고
EXTRA_ROWS = 100  # 표 아래에 잘못 적은 줄을 찾아볼 행 수

# 패키지 버전 고정: 새 버전이 나와도 확인한 버전만 씀 (올릴 땐 여기만 고침)
PACKAGES = {"xlwings": "0.37.8", "playwright": "1.64.1"}

# TU 품목 이름 = 웹 이름 + 상태 (예: '파동시커 슈링크', 'FB01 슈링크'). 테이프는 상태를 안 붙임 ('OP18')
# 괄호 없이 띄어쓰기만: 매장에서 직접 칠 때 편하게
# 웹 이름 앞의 시리즈 이름은 뗌 ('원피스 OP17' → 'OP17'). 긴 것부터
SERIES_PREFIXES = ["일판 드래곤볼 ", "드래곤볼 ", "원피스 "]
# 웹 시리즈 이름이 바뀌어도 같은 TU 품목 분류로 ({웹 이름: 엑셀 분류})
SERIES_ALIASES = {"일판 드래곤볼": "드래곤볼", "일판 원피스": "원피스"}
# 북미 포켓몬은 슈링크뿐이라 상태를 안 붙임 (이름은 TU 품목 시트에서 한글로 고쳐 씀)
NO_CONDITION = ["북미 포켓몬"]
# 웹 상태 이름. 테이프는 이름에 상태를 안 붙임 ('원피스 OP18' 테이프 → 'OP18')
SHRINK = "슈링크"
NON_SHRINK = "논슈링크"
TAPE = "테이프"
TAPE_CUT = "테이프컷"
# 논슈링크는 일판 포켓몬에만 있음. 다른 분류의 논슈링크·테이프컷과 낱팩은 웹에 있어도 안 다룸
NON_SHRINK_SERIES = "일판 포켓몬"
# 논슈링크 단가 = 같은 품목 슈링크 단가 − 할인액
NON_SHRINK_DISCOUNT = 5000

# TU 품목 정렬: 분류 순서 → 상품 이름순 → 상태 순서 (재고와 상관없이 고정된 순서)
# 같은 상품의 슈링크·논슈링크는 항상 붙어서 나옴
GROUPS = ["일판 포켓몬", "북미 포켓몬", "원피스", "드래곤볼"]
CONDITIONS = [SHRINK, NON_SHRINK]
# FCS 품목 정렬: 이 분류 순서(목록에 없는 분류는 맨 뒤) → 분류 안에서는 품목명순
FCS_GROUPS = ["오리파", "일판 포켓몬", "중판 포켓몬", "한판 포켓몬", "기타 박스", "용품", "직접입력"]


# 작은 도구 함수들
# 출력 모양 통일: 끝난 작업 · 확인할 것 · 멈춤 · 진행 중·직원이 할 일 · y/N 질문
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
    # 오류 메시지를 보여주고 멈춤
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
    # 숫자인지 (True/False는 숫자로 안 봄)
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def num(v) -> int | float:
    # 숫자면 그대로, 아니면 0
    return v if is_number(v) else 0


def is_formula(v) -> bool:
    # 엑셀 칸이 수식인지 ('='로 시작하는 글자)
    return isinstance(v, str) and v.startswith("=")


def order_of(x, names: list) -> int:
    # 목록 안 순서 (목록에 없으면 맨 뒤): 정렬용
    return names.index(x) if x in names else len(names)


def ask_yes(prompt: str) -> bool:
    # y를 눌러야만 진행 (그냥 엔터면 아니오)
    return input(f"{ASK} {prompt}").strip().lower() in ("y", "yes", "ㅛ")


def md(d: dt.date) -> str:
    # 날짜 → '11월 18일'
    return f"{d.month}월 {d.day}일"


def width(s: str) -> int:
    # 검은 창에서 보이는 폭 (한글은 2칸)
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in s)


def pad(s: str, w: int) -> str:
    # 보이는 폭 기준으로 오른쪽을 빈칸으로 채움 (한글이 섞여도 줄이 맞게)
    return s + " " * max(0, w - width(s))


def stamp() -> str:
    # 백업 파일 이름에 붙이는 시각 (예: 20261112-183005)
    return dt.datetime.now().strftime("%Y%m%d-%H%M%S")


def keep_recent(folder: Path, pattern: str, n: int = 30) -> None:
    # 백업 폴더에서 최근 n개만 남기고 지움
    for f in sorted(folder.glob(pattern))[:-n]:
        f.unlink(missing_ok=True)


def col_index(col: str) -> int:
    # 열 글자 → B:O로 읽은 줄 안의 위치 (B → 0, C → 1, ...)
    return ord(col) - ord("B")


def sheet_date(title: str | None, today: dt.date) -> dt.date | None:
    # 시트 이름 → 날짜 ('10월30일' → 2026-10-30), 날짜 시트가 아니면 None
    # 시트 이름엔 연도가 없어서, 작년·올해·내년 중 오늘과 가장 가까운 날짜로 봄
    # (12월31일 시트를 1월 1일 새벽에 실행해도 2026-12-31, 미리 만든 시트는 올해)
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

        # 열린 파일 중 'TU 품목' 시트가 있는 것 찾기
        cands = [b for app in xw.apps for b in app.books if TU_ITEMS in [s.name for s in b.sheets]]
        if not cands:
            die("판매관리 엑셀이 열려 있지 않아요. 파일을 열고 다시 실행해 주세요.")
        if len(cands) > 1:
            die("판매관리 엑셀이 여러 개 열려 있어요. 하나만 열어 두고 다시 실행해 주세요.")
        self.wb = cands[0]
        self.path = Path(self.wb.fullname)
        # 시트 이름 목록·시트 객체는 한 번만 가져옴 (엑셀 왕복 줄이기)
        self.sheets = {s.name: s for s in self.wb.sheets}
        ok(f"엑셀 연결: {self.wb.name}")

    def active_name(self) -> str:
        # 지금 보고 있는 시트 이름
        return self.wb.sheets.active.name

    def sheet_names(self) -> list[str]:
        return list(self.sheets)

    def read(self, sheet: str, addr: str) -> list[list]:
        # 범위 값 읽기 (수식 칸은 계산 결과), 항상 [[행], [행], ...] 모양
        return self.sheets[sheet].range(addr).options(ndim=2).value

    def formulas(self, sheet: str, addr: str) -> list[list]:
        # 범위 수식 읽기 (수식이 아니면 값이 글자로 옴)
        return self.sheets[sheet].range(addr).options(ndim=2).formula

    @contextlib.contextmanager
    def manual_calc(self):
        # 작업하는 동안 엑셀 자동 계산을 끔: 날짜 시트 수식이 1만 개가 넘어서
        # 프로그램이 쓸 때마다 전부 다시 계산하면 느림. 끝나면(중간에 멈춰도) 되돌리고 한 번만 계산
        # 계산 방식은 파일에도 저장되니 저장 전에 반드시 되돌림 (main에서 save보다 먼저 끝남)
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
        # 보호된 시트(단가 변경 등)는 잠깐 풀고 쓴 뒤 다시 잠금 (암호 없는 보호만)
        # strict=False면 못 풀어도 멈추지 않고 오류만 냄 (표시 형식처럼 없어도 되는 작업)
        api = self.sheets[sheet].api
        try:
            locked = bool(api.ProtectContents)
        except Exception:  # 윈도우 엑셀이 아니면 확인 못 함 → 그냥 씀
            locked = False
        opts = {}
        if locked:
            # 다시 잠글 때 원래 보호 옵션(서식 허용 등)을 그대로 살리려고 기억해 둠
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
        # 범위에 값 쓰기
        with self._unlocked(sheet):
            self.sheets[sheet].range(addr).value = rows

    def date_format(self, sheet: str, addr: str, fmt: str) -> None:
        # 칸 표시 형식 지정 (보이는 모양만 바꿈), 안 되면 그냥 넘어감
        try:
            with self._unlocked(sheet, strict=False):
                self.sheets[sheet].range(addr).number_format = fmt
        except Exception:
            pass

    def backup(self) -> None:
        # 마지막 저장본을 '.store_sync\excel-backup'에 복사 (최근 30개 유지)
        bdir = APP_DIR / "excel-backup"
        bdir.mkdir(parents=True, exist_ok=True)
        stem, ext = self.path.stem, self.path.suffix
        try:
            shutil.copy2(self.path, bdir / f"{stem}_{stamp()}{ext}")
        except Exception as e:
            # 원드라이브에서 연 파일·디스크 꽉 참 등. 백업 없이 바꾸면 되돌릴 수 없음
            warn(f"엑셀 백업이 안 됐어요: {e}")
            if not ask_yes("백업 없이 계속할까요? (y/N) "):
                die("백업이 안 돼서 멈췄어요. 파일을 PC에 저장한 뒤 다시 실행해 주세요.")
        # 이 파일 백업만: '이름_20261112-183005.xlsx' 모양만 정리
        # ('이름_2.xlsx'처럼 이름이 비슷한 다른 파일 백업은 안 건드림)
        digit = "[0-9]"
        keep_recent(bdir, f"{glob.escape(stem)}_{digit * 8}-{digit * 6}{glob.escape(ext)}")

    def save(self) -> None:
        # 저장이 실패해도 값은 이미 엑셀에 있으니, 멈추지 않고 Ctrl+S 안내
        try:
            self.wb.save()
            ok(f"엑셀 저장: {self.wb.name}")
        except Exception:
            warn(
                "엑셀 자동 저장이 안 됐어요. 값은 다 들어가 있으니 엑셀에서 Ctrl+S로 직접 저장해 주세요 "
                "(읽기 전용·보호된 보기이거나, 다운로드·메일에서 바로 연 파일이면 저장이 막혀요)."
            )


# 1) 판매 읽기: 날짜 시트 TU 표를 (품목코드, 웹 판매유형)별로 합산
# 품목·결제·수량이 이상해 건너뛴 줄이 있으면 unsure=True (그 판매가 빠진 합계라 웹을 줄이면 안 됨)
# 예) 카드 2 + 이체 1 + 현금 1 → {(PK005,'카드결제'): 2, (PK005,'계좌이체'): 1, (PK005,'퍼카결제'): 1}
def read_tu_sales(
    book: ExcelBook, sheet: str, codes: dict[str, str]
) -> tuple[dict[tuple[str, str], int], list[str], bool]:
    # L:O = 품목·수량·금액·결제
    # 표 아래(LAST+1행~)에 잘못 적은 줄도 같이 읽어서 알려줌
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
        if not code:  # 이름 오타·웹에 없는 품목 (엑셀에서도 빨간색)
            problems.append(f"{x}행 '{item}': TU 품목에 없거나 품목코드가 없어요 → 웹에 안 올려요")
            unsure = True  # 이 판매가 빠진 합계라 웹을 줄이면 안 됨
            continue
        if not pay and is_number(amt) and amt == 0:
            continue  # 0원 서비스 (결제 없음) → 웹에 안 올림
        if pay not in KIND:
            problems.append(f"{x}행 '{item}': 결제 '{pay}' → 건너뛰어요")
            unsure = True
            continue
        if qty == 0:
            continue  # 수량 0 = 판매 취소 (웹에서도 빠짐)
        if not is_number(qty) or qty < 0 or qty != int(qty):
            problems.append(f"{x}행 '{item}': 수량 '{qty}' → 건너뛰어요")
            unsure = True
            continue
        if qty > BIG_QTY:
            problems.append(f"{x}행 '{item}': 수량 {int(qty)} → 오타가 아닌지 확인해 주세요")
        totals[(code, KIND[pay])] += int(qty)
    return dict(totals), problems, unsure


# 2) 웹 판매를 엑셀과 같게: 엑셀이 많으면 추가, 적으면 줄임 (y를 눌러야만)
def is_closed(q: dict) -> bool:
    # 웹에서 이번 달이나 그날이 마감됐는지
    return bool(q.get("monthClosed") or (q.get("closing") or {}).get("closed"))


def quantities(q: dict) -> dict[tuple[str, str], int]:
    # 웹 간편입력 → {(품목코드, 판매유형): 수량} (같은 칸이 여러 줄이면 합산, 0인 칸은 뺌)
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

    # 웹에 지금 저장된 그날 간편입력(우리 소유) 불러오기
    q = web.quick_sheet(d)
    if q.get("monthClosed"):
        warn("이번 달이 웹에서 마감돼 판매는 올리지 않아요.")
        return
    if (q.get("closing") or {}).get("closed"):
        warn(f"{md(d)}은 웹에서 이미 마감돼 판매는 올리지 않아요.")
        return
    before = quantities(q)  # 모든 판매유형 (저장 후 확인용)
    webq = {k: v for k, v in before.items() if k[1] in KIND.values()}

    # 웹을 엑셀 수량으로 맞춤 (하루 총수량이라 다시 눌러도 중복 없음)
    # 엑셀에서 지우거나 줄인 판매는 웹에서도 줄임. 단, 건너뛴 줄이 있거나
    # 시트 TU 표가 통째로 비어 있으면(다른 시트에 입력 등) 줄이지 않고 '확인 필요'만
    can_reduce = not unsure and bool(excel)
    ups, cut_rows, fc_more, adds, checks, same = [], [], [], 0, 0, 0
    keys = sorted(set(excel) | set(webq), key=lambda k: (label(k[0]), k[1]))
    nw = max([width("품목")] + [width(label(k[0])) for k in keys])
    print(f"\n[웹 판매 비교] {d}")
    if keys:
        print(f"{pad('품목', nw)}  {pad('결제', 8)}  엑셀    웹")
    for k in keys:
        e, w = excel.get(k, 0), webq.get(k, 0)
        row = f"{pad(label(k[0]), nw)}  {pad(k[1], 8)}  {e:>4}  {w:>4}"
        if e == w:
            same += 1
            print(row + f" {OK} 완료")
        elif e < w and k[1] == FCARD:  # 웹에서 손으로 넣은 퍼카결제일 수 있음
            fc_more.append(f"{label(k[0])} 엑셀 현금 {e}·웹 퍼카결제 {w}")
            print(row + f" {WARN} 웹이 많음")
        elif e < w and not (can_reduce and k[0] in names):
            # TU 품목에 없는 웹 품목은 엑셀에 적을 수 없으니 줄이지 않음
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
            f"웹 퍼카결제가 엑셀 현금보다 많아 줄이지 않았어요 ({', '.join(fc_more)}). "
            "웹에서 손으로 넣은 게 맞는지, 엑셀에 현금 판매를 빠뜨리지 않았는지 확인하세요."
        )
    if checks:
        if unsure:
            why = "위 건너뛴 줄"
        elif not excel:
            why = "이 시트 TU 표가 비어 있음"
        else:
            why = "TU 품목 시트에 없는 웹 품목"
        warn(f"{why} 때문에 '확인 필요' 줄은 웹에 저장하지 않았어요. 엑셀을 고치고 다시 실행하세요.")
    if not ups:
        return
    if d > dt.date.today():  # 연도가 잘못 잡힌 시트 (예: 내년에 남아 있는 '11월17일')
        warn(f"{md(d)}은 아직 안 온 날짜라 웹에 올리지 않아요.")
        return
    if d < WEB_EDIT_FROM:  # 비교표만 보여주고 저장은 안 함
        warn(
            f"웹 판매는 {md(WEB_EDIT_FROM)}부터 올려요. "
            f"{md(WEB_LOCKED_UNTIL)}까지 기록은 바꾸지 않아요 (웹에서 직접 확인)."
        )
        return

    # y를 눌러야만 저장 (그냥 엔터면 건너뜀)
    if cut_rows:  # 실수로 y를 누르지 않게 줄어드는 판매를 한 번 더 보여줌
        warn("웹에서 줄어드는 판매: " + ", ".join(cut_rows))
    if not ask_yes(f"웹에 {len(ups)}건 저장할까요? (추가 {adds} · 줄임 {len(cut_rows)}) (y/N) "):
        warn("판매 저장은 건너뛰었어요.")
        return

    # 저장 전 웹 상태를 파일로 남겨 둠 (문제가 생기면 이걸 보고 되돌림)
    snap = save_web_snapshot(d, q)
    ok(f"저장 전 웹 상태 백업: {snap}")

    # 50개씩 나눠서 저장 (웹 화면의 '변경 내용 저장'과 같은 요청)
    # 바뀐 품목만 보냄. 웹은 품목·결제별로 덮어써서 안 보낸 품목은 그대로 남음
    # (0을 보내면 그 칸이 비워짐. 웹 화면도 같은 방식)
    chunks, cur, ids = [], [], set()
    for it in ups:
        if it["productId"] not in ids and len(ids) >= MAX_PRODUCTS_PER_SAVE:
            chunks.append(cur)
            cur, ids = [], set()
        cur.append(it)
        ids.add(it["productId"])
    chunks.append(cur)
    expect = dict(before)  # 저장하면서 웹이 이렇게 돼 있어야 함
    for i, chunk in enumerate(chunks, 1):
        if len(chunks) > 1:
            # 중간에 멈추면 앞 묶음은 이미 저장된 상태. 다시 실행하면 나머지만 올라감
            info(f"저장 중 {i}/{len(chunks)} (중간에 멈추면 다시 실행)")
        # 최신 버전 번호 받기. y를 기다리는 동안 다른 사람이 웹을 고쳤거나
        # 마감했으면 덮어쓰지 않고 멈춤 (비교표가 이미 옛날 것이라서)
        q = web.quick_sheet(d)
        if is_closed(q):
            die(f"그사이 웹에서 {md(d)}이 마감됐어요. 판매 저장을 멈췄어요.")
        if quantities(q) != expect:
            die("비교한 뒤에 웹 판매가 바뀌었어요 (다른 사람이 수정 중). 덮어쓰지 않고 멈췄어요. 다시 실행해 주세요.")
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
        expect = {k: v for k, v in expect.items() if v}  # 0인 칸은 웹에서 없어짐

    # 저장 후 다시 불러와서 정말 들어갔는지 확인
    after = quantities(web.quick_sheet(d))
    bad = [it for it in ups if after.get((it["productId"], it["kind"]), 0) != it["quantity"]]
    if bad:
        die(f"저장 후 확인해 보니 {len(bad)}건이 반영되지 않았어요: {bad}")
    # 안 보낸 칸(반품처리·입고 포함)이 바뀌지 않았는지도 확인
    # (웹이 '그날 목록 전체'나 품목 단위로 덮어쓰는 방식으로 바뀌면 여기서 잡힘)
    sent = {(it["productId"], it["kind"]) for it in ups}
    lost = [
        f"{label(k[0])} {k[1]} {before.get(k, 0)}→{after.get(k, 0)}"
        for k in sorted(set(before) | set(after))
        if k not in sent and after.get(k, 0) != before.get(k, 0)
    ]
    if lost:
        die(f"저장 후 웹에서 보내지 않은 {len(lost)}건이 바뀌었어요: {', '.join(lost)}\n  저장 전 상태: {snap}")
    ok(f"웹에 {len(ups)}건 저장 확인 (추가 {adds} · 줄임 {len(cut_rows)}, 나머지는 그대로예요)")


def save_web_snapshot(d: dt.date, q: dict) -> Path:
    # 저장 직전 웹 간편입력을 '.store_sync\web-backup'에 JSON으로 (최근 30개)
    bdir = APP_DIR / "web-backup"
    bdir.mkdir(parents=True, exist_ok=True)
    path = bdir / f"quick-sheet_{stamp()}_{d.isoformat()}.json"
    path.write_text(json.dumps(q, ensure_ascii=False, indent=2), "utf-8")
    keep_recent(bdir, "quick-sheet_*.json")
    return path


# 3) FCS 품목 정렬·검사
def sort_fcs_items(book: ExcelBook, raw: list[list]) -> list[list]:
    # FCS 품목(B 분류·C 품목명·D 판매가)을 정렬해서 돌려줌. 순서가 이미 맞으면 엑셀에 안 씀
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
    # 품목 시트의 (품목명, 가격) 줄들 → {품목명: 가격}
    return {text(n): num(p) for n, p in rows if text(n)}


def check_fcs_rows(book: ExcelBook, sheet: str, prices: dict) -> list[str]:
    # FCS 표에서 확인이 필요한 줄 (B:E = 품목·수량·금액·결제)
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


# 금액 고정: 품목이 적힌 줄의 금액 수식을 그때 계산된 숫자로 바꿈
# 대상 시트와 지난 날짜 시트 모두
# (수량을 고칠 땐 금액도 직접 고치기)
# 직접 쓴 금액(싱글카드·할인·서비스)과 빈 줄 수식은 그대로 둠
def freeze_amounts(book: ExcelBook, sheet: str, prices: dict[str, dict]) -> int:
    # prices = {'FCS': {품목: 단가}, 'TU': {품목: 단가}}, 고정한 줄 수를 돌려줌
    # 두 표(B:O)를 수식 한 번에 읽고, 고정할 줄이 있을 때만 값도 읽음
    # (이미 고정된 지난 시트는 읽기 한 번으로 끝남)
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
            # 입력된 줄의 수식 → 숫자. 목록에 없는 품목(오타·새 품목)이나 수량 빈칸은
            # 0으로 굳으면 나중에 고쳐도 안 돌아와서 수식 그대로 둠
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


# 4) TU 품목 갱신: 웹 단가·재고 반영, 신상품 추가, 분류·이름순 정렬
def handled(p: dict) -> bool:
    # 신상품으로 추가할 웹 품목인지: 북미 낱팩('... pack'), 테이프컷, 일판 포켓몬이 아닌 논슈링크는 추가 안 함
    # ('하이클래스팩' 같은 일판 박스가 빠지지 않게 영어 'pack'으로 끝날 때만)
    cond = p.get("condition", "")
    if str(p.get("name", "")).casefold().endswith("pack") or cond == TAPE_CUT:
        return False
    return cond != NON_SHRINK or category(p) == NON_SHRINK_SERIES


def display_name(p: dict) -> str:
    # 웹 품목 → TU 품목 이름 (예: '원피스 OP17' 테이프 → 'OP17', '파동시커' 슈링크 → '파동시커 슈링크')
    # 드래곤볼 'fb03'처럼 소문자로 올라온 번호는 대문자로 ('드래곤볼 fb03' → 'FB03')
    name, series, cond = p["name"], p.get("series", ""), p.get("condition", "")
    name = re.sub(r"\bfb(?=\d)", "FB", name)
    for prefix in SERIES_PREFIXES:
        if name.startswith(prefix):
            name = name.removeprefix(prefix)
            break
    return name if not cond or series in NO_CONDITION or cond == TAPE else f"{name} {cond}"


def category(p: dict) -> str:
    # 웹 카테고리 → TU 품목 분류 (웹에서 '일판 원피스'로 이름이 바뀌어도 같은 분류로)
    s = p.get("series", "")
    return SERIES_ALIASES.get(s) or s


def product_key(r: dict) -> tuple:
    # 정렬용 (분류 번호, 상품 이름, 상태 번호): 상태만 다른 줄은 상품 이름이 같음
    base, _, cond = r["name"].rpartition(" ")
    if cond not in CONDITIONS:  # 상태가 안 붙은 이름 (북미·테이프)
        base, cond = r["name"], ""
    # 대소문자 구분 없이, 숫자는 크기순 (OP9 < OP10)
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
    # 웹 품목을 엑셀에 쓰기 전에 검사 (사이트가 이상한 값을 줘도 엑셀이 안 망가지게)
    # 글자가 = + - @ 로 시작하면 엑셀이 수식으로 받아들여서 그 품목은 건너뜀
    # 단가·재고가 숫자가 아니면 단가는 없음, 재고는 0으로 봄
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
    # plan_tu_items 계산 결과 (write_tu_items가 엑셀에 씀)
    rows: list[dict]  # 새 TU 품목 줄 (정렬 끝남)
    changed: list[tuple]  # 단가 바뀐 품목 (이름, 이전 단가, 새 단가)
    added: list[str]  # 신상품 이름
    gone: list[str]  # 웹에서 없어진 품목 이름
    new_items: list[tuple]  # 단가 변경에 기록할 신상품 (이름, 단가)


def plan_tu_items(raw: list[list], products: list[dict]) -> TuPlan:
    # 엑셀에 쓰기 전에 새 TU 품목을 계산만 함 (금액 고정할 품목을 먼저 알기 위해)
    # raw = 지금 TU 품목 시트 B:G
    # 한 줄 = 품목 하나 (값이 글자·숫자·None 섞여 있어서 dict로만 표시)
    rows: list[dict] = [
        dict(cat=text(b), name=text(c), price=d, stock=e, special=sp, code=text(g))
        for b, c, d, sp, e, g in raw
        if text(c)
    ]
    by_code = {r["code"]: r for r in rows if r["code"]}
    # 코드 없이 직접 적어 둔 줄 (같은 이름의 웹 품목이 나오면 거기에 코드만 붙임)
    no_code = {r["name"]: r for r in rows if not r["code"]}
    # 웹에서 '제거됨' 품목은 없는 것으로 봄
    active = {p["id"]: p for p in products if not p.get("archivedAt")}
    used = {r["name"] for r in rows}

    changed, added = [], []
    r: dict | None
    for code, p in active.items():
        name = display_name(p)
        r = by_code.get(code) or no_code.pop(name, None)
        is_new = r is None
        if r is None:  # 엑셀에 없는 웹 품목 → 신상품으로 추가
            if not handled(p) or (p.get("priceGross") is None and not p.get("currentStock")):
                continue  # 안 다루는 품목, 단가도 재고도 없는 품목은 추가 안 함
            if name in used:  # 이름이 겹치면 판매가 엉뚱한 품목으로 가니 코드를 붙여 구분 (시트에서 고쳐 씀)
                name = f"{name} {code}"
            r = {"cat": category(p), "name": name, "price": None, "special": None}
            rows.append(r)
            used.add(name)
            added.append(r["name"])
        r["code"] = code
        g = p.get("priceGross")  # 웹 단가 (부가세 포함)
        # 논슈링크는 제외 (슈링크 단가에서 계산)
        if g is not None and base_name(r["name"]) is None:
            if not is_new and g != r["price"]:
                changed.append((r["name"], r["price"], g))
            r["price"] = g

    # 재고는 웹 값 그대로. 웹에서 없어졌거나 '제거됨'이면 줄은 남기고 재고 0
    # (예전 재고가 남아 '재고 있음'으로 위에 뜨지 않게)
    gone = []
    for r in rows:
        if r["code"] in active:
            r["stock"] = active[r["code"]].get("currentStock") or 0
        elif r["code"]:
            r["stock"] = 0
            gone.append(r["name"])

    # 논슈링크 단가 = 짝 슈링크 단가 − 할인액
    price_by_name = {r["name"]: r["price"] for r in rows}
    for r in rows:
        pair = base_name(r["name"])
        if pair and is_number(price_by_name.get(pair)):
            r["price"] = price_by_name[pair] - NON_SHRINK_DISCOUNT

    if len(rows) > M_ROWS:
        die(f"TU 품목이 {len(rows)}개라 {M_ROWS}줄을 넘어요.")
    rows.sort(key=lambda r: (*product_key(r), r["name"]))
    # 단가 변경 기록할 신상품 (논슈링크, 단가 없는 신상품은 기록 안 함)
    # 기록하는 품목은 짝 계산(할인)과 상관없어서 위 price_by_name을 그대로 씀
    new_items = [(n, price_by_name[n]) for n in added if base_name(n) is None and is_number(price_by_name[n])]
    return TuPlan(rows, changed, added, gone, new_items)


def write_tu_items(book: ExcelBook, plan: TuPlan, before: list[list]) -> None:
    rows, changed, added = plan.rows, plan.changed, plan.added
    # 시트에 쓰기 (B 분류·C 품목명·D 단가·E 특가·F 재고·G 품목코드)
    # 특가는 직원이 쓴 값 그대로 (줄 순서가 바뀌어도 그 품목을 따라감)
    out = [[r["cat"], r["name"], r["price"], r["special"], r["stock"], r["code"]] for r in rows]
    out += [[None] * 6] * (M_ROWS - len(out))
    if out != before:  # 바뀐 게 없으면 안 씀 (쓰면 날짜 시트 금액 수식이 전부 다시 계산됨)
        book.write(TU_ITEMS, f"B{M_FIRST}:G{M_LAST}", out)

    # 갱신 시각 (TU 품목·단가 변경 E1): E1:F1이 합쳐져 있어 시간까지 보임
    now = dt.datetime.now().replace(second=0, microsecond=0)
    for sh in (TU_ITEMS, PRICE_LOG):
        book.write(sh, "E1", [[now]])  # 한 칸도 [[값]] 모양으로
        book.date_format(sh, "E1", "yyyy-mm-dd hh:mm")

    # 결과 안내
    in_stock = sum(1 for r in rows if num(r["stock"]) > 0)
    print(f"\n[TU 품목] 재고 있는 품목 {in_stock}개 · 전체 {len(rows)}개")
    nw = max(map(width, [n for n, *_ in changed] + added), default=0)
    for n, o, g in changed:
        old = f"{o:,.0f}" if is_number(o) else "-"
        print(f"단가 변경    {pad(n, nw)}  {old:>10} → {g:>10,.0f}")
    for n in added:
        print(f"신상품 추가  {n}")
    if plan.gone:
        warn(f"웹에서 없어진 품목은 엑셀에 남겨 뒀어요: {', '.join(plan.gone)}")

    order = {r["name"]: i for i, r in enumerate(rows)}
    log_price_changes(book, changed, plan.new_items, order, now)


# 5) 단가 변경 기록: 이번에 바뀐 것을 기존 기록 위에 끼워 넣음 (최신이 위)
# 같은 회차 안에서는 TU 품목 순서, 신상품은 '이전 단가'가 빈칸
# 일시는 분까지 (같은 날 여러 번 바뀌어도 회차 구분), E1 갱신 시각과 같은 값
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


# 웹 접속: 전용 브라우저에 로그인 상태를 저장해 두고 사이트 API 호출
class Web:
    def __enter__(self) -> "Web":
        # Mac에는 playwright가 없어 VS Code가 못 찾는다고 표시함 (매장 PC에는 설치됨)
        from playwright.sync_api import sync_playwright  # pyright: ignore[reportMissingImports]

        self.pw = sync_playwright().start()
        self._launch(headless=True)  # 화면 없이 시작
        # 인터넷이 끊겼으면 바로 알림, 로그인 안 돼 있으면 창을 띄워 로그인 받기
        status = self._session()
        if status is None:
            die("웹에 연결할 수 없어요. 인터넷 연결을 확인하고 다시 실행해 주세요.")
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
            # 창을 닫았다 다시 열면 로그인이 풀리는 사이트도 있어서, 이 창으로 계속함
            # (다음 실행부터는 로그인이 남아 있으면 창 없이 진행)
            ok("로그인 확인. 창은 작업이 끝나면 자동으로 닫혀요.")
        return self

    def _launch(self, headless: bool) -> None:
        # 로그인 상태가 저장되는 전용 크롬 창 (평소 쓰는 크롬과 따로)
        prof = APP_DIR / "browser-profile"
        prof.mkdir(parents=True, exist_ok=True)
        # 크롬 보안 기능(샌드박스)을 켠 채로 실행 ('--no-sandbox' 경고 안 뜸)
        self.ctx = self.pw.chromium.launch_persistent_context(
            str(prof), channel="chrome", headless=headless, chromium_sandbox=True
        )

    def _page(self):
        # 전용 크롬 창의 탭 (없으면 새로 염)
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
        # 조회 (읽기만 함)
        try:
            r = self.ctx.request.get(
                f"{API}/{path}",
                params=params,
                headers={"Cache-Control": "no-store"},
            )
        except Exception:
            die("웹 연결이 끊겼어요. 다시 실행해 주세요.")
        if not r.ok:
            die(f"웹 조회 실패 ({r.status}): {path}")
        try:
            return r.json()
        except Exception:  # 로그인 풀림·점검 중이면 JSON 대신 웹페이지가 옴
            die(f"웹 응답을 읽지 못했어요: {path} — 다시 실행해서 로그인해 주세요.")

    def quick_sheet(self, d: dt.date) -> dict:
        # 그날 간편입력 (우리 소유)
        return self.get("quick-sheet", {"date": d.isoformat(), "owner": OWNER})

    def post(self, path: str, body: dict) -> dict:
        # 간편입력 저장: 사이트 화면 안에서 보내야
        # 사이트가 '같은 주소에서 온 요청'으로 받아줌
        # push_sales가 막지만, 혹시 빠져도 WEB_LOCKED_UNTIL까지는 여기서 한 번 더 막음
        try:
            bd = dt.date.fromisoformat(body["date"])
        except (KeyError, TypeError, ValueError):
            bd = None
        if bd is None or bd < WEB_EDIT_FROM:
            die(f"{md(WEB_LOCKED_UNTIL)}까지 웹 기록은 바꾸지 않아요.")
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
                # 같은 주소에서 보낸 요청으로 인정받기만 하면 돼서 화면 뼈대까지만 기다림 (이미지 등은 안 기다림)
                page.goto(BASE, wait_until="domcontentloaded")
            r = page.evaluate(
                js,
                [
                    f"{API}/{path}",
                    json.dumps(body, ensure_ascii=False),
                ],
            )
        except Exception:
            die("저장 중에 웹 연결이 끊겼어요. 다시 실행하면 이미 저장된 건 '완료'로 나오고 남은 것만 올라가요.")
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
                    " — 다른 사람이 동시에 고쳤거나, 그날 기준 웹 재고가 모자라요. "
                    "다시 실행해 보고, 또 나오면 웹 재고를 확인해 주세요."
                )
            die(f"웹 저장 실패 ({r['status']}): {msg}")
        return data

    def __exit__(self, *exc) -> None:
        self.ctx.close()
        self.pw.stop()


# 전체 순서 (아무 때나 실행해도 됨)
def dated_sheets(book: ExcelBook, today: dt.date) -> dict[str, dt.date]:
    # 날짜 시트만 {시트 이름: 날짜} ('11월13일', '11월 13일' 모두)
    return {name: d for name in book.sheet_names() if (d := sheet_date(name, today)) is not None}


def pick_sheet(book: ExcelBook, dated: dict[str, dt.date], today: dt.date) -> tuple[str, dt.date] | tuple[None, None]:
    # 판매를 올릴 날짜 시트: 보고 있는 날짜 시트 → 없으면 오늘 날짜 시트 → 없으면 None
    # 시트를 미리 만들어 두니, 보고 있는 시트가 오늘이 아니면 물어봄 (어제 시트를 띄워 둔 경우)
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

    # 품목 시트 읽기 (TU: B 분류·C 품목명·D 단가·E 특가·F 재고·G 코드, FCS: B~D)
    # (TU 품목은 갱신 직전에 한 번 더 읽음)
    tu_raw = book.read(TU_ITEMS, f"B{M_FIRST}:G{M_LAST}")
    fcs_raw = sort_fcs_items(book, book.read(FCS_ITEMS, f"B{M_FIRST}:D{M_LAST}"))
    prices = {
        "FCS": price_table((c, p) for _b, c, p in fcs_raw),
        # 금액 고정용 단가: 특가가 숫자면 특가, 아니면 단가 (엑셀 금액 수식과 같게)
        "TU": price_table((c, sp if is_number(sp) else p) for _b, c, p, sp, _e, _g in tu_raw),
    }

    # TU 품목에서 {품목명: 품목코드} 만들고 판매 합산
    codes = {text(c): text(g) for _b, c, _p, _sp, _e, g in tu_raw if text(c) and text(g)}
    excel: dict[tuple[str, str], int] = {}
    unsure = False
    if name:
        # 같은 날짜 시트가 둘이면 ('11월18일'·'11월 18일') 어느 쪽이 맞는지 몰라 멈춤
        same_day = [s for s, sd in dated.items() if sd == d]
        if len(same_day) > 1:
            die(f"{d} 날짜 시트가 여러 개예요: {', '.join(same_day)}. 하나만 남기고 다시 실행해 주세요.")
        excel, problems, unsure = read_tu_sales(book, name, codes)
        # TU 박스를 FCS 표(왼쪽)에 적었으면 그 판매가 빠진 합계라 웹을 줄이면 안 됨
        fcs_items = [text(r[0]) for r in book.read(name, f"{FCS['item']}{FIRST}:{FCS['item']}{LAST}")]
        for x, item in enumerate(fcs_items, FIRST):
            if item in codes:
                problems.append(f"FCS {x}행 '{item}': TU 품목이에요 → 오른쪽 TU 표에 적어 주세요")
                unsure = True
        for p in problems:
            warn(p)

    # 웹: 판매 올리기 → 최신 단가·재고 받기
    with Web() as web:
        if name and d:  # (d는 name이 있으면 항상 있음. 타입 검사용)
            push_sales(web, d, excel, {c: n for n, c in codes.items()}, unsure)
        # 단가·재고는 항상 이번 달 기준 (지난달 시트를 보고 있어도 TU 품목은 최신으로)
        state = web.get("state", {"month": today.strftime("%Y-%m")})
    products, skipped = clean_products(state if isinstance(state, dict) else {})
    if skipped:
        warn(f"웹 품목 값이 이상해서 건너뛰었어요: {', '.join(skipped)}")

    if name:
        # FCS 표: 품목 목록에 없는 품목·결제 빈칸 알려주기
        # (엑셀에서도 빨간색으로 표시됨. 목록에 있는데 금액을 0으로 고친 서비스는 제외)
        for p in check_fcs_rows(book, name, prices["FCS"]):
            warn(f"FCS {p}")

    # 금액 고정은 단가 갱신 '전에' (판 시점 가격으로 남기기)
    # 대상 시트 + 지난 날짜 시트(최근 40일, 이미 고정된 시트는 바뀌는 것 없음)
    since = today - dt.timedelta(days=40)
    past = [s for s, sd in dated.items() if since <= sd < today and s != name]
    for sheet in ([name] if name else []) + past:
        n = freeze_amounts(book, sheet, prices)
        if n:
            ok(f"금액 고정: {sheet} 시트 {n}줄을 숫자로 바꿨어요")

    # 판매 저장을 묻는 동안 직원이 특가 등을 고쳤을 수 있어 쓰기 직전에 다시 읽음
    tu_raw = book.read(TU_ITEMS, f"B{M_FIRST}:G{M_LAST}")
    write_tu_items(book, plan_tu_items(tu_raw, products), tu_raw)
    ok("모든 작업 완료")
    info("TU 품목 시트 재고와 진열대 실셈을 맞춰 보세요.")


# 실행 준비: 크롬 확인, 패키지(xlwings·playwright)가 없거나 버전이 다르면 설치
def chrome_installed() -> bool:
    # 크롬이 설치돼 있는지 (보통 설치 위치 3곳 확인)
    bases = [
        os.environ.get("ProgramFiles"),
        os.environ.get("ProgramFiles(x86)"),
        os.environ.get("LOCALAPPDATA"),
    ]
    return any((Path(base) / "Google" / "Chrome" / "Application" / "chrome.exe").exists() for base in bases if base)


def installed(pkg: str) -> str | None:
    # 설치된 패키지 버전 (없으면 None)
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
    # 새로 설치한 패키지(엑셀 연결용 pywin32 등)는 파이썬을 새로 켜야 잡혀서
    # 같은 명령으로 한 번 다시 실행하고, 그 결과로 끝냄
    ok("패키지 설치 완료. 다시 시작해요.")
    env = os.environ | {"STORE_SYNC_RESTARTED": "1"}
    sys.exit(subprocess.run([sys.executable, *sys.orig_argv[1:]], env=env).returncode)


def main() -> None:
    if os.name == "nt":
        os.system("")  # 옛날 검은 창에서도 색 코드가 보이게 켜는 방법
    prepare()  # 크롬·패키지 확인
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
