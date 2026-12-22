#!/usr/bin/env python3
"""카드납 자동 입력 도구 - DB손해보험 전산용 시제품.

사람이 평소 쓰는 크롬 창에서 직접 로그인(휴대폰 인증)한 뒤, 이 도구가 엑셀의 건을
하나씩 읽어 마우스/키보드로 대신 입력한다. 브라우저를 원격 제어하지 않으므로
전산 쪽에서 자동화 브라우저로 감지되지 않는다.

명령:
  setup   처음 한 번(PC마다): 화면에서 클릭할 위치를 기록한다.
  verify  기록한 위치로 마우스를 옮겨 보며 맞는지 눈으로 확인한다.
  check   엑셀만 읽어서 처리 가능한 건/건너뛸 건을 점검한다. (화면은 건드리지 않음)
  run     실제 입력. 기본은 '연습'(저장 직전에서 멈춤), --live 를 주면 실제 결제.

안전장치: 마우스를 화면 왼쪽 위 구석으로 던지거나 ESC 키를 누르고 있으면 즉시 중단.
카드번호·주민번호는 로그/결과파일/진행기록에 남기지 않는다.
"""
from __future__ import annotations

import argparse
import ctypes
import datetime as dt
import hashlib
import json
import os
import re
import sys
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Callable

BASE = Path(__file__).resolve().parent
CONFIG_PATH = BASE / "config.json"
PROGRESS_PATH = BASE / "progress.json"

# ---- 결과 분류 -------------------------------------------------------------
S_OK = "승인완료"
S_PAID = "기납입"
S_TEMP = "일시오류"
S_FIX = "정보수정"
S_FINAL = "최종실패"
S_MANUAL = "수동확인"
S_SKIP = "건너뜀"
S_DRY = "연습(저장안함)"
S_TRYING = "시도중"  # 저장 버튼을 누르기 직전에 기록. 이 상태로 남으면 중단된 것.

DONE_STATUSES = {S_OK, S_PAID}  # 같은 달에 다시 처리하지 않는 상태
FAIL_STATUSES = {S_TEMP, S_FIX, S_FINAL, S_MANUAL}

# 화면에서 복사한 글자에 이 낱말이 있으면 해당 분류로 본다. 위에서부터 먼저 맞는 것이 적용된다.
# ※ 실제 DB손보 전산의 문구를 보고 반드시 맞춰야 하는 값(임시 추정치).
DEFAULT_KEYWORDS = {
    S_FINAL: ["분실", "정지카드", "정지 카드", "해지카드", "사용불가", "거래불가"],
    S_TEMP: ["한도초과", "한도 초과", "잔액부족", "잔액 부족", "일시적"],
    S_PAID: ["이미 납입", "기납입", "이미 수납", "이미 결제"],
    S_FIX: ["유효기간", "카드번호를 확인", "카드번호 확인", "조회된 계약이 없", "일치하지 않"],
    S_OK: ["승인완료", "승인 완료", "결제가 완료", "수납 완료", "수납완료", "정상적으로 처리"],
}

DEFAULT_STEPS = [
    {"do": "fill", "at": "policy_field", "value": "policy", "desc": "증권번호를 입력하는 칸"},
    {"do": "click", "at": "search_btn", "desc": "증권번호 조회(검색) 버튼"},
    {"do": "wait", "sec": "after_search"},
    {"do": "fill", "at": "card_field", "value": "card", "desc": "카드번호를 입력하는 칸"},
    {"do": "fill", "at": "expiry_field", "value": "expiry", "desc": "카드 유효기간을 입력하는 칸"},
    {"do": "fill", "at": "birth_field", "value": "birth", "desc": "생년월일(또는 사업자번호)을 입력하는 칸",
     "ask": "카드 입력 화면에 생년월일(또는 사업자번호) 입력칸이 있습니까?", "enabled": False},
    {"do": "save", "at": "save_btn", "desc": "저장(결제) 버튼"},
    {"do": "wait", "sec": "after_save"},
    {"do": "read", "at": "blank_area",
     "desc": "화면에서 버튼·입력칸이 없는 빈 곳(결과 글자를 복사하려고 눌러도 안전한 곳)"},
    {"do": "click", "at": "confirm_btn", "desc": "저장 후 뜨는 팝업의 확인 버튼",
     "ask": "저장 후 확인 팝업(확인 버튼)이 뜹니까?", "enabled": False},
    {"do": "click", "at": "back_btn", "desc": "다음 건을 위해 증권번호 입력 화면으로 돌아가는 버튼",
     "ask": "한 건 처리 후 증권번호 입력 화면으로 돌아가려면 눌러야 하는 버튼이 있습니까?", "enabled": False},
]

DEFAULT_CONFIG = {
    "sheet": "DB손보",
    "input_method": "paste",       # paste(복사-붙여넣기) | type(키보드 입력). 보안키보드가 붙여넣기를 막으면 type
    "action_delay": 0.5,           # 동작 사이 대기(초)
    "after_search": 2.5,           # 조회 후 화면이 바뀔 때까지 대기(초)
    "after_save": 3.0,             # 저장 후 결과가 뜰 때까지 대기(초)
    "start_delay": 5,              # 시작 전 크롬을 앞으로 가져올 시간(초)
    "expiry_format": "MMYY",       # MMYY | YYMM | MM/YY | YY/MM | YYYYMM
    "birth_digits": 6,             # 주민번호 앞 몇 자리를 쓸지 (뒷자리는 읽자마자 버린다)
    "policy_regex": r"(?<!\d)\d{12}(?!\d)",
    "max_consecutive_fail": 5,
    "luhn_check": True,
    "points": {},
    "screen": None,
    "steps": DEFAULT_STEPS,
    "keywords": DEFAULT_KEYWORDS,
}


class StopRequested(Exception):
    """사용자가 중단을 요청함(ESC, 중단 버튼)."""


# ---- 설정/진행기록 ---------------------------------------------------------
def load_cfg() -> dict:
    cfg = json.loads(json.dumps(DEFAULT_CONFIG))
    if CONFIG_PATH.exists():
        cfg.update(json.loads(CONFIG_PATH.read_text(encoding="utf-8")))
    return cfg


def save_cfg(cfg: dict) -> None:
    CONFIG_PATH.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")


def load_progress(path: Path | None = None) -> dict:
    path = path or PROGRESS_PATH
    if path.exists():
        return json.loads(path.read_text(encoding="utf-8"))
    return {}


def save_progress(progress: dict, path: Path | None = None) -> None:
    path = path or PROGRESS_PATH
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(progress, ensure_ascii=False, indent=1), encoding="utf-8")
    tmp.replace(path)


def progress_key(policy: str, month: str) -> str:
    """증권번호 원문을 파일에 남기지 않도록 해시로 기록한다."""
    return hashlib.sha256(f"{policy}|{month}".encode()).hexdigest()[:20]


# ---- 엑셀 읽기/변환 --------------------------------------------------------
@dataclass
class Job:
    row: int
    name: str
    policy: str
    card: str
    exp_yy: int | None
    exp_mm: int | None
    birth: str
    pay_day: int | None
    skip_reason: str = ""


def _s(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def digits(v) -> str:
    return re.sub(r"\D", "", _s(v))


def luhn_ok(num: str) -> bool:
    total, alt = 0, False
    for ch in reversed(num):
        d = int(ch)
        if alt:
            d *= 2
            if d > 9:
                d -= 9
        total += d
        alt = not alt
    return total % 10 == 0


def parse_expiry(raw) -> tuple[int, int] | None:
    """'28년9월', '09/28', '0928' 등 -> (YY, MM). 해석 불가면 None."""
    s = _s(raw)
    m = re.search(r"(\d{2,4})\s*년\s*(\d{1,2})\s*월", s)
    if m:
        yy, mm = int(m.group(1)) % 100, int(m.group(2))
    else:
        m = re.fullmatch(r"(\d{1,4})\s*[/.\-]\s*(\d{1,4})", s)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            yy, mm = (b % 100, a) if a <= 12 else (a % 100, b)
        else:
            d = re.sub(r"\D", "", s)
            if len(d) == 4:
                a, b = int(d[:2]), int(d[2:])
                yy, mm = (b, a) if a <= 12 else (a, b)
            elif len(d) == 6:
                yy, mm = int(d[2:4]), int(d[4:])
            else:
                return None
    return (yy, mm) if 1 <= mm <= 12 else None


def format_expiry(yy: int, mm: int, fmt: str) -> str:
    return {
        "MMYY": f"{mm:02d}{yy:02d}",
        "YYMM": f"{yy:02d}{mm:02d}",
        "MM/YY": f"{mm:02d}/{yy:02d}",
        "YY/MM": f"{yy:02d}/{mm:02d}",
        "YYYYMM": f"20{yy:02d}{mm:02d}",
    }[fmt]


def parse_day(raw) -> int | None:
    d = digits(raw)
    return int(d) if d and 1 <= int(d) <= 31 else None


def mask_name(s: str) -> str:
    if len(s) <= 1:
        return s
    return s[0] + "*" * (len(s) - 2) + s[-1] if len(s) > 2 else s[0] + "*"


def mask_policy(s: str) -> str:
    return s[:4] + "*" * max(len(s) - 6, 0) + s[-2:] if len(s) > 6 else "*" * len(s)


def _find_header(ws) -> tuple[int, dict[str, int]]:
    for r in range(1, min(ws.max_row, 12) + 1):
        cols: dict[str, int] = {}
        for c in range(1, ws.max_column + 1):
            t = re.sub(r"\s", "", _s(ws.cell(r, c).value))
            if not t:
                continue
            if t == "계약자":
                cols["name"] = c
            elif "납입날짜" in t or t == "납입일":
                cols["day"] = c
            elif "카드번호" in t:
                cols["card"] = c
            elif "유효기간" in t:
                cols["expiry"] = c
            elif "생년월일" in t:
                cols["birth"] = c
            elif "증권번호" in t:
                cols["policy"] = c
            elif t == "비고":
                cols["note"] = c
        if "name" in cols and "card" in cols and "expiry" in cols:
            return r, cols
    raise ValueError("엑셀에서 '계약자 / 카드번호 / 유효기간' 제목 줄을 찾지 못했습니다. 시트 이름과 양식을 확인하세요.")


def load_jobs(xlsx: str | Path, cfg: dict, sheet: str | None = None) -> list[Job]:
    import openpyxl

    wb = openpyxl.load_workbook(xlsx, data_only=True)
    name = sheet or cfg["sheet"]
    if name not in wb.sheetnames:
        raise ValueError(f"'{name}' 시트가 없습니다. 있는 시트: {', '.join(wb.sheetnames)}")
    ws = wb[name]
    hdr, cols = _find_header(ws)
    rx = re.compile(cfg["policy_regex"])
    jobs: list[Job] = []
    for r in range(hdr + 1, ws.max_row + 1):
        get = lambda k: ws.cell(r, cols[k]).value if k in cols else None  # noqa: E731
        cname, card_raw = _s(get("name")), _s(get("card"))
        if not cname and not card_raw:
            continue
        # 증권번호: 전용 열이 있으면 그것, 없으면 비고에서 12자리 숫자를 찾는다.
        policy = ""
        for k in ("policy", "note"):
            m = rx.search(_s(get(k))) if k in cols else None
            if m:
                policy = m.group(0)
                break
        card = digits(card_raw)
        exp = parse_expiry(get("expiry"))
        # 생년월일은 앞 N자리만 보관하고 뒷자리는 즉시 버린다.
        birth = digits(get("birth"))[: int(cfg["birth_digits"])]
        reason = ""
        if not policy:
            reason = "증권번호 없음(비고 칸 확인) - 수동 처리 필요"
        elif len(card) not in (15, 16):
            reason = "카드번호 자릿수 이상"
        elif cfg["luhn_check"] and not luhn_ok(card):
            reason = "카드번호 검증 실패(오타 가능)"
        elif exp is None:
            reason = "유효기간 해석 불가"
        jobs.append(Job(r, cname, policy, card, exp[0] if exp else None, exp[1] if exp else None,
                        birth, parse_day(get("day")), reason))
    return jobs


def job_value(job: Job, field: str, cfg: dict) -> str:
    if field == "policy":
        return job.policy
    if field == "card":
        return job.card
    if field == "birth":
        return job.birth
    if field == "expiry":
        return format_expiry(job.exp_yy, job.exp_mm, cfg["expiry_format"])
    raise KeyError(field)


def classify(text: str, cfg: dict) -> tuple[str, str]:
    """화면에서 복사한 글자를 결과 분류로 바꾼다. 못 맞추면 수동확인."""
    if not text.strip():
        return S_MANUAL, "화면 글자를 읽지 못함(팝업창 등) - 전산에서 직접 확인"
    flat = re.sub(r"\s+", " ", text)
    for status, words in cfg["keywords"].items():
        for w in words:
            if w in flat:
                return status, f"화면 문구 감지: {w}"
    return S_MANUAL, "결과 문구를 판별하지 못함 - 전산에서 직접 확인"


# ---- 화면 조작 -------------------------------------------------------------
def set_dpi_aware() -> None:
    """윈도우 배율(125% 등)과 상관없이 같은 좌표계를 쓰도록 한다."""
    if os.name != "nt":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def esc_held() -> bool:
    if os.name != "nt":
        return False
    try:
        return bool(ctypes.windll.user32.GetAsyncKeyState(0x1B) & 0x8000)
    except Exception:
        return False


class Driver:
    """실제 마우스·키보드 조작. 테스트에서는 같은 메서드를 가진 가짜로 바꿔 끼운다."""

    def __init__(self, cfg: dict):
        try:
            import pyautogui
            import pyperclip
        except ImportError:
            sys.exit("pyautogui / pyperclip 이 설치되어 있지 않습니다. install.bat 을 먼저 실행하세요.")
        pyautogui.FAILSAFE = True
        pyautogui.PAUSE = 0.05
        self.pg, self.clip, self.cfg = pyautogui, pyperclip, cfg
        size = list(pyautogui.size())
        if cfg.get("screen") and list(cfg["screen"]) != size:
            sys.exit(f"화면 해상도가 설정할 때({cfg['screen']})와 다릅니다({size}). setup 을 다시 하세요.")

    def _pt(self, name: str) -> tuple[int, int]:
        p = self.cfg["points"].get(name)
        if not p:
            sys.exit(f"'{name}' 위치가 기록되어 있지 않습니다. setup.bat 을 먼저 실행하세요.")
        return p[0], p[1]

    def pause(self, sec: float) -> None:
        end = time.time() + sec
        while time.time() < end:
            if esc_held():
                raise StopRequested()
            time.sleep(0.1)

    def click(self, name: str) -> None:
        self.pause(self.cfg["action_delay"])
        self.pg.click(*self._pt(name))

    def fill(self, name: str, text: str) -> None:
        self.click(name)
        self.pg.hotkey("ctrl", "a")
        if self.cfg["input_method"] == "paste":
            self.clip.copy(text)
            self.pg.hotkey("ctrl", "v")
        else:
            self.pg.write(text, interval=0.05)

    def read_text(self, name: str) -> str:
        self.clip.copy("")
        self.click(name)
        self.pg.hotkey("ctrl", "a")
        self.pg.hotkey("ctrl", "c")
        self.pause(0.4)
        text = self.clip.paste()
        self.pg.click(*self._pt(name))  # 선택 해제
        return text or ""

    def ask(self, msg: str, buttons: list[str]) -> str:
        try:
            ans = self.pg.confirm(msg, "카드납 자동 입력", buttons=buttons)
        except Exception:
            ans = input(f"{msg}\n{' / '.join(buttons)} > ").strip()
        return ans if ans in buttons else buttons[-1]

    def cleanup(self) -> None:
        try:
            self.clip.copy("")  # 클립보드에 카드번호가 남지 않게 비운다
        except Exception:
            pass


# ---- 실행 본체 -------------------------------------------------------------
def process_job(job: Job, cfg: dict, drv, live: bool, confirm_this: bool,
                progress: dict, key: str, label: str) -> tuple[str, str]:
    text = ""
    for st in cfg["steps"]:
        if not st.get("enabled", True):
            continue
        d = st["do"]
        if d == "fill":
            drv.fill(st["at"], job_value(job, st["value"], cfg))
        elif d == "click":
            drv.click(st["at"])
        elif d == "wait":
            sec = st["sec"]
            drv.pause(cfg[sec] if isinstance(sec, str) else sec)
        elif d == "save":
            if not live:
                return S_DRY, "연습 모드: 저장 직전에서 멈춤"
            if confirm_this:
                ans = drv.ask(f"{label}\n화면에 입력된 내용을 확인하세요.\n저장(실제 결제)할까요?",
                              ["저장", "이 건 건너뜀", "중단"])
                if ans == "이 건 건너뜀":
                    return S_SKIP, "사용자가 건너뜀"
                if ans != "저장":
                    raise StopRequested()
            # 저장 직전에 먼저 기록: 이 뒤에 프로그램이 죽어도 같은 건을 두 번 결제하지 않는다.
            progress[key] = {"status": S_TRYING, "time": dt.datetime.now().isoformat(timespec="seconds")}
            save_progress(progress)
            drv.click(st["at"])
        elif d == "read":
            if live:
                text = drv.read_text(st["at"])
    return classify(text, cfg)


def run_jobs(jobs: list[Job], cfg: dict, drv, live: bool, progress: dict, month: str,
             confirm_first: int = 3, on_result: Callable[[dict], None] = lambda r: None) -> list[dict]:
    results: list[dict] = []

    def emit(job: Job, status: str, detail: str) -> None:
        r = {"행": job.row, "계약자": mask_name(job.name), "증권번호": mask_policy(job.policy),
             "납입일": job.pay_day or "", "결과": status, "상세": detail,
             "시각": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
        results.append(r)
        on_result(r)
        print(f"[{len(results):>3}] 행{job.row:<4} {r['계약자']:<5} {r['증권번호']:<14} {status} {detail}")

    consecutive_fail, processed = 0, 0
    try:
        for job in jobs:
            if job.skip_reason:
                emit(job, S_SKIP, job.skip_reason)
                continue
            key = progress_key(job.policy, month)
            prev = progress.get(key, {}).get("status")
            if prev in DONE_STATUSES:
                emit(job, S_SKIP, f"이번 달 이미 처리됨({prev})")
                continue
            if prev == S_TRYING:
                emit(job, S_MANUAL, "이전 실행에서 저장 도중 중단됨 - 전산에서 결제 여부를 직접 확인하세요")
                continue
            label = f"{mask_name(job.name)} / {mask_policy(job.policy)}"
            status, detail = process_job(job, cfg, drv, live, processed < confirm_first, progress, key, label)
            processed += 1
            if status == S_MANUAL:
                ans = drv.ask(f"{label}\n결과를 자동으로 판별하지 못했습니다.\n전산 화면에서 직접 확인한 뒤 버튼을 누르세요.",
                              ["확인했음, 다음 건", "중단"])
                if ans == "중단":
                    emit(job, status, detail)
                    raise StopRequested()
            if live:
                progress[key] = {"status": status, "time": dt.datetime.now().isoformat(timespec="seconds")}
                save_progress(progress)
            emit(job, status, detail)
            consecutive_fail = consecutive_fail + 1 if status in FAIL_STATUSES else 0
            if consecutive_fail >= cfg["max_consecutive_fail"]:
                print(f"\n연속 {consecutive_fail}건 실패 - 로그인 만료나 화면 변경일 수 있어 중단합니다.")
                break
    except StopRequested:
        print("\n사용자 요청으로 중단했습니다.")
    return results


def write_results(results: list[dict], path: Path) -> None:
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "결과"
    heads = ["행", "계약자", "증권번호", "납입일", "결과", "상세", "시각"]
    ws.append(heads)
    for r in results:
        ws.append([r[h] for h in heads])
    for col, w in zip("ABCDEFG", (6, 10, 16, 8, 14, 48, 20)):
        ws.column_dimensions[col].width = w
    wb.save(path)


# ---- 명령 ------------------------------------------------------------------
def ask_yn(q: str) -> bool:
    while True:
        a = input(f"{q} (y/n) > ").strip().lower()
        if a in ("y", "n"):
            return a == "y"


def cmd_setup(args) -> None:
    set_dpi_aware()
    import pyautogui

    cfg = load_cfg()
    for st in cfg["steps"]:
        if "ask" in st:
            st["enabled"] = ask_yn(st["ask"])
    wanted: dict[str, str] = {}
    for st in cfg["steps"]:
        if st.get("enabled", True) and "at" in st:
            wanted.setdefault(st["at"], st["desc"])
    print("\n평소 쓰는 크롬을 최대화(전체화면)한 상태로, 전산에 로그인해 증권번호 입력 화면을 띄워 두세요.")
    print("각 항목마다 안내가 나오면 카운트다운 동안 크롬으로 가서 해당 위치에 마우스를 올려두면 됩니다.")
    input("준비되면 Enter > ")
    cfg["points"] = {}
    for name, desc in wanted.items():
        print(f"\n▶ {desc}")
        print("   (카드 입력칸·저장 버튼은 해당 화면으로 넘어가야 보입니다. 안 보이면 직접 그 화면까지 이동해 두세요.)")
        for i in range(args.countdown, 0, -1):
            print(f"   {i}초 후 마우스 위치를 기록합니다...", end="\r", flush=True)
            time.sleep(1)
        x, y = pyautogui.position()
        cfg["points"][name] = [int(x), int(y)]
        print(f"   기록됨: ({x}, {y})            ")
    cfg["screen"] = list(pyautogui.size())
    save_cfg(cfg)
    print(f"\n저장 완료: {CONFIG_PATH}\n이어서 verify.bat 으로 위치가 맞는지 확인하세요.")


def cmd_verify(args) -> None:
    set_dpi_aware()
    cfg = load_cfg()
    drv = Driver(cfg)
    print("기록된 위치로 마우스를 옮깁니다(클릭하지 않음). 크롬을 앞으로 가져오세요.")
    drv.pause(cfg["start_delay"])
    shown = set()
    for st in cfg["steps"]:
        if st.get("enabled", True) and "at" in st and st["at"] not in shown:
            shown.add(st["at"])
            drv.pg.moveTo(*drv._pt(st["at"]), duration=0.6)
            print(f"  → {st['desc']}")
            drv.pause(1.8)
    print("모든 위치를 보여드렸습니다. 어긋나면 setup.bat 을 다시 하세요.")


def _select(jobs: list[Job], day: int | None, limit: int | None) -> list[Job]:
    if day:
        jobs = [j for j in jobs if j.pay_day == day]
    return jobs[:limit] if limit else jobs


def cmd_check(args) -> None:
    cfg = load_cfg()
    jobs = _select(load_jobs(args.excel, cfg, args.sheet), args.day, None)
    ok = [j for j in jobs if not j.skip_reason]
    print(f"시트: {args.sheet or cfg['sheet']} / 전체 {len(jobs)}건 / 처리 가능 {len(ok)}건 / 수동 처리 {len(jobs) - len(ok)}건")
    reasons: dict[str, int] = {}
    for j in jobs:
        if j.skip_reason:
            reasons[j.skip_reason] = reasons.get(j.skip_reason, 0) + 1
    for k, v in reasons.items():
        print(f"  - {k}: {v}건")
    days: dict[int | str, int] = {}
    for j in ok:
        days[j.pay_day or "미상"] = days.get(j.pay_day or "미상", 0) + 1
    print("납입일별 처리 가능 건수:", ", ".join(f"{k}일 {v}건" if k != "미상" else f"미상 {v}건" for k, v in sorted(days.items(), key=str)))
    print("\n미리보기(개인정보는 가림):")
    for j in jobs[:5]:
        print(f"  행{j.row:<4} {mask_name(j.name):<5} 증권 {mask_policy(j.policy) or '-':<14} 카드 ****{j.card[-4:] if j.card else '-'}  {j.skip_reason}")


def cmd_run(args) -> None:
    set_dpi_aware()
    cfg = load_cfg()
    if not cfg["points"]:
        sys.exit("먼저 setup.bat 으로 화면 위치를 기록하세요.")
    live = args.live
    limit = args.limit if args.limit else (None if live else 1)
    jobs = _select(load_jobs(args.excel, cfg, args.sheet), args.day, limit)
    if not jobs:
        sys.exit("처리할 건이 없습니다.")
    progress, month = load_progress(), dt.date.today().strftime("%Y%m")
    n_ok = sum(1 for j in jobs if not j.skip_reason)
    mode = "★실제 결제★" if live else "연습(저장 안 함)"
    print(f"모드: {mode} / 대상 {len(jobs)}건(처리 가능 {n_ok}건)")
    if live:
        if input(f'실제로 카드 결제가 {n_ok}건 진행됩니다. 계속하려면 "결제" 라고 입력 > ').strip() != "결제":
            sys.exit("취소했습니다.")
    drv = Driver(cfg)
    print(f"{cfg['start_delay']}초 안에 크롬 창을 앞으로 가져오세요. (중단: ESC 누르고 있기 / 마우스를 화면 왼쪽 위 구석으로)")
    out = Path(args.excel).resolve().with_name(f"결과_{Path(args.excel).stem}_{dt.datetime.now():%Y%m%d_%H%M}.xlsx")
    results: list[dict] = []
    try:
        drv.pause(cfg["start_delay"])
        results = run_jobs(jobs, cfg, drv, live, progress, month, args.confirm_first)
    except StopRequested:
        print("중단했습니다.")
    finally:
        drv.cleanup()
        if results:
            write_results(results, out)
            print(f"\n결과 파일: {out}")


def main(argv: list[str] | None = None) -> None:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")
        except Exception:
            pass
    ap = argparse.ArgumentParser(description="DB손해보험 카드납 자동 입력 도구")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("setup", help="클릭 위치 기록(PC마다 한 번)")
    p.add_argument("--countdown", type=int, default=8)
    p.set_defaults(fn=cmd_setup)
    sub.add_parser("verify", help="기록한 위치 확인").set_defaults(fn=cmd_verify)
    for name, fn, hlp in (("check", cmd_check, "엑셀 점검(화면 조작 없음)"), ("run", cmd_run, "자동 입력")):
        p = sub.add_parser(name, help=hlp)
        p.add_argument("excel")
        p.add_argument("--sheet")
        p.add_argument("--day", type=int, help="이 납입일(예: 20)인 건만")
        p.set_defaults(fn=fn)
        if name == "run":
            p.add_argument("--live", action="store_true", help="실제 결제(없으면 연습)")
            p.add_argument("--limit", type=int, help="처리할 최대 건수(연습 기본 1건)")
            p.add_argument("--confirm-first", type=int, default=3, help="처음 N건은 저장 전 확인(기본 3)")
    args = ap.parse_args(argv)
    try:
        args.fn(args)
    except (ValueError, FileNotFoundError) as e:
        sys.exit(f"오류: {e}")


if __name__ == "__main__":
    main()
