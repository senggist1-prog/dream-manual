#!/usr/bin/env python3
"""카드납 자동 입력 도구 - DB손해보험 전산용 시제품.

사람이 평소 쓰는 크롬 창에서 직접 로그인(휴대폰 인증)한 뒤, 이 도구가 엑셀의 건을
하나씩 읽어 마우스/키보드로 대신 입력한다. 브라우저를 원격 제어하지 않으므로
전산 쪽에서 자동화 브라우저로 감지되지 않는다.

한 건의 흐름(DB손보 전산):
  증권번호 입력 → 검색(새 창) → [입금처리](새 창) → [신용카드] → 카드번호·유효기간 입력
  → [카드승인] → [보험료영수] → "수납처리 되었습니다." 팝업 [확인] → 창 닫기 → 다음 건

명령:
  setup   처음 한 번(PC마다): 실제 1건을 직접 진행하면서 클릭 위치와 팝업 모양을 기록한다.
  verify  기록한 위치로 마우스를 옮겨 보며 맞는지 눈으로 확인한다.
  learn   팝업 문구 이미지를 다시 기록한다.
  check   엑셀만 읽어서 처리 가능한 건/건너뛸 건을 점검한다. (화면은 건드리지 않음)
  run     자동 입력. 기본은 '연습'([카드승인] 직전에 멈추고 창을 닫음), --live 면 실제 결제.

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
IMAGES_DIR = BASE / "images"
CONFIG_VERSION = 2
SETTINGS_REV = 4  # 기본값이 바뀔 때 올린다(예전 config.json 의 값을 한 번만 옮겨 준다)

# ---- 결과 분류 -------------------------------------------------------------
S_OK = "승인완료"
S_TEMP = "일시오류"
S_FIX = "정보수정"
S_FINAL = "최종실패"
S_MANUAL = "수동확인"
S_SKIP = "건너뜀"
S_DRY = "연습(결제안함)"
S_TRYING = "시도중"  # [카드승인]을 누르기 직전에 기록. 이 상태로 남으면 중간에 중단된 것.

DONE_STATUSES = {S_OK}  # 같은 달에 다시 처리하지 않는 상태
FAIL_STATUSES = {S_TEMP, S_FIX, S_FINAL, S_MANUAL}

BTN_OK, BTN_TEMP, BTN_FIX, BTN_FINAL, BTN_OTHER, BTN_STOP = (
    "성공, 계속 진행", "실패-한도/잔액", "실패-카드정보", "실패-분실/정지카드", "실패-기타", "중단")
FAIL_BY_BUTTON = {BTN_TEMP: S_TEMP, BTN_FIX: S_FIX, BTN_FINAL: S_FINAL}

# 한 건의 동작 순서. at = 클릭/입력할 위치 이름, opens_window = 누르면 새 창이 떠야 함.
DEFAULT_STEPS = [
    {"do": "fill", "at": "policy_field", "value": "policy", "desc": "① 증권번호를 입력하는 칸"},
    {"do": "click", "at": "search_btn", "opens_window": True, "desc": "② 증권번호 [검색] 버튼 (누르면 새 창이 뜹니다)"},
    {"do": "click", "at": "deposit_btn", "opens_window": True, "desc": "③ 새 창의 [입금처리] 버튼 (누르면 또 새 창이 뜹니다)"},
    {"do": "click", "at": "credit_btn", "desc": "④ [신용카드] 버튼"},
    {"do": "wait", "sec": "after_card_tab"},
    {"do": "fill", "at": "card_field", "value": "card", "desc": "⑤ 신용카드번호를 입력하는 칸"},
    {"do": "fill", "at": "expiry_field", "value": "expiry", "desc": "⑥ 유효기간을 입력하는 칸"},
    {"do": "fill", "at": "birth_field", "value": "birth", "desc": "⑥-1 생년월일(또는 사업자번호)을 입력하는 칸",
     "ask": "카드 입력 화면에 생년월일(또는 사업자번호) 입력칸이 있습니까?", "enabled": False},
    {"do": "commit", "at": "approve_btn", "desc": "⑦ [카드승인] 버튼 (실제 결제가 일어나는 버튼)"},
    {"do": "wait", "sec": "after_approve"},
    # DB손보는 [카드승인] 뒤에 별도 팝업이 없어서 기본은 끔. 구분되는 화면이 생기면 enabled 를 true 로.
    {"do": "check", "image": "approve_ok", "desc": "카드승인 결과", "enabled": False},
    {"do": "click", "at": "receipt_btn", "desc": "⑧ [보험료영수] 버튼"},
    {"do": "wait", "sec": "after_receipt"},
    {"do": "check", "image": "receipt_ok", "desc": "\"수납처리 되었습니다.\" 팝업"},
    {"do": "click", "at": "popup_ok_btn", "desc": "⑨ 그 팝업의 [확인] 버튼"},
    {"do": "close_window", "desc": "카드 입력 창 닫기"},
    {"do": "close_window", "desc": "처음 검색으로 열린 창 닫기",
     "ask": "카드 입력 창을 닫은 뒤, 검색으로 열린 창도 따로 닫아야 합니까?", "enabled": False},
]

DEFAULT_CONFIG = {
    "version": CONFIG_VERSION,
    "settings_rev": SETTINGS_REV,
    "sheet": "DB손보",
    "input_method": "paste",       # paste(복사-붙여넣기) | type(키보드 입력) | press(한 글자씩 누르기)
    "paste_key": ["ctrl", "v"],    # 붙여넣기 단축키. 막히면 ["shift", "insert"]
    "close_focus_at": "card_field",  # 닫기 전에 눌러 팝업에 포커스를 주는 위치 이름(빈 값이면 안 누름)
    "close_keys": [["alt", "f4"], ["ctrl", "w"]],  # 팝업 닫는 키(앞에서부터 시도). 메인 창이 맨 앞이면 보내지 않는다
    "warmup_keys": 1,              # 입력 직전에 글자에 영향 없는 키(Shift)를 몇 번 눌러 첫 글자가 씹히는 것을 막는다
    "drop_leading_blank": False,   # 입력 뒤 맨 앞의 빈칸 한 글자를 지운다(앞에 공백이 생기는 칸용)
    "action_delay": 0.5,           # 동작 사이 대기(초)
    "after_open": 1.2,             # 새 창이 뜬 뒤 화면이 그려질 때까지(초)
    "after_card_tab": 1.0,
    "after_approve": 4.0,          # [카드승인] 뒤 결과가 뜰 때까지(초)
    "after_receipt": 3.0,          # [보험료영수] 뒤 팝업이 뜰 때까지(초)
    "open_timeout": 10,            # 새 창이 뜨기를 기다리는 최대 시간(초)
    "check_timeout": 10,           # 팝업 이미지를 찾는 최대 시간(초)
    "start_delay": 5,
    "expiry_format": "YYYYMM",     # DB손보 전산 형식: 2031년 5월 -> 203105. (MMYY | YYMM | MM/YY | YY/MM | YYYYMM)
    "birth_digits": 6,             # 주민번호 앞 몇 자리를 쓸지 (뒷자리는 읽자마자 버린다)
    "policy_regex": r"(?<!\d)\d{12}(?!\d)",
    "max_consecutive_fail": 5,
    "luhn_check": True,
    "unattended": False,           # True: 자리를 비워도 계속(확인창 없음, 모르는 화면이 나오면 멈춤)
    "offer_learning": True,        # 사람이 확인할 때 그 팝업 모양을 기록해 다음부터 자동 인식
    "known_popups": [],            # 기록해 둔 실패 팝업: [{image, status, label}]
    "points": {},
    "screen": None,
    "steps": DEFAULT_STEPS,
}


class StopRequested(Exception):
    """사용자가 중단을 요청함(ESC, 중단 버튼)."""


class StepFailed(Exception):
    """화면이 예상과 달라 자동으로 계속할 수 없음(새 창이 안 뜸 등)."""


# ---- 설정/진행기록 ---------------------------------------------------------
def load_cfg() -> dict:
    cfg = json.loads(json.dumps(DEFAULT_CONFIG))
    if CONFIG_PATH.exists():
        saved = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
        if saved.get("version") == CONFIG_VERSION:
            rev = saved.get("settings_rev", 1)
            if rev < 2 and saved.get("expiry_format") == "MMYY":  # 예전 기본값을 DB손보 형식으로 한 번만 바꿔 준다
                saved["expiry_format"] = "YYYYMM"
            if rev < 3:  # [카드승인] 뒤 팝업이 없으므로 승인 결과 확인 단계를 끈다
                for st in saved.get("steps", []):
                    if st.get("do") == "check" and st.get("image") == "approve_ok":
                        st["enabled"] = False
            if rev < 4:  # 팝업은 한 번만 닫는다: 두 번째 닫기 단계를 끈다
                closes = [st for st in saved.get("steps", []) if st.get("do") == "close_window"]
                for st in closes[1:]:
                    st["enabled"] = False
            saved["settings_rev"] = SETTINGS_REV
            cfg.update(saved)
        else:
            print("※ 프로그램이 바뀌어 예전 설정(config.json)을 쓸 수 없습니다. setup.bat 을 다시 실행하세요.")
    return cfg


def save_cfg(cfg: dict) -> None:
    CONFIG_PATH.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")


def active_steps(cfg: dict) -> list[dict]:
    return [s for s in cfg["steps"] if s.get("enabled", True)]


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


def shape(v) -> str:
    """값의 '모양'만 보여 준다(숫자=#, 글자=A). 개인정보 원문은 노출하지 않는다."""
    return re.sub(r"[A-Za-z]", "A", re.sub(r"\d", "#", _s(v)))[:30]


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
        # 증권번호: 전용 열이 있으면 그것(공백·하이픈 제거, 8~16자리 영숫자), 없으면 비고에서 12자리 숫자를 찾는다.
        policy, raw_policy = "", _s(get("policy"))
        if raw_policy:
            cand = re.sub(r"[\s\-]", "", raw_policy)
            if re.fullmatch(r"[0-9A-Za-z]{8,16}", cand):
                policy = cand
        if not policy and "note" in cols:
            m = rx.search(_s(get("note")))
            if m:
                policy = m.group(0)
        card = digits(card_raw)
        exp = parse_expiry(get("expiry"))
        # 생년월일은 앞 N자리만 보관하고 뒷자리는 즉시 버린다.
        birth = digits(get("birth"))[: int(cfg["birth_digits"])]
        reason = ""
        if not policy:
            reason = ("증권번호 칸 모양 이상(모양: " + shape(raw_policy) + ") - 수동 처리 필요" if raw_policy
                      else ("증권번호 없음" + ("(증권번호 칸이 비어 있고 비고에서도 12자리 숫자를 못 찾음)" if "policy" in cols
                                           else "(비고 칸에서 12자리 숫자를 못 찾음)") + " - 수동 처리 필요"))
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


def beep(n: int = 1) -> None:
    """알림음(윈도우). 자리를 비운 사람에게 멈춤/끝남을 알린다."""
    try:
        import winsound

        for _ in range(n):
            winsound.Beep(1000, 300)
            time.sleep(0.15)
    except Exception:
        print("\a" * n, end="", flush=True)


def chrome_window_count() -> int | None:
    """보이는 크롬/엣지 창 개수(윈도우 전용). 새 창이 떴는지/닫혔는지 확인하는 데 쓴다."""
    if os.name != "nt":
        return None
    try:
        user32 = ctypes.windll.user32
        count = [0]
        proc_t = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

        def cb(hwnd, _):
            if user32.IsWindowVisible(hwnd) and user32.GetWindowTextLengthW(hwnd) > 0:
                buf = ctypes.create_unicode_buffer(64)
                user32.GetClassNameW(hwnd, buf, 64)
                if buf.value == "Chrome_WidgetWin_1":
                    count[0] += 1
            return True

        user32.EnumWindows(proc_t(cb), 0)
        return count[0]
    except Exception:
        return None


def foreground_window() -> int | None:
    """지금 맨 앞에 있는 창의 번호(윈도우 전용). 새 창이 뜨면 이 번호가 바뀐다."""
    if os.name != "nt":
        return None
    try:
        return int(ctypes.windll.user32.GetForegroundWindow())
    except Exception:
        return None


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
        self.opened = 0
        self._no_cv = False
        size = list(pyautogui.size())
        if cfg.get("screen") and list(cfg["screen"]) != size:
            sys.exit(f"화면 해상도가 설정할 때({cfg['screen']})와 다릅니다({size}). setup 을 다시 하세요.")

    def _pt(self, name: str) -> tuple[int, int]:
        p = self.cfg["points"].get(name)
        if not p:
            sys.exit(f"'{name}' 위치가 기록되어 있지 않습니다. setup.bat 을 먼저 실행하세요.")
        return p[0], p[1]

    def begin_job(self) -> None:
        self.opened = 0
        self.main_hwnd = foreground_window()  # 검색 화면이 있는 메인 창

    def pause(self, sec: float) -> None:
        end = time.time() + sec
        while time.time() < end:
            if esc_held():
                raise StopRequested()
            time.sleep(0.1)

    def click(self, name: str) -> None:
        self.pause(self.cfg["action_delay"])
        self.pg.click(*self._pt(name))

    def click_open(self, name: str) -> None:
        """누르면 새 창이 떠야 하는 버튼. 새 창이 안 뜨면 더 진행하지 않고 멈춘다.
        새 창 판정: 크롬/엣지 창 개수가 늘었거나, 맨 앞 창이 바뀌었으면 뜬 것으로 본다."""
        before, fg0 = chrome_window_count(), foreground_window()
        self.click(name)
        if before is None and fg0 is None:  # 윈도우가 아닌 환경: 시간만 기다린다
            self.pause(self.cfg["after_open"] + 1.5)
            self.opened += 1
            return
        end, now, fg = time.time() + self.cfg["open_timeout"], before, fg0
        while time.time() < end:
            self.pause(0.3)
            now, fg = chrome_window_count(), foreground_window()
            if (before is not None and now is not None and now > before) or (fg0 is not None and fg != fg0):
                self.pause(self.cfg["after_open"])
                self.opened += 1
                return
        raise StepFailed(f"새 창이 열리지 않았습니다(창 개수 {before}→{now}, 맨 앞 창 변화 "
                         f"{'있음' if fg != fg0 else '없음'}). 버튼 위치·증권번호·검색 결과를 확인하세요")

    def close_window(self) -> None:
        """Ctrl+W 로 맨 앞 팝업창을 닫는다. 이 건에서 연 창이 없으면 메인 창이 닫힐 수 있어 하지 않는다."""
        if self.opened <= 0:
            raise StepFailed("닫을 팝업창이 없어 창 닫기를 건너뜀(안전장치)")
        main = getattr(self, "main_hwnd", None)
        fg0 = foreground_window()
        if main is not None and fg0 == main:
            # 맨 앞이 이미 메인 창 = 팝업이 스스로 닫혔다. 여기서 Ctrl+W 를 하면 메인 창이 닫히므로 보내지 않는다.
            self.opened = 0
            return
        before = chrome_window_count()
        for keys in self.cfg.get("close_keys") or [["ctrl", "w"]]:
            if main is not None and foreground_window() == main:
                break  # 메인 창이 맨 앞이면 더 보내지 않는다(메인이 닫힐 수 있음)
            self.pause(self.cfg["action_delay"])
            if self.cfg.get("close_focus_at"):
                # 팝업에 키보드 포커스가 없으면 닫기 키가 먹지 않는다. 팝업 안의 무해한 칸을 눌러 포커스를 준다.
                try:
                    self.pg.click(*self._pt(self.cfg["close_focus_at"]))
                except Exception:
                    pass
                self.pause(0.4)
            for k in keys:
                self.pg.keyDown(k)
                time.sleep(0.12)
            for k in reversed(keys):
                self.pg.keyUp(k)
                time.sleep(0.08)
            if before is None and fg0 is None:
                self.pause(1.0)
                self.opened = 0
                return
            end = time.time() + 3
            while time.time() < end:
                self.pause(0.3)
                now, fg = chrome_window_count(), foreground_window()
                if (before is not None and now is not None and now < before) or (fg0 is not None and fg != fg0):
                    self.opened = 0  # 한 번만 닫는다: 남은 창은 Alt+F4 를 또 누르지 않는다
                    return
        if main is not None and foreground_window() == main:
            self.opened = 0  # 위 시도 중 팝업이 닫혀 메인 창이 앞으로 옴
            return
        raise StepFailed(f"창이 닫히지 않았습니다(창 개수 {before}→{chrome_window_count()}). "
                         "닫기 키(Alt+F4, Ctrl+W)가 먹히지 않는 창입니다 - 닫기(X) 버튼 방식이 필요합니다")

    def close_opened(self) -> None:
        while self.opened > 0:
            self.close_window()

    def type_text(self, text: str, method: str | None = None, paste_key: list[str] | None = None) -> None:
        """현재 커서가 있는 칸에 글자를 넣는다. 방법은 설정(input_method)에 따른다."""
        method = method or self.cfg["input_method"]
        # 보안 프로그램이 첫 키 입력을 삼키는 경우가 있어, 글자에 영향 없는 키로 먼저 깨워 둔다.
        for _ in range(int(self.cfg.get("warmup_keys", 0))):
            self.pg.press("shift")
            self.pause(0.15)
        if method == "paste":
            self.clip.copy(text)
            self.pause(0.3)  # 클립보드에 들어갈 시간
            self.pg.hotkey(*(paste_key or self.cfg["paste_key"]))
        elif method == "press":
            for ch in text:
                self.pg.keyDown(ch)
                time.sleep(0.05)
                self.pg.keyUp(ch)
                time.sleep(0.08)
        else:
            self.pg.write(text, interval=0.1)
        if self.cfg.get("drop_leading_blank"):
            self.pause(0.2)
            self.pg.press("home")
            self.pg.press("delete")

    def fill(self, name: str, text: str) -> None:
        self.click(name)
        self.pause(0.3)
        self.pg.hotkey("ctrl", "a")
        self.type_text(text)
        self.pause(0.3)

    def _find(self, path: Path) -> bool:
        try:
            if self._no_cv:
                return bool(self.pg.locateOnScreen(str(path)))
            return bool(self.pg.locateOnScreen(str(path), confidence=0.9))
        except NotImplementedError:  # OpenCV 없음 -> 정확히 같은 그림만 찾는다
            self._no_cv = True
            return self._find(path)
        except Exception:  # ImageNotFoundException 등
            return False

    def wait_any(self, names: list[str], timeout: float) -> str | None:
        """기록해 둔 팝업 그림 중 화면에 나타난 것의 이름. 앞쪽 이름이 우선. 없거나 기록된 그림이 없으면 None."""
        paths = {n: IMAGES_DIR / f"{n}.png" for n in names if (IMAGES_DIR / f"{n}.png").exists()}
        if not paths:
            return None
        end = time.time() + timeout
        while True:
            for n, pth in paths.items():
                if self._find(pth):
                    return n
            if time.time() >= end:
                return None
            self.pause(0.4)

    def dismiss_popup(self) -> None:
        self.pg.press("enter")  # 알림창은 [확인]에 포커스가 있어 Enter 로 닫힌다

    def beep(self, n: int = 1) -> None:
        beep(n)

    def capture_region(self, name: str) -> bool:
        """팝업 글자 영역을 사람이 알려 주면(삑 소리 두 번) 그림으로 저장한다."""
        self.pg.alert("[확인]을 누른 뒤 6초 안에 마우스를 팝업 글자 영역의 '왼쪽 위' 모서리에 올려 두세요.\n"
                      "삑 소리가 나면 그 위치가 기록됩니다. 이어서 6초 안에 '오른쪽 아래' 모서리로 옮기세요.\n"
                      "두 번째 삑 소리가 나면 끝입니다.", "팝업 모양 기록")
        pts = []
        for _ in range(2):
            self.pause(6)
            self.beep()
            pts.append(tuple(self.pg.position()))
        (x1, y1), (x2, y2) = pts
        w, h = x2 - x1, y2 - y1
        if w < 8 or h < 8:
            self.pg.alert("영역이 너무 작거나 순서가 반대였습니다. 기록하지 않았습니다.", "팝업 모양 기록")
            return False
        IMAGES_DIR.mkdir(exist_ok=True)
        self.pg.screenshot(region=(x1, y1, w, h)).save(IMAGES_DIR / f"{name}.png")
        return True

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
CARD_NOTE = " ※ 카드 승인이 이미 진행됐을 수 있습니다. 전산에서 수납 여부를 반드시 확인하세요."


class HaltRun(Exception):
    """무인 모드에서 모르는 화면을 만났다. 화면은 그대로 두고 전체 작업을 멈춘다."""

    committed = False


def _learn_offer(drv, cfg: dict, text: str) -> bool:
    return bool(cfg.get("offer_learning")) and drv.ask(text, ["기록", "건너뜀"]) == "기록"


def process_job(job: Job, cfg: dict, drv, live: bool, confirm_this: bool,
                progress: dict, key: str, label: str) -> tuple[str, str, bool, bool]:
    """한 건 처리. 반환: (결과, 상세, 카드승인을 눌렀는지, 화면을 이미 정리했는지)."""
    committed = False
    note = lambda: CARD_NOTE if committed else ""  # noqa: E731
    drv.begin_job()
    try:
        for st in active_steps(cfg):
            d = st["do"]
            if d == "fill":
                drv.fill(st["at"], job_value(job, st["value"], cfg))
            elif d == "click":
                (drv.click_open if st.get("opens_window") else drv.click)(st["at"])
            elif d == "wait":
                sec = st["sec"]
                drv.pause(cfg[sec] if isinstance(sec, str) else sec)
            elif d == "close_window":
                drv.close_window()
            elif d == "commit":
                if not live:
                    drv.close_opened()
                    return S_DRY, "연습 모드: [카드승인] 직전까지 입력하고 열린 창을 닫음", False, True
                if confirm_this:
                    ans = drv.ask(f"{label}\n화면에 입력된 내용을 확인하세요.\n[카드승인]을 눌러 실제로 결제할까요?",
                                  ["결제 진행", "이 건 건너뜀", "중단"])
                    if ans == "이 건 건너뜀":
                        drv.close_opened()
                        return S_SKIP, "사용자가 건너뜀", False, True
                    if ans != "결제 진행":
                        raise StopRequested()
                # 승인 버튼을 누르기 직전에 먼저 기록: 이 뒤에 프로그램이 죽어도 같은 건을 두 번 결제하지 않는다.
                progress[key] = {"status": S_TRYING, "time": dt.datetime.now().isoformat(timespec="seconds")}
                save_progress(progress)
                committed = True
                drv.click(st["at"])
            elif d == "check":
                known = cfg.get("known_popups", [])
                found = drv.wait_any([st["image"]] + [k["image"] for k in known], cfg["check_timeout"])
                if found == st["image"]:
                    continue
                kp = next((k for k in known if k["image"] == found), None)
                if kp:  # 이미 기록해 둔 실패 팝업: 닫고 창을 정리한 뒤 다음 건으로
                    drv.pause(0.5)
                    drv.dismiss_popup()
                    drv.pause(1.0)
                    drv.close_opened()
                    return kp["status"], f"자동 인식: {kp.get('label', kp['image'])}", committed, True
                if cfg.get("unattended"):
                    exc = HaltRun(f"[{st['desc']}]를 알아보지 못해 무인 진행을 멈춥니다(화면은 그대로 둡니다)." + note())
                    exc.committed = committed
                    raise exc
                ans = drv.ask(f"{label}\n[{st['desc']}]를 자동으로 확인하지 못했습니다.\n화면을 직접 보고 선택하세요." + note(),
                              [BTN_OK, BTN_TEMP, BTN_FIX, BTN_FINAL, BTN_OTHER, BTN_STOP])
                if ans == BTN_STOP:
                    raise StopRequested()
                if ans == BTN_OK:
                    if _learn_offer(drv, cfg, "이 팝업의 모양을 기록해 두면 다음부터 자동으로 알아봅니다.\n지금 기록할까요?"):
                        drv.capture_region(st["image"])
                    continue
                status = FAIL_BY_BUTTON.get(ans, S_MANUAL)
                if status != S_MANUAL and _learn_offer(
                        drv, cfg, f"이 실패 팝업({ans})의 모양을 기록해 두면 다음부터 자동으로 닫고\n다음 건으로 넘어갑니다. 지금 기록할까요?"):
                    name = f"fail_{status}_{len(known) + 1}"
                    if drv.capture_region(name):
                        cfg.setdefault("known_popups", []).append({"image": name, "status": status, "label": ans})
                        save_cfg(cfg)
                return status, f"사용자 판단: {ans} ({st['desc']})" + note(), committed, False
    except StepFailed as e:
        return S_MANUAL, str(e) + note(), committed, False
    except HaltRun:
        raise
    return S_OK, "수납처리 완료", committed, True


def _mark(progress: dict, key: str, status: str) -> None:
    progress[key] = {"status": status, "time": dt.datetime.now().isoformat(timespec="seconds")}
    save_progress(progress)


def run_jobs(jobs: list[Job], cfg: dict, drv, live: bool, progress: dict, month: str,
             confirm_first: int = 3, on_result: Callable[[dict], None] = lambda r: None) -> list[dict]:
    results: list[dict] = []
    unattended = bool(cfg.get("unattended"))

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
                emit(job, S_MANUAL, "이전 실행에서 카드승인 도중 중단됨 - 전산에서 결제·수납 여부를 직접 확인하세요 "
                                    "(확인 후 resolve.bat 으로 처리 상태를 기록)")
                continue
            label = f"{mask_name(job.name)} / {mask_policy(job.policy)}"
            try:
                status, detail, committed, tidy = process_job(
                    job, cfg, drv, live, processed < confirm_first, progress, key, label)
            except HaltRun as h:
                emit(job, S_MANUAL, str(h))  # 승인 뒤였다면 시도중 표시가 남아 다음 실행에서 자동 재결제되지 않는다
                print("\n무인 모드: 모르는 화면이 나와 멈췄습니다. 화면을 확인하세요.")
                break
            processed += 1
            if live and status in FAIL_STATUSES:
                emit(job, status, detail)
                if not (committed and status == S_MANUAL):  # 승인 뒤의 불확실한 결과는 '시도중'으로 남겨 재결제를 막는다
                    _mark(progress, key, status)
                consecutive_fail += 1
                if not tidy:
                    if unattended:
                        print("\n무인 모드: 화면 상태가 불확실해 멈춥니다. 화면을 확인하세요.")
                        break
                    ans = drv.ask(f"{label}\n결과: {status}\n{detail}\n\n열려 있는 팝업창 등을 직접 정리한 뒤 버튼을 누르세요.",
                                  ["정리했음, 다음 건", "중단"])
                    if ans == "중단":
                        raise StopRequested()
            else:
                if live and status != S_SKIP:
                    _mark(progress, key, status)
                emit(job, status, detail)
                consecutive_fail = 0
            if consecutive_fail >= cfg["max_consecutive_fail"]:
                print(f"\n연속 {consecutive_fail}건 실패 - 로그인 만료나 화면 변경일 수 있어 중단합니다.")
                break
    except StopRequested:
        print("\n사용자 요청으로 중단했습니다.")
    return results


def resolve_flagged(jobs: list[Job], progress: dict, month: str, decide: Callable[[Job], str]) -> dict:
    """'시도중'으로 남은(결제 여부가 불확실한) 건을 사람이 전산에서 확인한 결과대로 정리한다.
    decide(job) -> 'done'(승인완료로 기록) | 'retry'(기록 삭제, 다시 시도) | 'keep'(그대로)."""
    counts = {"done": 0, "retry": 0, "keep": 0}
    for job in jobs:
        if job.skip_reason:
            continue
        key = progress_key(job.policy, month)
        if progress.get(key, {}).get("status") != S_TRYING:
            continue
        choice = decide(job)
        counts[choice] += 1
        if choice == "done":
            _mark(progress, key, S_OK)
        elif choice == "retry":
            progress.pop(key, None)
            save_progress(progress)
    return counts


def write_results(results: list[dict], path: Path) -> None:
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "결과"
    heads = ["행", "계약자", "증권번호", "납입일", "결과", "상세", "시각"]
    ws.append(heads)
    for r in results:
        ws.append([r[h] for h in heads])
    for col, w in zip("ABCDEFG", (6, 10, 16, 8, 14, 60, 20)):
        ws.column_dimensions[col].width = w
    wb.save(path)


# ---- 명령 ------------------------------------------------------------------
def ask_yn(q: str) -> bool:
    while True:
        a = input(f"{q} (y/n) > ").strip().lower()
        if a in ("y", "n"):
            return a == "y"


def _countdown(secs: int, text: str):
    import pyautogui

    for i in range(secs, 0, -1):
        print(f"   {i}초 후 {text}...", end="\r", flush=True)
        time.sleep(1)
    x, y = pyautogui.position()
    print(" " * 60, end="\r")
    return int(x), int(y)


def _capture_image(name: str, desc: str, countdown: int) -> None:
    import pyautogui

    print(f"\n▶ 팝업 모양 기록: {desc}")
    print("   이 문구가 화면에 떠 있는 상태여야 합니다. 건너뛰려면 s + Enter (건너뛰면 그때마다 사람이 확인합니다)")
    if input("   Enter=기록 / s=건너뜀 > ").strip().lower() == "s":
        return
    x1, y1 = _countdown(countdown, "문구 글자 영역의 '왼쪽 위' 모서리를 기록합니다(마우스를 올려두세요)")
    print(f"   왼쪽 위 기록: ({x1}, {y1})")
    x2, y2 = _countdown(countdown, "문구 글자 영역의 '오른쪽 아래' 모서리를 기록합니다")
    print(f"   오른쪽 아래 기록: ({x2}, {y2})")
    w, h = x2 - x1, y2 - y1
    if w < 8 or h < 8:
        print("   영역이 너무 작거나 순서가 반대입니다. 이 항목은 건너뜁니다(나중에 learn.bat 으로 다시 기록 가능).")
        return
    IMAGES_DIR.mkdir(exist_ok=True)
    pyautogui.screenshot(region=(x1, y1, w, h)).save(IMAGES_DIR / f"{name}.png")
    print(f"   저장됨: images/{name}.png")


def cmd_setup(args) -> None:
    set_dpi_aware()
    import pyautogui

    cfg = load_cfg()
    for st in cfg["steps"]:
        if "ask" in st:
            st["enabled"] = ask_yn(st["ask"])
    print("""
※ 이 설정은 '실제 1건을 평소처럼 직접 결제하면서' 진행합니다.
   - 아직 수납하지 않은 실제 건 하나를 준비하세요. (이 단계에서는 카드 결제가 실제로 일어납니다)
   - 각 단계에서: 안내를 읽고 Enter → 카운트다운 동안 해당 버튼/칸 위에 마우스를 올려둠 → 위치 기록
                  → 그 버튼을 직접 눌러 다음 화면으로 진행 → Enter
   - 크롬은 최대화한 상태, 전산에 로그인해 증권번호 입력 화면에서 시작합니다.""")
    input("\n준비되면 Enter > ")
    pts: dict[str, list[int]] = {}
    for st in active_steps(cfg):
        d, at = st["do"], st.get("at")
        if d == "check" and st.get("image"):
            _capture_image(st["image"], st["desc"], args.countdown)
            continue
        if d == "close_window":
            print(f"\n▶ {st['desc']}: 지금 직접 그 창을 닫아 주세요(Ctrl+W 또는 창의 X).")
            input("   닫았으면 Enter > ")
            continue
        if not at or at in pts:
            continue
        print(f"\n▶ {st['desc']}")
        input("   Enter 를 누르면 카운트다운이 시작됩니다. 그 안에 해당 위치에 마우스를 올려두세요 > ")
        x, y = _countdown(args.countdown, "마우스 위치를 기록합니다")
        pts[at] = [x, y]
        print(f"   기록됨: ({x}, {y})")
        if d == "commit":
            input("   ⇒ 이제 [카드승인]을 직접 누르세요(실제 결제). 결과가 뜨면 Enter > ")
        elif d == "click":
            input("   ⇒ 이제 그 버튼을 직접 눌러 진행하세요. 화면이 넘어가면 Enter > ")
        elif d == "fill":
            input("   ⇒ 이 칸에 실제 값을 직접 입력해 두세요. 끝나면 Enter > ")
    cfg["points"], cfg["screen"] = pts, list(pyautogui.size())
    save_cfg(cfg)
    print(f"\n저장 완료: {CONFIG_PATH}\n이어서 verify.bat 으로 위치가 맞는지 확인하세요.")


def cmd_learn(args) -> None:
    set_dpi_aware()
    cfg = load_cfg()
    names = {s["image"]: s["desc"] for s in cfg["steps"] if s["do"] == "check"}
    if args.name not in names:
        sys.exit(f"이름은 {', '.join(names)} 중 하나여야 합니다.")
    _capture_image(args.name, names[args.name], args.countdown)


def cmd_verify(args) -> None:
    set_dpi_aware()
    cfg = load_cfg()
    missing = [s["at"] for s in active_steps(cfg) if s.get("at") and s["at"] not in cfg["points"]]
    if missing:
        sys.exit("기록되지 않은 위치가 있습니다. setup.bat 을 다시 실행하세요: " + ", ".join(missing))
    drv = Driver(cfg)
    print("기록된 위치로 마우스를 옮깁니다(클릭하지 않음). 새 창들의 위치는 실제 실행 중에 확인하세요.")
    print("크롬을 앞으로 가져오세요.")
    drv.pause(cfg["start_delay"])
    shown = set()
    for st in active_steps(cfg):
        if st.get("at") and st["at"] not in shown:
            shown.add(st["at"])
            drv.pg.moveTo(*drv._pt(st["at"]), duration=0.6)
            print(f"  → {st['desc']}")
            drv.pause(1.6)
    for st in active_steps(cfg):
        if st["do"] == "check":
            have = (IMAGES_DIR / f"{st['image']}.png").exists()
            print(f"  팝업 이미지 [{st['image']}]: {'기록됨' if have else '없음(그때마다 사람이 확인)'}")
    print("끝났습니다. 어긋나면 setup.bat 을 다시 하세요.")


PROBE_METHODS = [
    ("붙여넣기 (Ctrl+V)", "paste", ["ctrl", "v"]),
    ("붙여넣기 (Shift+Insert)", "paste", ["shift", "insert"]),
    ("키보드 입력 (천천히)", "type", None),
    ("키보드 입력 (한 글자씩 누르기)", "press", None),
]


def apply_probe_choice(cfg: dict, choice: int) -> dict:
    """probe 에서 성공한 방법 번호(1~4)를 설정에 반영한다."""
    _, method, key = PROBE_METHODS[choice - 1]
    cfg["input_method"] = method
    if key:
        cfg["paste_key"] = key
    return cfg


SHAPE_CHOICES = {
    1: "시험 숫자가 정확히 들어감",
    2: "맨 앞 숫자가 빠지고 뒤부터 들어감 (예: 23456789012)",
    3: "맨 앞에 빈칸(공백)이 한 칸 생김",
    4: "그 밖의 모양",
}


def apply_probe_shape(cfg: dict, choice: int) -> dict:
    """probe 에서 '입력된 모양' 답을 설정에 반영한다."""
    if choice == 2:
        cfg["warmup_keys"] = min(int(cfg.get("warmup_keys", 0)) + 1, 5)
    elif choice == 3:
        cfg["drop_leading_blank"] = True
    return cfg


def cmd_probe(args) -> None:
    """증권번호 칸에 시험 숫자를 여러 방법으로 넣어 보고, 어떤 방법이 먹는지 알아내 설정에 저장한다."""
    set_dpi_aware()
    cfg = load_cfg()
    if "policy_field" not in cfg["points"]:
        sys.exit("먼저 setup.bat 으로 화면 위치를 기록하세요.")
    drv = Driver(cfg)
    test = "123456789012"
    print("증권번호 입력칸에 시험 숫자(123456789012)를 4가지 방법으로 차례로 넣어 봅니다.")
    print("크롬(증권번호 입력 화면)을 앞으로 가져오고, 칸에 숫자가 들어가는지 지켜보세요. 검색은 누르지 않습니다.")
    drv.pause(cfg["start_delay"])
    for i, (label, method, key) in enumerate(PROBE_METHODS, start=1):
        print(f"  방법 {i}: {label}")
        drv.click("policy_field")
        drv.pause(0.3)
        drv.pg.hotkey("ctrl", "a")
        drv.pg.press("delete")
        drv.pause(0.3)
        drv.type_text(test, method, key)
        drv.pause(3.0)
    drv.pg.hotkey("ctrl", "a")
    drv.pg.press("delete")
    drv.cleanup()
    while True:
        a = input("\n숫자가 칸에 들어간 방법의 번호(1~4)를 입력하세요. 하나도 안 들어갔으면 0 > ").strip()
        if a in ("0", "1", "2", "3", "4"):
            break
    if a == "0":
        print("모든 방법이 막혔습니다. 전산의 키보드 보안 프로그램이 가짜 입력을 막는 것으로 보입니다. 개발자에게 알려 주세요.")
        return
    cfg = apply_probe_choice(cfg, int(a))
    print("\n칸에 들어간 숫자의 모양은 어땠나요?")
    for k, v in SHAPE_CHOICES.items():
        print(f"  {k}. {v}")
    while True:
        b = input("번호 > ").strip()
        if b in ("1", "2", "3", "4"):
            break
    cfg = apply_probe_shape(cfg, int(b))
    save_cfg(cfg)
    print(f"저장했습니다(입력 방법 {a}번, 모양 보정 {'있음' if int(b) in (2, 3) else '없음'}).")
    if int(b) in (2, 3):
        print("보정을 적용했으니 probe.bat 을 한 번 더 실행해 '정확히 들어감(1)'이 나오는지 확인하세요.")
    else:
        print("practice.bat 을 다시 실행하세요.")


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
    missing = [s["at"] for s in active_steps(cfg) if s.get("at") and s["at"] not in cfg["points"]]
    if missing:
        sys.exit("먼저 setup.bat 으로 화면 위치를 기록하세요. (없는 위치: " + ", ".join(missing) + ")")
    live = args.live
    limit = args.limit if args.limit else (None if live else 1)
    jobs = _select(load_jobs(args.excel, cfg, args.sheet), args.day, limit)
    if not jobs:
        sys.exit("처리할 건이 없습니다.")
    progress, month = load_progress(), dt.date.today().strftime("%Y%m")
    n_ok = sum(1 for j in jobs if not j.skip_reason)
    unattended = False
    if live:
        if args.unattended:
            unattended = True
        elif not args.attended:
            a = input('\n자리를 비워도 계속 진행하는 "무인 모드"로 할까요?\n'
                      '  y = 무인 (확인창 없이 연속 진행, 모르는 화면이 나오면 멈춤)\n'
                      '  n = 확인하며 진행 (처음 몇 건은 결제 전 확인, 모르는 팝업은 사람에게 물음)\n선택(y/n) > ').strip().lower()
            unattended = a == "y"
    cfg["unattended"] = unattended
    if unattended:
        need = [st["image"] for st in active_steps(cfg) if st["do"] == "check"]
        missing = [n for n in need if not (IMAGES_DIR / f"{n}.png").exists()]
        if missing:
            sys.exit("무인 모드는 성공 팝업의 모양이 기록되어 있어야 합니다(" + ", ".join(missing) + ").\n"
                     "먼저 '확인하며 진행(n)'으로 1건을 처리하세요. 팝업이 뜨면 안내에 따라 모양을 기록할 수 있습니다.")
        args.confirm_first = 0
    mode = "★실제 결제★" if live else "연습(카드승인 직전에 멈춤)"
    if live:
        mode += " / " + ("무인 모드" if unattended else "확인하며 진행")
    print(f"모드: {mode} / 대상 {len(jobs)}건(처리 가능 {n_ok}건)")
    if live:
        if input(f'실제로 카드 결제가 최대 {n_ok}건 진행됩니다. 계속하려면 "결제" 라고 입력 > ').strip() != "결제":
            sys.exit("취소했습니다.")
    drv = Driver(cfg)
    print(f"{cfg['start_delay']}초 안에 크롬(증권번호 입력 화면)을 앞으로 가져오세요. "
          "(중단: ESC 누르고 있기 / 마우스를 화면 왼쪽 위 구석으로)")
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
        if live and results:
            beep(3)  # 끝났거나 멈췄음을 알림


def cmd_resolve(args) -> None:
    """결제 여부가 불확실해 멈춘('시도중') 건을, 전산에서 직접 확인한 결과대로 정리한다."""
    cfg = load_cfg()
    jobs = load_jobs(args.excel, cfg, args.sheet)
    progress = load_progress()
    month = args.month or dt.date.today().strftime("%Y%m")
    flagged = [j for j in jobs if not j.skip_reason
               and progress.get(progress_key(j.policy, month), {}).get("status") == S_TRYING]
    if not flagged:
        print("정리할 건이 없습니다.")
        return
    print(f"결제 여부 확인이 필요한 건: {len(flagged)}건. 각 건을 전산에서 확인한 결과를 알려 주세요.")

    def decide(job: Job) -> str:
        while True:
            a = input(f"행{job.row} {mask_name(job.name)} {mask_policy(job.policy)} -> "
                      "d=수납 완료돼 있음 / r=결제 안 됨(다시 시도) / k=나중에 > ").strip().lower()
            if a in ("d", "r", "k"):
                return {"d": "done", "r": "retry", "k": "keep"}[a]

    c = resolve_flagged(jobs, progress, month, decide)
    print(f"수납완료로 기록 {c['done']}건 / 다시 시도 대기 {c['retry']}건 / 그대로 {c['keep']}건")


def main(argv: list[str] | None = None) -> None:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")
        except Exception:
            pass
    ap = argparse.ArgumentParser(description="DB손해보험 카드납 자동 입력 도구")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("setup", help="클릭 위치·팝업 모양 기록(PC마다 한 번)")
    p.add_argument("--countdown", type=int, default=8)
    p.set_defaults(fn=cmd_setup)
    p = sub.add_parser("learn", help="팝업 문구 이미지 다시 기록")
    p.add_argument("name", choices=["approve_ok", "receipt_ok"])
    p.add_argument("--countdown", type=int, default=8)
    p.set_defaults(fn=cmd_learn)
    sub.add_parser("verify", help="기록한 위치 확인").set_defaults(fn=cmd_verify)
    sub.add_parser("probe", help="입력 방법 시험(어떤 방법이 먹히는지 찾아 저장)").set_defaults(fn=cmd_probe)
    for name, fn, hlp in (("check", cmd_check, "엑셀 점검(화면 조작 없음)"), ("run", cmd_run, "자동 입력")):
        p = sub.add_parser(name, help=hlp)
        p.add_argument("excel")
        p.add_argument("--sheet")
        p.add_argument("--day", type=int, help="이 납입일(예: 20)인 건만")
        p.set_defaults(fn=fn)
        if name == "run":
            p.add_argument("--live", action="store_true", help="실제 결제(없으면 연습)")
            p.add_argument("--limit", type=int, help="처리할 최대 건수(연습 기본 1건)")
            p.add_argument("--confirm-first", type=int, default=3, help="처음 N건은 [카드승인] 전 확인(기본 3)")
            p.add_argument("--unattended", action="store_true", help="무인 모드(묻지 않고 연속 진행)")
            p.add_argument("--attended", action="store_true", help="확인하며 진행(무인 모드 질문 생략)")
    p = sub.add_parser("resolve", help="결제 여부가 불확실했던 건을 정리")
    p.add_argument("excel")
    p.add_argument("--sheet")
    p.add_argument("--month", help="YYYYMM (기본: 이번 달)")
    p.set_defaults(fn=cmd_resolve)
    args = ap.parse_args(argv)
    try:
        args.fn(args)
    except (ValueError, FileNotFoundError) as e:
        sys.exit(f"오류: {e}")


if __name__ == "__main__":
    main()
