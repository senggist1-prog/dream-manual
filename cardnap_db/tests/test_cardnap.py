"""합성(가짜) 데이터만 사용하는 테스트. 실제 고객정보는 넣지 않는다."""
import sys
from pathlib import Path

import openpyxl
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import cardnap as cn  # noqa: E402

VISA = "4111111111111111"  # 공개된 테스트용 카드번호(Luhn 통과)


def make_xlsx(path, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DB손보"
    ws["A1"] = "카드수납 (DB손보)"
    for col, t in zip("ABCDEHIK", ["보험사", "계약자", "피보험자", "납입날짜", "카드사/카드번호", "유효기간", "계약자 생년월일", "비고"]):
        ws[f"{col}2"] = t
    ws.merge_cells("E2:G2")
    ws.merge_cells("I2:J2")
    for i, (name, day, card, exp, birth, note) in enumerate(rows, start=4):
        ws[f"A{i}"], ws[f"B{i}"], ws[f"D{i}"] = "DB", name, day
        ws[f"E{i}"], ws[f"H{i}"], ws[f"I{i}"], ws[f"K{i}"] = card, exp, birth, note
        ws.merge_cells(f"E{i}:G{i}")
        ws.merge_cells(f"I{i}:J{i}")
    wb.save(path)


@pytest.fixture
def cfg():
    c = cn.load_cfg()
    c["offer_learning"] = False  # 기존 테스트는 '기록할까요?' 질문 없이 진행
    return c


def test_parse_expiry_variants():
    assert cn.parse_expiry("28년9월") == (28, 9)
    assert cn.parse_expiry("28년10월") == (28, 10)
    assert cn.parse_expiry("09/28") == (28, 9)
    assert cn.parse_expiry("0928") == (28, 9)
    assert cn.parse_expiry("2810") == (28, 10)
    assert cn.parse_expiry("28년13월") is None
    assert cn.parse_expiry("") is None
    assert cn.format_expiry(28, 9, "MMYY") == "0928"
    assert cn.format_expiry(28, 9, "YYMM") == "2809"


def test_luhn():
    assert cn.luhn_ok(VISA)
    assert not cn.luhn_ok("4111111111111112")


def test_masking():
    assert cn.mask_name("홍길동") == "홍*동"
    assert cn.mask_name("김구") == "김*"
    assert cn.mask_policy("123456789012") == "1234******12"


def test_load_jobs_parsing(tmp_path, cfg):
    f = tmp_path / "t.xlsx"
    make_xlsx(f, [
        ("홍길동", "20일", VISA[:4] + " " + VISA[4:8] + " " + VISA[8:12] + " " + VISA[12:], "28년9월", "900101-1234567", 123456789012),
        ("김철수", "5일", "-".join([VISA[i:i + 4] for i in range(0, 16, 4)]), "28년10월", "900101-1234567", "메모 123456789012"),
        ("이메모", "20일", VISA, "28년9월", "900101-1234567", "한글메모만"),
        ("박오타", "20일", "4111111111111112", "28년9월", "900101-1234567", 123456789012),
        ("최기간", "20일", VISA, "??", "900101-1234567", 123456789012),
    ])
    jobs = cn.load_jobs(f, cfg)
    assert [j.skip_reason == "" for j in jobs] == [True, True, False, False, False]
    j0, j1 = jobs[0], jobs[1]
    assert j0.policy == "123456789012" and j0.card == VISA and (j0.exp_yy, j0.exp_mm) == (28, 9)
    assert j0.birth == "900101"  # 뒷자리는 버려진다
    assert "1234567" not in j0.birth
    assert j0.pay_day == 20 and j1.pay_day == 5
    assert j1.policy == "123456789012" and j1.card == VISA
    assert "증권번호" in jobs[2].skip_reason
    assert "검증" in jobs[3].skip_reason
    assert "유효기간" in jobs[4].skip_reason


def test_missing_sheet(tmp_path, cfg):
    f = tmp_path / "t.xlsx"
    make_xlsx(f, [])
    with pytest.raises(ValueError):
        cn.load_jobs(f, cfg, sheet="없는시트")


class FakeDriver:
    """화면 대신 동작 기록만 남기는 가짜. images: 이름 -> True/False/None(이미지 없음)."""

    def __init__(self, images=None, answers=None, open_fails=False):
        self.images, self.answers, self.open_fails = images or {}, list(answers or []), open_fails
        self.actions, self.opened, self.checked = [], 0, []

    def begin_job(self):
        self.opened = 0

    def pause(self, sec):
        pass

    def click(self, name):
        self.actions.append(("click", name))

    def click_open(self, name):
        if self.open_fails:
            raise cn.StepFailed("새 창이 열리지 않았습니다")
        self.actions.append(("click", name))
        self.opened += 1

    def close_window(self):
        if self.opened <= 0:
            raise cn.StepFailed("닫을 팝업창이 없음")
        self.actions.append(("close",))
        self.opened -= 1

    def close_opened(self):
        while self.opened:
            self.close_window()

    def fill(self, name, text):
        self.actions.append(("fill", name, text))

    def wait_any(self, names, timeout):
        self.checked.append(names[0])
        for n in names:
            if self.images.get(n):
                return n
        return None

    def dismiss_popup(self):
        self.actions.append(("dismiss",))

    def beep(self, n=1):
        pass

    def capture_region(self, name):
        self.actions.append(("capture", name))
        return True

    def ask(self, msg, buttons):
        self.actions.append(("ask", buttons[0]))
        return self.answers.pop(0) if self.answers else buttons[0]


OK_IMAGES = {"approve_ok": True, "receipt_ok": True}


def enable_approve_check(cfg):
    for st in cfg["steps"]:
        if st["do"] == "check" and st["image"] == "approve_ok":
            st["enabled"] = True


def clicks(drv):
    return [a[1] for a in drv.actions if a[0] == "click"]


def three_jobs(tmp_path, cfg):
    f = tmp_path / "t.xlsx"
    make_xlsx(f, [(n, "20일", VISA, "28년9월", "900101-1234567", p)
                  for n, p in (("가나다", 111111111111), ("라마바", 222222222222), ("사아자", 333333333333))])
    return cn.load_jobs(f, cfg)


@pytest.fixture
def prog(tmp_path, monkeypatch):
    monkeypatch.setattr(cn, "PROGRESS_PATH", tmp_path / "progress.json")
    return tmp_path / "progress.json"


def test_dry_run_stops_before_approve_and_closes_windows(tmp_path, cfg):
    drv = FakeDriver()
    res = cn.run_jobs(three_jobs(tmp_path, cfg)[:1], cfg, drv, False, {}, "202612")
    assert res[0]["결과"] == cn.S_DRY
    assert "approve_btn" not in clicks(drv) and "receipt_btn" not in clicks(drv)
    assert ("fill", "card_field", VISA) in drv.actions
    assert ("fill", "expiry_field", "202809") in drv.actions
    assert clicks(drv) == ["search_btn", "deposit_btn", "credit_btn"]
    assert drv.actions.count(("close",)) == 2 and drv.opened == 0  # 연 창 2개를 모두 닫음


def test_live_full_flow_in_order(tmp_path, cfg, prog):
    drv = FakeDriver(OK_IMAGES)
    res = cn.run_jobs(three_jobs(tmp_path, cfg)[:1], cfg, drv, True, {}, "202612", confirm_first=0)
    assert res[0]["결과"] == cn.S_OK
    assert clicks(drv) == ["search_btn", "deposit_btn", "credit_btn", "approve_btn", "receipt_btn", "popup_ok_btn"]
    assert drv.actions[-1] == ("close",)


def test_second_close_step_when_enabled(tmp_path, cfg, prog):
    for st in cfg["steps"]:
        if st["do"] == "close_window":
            st["enabled"] = True
    drv = FakeDriver(OK_IMAGES)
    res = cn.run_jobs(three_jobs(tmp_path, cfg)[:1], cfg, drv, True, {}, "202612", confirm_first=0)
    assert res[0]["결과"] == cn.S_OK and drv.actions.count(("close",)) == 2


def test_never_clicks_receipt_when_approval_unverified_and_user_says_fail(tmp_path, cfg, prog):
    enable_approve_check(cfg)
    drv = FakeDriver({"approve_ok": None}, answers=["실패-한도/잔액", "정리했음, 다음 건"])
    res = cn.run_jobs(three_jobs(tmp_path, cfg)[:1], cfg, drv, True, {}, "202612", confirm_first=0)
    assert res[0]["결과"] == cn.S_TEMP and "승인이 이미 진행" in res[0]["상세"]
    assert "receipt_btn" not in clicks(drv)
    assert ("ask", "정리했음, 다음 건") in drv.actions


def test_unverified_but_user_confirms_success_continues(tmp_path, cfg, prog):
    drv = FakeDriver({"approve_ok": None, "receipt_ok": None})  # ask 기본 = 첫 버튼 = 성공, 계속 진행
    res = cn.run_jobs(three_jobs(tmp_path, cfg)[:1], cfg, drv, True, {}, "202612", confirm_first=0)
    assert res[0]["결과"] == cn.S_OK
    assert "receipt_btn" in clicks(drv) and "popup_ok_btn" in clicks(drv)


def test_image_not_found_also_asks(tmp_path, cfg, prog):
    drv = FakeDriver({"approve_ok": True, "receipt_ok": False}, answers=["중단"])
    res = cn.run_jobs(three_jobs(tmp_path, cfg)[:1], cfg, drv, True, {}, "202612", confirm_first=0)
    assert res == []  # 중단


def test_window_not_opened_is_manual_and_not_charged(tmp_path, cfg, prog):
    drv = FakeDriver(OK_IMAGES, open_fails=True)
    res = cn.run_jobs(three_jobs(tmp_path, cfg)[:1], cfg, drv, True, {}, "202612", confirm_first=0)
    assert res[0]["결과"] == cn.S_MANUAL and "새 창" in res[0]["상세"]
    assert "approve_btn" not in clicks(drv)
    assert "승인이 이미 진행" not in res[0]["상세"]  # 승인 전 실패에는 경고문 없음


def test_records_and_blocks_duplicates(tmp_path, cfg, prog):
    jobs, progress = three_jobs(tmp_path, cfg), {}
    res = cn.run_jobs(jobs[:2], cfg, FakeDriver(OK_IMAGES), True, progress, "202612", confirm_first=0)
    assert [r["결과"] for r in res] == [cn.S_OK, cn.S_OK]
    drv2 = FakeDriver(OK_IMAGES)
    res2 = cn.run_jobs(jobs, cfg, drv2, True, progress, "202612", confirm_first=0)
    assert [r["결과"] for r in res2] == [cn.S_SKIP, cn.S_SKIP, cn.S_OK]
    assert clicks(drv2).count("approve_btn") == 1  # 새 건만 결제
    text = prog.read_text(encoding="utf-8")
    assert "111111111111" not in text and VISA not in text  # 원문 미저장


def test_crash_between_approve_and_result_is_flagged(tmp_path, cfg, prog):
    jobs = three_jobs(tmp_path, cfg)[:1]
    progress = {cn.progress_key(jobs[0].policy, "202612"): {"status": cn.S_TRYING, "time": "x"}}
    drv = FakeDriver(OK_IMAGES)
    res = cn.run_jobs(jobs, cfg, drv, True, progress, "202612", confirm_first=0)
    assert res[0]["결과"] == cn.S_MANUAL and "직접 확인" in res[0]["상세"]
    assert "approve_btn" not in clicks(drv) and drv.actions == []


def test_confirm_first_can_skip_and_stop(tmp_path, cfg, prog):
    drv = FakeDriver(OK_IMAGES, answers=["이 건 건너뜀", "결제 진행", "중단"])
    res = cn.run_jobs(three_jobs(tmp_path, cfg), cfg, drv, True, {}, "202612", confirm_first=3)
    assert [r["결과"] for r in res] == [cn.S_SKIP, cn.S_OK]  # 세 번째에서 중단
    assert clicks(drv).count("approve_btn") == 1


def test_stops_after_consecutive_failures(tmp_path, cfg, prog):
    enable_approve_check(cfg)
    cfg["max_consecutive_fail"] = 2
    drv = FakeDriver({"approve_ok": None}, answers=["실패-카드정보", "정리했음, 다음 건"] * 3)
    res = cn.run_jobs(three_jobs(tmp_path, cfg), cfg, drv, True, {}, "202612", confirm_first=0)
    assert len(res) == 2 and all(r["결과"] == cn.S_FIX for r in res)


def test_old_config_version_is_ignored(tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(cn, "CONFIG_PATH", tmp_path / "config.json")
    (tmp_path / "config.json").write_text('{"points": {"x": [1, 2]}, "steps": []}', encoding="utf-8")
    c = cn.load_cfg()
    assert c["points"] == {} and c["steps"]
    assert "setup.bat" in capsys.readouterr().out


def test_probe_choice_updates_config():
    c = cn.apply_probe_choice(cn.load_cfg(), 2)
    assert c["input_method"] == "paste" and c["paste_key"] == ["shift", "insert"]
    c = cn.apply_probe_choice(cn.load_cfg(), 4)
    assert c["input_method"] == "press"
    c = cn.apply_probe_choice(cn.load_cfg(), 3)
    assert c["input_method"] == "type"


def make_form(path, policies):
    """새 붙여넣기 양식(증권번호 전용 열) 구조."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DB손보"
    ws.append(["보험사", "계약자", "피보험자", "납입날짜", "증권번호", "카드번호", "유효기간", "계약자 생년월일", "비고"])
    for i, pol in enumerate(policies):
        ws.append(["DB", f"이름{i}", "", "20일", pol, VISA, "28년9월", "900101-1234567", None])
    wb.save(path)


def test_policy_column_variants(tmp_path, cfg):
    f = tmp_path / "f.xlsx"
    make_form(f, ["123456789012", "1234-5678-9012", " 123456789012 ", 123456789012, "AB12345678", "1234", None, "3.2E+11"])
    jobs = cn.load_jobs(f, cfg)
    assert [j.policy for j in jobs[:5]] == ["123456789012"] * 4 + ["AB12345678"]
    assert "모양 이상(모양: ####)" in jobs[5].skip_reason
    assert "증권번호 없음" in jobs[6].skip_reason
    assert "#.#A+##" in jobs[7].skip_reason  # 지수 표기로 깨진 경우를 알아볼 수 있다
    assert all("123456789012" not in j.skip_reason for j in jobs)


def test_policy_falls_back_to_note_when_column_empty(tmp_path, cfg):
    f = tmp_path / "f.xlsx"
    make_form(f, [None])
    wb = openpyxl.load_workbook(f)
    wb.active["I2"] = "메모 123456789012"
    wb.save(f)
    assert cn.load_jobs(f, cfg)[0].policy == "123456789012"


class RecPG:
    def __init__(self):
        self.calls = []

    def __getattr__(self, name):
        return lambda *a, **k: self.calls.append((name, a))


class RecClip:
    def copy(self, text):
        pass


def make_driver(**over):
    d = cn.Driver.__new__(cn.Driver)  # 실제 화면 라이브러리 없이 입력 순서만 검증
    d.cfg, d.pg, d.clip, d.opened = {**cn.load_cfg(), **over}, RecPG(), RecClip(), 0
    return d


def test_warmup_keys_pressed_before_typing():
    d = make_driver(input_method="type", warmup_keys=2)
    d.type_text("123")
    assert [c[0] for c in d.pg.calls] == ["press", "press", "write"]
    assert d.pg.calls[0] == ("press", ("shift",))


def test_drop_leading_blank_after_typing():
    d = make_driver(input_method="type", warmup_keys=0, drop_leading_blank=True)
    d.type_text("123")
    assert [c[0] for c in d.pg.calls] == ["write", "press", "press"]
    assert d.pg.calls[1:] == [("press", ("home",)), ("press", ("delete",))]


def test_probe_shape_choice():
    c = cn.apply_probe_shape(cn.load_cfg(), 2)
    assert c["warmup_keys"] == 2
    c["warmup_keys"] = 5
    assert cn.apply_probe_shape(c, 2)["warmup_keys"] == 5  # 상한
    assert cn.apply_probe_shape(cn.load_cfg(), 3)["drop_leading_blank"] is True
    assert cn.apply_probe_shape(cn.load_cfg(), 1)["warmup_keys"] == 1


def test_expiry_default_is_yyyymm_for_db():
    cfg = cn.load_cfg()
    assert cfg["expiry_format"] == "YYYYMM"
    assert cn.format_expiry(31, 5, cfg["expiry_format"]) == "203105"
    assert cn.format_expiry(*cn.parse_expiry("31년5월"), "YYYYMM") == "203105"
    assert cn.format_expiry(*cn.parse_expiry("2031년10월"), "YYYYMM") == "203110"


def test_old_saved_expiry_format_is_migrated_once(tmp_path, monkeypatch):
    monkeypatch.setattr(cn, "CONFIG_PATH", tmp_path / "config.json")
    (tmp_path / "config.json").write_text('{"version": 2, "expiry_format": "MMYY"}', encoding="utf-8")
    assert cn.load_cfg()["expiry_format"] == "YYYYMM"
    # 사용자가 이후 직접 바꾼 값(settings_rev 최신)은 건드리지 않는다
    (tmp_path / "config.json").write_text('{"version": 2, "settings_rev": 2, "expiry_format": "MMYY"}', encoding="utf-8")
    assert cn.load_cfg()["expiry_format"] == "MMYY"


def test_default_flow_has_no_approve_check_but_still_checks_receipt_popup(tmp_path, cfg, prog):
    drv = FakeDriver({"receipt_ok": True})
    res = cn.run_jobs(three_jobs(tmp_path, cfg)[:1], cfg, drv, True, {}, "202612", confirm_first=0)
    assert res[0]["결과"] == cn.S_OK
    assert drv.checked == ["receipt_ok"]  # 카드승인 뒤 확인은 없고, 영수 팝업만 확인
    assert clicks(drv).index("approve_btn") + 1 == clicks(drv).index("receipt_btn")  # 곧바로 [보험료영수]


def test_missing_receipt_popup_goes_to_human(tmp_path, cfg, prog):
    drv = FakeDriver({"receipt_ok": False}, answers=["실패-기타", "정리했음, 다음 건"])
    res = cn.run_jobs(three_jobs(tmp_path, cfg)[:1], cfg, drv, True, {}, "202612", confirm_first=0)
    assert res[0]["결과"] == cn.S_MANUAL and "승인이 이미 진행" in res[0]["상세"]
    assert "popup_ok_btn" not in clicks(drv)


def test_migration_disables_old_approve_check(tmp_path, monkeypatch):
    monkeypatch.setattr(cn, "CONFIG_PATH", tmp_path / "config.json")
    steps = [{"do": "check", "image": "approve_ok", "desc": "x"}, {"do": "check", "image": "receipt_ok", "desc": "y"}]
    (tmp_path / "config.json").write_text(
        __import__("json").dumps({"version": 2, "settings_rev": 2, "steps": steps}), encoding="utf-8")
    saved = cn.load_cfg()["steps"]
    assert saved[0]["enabled"] is False and saved[1].get("enabled", True) is True


def known_fail_cfg(cfg):
    cfg["known_popups"] = [{"image": "fail_limit", "status": cn.S_TEMP, "label": "한도초과"}]
    cfg["unattended"] = True
    return cfg


def test_unattended_known_failure_popup_is_dismissed_and_run_continues(tmp_path, cfg, prog):
    known_fail_cfg(cfg)
    enable_approve_check(cfg)
    jobs = three_jobs(tmp_path, cfg)
    # 1번 건: 한도초과 팝업(기록됨) / 2,3번 건: 성공
    class D(FakeDriver):
        n = 0
        def wait_any(self, names, timeout):
            D.n += 1
            if D.n == 1:
                return "fail_limit"          # 첫 건의 카드승인 직후
            return names[0]                   # 이후는 모두 성공 화면
    drv = D(OK_IMAGES)
    res = cn.run_jobs(jobs, cfg, drv, True, {}, "202612", confirm_first=0)
    assert [r["결과"] for r in res] == [cn.S_TEMP, cn.S_OK, cn.S_OK]
    assert ("dismiss",) in drv.actions
    assert not [a for a in drv.actions if a[0] == "ask"]  # 사람에게 한 번도 묻지 않음


def test_unattended_unknown_screen_halts_without_asking(tmp_path, cfg, prog):
    cfg["unattended"] = True
    jobs = three_jobs(tmp_path, cfg)
    drv = FakeDriver({"receipt_ok": None})
    res = cn.run_jobs(jobs, cfg, drv, True, {}, "202612", confirm_first=0)
    assert len(res) == 1 and res[0]["결과"] == cn.S_MANUAL  # 첫 건에서 멈춤, 나머지는 건드리지 않음
    assert not [a for a in drv.actions if a[0] == "ask"]
    assert "popup_ok_btn" not in clicks(drv)


def test_halted_committed_job_is_not_charged_twice_on_next_run(tmp_path, cfg, prog):
    cfg["unattended"] = True
    jobs = three_jobs(tmp_path, cfg)
    progress = {}
    cn.run_jobs(jobs, cfg, FakeDriver({"receipt_ok": None}), True, progress, "202612", confirm_first=0)
    drv2 = FakeDriver(OK_IMAGES)
    res = cn.run_jobs(jobs[:1], cfg, drv2, True, progress, "202612", confirm_first=0)
    assert res[0]["결과"] == cn.S_MANUAL and "카드승인" in res[0]["상세"]
    assert "approve_btn" not in clicks(drv2)


def test_resolve_flagged(tmp_path, cfg, prog):
    jobs = three_jobs(tmp_path, cfg)
    progress = {cn.progress_key(j.policy, "202612"): {"status": cn.S_TRYING} for j in jobs}
    choices = iter(["done", "retry", "keep"])
    c = cn.resolve_flagged(jobs, progress, "202612", lambda j: next(choices))
    assert c == {"done": 1, "retry": 1, "keep": 1}
    st = [progress.get(cn.progress_key(j.policy, "202612"), {}).get("status") for j in jobs]
    assert st == [cn.S_OK, None, cn.S_TRYING]


def test_learn_offer_saves_known_popup(tmp_path, cfg, prog, monkeypatch):
    cfg["offer_learning"] = True
    monkeypatch.setattr(cn, "CONFIG_PATH", tmp_path / "config.json")
    drv = FakeDriver({"receipt_ok": None}, answers=["실패-한도/잔액", "기록", "정리했음, 다음 건"])
    res = cn.run_jobs(three_jobs(tmp_path, cfg)[:1], cfg, drv, True, {}, "202612", confirm_first=0)
    assert res[0]["결과"] == cn.S_TEMP
    assert cfg["known_popups"][0]["status"] == cn.S_TEMP and ("capture", cfg["known_popups"][0]["image"]) in drv.actions


def test_migration_disables_second_close_step(tmp_path, monkeypatch):
    monkeypatch.setattr(cn, "CONFIG_PATH", tmp_path / "config.json")
    steps = [{"do": "close_window"}, {"do": "close_window", "enabled": True}]
    (tmp_path / "config.json").write_text(
        __import__("json").dumps({"version": 2, "settings_rev": 3, "steps": steps}), encoding="utf-8")
    st = cn.load_cfg()["steps"]
    assert st[0].get("enabled", True) is True and st[1]["enabled"] is False
