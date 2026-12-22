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
    return cn.load_cfg()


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


def test_classify(cfg):
    assert cn.classify("결제가 완료되었습니다", cfg)[0] == cn.S_OK
    assert cn.classify("한도 초과입니다", cfg)[0] == cn.S_TEMP
    assert cn.classify("분실 신고된 카드", cfg)[0] == cn.S_FINAL
    assert cn.classify("이미 납입 처리된 건", cfg)[0] == cn.S_PAID
    assert cn.classify("", cfg)[0] == cn.S_MANUAL
    assert cn.classify("알 수 없는 문구", cfg)[0] == cn.S_MANUAL


class FakeDriver:
    def __init__(self, screens, answers=None):
        self.screens, self.actions, self.answers = list(screens), [], list(answers or [])

    def pause(self, sec):
        pass

    def click(self, name):
        self.actions.append(("click", name))

    def fill(self, name, text):
        self.actions.append(("fill", name, text))

    def read_text(self, name):
        return self.screens.pop(0)

    def ask(self, msg, buttons):
        self.actions.append(("ask", buttons[0]))
        return self.answers.pop(0) if self.answers else buttons[0]


def three_jobs(tmp_path, cfg):
    f = tmp_path / "t.xlsx"
    make_xlsx(f, [(n, "20일", VISA, "28년9월", "900101-1234567", p)
                  for n, p in (("가나다", 111111111111), ("라마바", 222222222222), ("사아자", 333333333333))])
    return cn.load_jobs(f, cfg)


def test_dry_run_never_saves(tmp_path, cfg):
    cfg["points"] = {}
    drv = FakeDriver([])
    res = cn.run_jobs(three_jobs(tmp_path, cfg)[:1], cfg, drv, False, {}, "202612")
    assert res[0]["결과"] == cn.S_DRY
    assert ("click", "save_btn") not in drv.actions
    assert ("fill", "card_field", VISA) in drv.actions
    assert ("fill", "expiry_field", "0928") in drv.actions


def test_live_records_and_blocks_duplicates(tmp_path, cfg, monkeypatch):
    monkeypatch.setattr(cn, "PROGRESS_PATH", tmp_path / "progress.json")
    jobs, progress = three_jobs(tmp_path, cfg), {}
    drv = FakeDriver(["승인완료", "한도 초과", "결제가 완료되었습니다"])
    res = cn.run_jobs(jobs, cfg, drv, True, progress, "202612", confirm_first=0)
    assert [r["결과"] for r in res] == [cn.S_OK, cn.S_TEMP, cn.S_OK]
    assert ("click", "save_btn") in drv.actions
    # 같은 달 재실행: 승인완료 건은 건너뛰고 일시오류 건만 다시 시도
    drv2 = FakeDriver(["승인완료"])
    res2 = cn.run_jobs(jobs, cfg, drv2, True, progress, "202612", confirm_first=0)
    assert [r["결과"] for r in res2] == [cn.S_SKIP, cn.S_OK, cn.S_SKIP]
    # 파일에는 원문 증권번호/카드번호가 없다
    text = (tmp_path / "progress.json").read_text(encoding="utf-8")
    assert "111111111111" not in text and VISA not in text


def test_crash_between_click_and_result_is_flagged(tmp_path, cfg, monkeypatch):
    monkeypatch.setattr(cn, "PROGRESS_PATH", tmp_path / "progress.json")
    jobs, progress = three_jobs(tmp_path, cfg)[:1], {}
    key = cn.progress_key(jobs[0].policy, "202612")
    progress[key] = {"status": cn.S_TRYING, "time": "x"}
    drv = FakeDriver([])
    res = cn.run_jobs(jobs, cfg, drv, True, progress, "202612", confirm_first=0)
    assert res[0]["결과"] == cn.S_MANUAL and "직접 확인" in res[0]["상세"]
    assert ("click", "save_btn") not in drv.actions


def test_confirm_first_can_skip_and_stop(tmp_path, cfg, monkeypatch):
    monkeypatch.setattr(cn, "PROGRESS_PATH", tmp_path / "progress.json")
    jobs = three_jobs(tmp_path, cfg)
    drv = FakeDriver(["승인완료"], answers=["이 건 건너뜀", "저장", "중단"])
    res = cn.run_jobs(jobs, cfg, drv, True, {}, "202612", confirm_first=3)
    assert [r["결과"] for r in res] == [cn.S_SKIP, cn.S_OK]  # 세 번째에서 중단
    assert drv.actions.count(("click", "save_btn")) == 1


def test_stops_after_consecutive_failures(tmp_path, cfg, monkeypatch):
    monkeypatch.setattr(cn, "PROGRESS_PATH", tmp_path / "progress.json")
    cfg["max_consecutive_fail"] = 2
    drv = FakeDriver(["한도 초과"] * 3)
    res = cn.run_jobs(three_jobs(tmp_path, cfg), cfg, drv, True, {}, "202612", confirm_first=0)
    assert len(res) == 2


def test_manual_status_waits_for_human(tmp_path, cfg, monkeypatch):
    monkeypatch.setattr(cn, "PROGRESS_PATH", tmp_path / "progress.json")
    drv = FakeDriver(["??"], answers=["확인했음, 다음 건"])
    res = cn.run_jobs(three_jobs(tmp_path, cfg)[:1], cfg, drv, True, {}, "202612", confirm_first=0)
    assert res[0]["결과"] == cn.S_MANUAL
    assert ("ask", "확인했음, 다음 건") in drv.actions
