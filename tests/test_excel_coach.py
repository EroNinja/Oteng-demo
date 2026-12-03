import io
import json
import zipfile
from types import SimpleNamespace

import pytest
from openpyxl import load_workbook

from excel_coach.batch import export_feedback, export_results, grade_zip, student_from_filename
from excel_coach.checks import run_checks
from excel_coach.grading import grade_submission
from excel_coach.grading.claude import grade_with_claude
from excel_coach.inspect_workbook import inspect_workbook
from excel_coach.modules import build, from_code
from excel_coach.modules.base import parse_code
from excel_coach.samples import demo_class_zip, lookup_submission, summary_submission
from excel_coach.validation import validate_upload
from excel_coach.workbooks import csv_bundle, starter_workbook


# ---------- generation ----------

def test_same_seed_same_assignment():
    a, b = build("M2", 4242), build("M2", 4242)
    assert a.prompt_markdown == b.prompt_markdown
    for name in a.tables:
        assert a.tables[name].equals(b.tables[name])


def test_each_student_gets_different_data():
    a, b = build("M2", 4242, "asu1"), build("M2", 4242, "asu2")
    assert a.fingerprint_values != b.fingerprint_values
    assert from_code("M2-4242-P", "ASU1").fingerprint_values == a.fingerprint_values  # IDs are case-insensitive


@pytest.mark.parametrize("module", ["M2", "M3"])
def test_prompt_never_names_a_method(module):
    for seed in range(20):
        text = build(module, seed).prompt_markdown.upper()
        for word in ("VLOOKUP", "XLOOKUP", "INDEX", "MATCH", "PIVOT", "SUMIFS"):
            assert word not in text


def test_lookup_module_always_has_unmatched_rows():
    for seed in range(30):
        assert len(build("M2", seed).orphan_keys) >= 3


def test_codes_round_trip_and_reject_garbage():
    assert parse_code("m2-123-p") == ("M2", 123, True)
    with pytest.raises(ValueError):
        parse_code("hello")
    with pytest.raises(ValueError):
        from_code("M2-123-P")  # personalized without a student


def test_downloads_open_cleanly():
    a = build("M3", 99)
    wb = load_workbook(io.BytesIO(starter_workbook(a)))
    assert wb.sheetnames == ["Instructions", "Sales"]
    names = zipfile.ZipFile(io.BytesIO(csv_bundle(a))).namelist()
    assert "Sales.csv" in names


# ---------- validation ----------

@pytest.mark.parametrize("name,data,needle", [
    ("work.csv", b"a,b\n1,2\n", "CSV"),
    ("work.xls", b"\xd0\xcf\x11\xe0junk", "97-2003"),
    ("work.xlsx", b"\xd0\xcf\x11\xe0junk", "password"),
    ("work.xlsx", b"not a zip at all", "not a real Excel"),
    ("work.xlsx", b"", "empty"),
])
def test_bad_uploads_are_rejected_with_a_reason(name, data, needle):
    result = validate_upload(name, data)
    assert not result.ok and needle in result.errors[0]


def test_wrong_students_data_is_warned():
    mine, theirs = build("M2", 7, "asu1"), build("M2", 7, "asu2")
    result = validate_upload("w.xlsx", lookup_submission(theirs, "vlookup"), mine)
    assert result.ok and any("does not seem to contain" in w for w in result.warnings)


# ---------- checks and offline grading ----------

@pytest.fixture(scope="module")
def m2():
    return build("M2", 12345)


def _grade(assignment, style):
    return grade_submission(assignment, f"{style}.xlsx", lookup_submission(assignment, style), use_ai=False).report


def test_any_correct_method_gets_full_marks_on_results(m2):
    for style in ("vlookup", "xlookup"):
        report = _grade(m2, style)
        scores = {c.key: c for c in report.criteria}
        assert scores["row_results"].points == scores["row_results"].max_points
        assert scores["summary"].points == scores["summary"].max_points
        assert scores["missing_keys"].points == scores["missing_keys"].max_points


def test_ranking_matches_quality(m2):
    totals = {s: _grade(m2, s).total for s in ("vlookup", "indexmatch", "pasted", "wrongmath")}
    assert totals["vlookup"] > totals["indexmatch"] > totals["pasted"] > totals["wrongmath"]


def test_raw_na_errors_are_noticed(m2):
    data = lookup_submission(m2, "indexmatch")
    checks = run_checks(m2, inspect_workbook(data, {k: list(v.columns) for k, v in m2.tables.items()}))
    assert checks.error_cells > 0 and checks.orphans_flagged is False


def test_pasted_values_are_not_live(m2):
    report = _grade(m2, "pasted")
    assert {c.key: c.points for c in report.criteria}["live_work"] == 0


def test_summary_module_grades():
    a = build("M3", 555)
    good = grade_submission(a, "g.xlsx", summary_submission(a, "sumifs"), use_ai=False).report
    pasted = grade_submission(a, "p.xlsx", summary_submission(a, "pasted"), use_ai=False).report
    assert all(c.points == c.max_points for c in good.criteria if c.key in ("region_totals", "monthly", "top_reps"))
    assert good.total > pasted.total


# ---------- batch ----------

def test_student_id_comes_from_filename():
    assert student_from_filename("folder/asu1234_final v2.xlsx") == "asu1234"
    assert student_from_filename("solo.xlsx") == "solo"


def test_batch_grades_personalized_class():
    code = "M2-24680-P"
    data = demo_class_zip(None, lambda s: from_code(code, s))
    rows = grade_zip(code, data, use_ai=False, workers=2)
    by_student = {r.student: r.result for r in rows}
    assert len(rows) == 6
    assert by_student["asu1006"].report is None  # the CSV
    assert by_student["asu1001"].report.percent > 90
    assert not by_student["asu1001"].validation.warnings  # matched to the right personal dataset
    assert load_workbook(io.BytesIO(export_results(rows))).sheetnames == ["Grades", "Feedback"]
    assert len(zipfile.ZipFile(io.BytesIO(export_feedback(rows))).namelist()) == 6


# ---------- AI grader (with a stand-in client, no network) ----------

class FakeClient:
    def __init__(self, payload, stop_reason="end_turn"):
        self.calls = []
        self._payload, self._stop = payload, stop_reason
        self.beta = SimpleNamespace(messages=SimpleNamespace(create=self._create))

    def _create(self, **kwargs):
        self.calls.append(kwargs)
        return SimpleNamespace(stop_reason=self._stop, model=kwargs["model"],
                               content=[SimpleNamespace(type="text", text=json.dumps(self._payload))])


def test_claude_grader_clamps_scores_and_sends_evidence(m2):
    data = lookup_submission(m2, "xlookup")
    evidence = inspect_workbook(data, {k: list(v.columns) for k, v in m2.tables.items()})
    checks = run_checks(m2, evidence)
    payload = {
        "criteria": [{"key": c.key, "points": 999, "comment": "ok"} for c in m2.rubric[:-1]],
        "summary": "Nice work.", "strengths": ["a"], "next_steps": ["b"],
        "method_detected": "XLOOKUP", "needs_human_review": False, "review_reason": "",
    }
    client = FakeClient(payload)
    report = grade_with_claude(m2, evidence, checks, client=client)
    sent = client.calls[0]
    assert sent["model"] == "claude-opus-5-5"
    assert "XLOOKUP" in sent["messages"][0]["content"]  # the workbook dump reached the model
    assert sent["output_config"]["format"]["type"] == "json_schema"
    assert all(c.points <= c.max_points for c in report.criteria)
    assert report.needs_review  # the last criterion was skipped, so a human should look


def test_refusal_falls_back_to_offline_grader(m2):
    client = FakeClient({}, stop_reason="refusal")
    result = grade_submission(m2, "x.xlsx", lookup_submission(m2, "vlookup"), use_ai=True, client=client)
    assert result.report.grader.startswith("Offline")
    assert result.report.needs_review and "declined" in result.report.review_reason
