"""One entry point that validates, inspects, checks and grades a single file."""

from __future__ import annotations

from dataclasses import dataclass

from ..checks import run_checks
from ..inspect_workbook import inspect_workbook
from ..modules.base import Assignment
from ..validation import ValidationResult, validate_upload
from . import claude
from .offline import grade_offline
from .report import CriterionScore, GradeReport


@dataclass
class SubmissionResult:
    filename: str
    validation: ValidationResult
    report: GradeReport | None


def grade_submission(assignment: Assignment, filename: str, data: bytes, use_ai: bool | None = None,
                     client=None, model: str | None = None) -> SubmissionResult:
    validation = validate_upload(filename, data, assignment)
    if not validation.ok:
        return SubmissionResult(filename, validation, None)

    original = {name: list(df.columns) for name, df in assignment.tables.items()}
    evidence = inspect_workbook(data, original)
    checks = run_checks(assignment, evidence)

    want_ai = claude.is_configured() if use_ai is None else use_ai
    if want_ai:
        try:
            report = claude.grade_with_claude(assignment, evidence, checks, validation.warnings,
                                              client=client, model=model)
            return SubmissionResult(filename, validation, report)
        except claude.GraderUnavailable as exc:
            report = grade_offline(assignment, evidence, checks)
            report.notes.append(f"AI grading failed ({exc}). Fell back to the offline grader.")
            report.needs_review = True
            report.review_reason = (report.review_reason + "; " if report.review_reason else "") + str(exc)
            return SubmissionResult(filename, validation, report)
    return SubmissionResult(filename, validation, grade_offline(assignment, evidence, checks))


__all__ = ["CriterionScore", "GradeReport", "SubmissionResult", "grade_submission"]
