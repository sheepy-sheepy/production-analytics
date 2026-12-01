from datetime import datetime
from sqlalchemy import select
from database.models import QualityIssue


def sync_issues(session, source_type, record_id, drafts):
    """Upsert active issues and resolve previously detected issues that disappeared."""
    current_codes = {d.error_code for d in drafts}
    existing = session.scalars(select(QualityIssue).where(
        QualityIssue.source_type == source_type,
        QualityIssue.record_id == record_id,
    )).all()
    by_code = {x.error_code: x for x in existing}
    for draft in drafts:
        issue = by_code.get(draft.error_code)
        if issue is None:
            session.add(QualityIssue(
                source_type=source_type, record_id=record_id,
                severity=draft.severity, error_code=draft.error_code,
                description=draft.description, status="open"))
        else:
            issue.severity = draft.severity
            issue.description = draft.description
            if issue.status != "ignored":
                issue.status = "open"
            issue.updated_at = datetime.utcnow()
    for issue in existing:
        if issue.error_code not in current_codes and issue.status in ("open", "ignored"):
            issue.status = "resolved"
            issue.updated_at = datetime.utcnow()


def add_import_issue(session, source_type, record_id, error_code, description, severity="warning"):
    existing = session.scalar(select(QualityIssue).where(
        QualityIssue.source_type == source_type,
        QualityIssue.record_id == record_id,
        QualityIssue.error_code == error_code,
    ))
    if existing is None:
        session.add(QualityIssue(source_type=source_type, record_id=record_id,
            severity=severity, error_code=error_code, description=description, status="open"))
