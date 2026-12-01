import pandas as pd
from sqlalchemy import select
from database.models import PreparationRecord, WeldingRecord, DocumentationRecord, QualityIssue


def _date_filter(df, start_date, end_date):
    if df.empty:
        return df
    dates = pd.to_datetime(df["date"]).dt.date
    mask = (dates >= start_date) & (dates <= end_date)
    result = df.loc[mask].copy()
    # Keep date-only values for Streamlit tables and Excel exports (no midnight time).
    result["date"] = dates.loc[mask]
    return result


def load_period_data(session, start_date, end_date):
    prep = pd.DataFrame([{
        "record_id": x.record_id, "date": x.date, "batch_id": x.batch_id,
        "employee": x.employee, "plan_qty": x.plan_qty, "fact_qty": x.fact_qty,
    } for x in session.scalars(select(PreparationRecord)).all()])
    weld = pd.DataFrame([{
        "record_id": x.record_id, "date": x.date, "batch_id": x.batch_id,
        "need_qty": x.need_qty,
    } for x in session.scalars(select(WeldingRecord)).all()])
    docs = pd.DataFrame([{
        "record_id": x.record_id, "date": x.date, "employee": x.employee,
        "plan_docs": x.plan_docs, "fact_docs": x.fact_docs,
    } for x in session.scalars(select(DocumentationRecord)).all()])
    issues = pd.DataFrame([{
        "issue_id": x.issue_id, "source_type": x.source_type, "record_id": x.record_id,
        "severity": x.severity, "error_code": x.error_code,
        "description": x.description, "status": x.status,
    } for x in session.scalars(select(QualityIssue)).all()])
    return (_date_filter(prep, start_date, end_date),
            _date_filter(weld, start_date, end_date),
            _date_filter(docs, start_date, end_date), issues)


def _summary(plan_col, fact_col, df):
    if df.empty:
        return {"plan": 0, "fact": 0, "completion": None, "rows": 0, "excluded": 0}
    plan = pd.to_numeric(df[plan_col], errors="coerce")
    fact = pd.to_numeric(df[fact_col], errors="coerce")
    valid = plan.notna() & fact.notna() & (plan >= 0) & (fact >= 0) & ~((plan == 0) & (fact > 0))
    valid_df = df.loc[valid]
    total_plan = int(pd.to_numeric(valid_df[plan_col]).sum())
    total_fact = int(pd.to_numeric(valid_df[fact_col]).sum())
    completion = (total_fact / total_plan * 100) if total_plan > 0 else None
    return {"plan": total_plan, "fact": total_fact, "completion": completion,
            "rows": int(valid.sum()), "excluded": int((~valid).sum())}


def build_kpis(prep, weld, docs, issues):
    p = _summary("plan_qty", "fact_qty", prep)
    d = _summary("plan_docs", "fact_docs", docs)
    if weld.empty:
        w = {"need": 0, "rows": 0, "excluded": 0}
    else:
        vals = pd.to_numeric(weld["need_qty"], errors="coerce")
        valid = vals.notna() & (vals >= 0)
        w = {"need": int(vals[valid].sum()), "rows": int(valid.sum()), "excluded": int((~valid).sum())}
    active = issues[issues["status"].eq("open")] if not issues.empty else issues
    return {"preparation": p, "welding": w, "documentation": d,
            "open_issues": int(len(active)),
            "critical_issues": int((active["severity"] == "error").sum()) if not active.empty else 0}


def linked_welding_status(session, weld_df):
    """Attach preparation-quality status by batch without changing welding demand totals."""
    if weld_df.empty:
        return weld_df
    from database.models import PreparationRecord
    from sqlalchemy import select
    prep_records = session.scalars(select(PreparationRecord)).all()
    open_prep_issues = session.scalars(select(QualityIssue).where(
        QualityIssue.source_type == "preparation", QualityIssue.status == "open")).all()
    problematic_ids = {issue.record_id for issue in open_prep_issues}
    bad_batches = {record.batch_id for record in prep_records if record.record_id in problematic_ids}
    out = weld_df.copy()
    out["preparation_quality"] = out["batch_id"].apply(
        lambda b: "Проверить заготовку" if b in bad_batches else "Нет открытых проблем в заготовке")
    return out
