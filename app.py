from datetime import date, datetime, timedelta
import re
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from sqlalchemy import select

from database.connection import SessionLocal, engine
from database.models import Base, Batch, PreparationRecord, WeldingRecord, DocumentationRecord, QualityIssue
from database.init_db import migrate_welding_batch_to_one_to_many
from services.validation import validate_preparation, validate_welding, validate_documentation
from services.quality import sync_issues
from services.calculations import load_period_data, build_kpis, linked_welding_status
from services.report import create_excel_report

st.set_page_config(page_title="Единая производственная система", page_icon="🏭", layout="wide")
Base.metadata.create_all(engine)
migrate_welding_batch_to_one_to_many()

st.markdown("""<style>
.block-container {padding-top: 1.5rem; padding-bottom: 2rem;}
[data-testid="stMetric"] {background: #f7f9fc; border: 1px solid #e6eaf0; padding: 12px 14px; border-radius: 12px;}
.small-muted {color: #667085; font-size: .88rem;}
</style>""", unsafe_allow_html=True)

st.title("🏭 Единая производственная система")
st.caption("Демо: заготовка · потребность сварки · документация · панель руководителя")

with st.sidebar:
    st.header("Навигация")
    role = st.radio("Рабочая область", ["Панель директора", "Сотрудник заготовки", "Сотрудник сварки", "Сотрудник документации", "Контроль качества"])
    st.divider()
    st.caption("Демо-переключение ролей. Полноценная авторизация не реализована.")
    st.caption("Хранилище: `data/app.db`")


def show_record_issues(session, source_type, record_id):
    issues = session.scalars(select(QualityIssue).where(
        QualityIssue.source_type == source_type,
        QualityIssue.record_id == record_id,
        QualityIssue.status == "open")).all()
    for issue in issues:
        if issue.severity == "error":
            st.error(f"{issue.error_code}: {issue.description}")
        elif issue.severity == "incomplete":
            st.warning(f"{issue.error_code}: {issue.description}")
        else:
            st.warning(f"{issue.error_code}: {issue.description}")


def parse_optional_int(value, field_name):
    value = str(value).strip()
    if value == "":
        return None
    try:
        return int(value)
    except ValueError:
        raise ValueError(f"Поле «{field_name}» должно быть целым числом или пустым.")


def persist_issue_sync(session, source, record_id, drafts):
    sync_issues(session, source, record_id, drafts)


def get_all(session, model):
    return session.scalars(select(model).order_by(model.date, model.record_id)).all()


def next_record_id(session, model, prefix):
    """Generate the next human-readable sequential ID, continuing after imported IDs."""
    existing = session.scalars(select(model.record_id)).all()
    numbers = []
    pattern = re.compile(rf"^{re.escape(prefix)}(\d+)$")
    for value in existing:
        match = pattern.match(str(value))
        if match:
            numbers.append(int(match.group(1)))
    return f"{prefix}{max(numbers, default=0) + 1:03d}"


def render_preparation(session):
    st.header("Заготовка")
    records = get_all(session, PreparationRecord)
    if records:
        df = pd.DataFrame([{"ID": r.record_id, "Дата": r.date, "Партия": r.batch_id,
                            "Сотрудник": r.employee, "План": r.plan_qty, "Факт": r.fact_qty}
                           for r in records])
        st.dataframe(df, use_container_width=True, hide_index=True)
    else:
        st.info("Записей пока нет.")
    st.subheader("Добавить запись")
    batches = [b.batch_id for b in session.scalars(select(Batch).order_by(Batch.batch_id)).all()]
    with st.form("prep_add", clear_on_submit=True):
        c1, c2, c3 = st.columns(3)
        rid = next_record_id(session, PreparationRecord, "P-")
        c1.text_input("ID записи (создаётся автоматически)", value=rid, disabled=True)
        dt = c2.date_input("Дата", value=date.today())
        batch = c3.selectbox("Партия", batches if batches else ["Нет партий"])
        c4, c5, c6 = st.columns(3)
        employee = c4.text_input("Сотрудник")
        plan_s = c5.text_input("План", value="100")
        fact_s = c6.text_input("Факт", value="")
        submitted = st.form_submit_button("Добавить запись", type="primary")
    if submitted:
        try:
            plan, fact = parse_optional_int(plan_s, "План"), parse_optional_int(fact_s, "Факт")
            rid = next_record_id(session, PreparationRecord, "P-")
            if not employee.strip():
                raise ValueError("Укажите сотрудника.")
            if not batches:
                raise ValueError("Сначала загрузите партии.")
            if plan is not None and plan < 0 or fact is not None and fact < 0:
                raise ValueError("Отрицательные значения нельзя сохранять.")
            obj = PreparationRecord(record_id=rid.strip(), date=dt, batch_id=batch,
                                    employee=employee.strip() or None, plan_qty=plan, fact_qty=fact)
            session.add(obj)
            session.flush()
            persist_issue_sync(session, "preparation", obj.record_id, validate_preparation(plan, fact, employee.strip() or None))
            session.commit()
            st.success("Запись добавлена.")
            st.rerun()
        except Exception as e:
            session.rollback(); st.error(str(e))
    st.subheader("Изменить запись")
    if records:
        options = {f"{r.record_id} · {r.batch_id} · {r.date}": r.record_id for r in records}
        selected_label = st.selectbox("Выберите запись", list(options), key="prep_edit_select")
        obj = session.get(PreparationRecord, options[selected_label])
        show_record_issues(session, "preparation", obj.record_id)
        with st.form("prep_edit"):
            c1, c2, c3 = st.columns(3)
            dt2 = c1.date_input("Дата", value=obj.date, key=f"prep_date_edit_{obj.record_id}")
            batch2 = c2.selectbox("Партия", batches, index=batches.index(obj.batch_id), key=f"prep_batch_edit_{obj.record_id}")
            employee2 = c3.text_input("Сотрудник", value=obj.employee or "", key=f"prep_employee_edit_{obj.record_id}")
            c4, c5 = st.columns(2)
            plan2 = c4.text_input("План", value="" if obj.plan_qty is None else str(obj.plan_qty), key=f"prep_plan_edit_{obj.record_id}")
            fact2 = c5.text_input("Факт", value="" if obj.fact_qty is None else str(obj.fact_qty), key=f"prep_fact_edit_{obj.record_id}")
            save = st.form_submit_button("Сохранить изменения", type="primary")
        if save:
            try:
                p, f = parse_optional_int(plan2, "План"), parse_optional_int(fact2, "Факт")
                if p is not None and p < 0 or f is not None and f < 0:
                    raise ValueError("Отрицательные значения нельзя сохранить. Исправьте значение.")
                if not employee2.strip(): raise ValueError("Укажите сотрудника.")
                obj.date, obj.batch_id, obj.employee = dt2, batch2, employee2.strip() or None
                obj.plan_qty, obj.fact_qty = p, f
                persist_issue_sync(session, "preparation", obj.record_id, validate_preparation(p, f, employee2.strip() or None))
                session.commit()
                st.success("Изменения сохранены. Показатели будут пересчитаны при обновлении панели директора.")
                st.rerun()
            except Exception as e:
                session.rollback(); st.error(str(e))


def render_welding(session):
    st.header("Потребность сварки")
    records = get_all(session, WeldingRecord)
    batches = [b.batch_id for b in session.scalars(select(Batch).order_by(Batch.batch_id)).all()]
    if records:
        df = pd.DataFrame([{"ID": r.record_id, "Дата": r.date, "Партия": r.batch_id, "Потребность": r.need_qty}
                           for r in records])
        st.dataframe(df, use_container_width=True, hide_index=True)
    else: st.info("Записей пока нет.")
    st.subheader("Добавить запись")
    available = batches
    with st.form("weld_add", clear_on_submit=True):
        c1, c2, c3 = st.columns(3)
        rid = next_record_id(session, WeldingRecord, "W-")
        c1.text_input("ID записи (создаётся автоматически)", value=rid, disabled=True)
        dt = c2.date_input("Дата", value=date.today(), key="weld_add_date")
        batch = c3.selectbox("Партия", available if available else ["Нет свободных партий"])
        need_s = st.text_input("Потребность", value="100")
        submitted = st.form_submit_button("Добавить запись", type="primary")
    if submitted:
        try:
            need = parse_optional_int(need_s, "Потребность")
            rid = next_record_id(session, WeldingRecord, "W-")
            if not available: raise ValueError("Сначала добавьте партию в справочник.")
            if need is not None and need < 0: raise ValueError("Потребность не может быть отрицательной.")
            obj = WeldingRecord(record_id=rid.strip(), date=dt, batch_id=batch, need_qty=need)
            session.add(obj); session.flush()
            persist_issue_sync(session, "welding", obj.record_id, validate_welding(need))
            session.commit(); st.success("Запись добавлена."); st.rerun()
        except Exception as e: session.rollback(); st.error(str(e))
    st.subheader("Изменить запись")
    if records:
        options = {f"{r.record_id} · {r.batch_id} · {r.date}": r.record_id for r in records}
        label = st.selectbox("Выберите запись", list(options), key="weld_edit_select")
        obj = session.get(WeldingRecord, options[label])
        show_record_issues(session, "welding", obj.record_id)
        allowed = batches
        with st.form("weld_edit"):
            c1,c2 = st.columns(2)
            dt2 = c1.date_input("Дата", value=obj.date, key=f"weld_edit_date_{obj.record_id}")
            batch2 = c2.selectbox("Партия", allowed, index=allowed.index(obj.batch_id), key=f"weld_edit_batch_{obj.record_id}")
            need2 = st.text_input("Потребность", value="" if obj.need_qty is None else str(obj.need_qty), key=f"weld_edit_need_{obj.record_id}")
            save = st.form_submit_button("Сохранить изменения", type="primary")
        if save:
            try:
                n = parse_optional_int(need2, "Потребность")
                if n is not None and n < 0: raise ValueError("Потребность не может быть отрицательной.")
                obj.date, obj.batch_id, obj.need_qty = dt2, batch2, n
                persist_issue_sync(session, "welding", obj.record_id, validate_welding(n))
                session.commit(); st.success("Изменения сохранены."); st.rerun()
            except Exception as e: session.rollback(); st.error(str(e))


def render_documentation(session):
    st.header("Документация")
    records = get_all(session, DocumentationRecord)
    if records:
        df = pd.DataFrame([{"ID": r.record_id, "Дата": r.date, "Сотрудник": r.employee,
                            "План документов": r.plan_docs, "Факт документов": r.fact_docs} for r in records])
        st.dataframe(df, use_container_width=True, hide_index=True)
    else: st.info("Записей пока нет.")
    st.subheader("Добавить запись")
    with st.form("docs_add", clear_on_submit=True):
        c1,c2,c3 = st.columns(3)
        rid = next_record_id(session, DocumentationRecord, "D-")
        c1.text_input("ID записи (создаётся автоматически)", value=rid, disabled=True)
        dt = c2.date_input("Дата", value=date.today(), key="docs_add_date")
        employee = c3.text_input("Сотрудник")
        c4,c5 = st.columns(2)
        plan_s = c4.text_input("План документов", value="")
        fact_s = c5.text_input("Факт документов", value="")
        submitted = st.form_submit_button("Добавить запись", type="primary")
    if submitted:
        try:
            p,f = parse_optional_int(plan_s,"План документов"),parse_optional_int(fact_s,"Факт документов")
            rid = next_record_id(session, DocumentationRecord, "D-")
            if not employee.strip(): raise ValueError("Укажите сотрудника.")
            if p is not None and p < 0 or f is not None and f < 0: raise ValueError("Отрицательные значения нельзя сохранить.")
            obj=DocumentationRecord(record_id=rid.strip(),date=dt,employee=employee.strip() or None,plan_docs=p,fact_docs=f)
            session.add(obj);session.flush();persist_issue_sync(session,"documentation",obj.record_id,validate_documentation(p,f,employee.strip() or None))
            session.commit();st.success("Запись добавлена.");st.rerun()
        except Exception as e:session.rollback();st.error(str(e))
    st.subheader("Изменить запись")
    if records:
        options={f"{r.record_id} · {r.date}":r.record_id for r in records}
        label=st.selectbox("Выберите запись",list(options),key="docs_edit_select")
        obj=session.get(DocumentationRecord,options[label]);show_record_issues(session,"documentation",obj.record_id)
        with st.form("docs_edit"):
            c1,c2,c3=st.columns(3)
            dt2=c1.date_input("Дата",value=obj.date,key=f"docs_edit_date_{obj.record_id}")
            employee2=c2.text_input("Сотрудник",value=obj.employee or "",key=f"docs_edit_employee_{obj.record_id}")
            plan2=c3.text_input("План документов",value="" if obj.plan_docs is None else str(obj.plan_docs),key=f"docs_edit_plan_{obj.record_id}")
            fact2=st.text_input("Факт документов",value="" if obj.fact_docs is None else str(obj.fact_docs),key=f"docs_edit_fact_{obj.record_id}")
            save=st.form_submit_button("Сохранить изменения",type="primary")
        if save:
            try:
                p,f=parse_optional_int(plan2,"План документов"),parse_optional_int(fact2,"Факт документов")
                if p is not None and p<0 or f is not None and f<0:raise ValueError("Отрицательные значения нельзя сохранить.")
                if not employee2.strip():raise ValueError("Укажите сотрудника.")
                obj.date,obj.employee,obj.plan_docs,obj.fact_docs=dt2,employee2.strip() or None,p,f
                persist_issue_sync(session,"documentation",obj.record_id,validate_documentation(p,f,employee2.strip() or None))
                session.commit();st.success("Изменения сохранены.");st.rerun()
            except Exception as e:session.rollback();st.error(str(e))


def render_quality(session):
    st.header("Контроль качества данных")
    issues=session.scalars(select(QualityIssue).order_by(QualityIssue.status,QualityIssue.severity,QualityIssue.source_type,QualityIssue.record_id)).all()
    if not issues:
        st.success("Проблем качества не обнаружено.");return
    df=pd.DataFrame([{"ID":i.issue_id,"Участок":i.source_type,"Запись":i.record_id,"Уровень":i.severity,
                      "Код":i.error_code,"Описание":i.description,"Статус":i.status} for i in issues])
    st.dataframe(df,use_container_width=True,hide_index=True)
    open_issues=[i for i in issues if i.status=="open"]
    if open_issues:
        st.subheader("Разобрать проблему")
        labels={f"#{i.issue_id} · {i.source_type} · {i.record_id} · {i.error_code}":i.issue_id for i in open_issues}
        label=st.selectbox("Проблема",list(labels))
        chosen=session.get(QualityIssue,labels[label])
        st.info(chosen.description)
        if st.button("Пометить как проверенную (ignored)"):
            chosen.status="ignored";session.commit();st.success("Статус обновлён.");st.rerun()
    st.caption("Статус ignored не удаляет проблему из истории и означает, что ответственное лицо проверило её и приняло.")


def render_ceo(session):
    st.header("Панель генерального директора")
    all_dates=[]
    for model in [PreparationRecord,WeldingRecord,DocumentationRecord]:
        all_dates.extend([x for x in session.scalars(select(model.date)).all() if x is not None])
    if not all_dates:
        st.warning("Сначала выполните первоначальную загрузку данных.");return
    min_d,max_d=min(all_dates),max(all_dates)
    c1,c2=st.columns(2)
    start=c1.date_input("Период с",value=min_d,min_value=min_d,max_value=max_d)
    end=c2.date_input("Период по",value=max_d,min_value=min_d,max_value=max_d)
    if start>end:st.error("Начало периода не может быть позже окончания.");return
    prep,weld,docs,issues=load_period_data(session,start,end)
    period_keys=set()
    for source,df in [("preparation",prep),("welding",weld),("documentation",docs)]:
        period_keys.update((source,str(x)) for x in (df["record_id"].tolist() if "record_id" in df.columns else []))
    period_issues_all=issues[issues.apply(lambda r:(r.source_type,str(r.record_id)) in period_keys,axis=1)] if not issues.empty else issues
    kpis=build_kpis(prep,weld,docs,period_issues_all)
    # Сравниваем с непосредственно предшествующим периодом той же длительности.
    period_days = (end - start).days + 1
    previous_end = start - timedelta(days=1)
    previous_start = previous_end - timedelta(days=period_days - 1)
    prev_prep, prev_weld, prev_docs, prev_issues = load_period_data(session, previous_start, previous_end)
    prev_keys = set()
    for source, df in [("preparation", prev_prep), ("welding", prev_weld), ("documentation", prev_docs)]:
        prev_keys.update((source, str(x)) for x in (df["record_id"].tolist() if "record_id" in df.columns else []))
    prev_period_issues = prev_issues[prev_issues.apply(lambda r: (r.source_type, str(r.record_id)) in prev_keys, axis=1)] if not prev_issues.empty else prev_issues
    prev_kpis = build_kpis(prev_prep, prev_weld, prev_docs, prev_period_issues)
    active=period_issues_all[period_issues_all.status.eq("open")] if not period_issues_all.empty else period_issues_all
    prep_open=int((active.source_type=="preparation").sum()) if not active.empty else 0
    weld_open=int((active.source_type=="welding").sum()) if not active.empty else 0
    docs_open=int((active.source_type=="documentation").sum()) if not active.empty else 0
    st.caption(f"Период: {start:%d.%m.%Y} — {end:%d.%m.%Y}. KPI рассчитываются по записям с допустимыми числовыми значениями.")
    st.subheader("Ключевые показатели")
    cols=st.columns(4)
    p=kpis["preparation"];w=kpis["welding"];d=kpis["documentation"]
    cols[0].metric("Заготовка · выполнение", "—" if p["completion"] is None else f"{p['completion']:.1f}%", f"{p['fact']} / {p['plan']} ед. · {'есть проблемы' if prep_open else 'без открытых проблем'}")
    cols[1].metric("Сварка · потребность", f"{w['need']:,}".replace(","," "), f"{w['rows']} записей · {'есть проблемы' if weld_open else 'без открытых проблем'}")
    cols[2].metric("Документация · выполнение", "—" if d["completion"] is None else f"{d['completion']:.1f}%", f"{d['fact']} / {d['plan']} док. · {'есть проблемы' if docs_open else 'без открытых проблем'}")
    cols[3].metric("Открытые проблемы", str(kpis["open_issues"]), f"Критические: {kpis['critical_issues']}")
    if p["excluded"] or d["excluded"] or w["excluded"]:
        st.warning(f"Из KPI исключены неполные/недопустимые записи: заготовка — {p['excluded']}, сварка — {w['excluded']}, документация — {d['excluded']}. Они доступны в детализации и контроле качества.")
    st.subheader("Сводная таблица")
    summary=pd.DataFrame([
        {"Участок":"Заготовка","План":p["plan"],"Факт":p["fact"],"Выполнение, %":p["completion"],"Открытые проблемы":prep_open,"Записей в периоде":len(prep)},
        {"Участок":"Сварка","План":None,"Факт":w["need"],"Выполнение, %":None,"Открытые проблемы":weld_open,"Записей в периоде":len(weld)},
        {"Участок":"Документация","План":d["plan"],"Факт":d["fact"],"Выполнение, %":d["completion"],"Открытые проблемы":docs_open,"Записей в периоде":len(docs)},
    ])
    st.dataframe(summary,use_container_width=True,hide_index=True)
    st.subheader("Графики")
    # 1. Заготовка: план и факт по партиям.
    prep_valid = prep.copy()
    if not prep_valid.empty:
        prep_valid["plan_qty"] = pd.to_numeric(prep_valid["plan_qty"], errors="coerce")
        prep_valid["fact_qty"] = pd.to_numeric(prep_valid["fact_qty"], errors="coerce")
        prep_valid = prep_valid[prep_valid["plan_qty"].notna() & prep_valid["fact_qty"].notna() & (prep_valid["plan_qty"] >= 0) & (prep_valid["fact_qty"] >= 0) & ~((prep_valid["plan_qty"] == 0) & (prep_valid["fact_qty"] > 0))]
    prep_trend = pd.DataFrame()
    if not prep_valid.empty:
        prep_trend = prep_valid.groupby("date", as_index=False)[["plan_qty", "fact_qty"]].sum()
        prep_trend["Дата"] = pd.to_datetime(prep_trend["date"]).dt.strftime("%d.%m.%Y")
        prep_trend = prep_trend.melt(id_vars="Дата", value_vars=["plan_qty", "fact_qty"], var_name="Показатель", value_name="Количество")
        prep_trend["Показатель"] = prep_trend["Показатель"].map({"plan_qty": "План", "fact_qty": "Факт"})

    # 2. Сварка: потребность по партиям (не показатель выполнения плана).
    weld_chart = weld.copy()
    if not weld_chart.empty:
        weld_chart["need_qty"] = pd.to_numeric(weld_chart["need_qty"], errors="coerce")
        weld_chart = weld_chart[weld_chart["need_qty"].notna() & (weld_chart["need_qty"] >= 0)]
        weld_chart = weld_chart.groupby("batch_id", as_index=False)["need_qty"].sum()

    # 3. Документация: план и факт по датам.
    docs_valid = docs.copy()
    if not docs_valid.empty:
        docs_valid["plan_docs"] = pd.to_numeric(docs_valid["plan_docs"], errors="coerce")
        docs_valid["fact_docs"] = pd.to_numeric(docs_valid["fact_docs"], errors="coerce")
        docs_valid = docs_valid[docs_valid["plan_docs"].notna() & docs_valid["fact_docs"].notna() & (docs_valid["plan_docs"] >= 0) & (docs_valid["fact_docs"] >= 0) & ~((docs_valid["plan_docs"] == 0) & (docs_valid["fact_docs"] > 0))]
    docs_trend = pd.DataFrame()
    if not docs_valid.empty:
        docs_trend = docs_valid.groupby("date", as_index=False)[["plan_docs", "fact_docs"]].sum()
        docs_trend["Дата"] = pd.to_datetime(docs_trend["date"]).dt.strftime("%d.%m.%Y")
        docs_trend = docs_trend.melt(id_vars="Дата", value_vars=["plan_docs", "fact_docs"], var_name="Показатель", value_name="Количество")
        docs_trend["Показатель"] = docs_trend["Показатель"].map({"plan_docs": "План", "fact_docs": "Факт"})

    # Партии, где хотя бы одна запись заготовки превысила план более чем на 50%.
    prep_warning_batches = set()
    if not prep.empty:
        warning_rows = prep.copy()
        warning_rows["plan_qty"] = pd.to_numeric(warning_rows["plan_qty"], errors="coerce")
        warning_rows["fact_qty"] = pd.to_numeric(warning_rows["fact_qty"], errors="coerce")
        warning_rows = warning_rows[
            warning_rows["plan_qty"].notna() & warning_rows["fact_qty"].notna()
            & (warning_rows["plan_qty"] > 0) & (warning_rows["fact_qty"] > warning_rows["plan_qty"] * 1.5)
        ]
        prep_warning_batches = set(warning_rows["batch_id"].astype(str))

    # 4. Сравнение только сопоставимых процентов выполнения в двух равных периодах.
    compare_rows = []
    for label, metrics in [("Предыдущий период", prev_kpis), ("Текущий период", kpis)]:
        for area, key in [("Заготовка", "preparation"), ("Документация", "documentation")]:
            value = metrics[key]["completion"]
            if value is not None:
                compare_rows.append({"Период": label, "Участок": area, "Выполнение, %": value})
    compare = pd.DataFrame(compare_rows)

    # 5. Открытые проблемы качества: фиксированный порядок участков и типов.
    # Сгруппированные (не накопительные) столбцы не перекрывают значения друг друга.
    issue_areas = ["Заготовка", "Сварка", "Документация"]
    issue_types = ["Критическая", "Неполные данные", "Предупреждение"]
    issue_chart = pd.DataFrame()
    if not active.empty:
        issue_counts = active.groupby(["source_type", "severity"]).size().reset_index(name="Количество")
        issue_counts["Участок"] = issue_counts["source_type"].map({"preparation": "Заготовка", "welding": "Сварка", "documentation": "Документация"}).fillna(issue_counts["source_type"])
        issue_counts["Тип проблемы"] = issue_counts["severity"].map({"error": "Критическая", "incomplete": "Неполные данные", "warning": "Предупреждение"}).fillna(issue_counts["severity"])
        issue_pivot = issue_counts.pivot_table(index="Участок", columns="Тип проблемы", values="Количество", aggfunc="sum", fill_value=0)
        issue_pivot = issue_pivot.reindex(index=issue_areas, columns=issue_types, fill_value=0)
        issue_chart = issue_pivot.reset_index()
        # Не показываем участок, если по нему нет проблем ни одного типа.
        issue_chart = issue_chart.loc[issue_chart[issue_types].sum(axis=1) > 0]

    left, right = st.columns(2)
    with left:
        if not prep_valid.empty:
            batch_totals = prep_valid.groupby("batch_id", as_index=False)[["plan_qty", "fact_qty"]].sum()
            batch_totals = batch_totals.rename(columns={"batch_id": "Партия", "plan_qty": "План", "fact_qty": "Факт"})
            by_batch = batch_totals.melt(id_vars="Партия", var_name="Показатель", value_name="Количество")
            prep_fig = px.bar(by_batch, x="Партия", y="Количество", color="Показатель", barmode="group", title="Заготовка: план и факт по партиям", labels={"Количество": "Количество, шт"})
            warning_points = batch_totals[batch_totals["Партия"].astype(str).isin(prep_warning_batches)]
            if not warning_points.empty:
                prep_fig.add_trace(go.Scatter(
                    x=warning_points["Партия"], y=warning_points["Факт"],
                    mode="markers+text", name="Превышение >150%",
                    marker=dict(symbol="triangle-up", size=13, color="#C00000", line=dict(width=1, color="white")),
                    text=[">150%" for _ in range(len(warning_points))], textposition="top center",
                    hovertemplate="Партия %{x}<br>Факт: %{y}<br>В одной или нескольких записях факт >150% плана<extra></extra>",
                ))
            st.plotly_chart(prep_fig, use_container_width=True)
            if not warning_points.empty:
                st.caption("Красный маркер означает: в партии есть запись, где факт превышает план более чем на 50%. Такие допустимые по числовому формату записи остаются в KPI, но требуют проверки.")
        else:
            st.info("Нет полных числовых данных плана и факта заготовки по партиям.")
    with right:
        if not prep_trend.empty:
            st.plotly_chart(px.line(prep_trend, x="Дата", y="Количество", color="Показатель", markers=True, title="Заготовка: динамика плана и факта", labels={"Дата": "Дата", "Количество": "Количество, шт", "Показатель": "Показатель"}), use_container_width=True)
        else:
            st.info("Нет данных для динамики заготовки.")

    left, right = st.columns(2)
    with left:
        if not weld_chart.empty:
            weld_chart = weld_chart.rename(columns={"batch_id": "Партия", "need_qty": "Потребность"})
            weld_fig = px.bar(
                weld_chart.sort_values("Потребность", ascending=False),
                x="Партия",
                y="Потребность",
                title="Сварка: потребность по партиям",
                labels={"Потребность": "Потребность, шт", "Партия": "Партия"},
            )
            # Вертикальные столбцы; промежуточные значения читаются по
            # горизонтальным и вертикальным линиям сетки.
            weld_fig.update_xaxes(showgrid=True, zeroline=True)
            weld_fig.update_yaxes(showgrid=True, zeroline=True, rangemode="tozero", tickformat=".0f")
            st.plotly_chart(weld_fig, use_container_width=True)
        else:
            st.info("Нет допустимых значений потребности сварки за выбранный период.")
    with right:
        if not docs_trend.empty:
            st.plotly_chart(px.line(docs_trend, x="Дата", y="Количество", color="Показатель", markers=True, title="Документация: план и факт по датам", labels={"Дата": "Дата", "Количество": "Количество, шт", "Показатель": "Показатель"}), use_container_width=True)
        else:
            st.info("Нет полных числовых данных плана и факта документации.")

    left, right = st.columns(2)
    with left:
        if not compare.empty:
            upper = max(100, float(compare["Выполнение, %"].max()) * 1.1)
            compare_fig = px.bar(compare, x="Участок", y="Выполнение, %", color="Период", barmode="group", title="Выполнение плана: текущий и предыдущий периоды", text_auto=".1f", range_y=[0, upper])
            compare_fig.update_yaxes(title="Выполнение, %", rangemode="tozero")
            st.plotly_chart(compare_fig, use_container_width=True)
            st.caption(f"Сравниваются равные по длительности периоды: {previous_start:%d.%m.%Y}–{previous_end:%d.%m.%Y} и {start:%d.%m.%Y}–{end:%d.%m.%Y}. Сварка не включена: для неё нет пары «план/факт». Проценты заготовки и документации следует оценивать по отдельности.")
        else:
            st.info("Нет данных для сравнения выполнения плана в текущем и предыдущем периодах.")
    selected_issue_source = None
    with right:
        if not issue_chart.empty:
            issue_colors = {
                "Критическая": "#C00000",
                "Неполные данные": "#A5A5A5",
                "Предупреждение": "#ED7D31",
            }
            # Раскладываем только существующие типы проблем внутри каждого участка.
            # В отличие от barmode="group", это не резервирует пустые слоты для нулевых значений.
            issue_fig = go.Figure()
            visible_areas = issue_chart["Участок"].tolist()
            area_positions = {area: i for i, area in enumerate(visible_areas)}
            for issue_type in issue_types:
                xs, ys, widths = [], [], []
                for _, row in issue_chart.iterrows():
                    value = int(row[issue_type])
                    if value <= 0:
                        continue
                    area = row["Участок"]
                    present_types = [
                        kind for kind in issue_types
                        if int(row[kind]) > 0
                    ]
                    slot = present_types.index(issue_type)
                    # Фиксированная ширина: один тип остаётся узким и стоит по центру;
                    # несколько типов располагаются вплотную симметрично относительно центра участка.
                    bar_width = 0.8 / len(issue_types)
                    x = area_positions[area] + (slot - (len(present_types) - 1) / 2) * bar_width
                    xs.append(x)
                    ys.append(value)
                    widths.append(bar_width)
                if xs:
                    issue_fig.add_trace(go.Bar(
                        x=xs, y=ys, width=widths,
                        name=issue_type,
                        marker_color=issue_colors[issue_type],
                    ))
            issue_fig.update_layout(
                title="Открытые проблемы качества по участкам",
                barmode="overlay",
                xaxis=dict(
                    title="Участок",
                    tickmode="array",
                    tickvals=list(area_positions.values()),
                    ticktext=visible_areas,
                    range=[-0.5, len(visible_areas) - 0.5],
                ),
                yaxis=dict(title="Проблемы, шт", tickmode="linear", dtick=1, tickformat="d", rangemode="tozero"),
                legend_title_text="Тип проблемы",
            )
            st.plotly_chart(issue_fig, use_container_width=True)
            st.caption("Показано количество открытых замечаний, а не количество уникальных затронутых записей: у одной записи может быть несколько замечаний.")
        else:
            st.info("В выбранном периоде нет открытых проблем качества.")

    st.subheader("Детализация исходных записей")
    detail_tab1,detail_tab2,detail_tab3=st.tabs(["Заготовка","Сварка","Документация"])
    with detail_tab1:st.dataframe(prep,use_container_width=True,hide_index=True)
    with detail_tab2:
        weld_detail=linked_welding_status(session,weld)
        st.dataframe(weld_detail,use_container_width=True,hide_index=True)
        if not weld_detail.empty:
            st.caption("Потребность сварки не пересчитывается по факту заготовки: связь по партии используется для контроля качества связанных данных.")
    with detail_tab3:st.dataframe(docs,use_container_width=True,hide_index=True)
    st.subheader("Ошибки и предупреждения")
    report_issues = active.copy()
    period_issues = active.copy()
    if period_issues.empty:
        st.success("Для записей выбранного периода открытых проблем нет.")
    else:
        source_labels = {
            "preparation": "Заготовка", "welding": "Сварка",
            "documentation": "Документация",
        }
        source_options = ["Все участки"] + [
            label for key, label in source_labels.items()
            if (period_issues.source_type == key).any()
        ]
        default_label = source_labels.get(selected_issue_source, "Все участки")
        default_index = source_options.index(default_label) if default_label in source_options else 0
        chosen_area = st.selectbox(
            "Показать проблемы участка",
            source_options,
            index=default_index,
            key="ceo_issue_area_filter",
        )
        if chosen_area != "Все участки":
            chosen_source = next(key for key, label in source_labels.items() if label == chosen_area)
            period_issues = period_issues[period_issues.source_type == chosen_source]
        st.caption(f"Показано открытых проблем: {len(period_issues)}")
        st.dataframe(period_issues, use_container_width=True, hide_index=True)
    report=create_excel_report(prep,weld,docs,report_issues,kpis,start,end,previous_kpis=prev_kpis)
    st.download_button("⬇ Скачать отчёт Excel",data=report,file_name=f"management_report_{start}_{end}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",type="primary")

with SessionLocal() as session:
    if role=="Панель директора":render_ceo(session)
    elif role=="Сотрудник заготовки":render_preparation(session)
    elif role=="Сотрудник сварки":render_welding(session)
    elif role=="Сотрудник документации":render_documentation(session)
    else:render_quality(session)
