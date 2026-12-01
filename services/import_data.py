from pathlib import Path
import argparse
import pandas as pd
from sqlalchemy import select, func, delete
from database.connection import SessionLocal, engine, BASE_DIR
from database.models import Base, Batch, PreparationRecord, WeldingRecord, DocumentationRecord, QualityIssue
from services.validation import validate_preparation, validate_welding, validate_documentation
from services.quality import sync_issues, add_import_issue

INPUT_DIR = BASE_DIR / "input_files"

# Тип книги определяется по структуре листа, а не по имени файла или листа.
REQUIRED_COLUMNS = {
    "preparation": {"record_id", "date", "batch_id", "employee", "plan_qty", "fact_qty"},
    "welding": {"record_id", "date", "batch_id", "need_qty"},
    "documentation": {"record_id", "date", "employee", "plan_docs", "fact_docs"},
}
DATASET_LABELS = {
    "preparation": "Заготовка",
    "welding": "Потребность сварки",
    "documentation": "Документация",
}
EXCEL_EXTENSIONS = {".xlsx", ".xlsm", ".xls"}


def discover_excel_data():
    """Read all matching data sheets from Excel files in input_files.

    Workbook and worksheet names are deliberately ignored. A sheet is assigned
    to a dataset by its required column signature. Multiple workbooks for the
    same dataset are concatenated, allowing incremental source-file delivery.
    """
    if not INPUT_DIR.is_dir():
        raise FileNotFoundError(f"Не найдена папка с исходными Excel-файлами: {INPUT_DIR}")

    files = sorted(
        path for path in INPUT_DIR.iterdir()
        if path.is_file() and path.suffix.lower() in EXCEL_EXTENSIONS
        and not path.name.startswith("~$")
    )
    if not files:
        raise FileNotFoundError(
            f"В папке {INPUT_DIR} не найдено Excel-файлов (.xlsx, .xlsm, .xls)."
        )

    collected = {key: [] for key in REQUIRED_COLUMNS}
    sources = {key: [] for key in REQUIRED_COLUMNS}
    for path in files:
        try:
            workbook = pd.ExcelFile(path)
        except Exception as exc:
            raise ValueError(f"Не удалось открыть Excel-файл '{path.name}': {exc}") from exc

        for sheet_name in workbook.sheet_names:
            try:
                frame = pd.read_excel(workbook, sheet_name=sheet_name)
            except Exception as exc:
                raise ValueError(
                    f"Не удалось прочитать лист '{sheet_name}' файла '{path.name}': {exc}"
                ) from exc
            columns = {str(column).strip() for column in frame.columns}
            matches = [
                key for key, required in REQUIRED_COLUMNS.items()
                if required.issubset(columns)
            ]
            if not matches:
                # Например, служебный лист с пояснениями или формулами.
                continue
            if len(matches) > 1:
                raise ValueError(
                    f"Лист '{sheet_name}' файла '{path.name}' подходит сразу к нескольким участкам. "
                    "Проверьте названия столбцов."
                )
            key = matches[0]
            # Оставляем только известные поля, нормализуем пробелы в заголовках.
            frame.columns = [str(column).strip() for column in frame.columns]
            frame = frame[[column for column in frame.columns if column in REQUIRED_COLUMNS[key]]]
            collected[key].append(frame)
            sources[key].append(f"{path.name} / {sheet_name}")

    missing = [DATASET_LABELS[key] for key, frames in collected.items() if not frames]
    if missing:
        details = "\n".join(
            f"• {DATASET_LABELS[key]}: нужны столбцы {', '.join(sorted(REQUIRED_COLUMNS[key]))}"
            for key in REQUIRED_COLUMNS if not collected[key]
        )
        raise ValueError(
            "Не найдены листы с данными для участков: " + ", ".join(missing)
            + ".\nПроверьте структуру Excel-листов:\n" + details
        )

    result = {key: pd.concat(frames, ignore_index=True) for key, frames in collected.items()}
    for key, locations in sources.items():
        print(f"{DATASET_LABELS[key]}: найдено листов {len(locations)} — " + "; ".join(locations))
    return result


def as_int(value):
    if pd.isna(value) or value == "":
        return None
    numeric = float(value)
    if not numeric.is_integer():
        raise ValueError(f"Ожидалось целое количество, получено: {value}")
    return int(numeric)


def as_date(value):
    if pd.isna(value):
        raise ValueError("Не заполнена дата")
    return pd.to_datetime(value).date()


def import_all(force=False):
    # Сначала проверяем и читаем все источники; только затем очищаем БД при --force.
    source_data = discover_excel_data()
    Base.metadata.create_all(engine)
    with SessionLocal() as session:
        total = sum(session.scalar(select(func.count()).select_from(model)) or 0 for model in
                    [PreparationRecord, WeldingRecord, DocumentationRecord])
        if total and not force:
            print(f"Импорт пропущен: в БД уже есть {total} записей. Для полной переинициализации используйте --force.")
            return
        if force:
            session.execute(delete(QualityIssue))
            session.execute(delete(PreparationRecord))
            session.execute(delete(WeldingRecord))
            session.execute(delete(DocumentationRecord))
            session.execute(delete(Batch))
            session.commit()

        prep_df = source_data["preparation"]
        weld_df = source_data["welding"]
        docs_df = source_data["documentation"]

        try:
            # Register all production batches before loading dependent records.
            batch_ids = set(prep_df["batch_id"].dropna().astype(str)) | set(weld_df["batch_id"].dropna().astype(str))
            for batch_id in sorted(batch_ids):
                session.add(Batch(batch_id=batch_id))
            session.flush()

            seen_prep = {}
            for _, row in prep_df.iterrows():
                rid = str(row["record_id"]).strip()
                values = {
                    "record_id": rid, "date": as_date(row["date"]),
                    "batch_id": str(row["batch_id"]).strip(),
                    "employee": None if pd.isna(row["employee"]) else str(row["employee"]).strip(),
                    "plan_qty": as_int(row["plan_qty"]), "fact_qty": as_int(row["fact_qty"]),
                }
                if rid in seen_prep:
                    code = "DUPLICATE_IMPORT_ROW" if seen_prep[rid] == values else "CONFLICTING_DUPLICATE_ID"
                    desc = ("Повторяющаяся строка с полностью совпадающими данными; повтор не включён в расчёты."
                            if code == "DUPLICATE_IMPORT_ROW" else
                            "Один record_id встречается с разными значениями; дополнительная строка не загружена.")
                    add_import_issue(session, "preparation", rid, code, desc)
                    continue
                seen_prep[rid] = values
                if values["batch_id"] not in batch_ids:
                    add_import_issue(session, "preparation", rid, "UNKNOWN_BATCH", "Партия отсутствует в справочнике.", "error")
                    continue
                record = PreparationRecord(**values)
                session.add(record)
                session.flush()
                sync_issues(session, "preparation", rid, validate_preparation(values["plan_qty"], values["fact_qty"], values["employee"]))

            seen_weld = set()
            for _, row in weld_df.iterrows():
                rid = str(row["record_id"]).strip()
                batch_id = str(row["batch_id"]).strip()
                if rid in seen_weld:
                    add_import_issue(session, "welding", rid, "DUPLICATE_IMPORT_ROW", "Повторяющаяся запись сварки не включена в расчёты.")
                    continue
                seen_weld.add(rid)
                if batch_id not in batch_ids:
                    add_import_issue(session, "welding", rid, "UNKNOWN_BATCH", "Партия отсутствует в справочнике.", "error")
                    continue
                values = {"record_id": rid, "date": as_date(row["date"]), "batch_id": batch_id,
                          "need_qty": as_int(row["need_qty"])}
                session.add(WeldingRecord(**values))
                session.flush()
                sync_issues(session, "welding", rid, validate_welding(values["need_qty"]))

            seen_docs = set()
            for _, row in docs_df.iterrows():
                rid = str(row["record_id"]).strip()
                if rid in seen_docs:
                    add_import_issue(session, "documentation", rid, "DUPLICATE_IMPORT_ROW", "Повторяющаяся запись документации не включена в расчёты.")
                    continue
                seen_docs.add(rid)
                values = {"record_id": rid, "date": as_date(row["date"]),
                          "employee": None if pd.isna(row["employee"]) else str(row["employee"]).strip(),
                          "plan_docs": as_int(row["plan_docs"]), "fact_docs": as_int(row["fact_docs"])}
                session.add(DocumentationRecord(**values))
                session.flush()
                sync_issues(session, "documentation", rid,
                            validate_documentation(values["plan_docs"], values["fact_docs"], values["employee"]))
            session.commit()
        except Exception:
            session.rollback()
            raise

        print("Импорт завершён.")
        print(f"Заготовка: {session.scalar(select(func.count()).select_from(PreparationRecord))}")
        print(f"Сварка: {session.scalar(select(func.count()).select_from(WeldingRecord))}")
        print(f"Документация: {session.scalar(select(func.count()).select_from(DocumentationRecord))}")
        print(f"Партии: {session.scalar(select(func.count()).select_from(Batch))}")
        print(f"Проблемы качества: {session.scalar(select(func.count()).select_from(QualityIssue))}")

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Первоначальная загрузка трёх Excel-файлов в SQLite")
    parser.add_argument("--force", action="store_true", help="Очистить текущие данные и загрузить заново")
    args = parser.parse_args()
    import_all(force=args.force)
