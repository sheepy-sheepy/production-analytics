from sqlalchemy import inspect, text
from database.connection import engine
from database.models import Base


def _has_unique_batch_constraint():
    """Detect both named UNIQUE constraints and SQLite auto-indexes."""
    inspector = inspect(engine)
    if "welding_records" not in inspector.get_table_names():
        return False

    for item in inspector.get_unique_constraints("welding_records"):
        if set(item.get("column_names") or []) == {"batch_id"}:
            return True

    # SQLite does not expose implicit UNIQUE auto-indexes through SQLAlchemy's
    # get_indexes(); PRAGMA index_list/index_info does expose them.
    with engine.connect() as conn:
        indexes = conn.exec_driver_sql("PRAGMA index_list('welding_records')").fetchall()
        for index in indexes:
            index_name = index[1]
            is_unique = bool(index[2])
            if not is_unique:
                continue
            safe_name = str(index_name).replace("'", "''")
            columns = conn.exec_driver_sql(f"PRAGMA index_info('{safe_name}')").fetchall()
            if {column[2] for column in columns} == {"batch_id"}:
                return True
    return False


def migrate_welding_batch_to_one_to_many():
    """Remove a legacy UNIQUE(batch_id) constraint from SQLite."""
    if engine.dialect.name != "sqlite" or not _has_unique_batch_constraint():
        return

    # Use the DB-API connection so foreign_keys can be disabled outside a
    # transaction. SQLite implements column-level UNIQUE as an auto-index,
    # which cannot be dropped directly; rebuild the child table instead.
    raw = engine.raw_connection()
    cursor = raw.cursor()
    try:
        cursor.execute("PRAGMA foreign_keys=OFF")
        raw.commit()
        cursor.execute("""CREATE TABLE welding_records_new (
            record_id VARCHAR(50) NOT NULL PRIMARY KEY,
            date DATE NOT NULL,
            batch_id VARCHAR(50) NOT NULL,
            need_qty INTEGER,
            FOREIGN KEY(batch_id) REFERENCES batches (batch_id)
        )""")
        cursor.execute("""INSERT INTO welding_records_new
            (record_id, date, batch_id, need_qty)
            SELECT record_id, date, batch_id, need_qty FROM welding_records""")
        cursor.execute("DROP TABLE welding_records")
        cursor.execute("ALTER TABLE welding_records_new RENAME TO welding_records")
        cursor.execute("CREATE INDEX ix_welding_records_batch_id ON welding_records (batch_id)")
        raw.commit()
    except Exception:
        raw.rollback()
        raise
    finally:
        try:
            cursor.execute("PRAGMA foreign_keys=ON")
            raw.commit()
        finally:
            cursor.close()
            raw.close()


if __name__ == "__main__":
    Base.metadata.create_all(engine)
    migrate_welding_batch_to_one_to_many()
    print("SQLite database initialized and schema migrated.")
