from datetime import datetime, date
from sqlalchemy import String, Integer, Date, DateTime, ForeignKey, UniqueConstraint, Text
from sqlalchemy.orm import DeclarativeBase, Mapped, mapped_column, relationship

class Base(DeclarativeBase):
    pass

class Batch(Base):
    __tablename__ = "batches"
    batch_id: Mapped[str] = mapped_column(String(50), primary_key=True)
    preparation_records: Mapped[list["PreparationRecord"]] = relationship(back_populates="batch")
    welding_records: Mapped[list["WeldingRecord"]] = relationship(back_populates="batch")

class PreparationRecord(Base):
    __tablename__ = "preparation_records"
    record_id: Mapped[str] = mapped_column(String(50), primary_key=True)
    date: Mapped[date] = mapped_column(Date, nullable=False)
    batch_id: Mapped[str] = mapped_column(ForeignKey("batches.batch_id"), nullable=False, index=True)
    employee: Mapped[str | None] = mapped_column(String(150))
    plan_qty: Mapped[int | None] = mapped_column(Integer)
    fact_qty: Mapped[int | None] = mapped_column(Integer)
    batch: Mapped[Batch] = relationship(back_populates="preparation_records")

class WeldingRecord(Base):
    __tablename__ = "welding_records"
    record_id: Mapped[str] = mapped_column(String(50), primary_key=True)
    date: Mapped[date] = mapped_column(Date, nullable=False)
    batch_id: Mapped[str] = mapped_column(ForeignKey("batches.batch_id"), nullable=False, index=True)
    need_qty: Mapped[int | None] = mapped_column(Integer)
    batch: Mapped[Batch] = relationship(back_populates="welding_records")

class DocumentationRecord(Base):
    __tablename__ = "documentation_records"
    record_id: Mapped[str] = mapped_column(String(50), primary_key=True)
    date: Mapped[date] = mapped_column(Date, nullable=False)
    employee: Mapped[str | None] = mapped_column(String(150))
    plan_docs: Mapped[int | None] = mapped_column(Integer)
    fact_docs: Mapped[int | None] = mapped_column(Integer)

class QualityIssue(Base):
    __tablename__ = "quality_issues"
    __table_args__ = (UniqueConstraint("source_type", "record_id", "error_code", name="uq_issue_source_record_code"),)
    issue_id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    source_type: Mapped[str] = mapped_column(String(30), nullable=False, index=True)
    record_id: Mapped[str] = mapped_column(String(50), nullable=False, index=True)
    severity: Mapped[str] = mapped_column(String(20), nullable=False)
    error_code: Mapped[str] = mapped_column(String(60), nullable=False)
    description: Mapped[str] = mapped_column(Text, nullable=False)
    status: Mapped[str] = mapped_column(String(20), nullable=False, default="open")
    detected_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)
    updated_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)
