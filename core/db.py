"""SQLite + SQLAlchemy 세션. 단일 사용자 로컬 앱이라 단순 구조."""
import os
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker, declarative_base

DB_PATH = os.environ.get('INVOICE_DB',
    os.path.join(os.path.dirname(os.path.dirname(__file__)), 'invoice.db'))

engine = create_engine(f'sqlite:///{DB_PATH}', echo=False, future=True,
                       connect_args={'check_same_thread': False})
SessionLocal = sessionmaker(bind=engine, autoflush=False, autocommit=False, expire_on_commit=False)
Base = declarative_base()


def get_session():
    return SessionLocal()


def init_db():
    from . import models  # noqa: F401 — register tables
    Base.metadata.create_all(engine)
    _migrate()


def _migrate():
    """SQLite는 ALTER TABLE이 제한적. 누락 컬럼만 ADD."""
    with engine.begin() as conn:
        # transactions.batch_id / invoice_date
        tx_cols = {row[1] for row in conn.exec_driver_sql(
            "PRAGMA table_info(transactions)").fetchall()}
        if 'batch_id' not in tx_cols:
            conn.exec_driver_sql(
                "ALTER TABLE transactions ADD COLUMN batch_id INTEGER")
        if 'invoice_date' not in tx_cols:
            conn.exec_driver_sql(
                "ALTER TABLE transactions ADD COLUMN invoice_date DATE")

        # transactions.excl_reviewed (제외건 확인 여부)
        # 기존 제외건은 '페어 실패/비매출'만 미확인으로 남기고 나머지는 확인 처리.
        # 그래야 쌓여 있던 '이미 발행' 건들이 확인필요 목록을 가리지 않는다.
        if 'excl_reviewed' not in tx_cols:
            conn.exec_driver_sql(
                "ALTER TABLE transactions ADD COLUMN excl_reviewed INTEGER DEFAULT 0")
            res = conn.exec_driver_sql(
                "UPDATE transactions SET excl_reviewed=1 "
                "WHERE is_excluded=1 AND exclude_reason NOT LIKE '%페어 실패%'")
            try:
                migrated = res.rowcount
            except Exception:
                migrated = None
            if migrated:
                print(f'[migrate] 기존 제외건 {migrated}건을 확인 완료로 처리')

        # customers.is_closed (폐업 플래그) + 메모에 '폐업' 있는 기존 거래처 자동 마이그
        cust_cols = {row[1] for row in conn.exec_driver_sql(
            "PRAGMA table_info(customers)").fetchall()}
        if 'is_closed' not in cust_cols:
            conn.exec_driver_sql(
                "ALTER TABLE customers ADD COLUMN is_closed INTEGER DEFAULT 0")
            res = conn.exec_driver_sql(
                "UPDATE customers SET is_closed=1 "
                "WHERE memo LIKE '%폐업%' AND (is_closed IS NULL OR is_closed=0)")
            # rowcount는 SQLAlchemy의 driver level
            try:
                migrated = res.rowcount
            except Exception:
                migrated = None
            if migrated:
                print(f'[migrate] 메모에 "폐업" 포함된 거래처 {migrated}건을 폐업 처리')
