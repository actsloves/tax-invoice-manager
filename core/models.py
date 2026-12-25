"""거래처 / 별칭 / 트랜잭션 / 설정 4개 테이블."""
from datetime import datetime
from sqlalchemy import (Column, Integer, String, DateTime, Date, Boolean,
                        ForeignKey, Text)
from sqlalchemy.orm import relationship
from .db import Base


class Customer(Base):
    __tablename__ = 'customers'
    id = Column(Integer, primary_key=True)
    biz_no = Column(String(10), unique=True, nullable=False, index=True)
    name = Column(String, nullable=False, index=True)
    rep_name = Column(String, default='')
    address = Column(String, default='')
    biz_type = Column(String, default='')      # 업태
    biz_item = Column(String, default='')      # 종목
    email1 = Column(String, default='')
    email2 = Column(String, default='')
    default_item = Column(String, default='원단')
    memo = Column(Text, default='')
    is_closed = Column(Boolean, default=False, index=True)   # 폐업 — 매칭 제외
    updated_at = Column(DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    aliases = relationship('Alias', back_populates='customer',
                           cascade='all, delete-orphan')
    transactions = relationship('Transaction', back_populates='customer')


class Alias(Base):
    """입금명 변형 → 거래처 매핑. 한 번 매칭하면 다음부터 자동."""
    __tablename__ = 'aliases'
    id = Column(Integer, primary_key=True)
    customer_id = Column(Integer, ForeignKey('customers.id', ondelete='CASCADE'),
                         nullable=False, index=True)
    alias = Column(String, unique=True, nullable=False, index=True)
    source = Column(String, default='manual')  # seed / manual / auto
    created_at = Column(DateTime, default=datetime.utcnow)
    customer = relationship('Customer', back_populates='aliases')


class Transaction(Base):
    __tablename__ = 'transactions'
    id = Column(Integer, primary_key=True)
    deposit_dt = Column(DateTime, nullable=False, index=True)
    sender_raw = Column(String, nullable=False)
    supply_amount = Column(Integer, default=0)
    tax_amount = Column(Integer, default=0)
    total_amount = Column(Integer, default=0)
    # 세금계산서 작성일자 override. NULL이면 deposit_dt 날짜 사용.
    invoice_date = Column(Date, nullable=True)

    customer_id = Column(Integer, ForeignKey('customers.id'), nullable=True, index=True)
    match_status = Column(String, default='unmatched')  # exact / estimate / ambiguous / unmatched
    match_note = Column(String, default='')

    is_issued = Column(Boolean, default=False, index=True)
    issued_at = Column(DateTime, nullable=True)
    is_excluded = Column(Boolean, default=False)       # 국고환급 등 비매출
    exclude_reason = Column(String, default='')
    # 제외건 중 사람이 눈으로 확인한 것. '이미 발행'·수동 제외는 처음부터 True.
    # 자동 페어 실패/비매출만 False로 들어와서 '확인필요' 목록에 뜬다.
    excl_reviewed = Column(Boolean, default=False)

    source_file = Column(String, default='', index=True)
    source_no = Column(String, default='')   # 원본 No (페어 시 'a,b' 형태)
    memo = Column(Text, default='')
    created_at = Column(DateTime, default=datetime.utcnow)

    # 발행 배치 (홈택스 양식 파일 1개 = 1 배치)
    batch_id = Column(Integer, ForeignKey('issuance_batches.id'), nullable=True, index=True)

    customer = relationship('Customer', back_populates='transactions')
    batch = relationship('IssuanceBatch', back_populates='transactions')


class IssuanceBatch(Base):
    """홈택스 양식 파일 단위. export 시 1개 파일 = 1 배치."""
    __tablename__ = 'issuance_batches'
    id = Column(Integer, primary_key=True)
    file_name = Column(String, nullable=False)
    exported_at = Column(DateTime, default=datetime.utcnow)
    count = Column(Integer, default=0)
    status = Column(String, default='draft')   # draft / uploaded
    uploaded_at = Column(DateTime, nullable=True)
    memo = Column(Text, default='')

    transactions = relationship('Transaction', back_populates='batch')


class Setting(Base):
    """KV. 주로 공급자 정보(supplier_*) 저장."""
    __tablename__ = 'settings'
    key = Column(String, primary_key=True)
    value = Column(Text, default='')
