"""홈택스 전자세금계산서 일괄발급 엑셀(.xlsx) 생성."""
import json
import os
from datetime import datetime

from openpyxl import Workbook

from .models import IssuanceBatch, Setting, Transaction

NCOL = 59
NCOL_BULK = 51
# 홈택스 공식 양식(일반 / 대량)의 상단 6행(안내문 + 컬럼명).
# 데이터는 7행부터 들어가야 업로드가 되므로 이 6행을 그대로 복제한다.
_TPL_JSON = os.path.join(os.path.dirname(__file__), 'hometax_template.json')
with open(_TPL_JSON, encoding='utf-8') as _f:
    _TPL = json.load(_f)


def load_template_header():
    """1~100건 양식 헤더."""
    return _TPL['normal']


def load_bulk_template_header():
    """101~1000건 대량 양식 헤더."""
    return _TPL['bulk']


def get_supplier(session) -> dict:
    s = {row.key: row.value for row in session.query(Setting).all()}
    return {
        'biz_no': s.get('supplier_biz_no', ''),
        'name': s.get('supplier_name', ''),
        'rep': s.get('supplier_rep', ''),
        'address': s.get('supplier_address', ''),
        'biz_type': s.get('supplier_biz_type', ''),
        'biz_item': s.get('supplier_biz_item', ''),
        'email': s.get('supplier_email', ''),
    }


def _build_row(t: Transaction, supplier: dict) -> list:
    row = [''] * NCOL
    dt = t.deposit_dt
    inv_date = t.invoice_date or dt.date()         # 작성일자 override 우선
    # 공급자
    row[0] = '01'                                  # A 종류
    row[1] = inv_date.strftime('%Y%m%d')           # B 작성일자
    row[2] = supplier['biz_no']                    # C 공급자 등록번호
    row[4] = supplier['name']                      # E 공급자 상호
    row[5] = supplier['rep']                       # F 공급자 성명
    row[6] = supplier['address']                   # G 사업장주소
    row[7] = supplier['biz_type']                  # H 업태
    row[8] = supplier['biz_item']                  # I 종목
    row[9] = supplier['email']                     # J 이메일
    # 공급받는자
    c = t.customer
    row[10] = c.biz_no                             # K 등록번호
    row[12] = c.name                               # M 상호
    row[13] = c.rep_name or ''                     # N 성명
    row[14] = c.address or ''                      # O 주소
    row[15] = c.biz_type or ''                     # P 업태
    row[16] = c.biz_item or ''                     # Q 종목
    row[17] = c.email1 or ''                       # R 이메일1
    row[18] = c.email2 or ''                       # S 이메일2
    # 금액
    row[19] = t.supply_amount                      # T 공급가액 합계
    row[20] = t.tax_amount                         # U 세액 합계
    # 품목1
    row[22] = inv_date.strftime('%d')              # W 일자1 (2자리)
    row[23] = c.default_item or '원단'             # X 품목1
    row[25] = 1                                    # Z 수량1
    row[26] = t.supply_amount                      # AA 단가1
    row[27] = t.supply_amount                      # AB 공급가액1
    row[28] = t.tax_amount                         # AC 세액1
    # 결제 (입금받음 → 현금 영수)
    row[54] = t.total_amount                       # BC 현금
    row[55] = 0
    row[56] = 0
    row[57] = 0
    row[58] = '01'                                 # BG 영수(01)/청구(02)
    return row


def _build_row_bulk(t: Transaction) -> list:
    """대량 양식(51컬럼) — 공급자 정보 없음 (홈택스 로그인 사용자 자동인식)."""
    row = [''] * NCOL_BULK
    dt = t.deposit_dt
    inv_date = t.invoice_date or dt.date()  # 작성일자 override 우선
    c = t.customer
    row[0] = '01'                       # A 종류
    row[1] = inv_date.strftime('%Y%m%d')   # B 작성일자
    # 공급받는자
    row[2] = c.biz_no                   # C 등록번호
    # D 종사업장 (빈)
    row[4] = c.name                     # E 상호
    row[5] = c.rep_name or ''           # F 성명
    row[6] = c.address or ''            # G 주소
    row[7] = c.biz_type or ''           # H 업태
    row[8] = c.biz_item or ''           # I 종목
    row[9] = c.email1 or ''             # J 이메일1
    row[10] = c.email2 or ''            # K 이메일2
    # 금액
    row[11] = t.supply_amount           # L 공급가액 합
    row[12] = t.tax_amount              # M 세액 합
    # N 비고 (빈)
    # 품목1 (O~V)
    row[14] = inv_date.strftime('%d')   # O 일자1 (2자리 일)
    row[15] = c.default_item or '원단'  # P 품목1
    # Q 규격1 (빈)
    row[17] = 1                         # R 수량1
    row[18] = t.supply_amount           # S 단가1
    row[19] = t.supply_amount           # T 공급가액1
    row[20] = t.tax_amount              # U 세액1
    # V 품목비고1 (빈)
    # 품목 2~4 (빈)
    # 결제
    row[46] = t.total_amount            # AU 현금
    row[47] = 0                         # AV 수표
    row[48] = 0                         # AW 어음
    row[49] = 0                         # AX 외상미수금
    row[50] = '01'                      # AY 영수(01)
    return row


def export_hometax_bulk_xlsx(session, transaction_ids: list[int],
                             out_dir: str,
                             file_prefix: str = '홈택스_대량'):
    """대량 양식(101~1000건 화면용) xlsx 1파일 = 최대 1000건.

    홈택스 일괄발급신청 화면(02:00~21:00)에서 사용. 공급자 정보 없음.
    각 파일마다 IssuanceBatch 1개 생성.
    Returns (file_paths, batches, skipped_transactions).
    """
    tpl_header = load_bulk_template_header()

    txs = session.query(Transaction).filter(
        Transaction.id.in_(transaction_ids)).all()
    valid = [t for t in txs if t.customer and t.customer.biz_no]
    skipped = [t for t in txs if not (t.customer and t.customer.biz_no)]
    valid.sort(key=lambda t: t.deposit_dt)

    os.makedirs(out_dir, exist_ok=True)
    files: list[str] = []
    batches: list[IssuanceBatch] = []
    CHUNK = 1000   # 대량 양식 1파일 최대치
    for ci, i in enumerate(range(0, len(valid), CHUNK)):
        chunk = valid[i:i + CHUNK]
        wb = Workbook()
        ws = wb.active
        ws.title = '엑셀업로드양식'
        for r, vals in enumerate(tpl_header, start=1):
            for c, v in enumerate(vals, start=1):
                ws.cell(row=r, column=c, value=v)
        for ri, t in enumerate(chunk):
            row = _build_row_bulk(t)
            for c, v in enumerate(row, start=1):
                ws.cell(row=7 + ri, column=c, value=v)
        fname = f'{file_prefix}_{ci+1:02d}_{i+1:04d}-{i+len(chunk):04d}.xlsx'
        path = os.path.join(out_dir, fname)
        wb.save(path)
        files.append(path)

        batch = IssuanceBatch(
            file_name=fname, exported_at=datetime.now(),
            count=len(chunk), status='draft',
            memo='대량(101~1000건) 양식')
        session.add(batch)
        session.flush()
        for t in chunk:
            t.batch_id = batch.id
        batches.append(batch)
    session.commit()
    return files, batches, skipped


def export_hometax_xlsx(session, transaction_ids: list[int],
                        out_dir: str, file_prefix: str = '홈택스_미발행'):
    """선택 트랜잭션을 홈택스 일괄발급 xlsx로 50건씩 분할 저장.

    홈택스 발급 한도가 50건이라 파일도 50건씩 끊는다.
    각 파일마다 IssuanceBatch 1개 생성 + transactions.batch_id 연결.
    공급자 미입력/거래처 사업자번호 없음 건은 자동 제외.
    Returns (file_paths, batches, skipped_transactions).
    """
    tpl_header = load_template_header()
    supplier = get_supplier(session)

    txs = session.query(Transaction).filter(
        Transaction.id.in_(transaction_ids)).all()
    valid = [t for t in txs if t.customer and t.customer.biz_no]
    skipped = [t for t in txs if not (t.customer and t.customer.biz_no)]
    valid.sort(key=lambda t: t.deposit_dt)

    os.makedirs(out_dir, exist_ok=True)
    files: list[str] = []
    batches: list[IssuanceBatch] = []
    CHUNK = 50  # 홈택스 발급 한도
    for ci, i in enumerate(range(0, len(valid), CHUNK)):
        chunk = valid[i:i + CHUNK]
        wb = Workbook()
        ws = wb.active
        ws.title = '엑셀업로드양식'
        for r, vals in enumerate(tpl_header, start=1):
            for c, v in enumerate(vals, start=1):
                ws.cell(row=r, column=c, value=v)
        for ri, t in enumerate(chunk):
            row = _build_row(t, supplier)
            for c, v in enumerate(row, start=1):
                ws.cell(row=7 + ri, column=c, value=v)
        fname = f'{file_prefix}_{ci+1:02d}_{i+1:03d}-{i+len(chunk):03d}.xlsx'
        path = os.path.join(out_dir, fname)
        wb.save(path)
        files.append(path)

        batch = IssuanceBatch(
            file_name=fname, exported_at=datetime.now(),
            count=len(chunk), status='draft')
        session.add(batch)
        session.flush()
        for t in chunk:
            t.batch_id = batch.id
        batches.append(batch)
    session.commit()
    return files, batches, skipped
