"""엑셀 임포터: 거래처등록 간편엑셀 / 입금내역."""
import os
import re
from collections import defaultdict
from datetime import datetime

import pandas as pd

from .models import Alias, Customer, Setting, Transaction
from .matcher import MatcherIndex


def parse_biz(b):
    if b is None or (isinstance(b, float) and pd.isna(b)):
        return None
    s = re.sub(r'\D', '', str(b))
    return s if len(s) == 10 else None


def upsert_customers_from_excel(session, path: str) -> dict:
    """거래처등록 간편엑셀 → 사업자번호 기준 UPSERT.

    - 기존 사업자번호: 빈 값이 아닌 새 필드만 덮어씀 (기존 값 보존).
    - 신규 사업자번호: 새 customer 생성 + 거래처명을 alias로 등록.
    - 사업자번호 자체는 ID로 절대 변경하지 않음.

    Returns {'created': N, 'updated': N, 'unchanged': N, 'changes': [...]}.
    """
    c = pd.read_excel(path, sheet_name='일반거래처', header=None)
    m = c.iloc[:, [1, 6, 3, 7, 8, 9, 10, 11]].copy()
    m.columns = ['name', 'rep', 'biz', '업태', '종목', '우편', '주소', '주소상세']
    m['biz'] = m['biz'].apply(parse_biz)
    m = m.dropna(subset=['name'])
    m = m[m['biz'].notna()]
    m = m[m['name'] != '거래처명']

    created, updated, unchanged = 0, 0, 0
    changes = []

    for _, r in m.iterrows():
        biz = r['biz']
        name = str(r['name']).strip()
        rep = str(r['rep']).strip() if pd.notna(r['rep']) else ''
        biz_type = str(r['업태']).strip() if pd.notna(r['업태']) else ''
        biz_item = str(r['종목']).strip() if pd.notna(r['종목']) else ''
        addr_main = str(r['주소']).strip() if pd.notna(r['주소']) else ''
        addr_sub = str(r['주소상세']).strip() if pd.notna(r['주소상세']) else ''
        address = ' '.join(x for x in [addr_main, addr_sub] if x)

        cust = session.query(Customer).filter_by(biz_no=biz).first()
        if cust:
            row_changes = []
            for field, new_val, label in [
                ('name', name, '상호'),
                ('rep_name', rep, '대표자'),
                ('biz_type', biz_type, '업태'),
                ('biz_item', biz_item, '종목'),
                ('address', address, '주소'),
            ]:
                if new_val and getattr(cust, field) != new_val:
                    row_changes.append(
                        f'{label}: "{getattr(cust, field) or ""}" → "{new_val}"')
                    setattr(cust, field, new_val)
            if row_changes:
                updated += 1
                changes.append({
                    'biz_no': biz, 'name': cust.name, 'changes': row_changes,
                })
            else:
                unchanged += 1
            # 새 이름이 alias로 없으면 추가 (학습된 매칭에 도움)
            if name and not session.query(Alias).filter_by(alias=name).first():
                session.add(Alias(customer_id=cust.id, alias=name, source='seed'))
        else:
            cust = Customer(
                biz_no=biz, name=name, rep_name=rep,
                biz_type=biz_type, biz_item=biz_item,
                address=address, default_item='원단')
            session.add(cust)
            session.flush()
            if not session.query(Alias).filter_by(alias=name).first():
                session.add(Alias(customer_id=cust.id, alias=name, source='seed'))
            created += 1

    session.commit()
    return {
        'created': created,
        'updated': updated,
        'unchanged': unchanged,
        'changes': changes,
    }


def upsert_customers_from_hometax_invoices(session, path: str) -> dict:
    """홈택스 매출 전자세금계산서 목록(.xls) → 공급받는자 정보 UPSERT.

    국세청에 등록된 사업자 정보가 더 정확하다는 전제로:
    - 신규 사업자번호: 새 customer 등록 + alias 추가
    - 기존 사업자번호: 차이 나는 필드 모두 덮어씀 (단 새 값이 비어있으면 기존 유지)
    - 사업자번호 자체는 ID로 절대 변경하지 않음

    한 사업자번호에 invoice가 여러 건이면 가장 최근 작성일자 기준 사용.
    영향 필드: 상호, 대표자, 주소, 이메일1, 이메일2.
    (업태/종목은 홈택스 목록에 없으므로 변경 안 함)

    Returns {'created', 'updated', 'unchanged', 'changes', 'total_unique_biz'}.
    """
    df = pd.read_excel(path, sheet_name='세금계산서', header=None)
    HEADER_ROW = 5

    rows = []
    for i in range(HEADER_ROW + 1, len(df)):
        r = df.iloc[i]
        biz_raw = r.iloc[9]
        if biz_raw is None or (isinstance(biz_raw, float) and pd.isna(biz_raw)):
            continue
        biz = parse_biz(biz_raw)
        if not biz:
            continue

        def _s(v):
            if v is None or (isinstance(v, float) and pd.isna(v)):
                return ''
            return str(v).strip()

        rows.append({
            'biz_no': biz,
            'date': _s(r.iloc[0]),
            'name': _s(r.iloc[11]),
            'rep': _s(r.iloc[12]),
            'address': _s(r.iloc[13]),
            'email1': _s(r.iloc[23]),
            'email2': _s(r.iloc[24]),
        })

    # 같은 사업자번호 다수일 때 가장 최근 작성일자 채택
    by_biz: dict[str, dict] = {}
    for r in rows:
        existing = by_biz.get(r['biz_no'])
        if not existing or r['date'] > existing['date']:
            by_biz[r['biz_no']] = r

    created, updated, unchanged = 0, 0, 0
    changes = []
    FIELDS = [
        ('name', 'name', '상호'),
        ('rep_name', 'rep', '대표자'),
        ('address', 'address', '주소'),
        ('email1', 'email1', '이메일1'),
        ('email2', 'email2', '이메일2'),
    ]

    for biz, r in by_biz.items():
        cust = session.query(Customer).filter_by(biz_no=biz).first()
        if cust:
            row_changes = []
            for db_field, src_key, label in FIELDS:
                new_val = r[src_key]
                if new_val and getattr(cust, db_field) != new_val:
                    row_changes.append(
                        f'{label}: "{getattr(cust, db_field) or ""}" → "{new_val}"')
                    setattr(cust, db_field, new_val)
            if row_changes:
                updated += 1
                changes.append({
                    'biz_no': biz, 'name': cust.name, 'changes': row_changes,
                })
            else:
                unchanged += 1
            if r['name'] and not session.query(Alias).filter_by(alias=r['name']).first():
                session.add(Alias(customer_id=cust.id, alias=r['name'], source='seed'))
        else:
            cust = Customer(
                biz_no=biz, name=r['name'], rep_name=r['rep'],
                address=r['address'], email1=r['email1'], email2=r['email2'],
                default_item='원단')
            session.add(cust)
            session.flush()
            if r['name'] and not session.query(Alias).filter_by(alias=r['name']).first():
                session.add(Alias(customer_id=cust.id, alias=r['name'], source='seed'))
            created += 1

    session.commit()
    return {
        'created': created,
        'updated': updated,
        'unchanged': unchanged,
        'changes': changes,
        'total_unique_biz': len(by_biz),
    }


def import_customers_from_excel(session, path: str):
    """거래처등록 간편엑셀(.xls) → customers + seed alias.

    Returns (created, existing).
    """
    c = pd.read_excel(path, sheet_name='일반거래처', header=None)
    m = c.iloc[:, [1, 6, 3, 7, 8, 9, 10, 11]].copy()
    m.columns = ['name', 'rep', 'biz', '업태', '종목', '우편', '주소', '주소상세']
    m['biz'] = m['biz'].apply(parse_biz)
    m = m.dropna(subset=['name'])
    m = m[m['biz'].notna()]
    m = m[m['name'] != '거래처명']

    created, existing = 0, 0
    for _, r in m.iterrows():
        biz = r['biz']
        name = str(r['name']).strip()
        cust = session.query(Customer).filter_by(biz_no=biz).first()
        if cust:
            existing += 1
            continue
        cust = Customer(
            biz_no=biz, name=name,
            rep_name=(str(r['rep']).strip() if pd.notna(r['rep']) else ''),
            biz_type=(str(r['업태']).strip() if pd.notna(r['업태']) else ''),
            biz_item=(str(r['종목']).strip() if pd.notna(r['종목']) else ''),
            address=' '.join(x for x in [
                str(r['주소']).strip() if pd.notna(r['주소']) else '',
                str(r['주소상세']).strip() if pd.notna(r['주소상세']) else ''
            ] if x),
            default_item='원단',
        )
        session.add(cust)
        session.flush()
        # 시드 alias = 거래처명 자체 (이미 같은 alias가 있으면 skip)
        if not session.query(Alias).filter_by(alias=name).first():
            session.add(Alias(customer_id=cust.id, alias=name, source='seed'))
        created += 1
    session.commit()
    return created, existing


# 입금내역 헤더 자동 탐지: '거래일시' 컬럼 위치를 찾음
def _find_deposit_header(df):
    for i in range(min(15, len(df))):
        row = [str(x) for x in df.iloc[i].tolist()]
        if any('거래일시' in x for x in row):
            return i
    return None


def _base_strip(s: str) -> str:
    s = re.sub(r'\s+', '', s)
    for x in ('부가세포함', '부가세', '부포', '세액포함', '세액', '세포', 'vat', 'VAT'):
        if s.endswith(x) and len(s) > len(x):
            return s[:-len(x)]
    return s


def _is_vat_pair(prn_tot: int, vat_tot: int) -> bool:
    """공급가액행/부가세행 한 쌍인지. 세액 = 공급가액의 10% (절사 또는 반올림).

    공급가액이 10의 배수가 아니면 세액*10 이 공급가액과 최대 9원 어긋난다
    (67,014 → 6,701 → 67,010, 4원 차이). 예전엔 1원 이내만 통과시켜서
    이런 건이 통째로 제외로 빠졌다.
    """
    return vat_tot in (prn_tot // 10, round(prn_tot / 10))


def import_deposits_from_excel(session, path: str, matcher: MatcherIndex,
                               file_name: str | None = None,
                               dry_run: bool = False):
    """입금내역 엑셀 → transactions.

    - 공급가액/세액/합계가 모두 있는 행: 그대로 invoice 1건
    - 분리 입금된 본액/부가세는 페어링하여 invoice 1건으로 병합
    - 페어 실패 잔여 분리행은 is_excluded=True (예: 국고환급)
      단 G열에 '발행' 표시가 있으면 사유를 '이미 발행'으로 기록
    - source_file + source_no 가 같으면 중복 임포트 방지

    Returns summary dict.
    """
    d = pd.read_excel(path, sheet_name=0, header=None)
    header_row = _find_deposit_header(d)
    if header_row is None:
        raise ValueError("입금내역 헤더(예: '거래일시')를 찾지 못했습니다.")
    data = d.iloc[header_row + 1:].copy().reset_index(drop=True)

    # 컬럼 인덱스 — 표준 형식 가정
    # 0: No, 1: 거래일시, 2: 보낸분/받는분, 3: 공급가액(있을 수도/없을 수도),
    # 4: 세액, 5: 합계(입금액), 6: 발행 표시(있으면)
    NCOL = d.shape[1]
    data = data[data.iloc[:, 2].notna()].reset_index(drop=True)

    rows = []
    for _, r in data.iterrows():
        try:
            dt = pd.to_datetime(r.iloc[1])
        except Exception:
            continue
        sup = pd.to_numeric(r.iloc[3], errors='coerce') if NCOL > 3 else None
        tax = pd.to_numeric(r.iloc[4], errors='coerce') if NCOL > 4 else None
        tot = pd.to_numeric(r.iloc[5], errors='coerce') if NCOL > 5 else None
        if pd.isna(tot):
            continue
        no_val = r.iloc[0]
        try:
            no_val = int(no_val) if pd.notna(no_val) else None
        except Exception:
            no_val = None
        issued_mark = False
        if NCOL > 6:
            v = r.iloc[6]
            if isinstance(v, str) and '발행' in v:
                issued_mark = True
        rows.append({
            'no': no_val, 'dt': dt, 'name': str(r.iloc[2]),
            'sup': int(round(sup)) if pd.notna(sup) else None,
            'tax': int(round(tax)) if pd.notna(tax) else None,
            'tot': int(round(tot)),
            'issued': issued_mark,
        })

    # ── 부가세 분리행 페어링 ─────────────────────────────────
    splits = [i for i, x in enumerate(rows) if x['sup'] is None]
    used: set[int] = set()
    pairs: list[tuple[int, int]] = []

    # 1) 같은 base name + 시간순 인접
    groups = defaultdict(list)
    for i in splits:
        groups[_base_strip(rows[i]['name'])].append(i)
    for _b, idxs in groups.items():
        if len(idxs) >= 2:
            srt = sorted(idxs, key=lambda i: rows[i]['dt'])
            for j in range(0, len(srt) - 1, 2):
                a, b = srt[j], srt[j + 1]
                v1, v2 = rows[a]['tot'], rows[b]['tot']
                prn, vat = (a, b) if v1 >= v2 else (b, a)
                if _is_vat_pair(rows[prn]['tot'], rows[vat]['tot']):
                    pairs.append((prn, vat))
                    used.update([prn, vat])

    # 2) 남은 split → 시간(10분 이내) + 10:1 비율 휴리스틱
    remaining = [i for i in splits if i not in used]
    for i in remaining:
        if i in used:
            continue
        for j in remaining:
            if j == i or j in used:
                continue
            dt = abs((rows[i]['dt'] - rows[j]['dt']).total_seconds())
            if dt > 600:
                continue
            a, b = (i, j) if rows[i]['tot'] >= rows[j]['tot'] else (j, i)
            if _is_vat_pair(rows[a]['tot'], rows[b]['tot']):
                pairs.append((a, b))
                used.update([a, b])
                break

    # ── invoice 리스트 구성 ──────────────────────────────────
    invoices = []
    for i, row in enumerate(rows):
        if row['sup'] is None:
            continue
        invoices.append({
            'dt': row['dt'], 'name': row['name'],
            'sup': row['sup'], 'tax': row['tax'], 'tot': row['tot'],
            'issued': row['issued'],
            'src_no': str(row['no']) if row['no'] is not None else '',
        })
    for prn, vat in pairs:
        pr, vt = rows[prn], rows[vat]
        invoices.append({
            'dt': pr['dt'], 'name': pr['name'],
            'sup': pr['tot'], 'tax': vt['tot'], 'tot': pr['tot'] + vt['tot'],
            'issued': pr['issued'] or vt['issued'],
            'src_no': f"{pr['no']},{vt['no']}" if pr['no'] is not None else '',
        })
    excluded = []
    for i in splits:
        if i in used:
            continue
        excluded.append({
            'dt': rows[i]['dt'], 'name': rows[i]['name'],
            'tot': rows[i]['tot'], 'issued': rows[i]['issued'],
            'src_no': str(rows[i]['no']) if rows[i]['no'] is not None else '',
        })
    invoices.sort(key=lambda x: x['dt'])

    if dry_run:
        return {'invoices': len(invoices), 'pairs': len(pairs),
                'excluded': len(excluded), 'preview': invoices[:5]}

    file_name = file_name or os.path.basename(path)
    created, dup = 0, 0
    for inv in invoices:
        if inv['src_no'] and session.query(Transaction).filter_by(
                source_file=file_name, source_no=inv['src_no']).first():
            dup += 1
            continue
        cid, status, note = matcher.match(inv['name'])
        t = Transaction(
            deposit_dt=inv['dt'], sender_raw=inv['name'],
            supply_amount=inv['sup'], tax_amount=inv['tax'], total_amount=inv['tot'],
            customer_id=cid, match_status=status, match_note=note,
            is_issued=inv['issued'],
            issued_at=(inv['dt'] if inv['issued'] else None),
            source_file=file_name, source_no=inv['src_no'],
        )
        session.add(t)
        created += 1
    for ex in excluded:
        if ex['src_no'] and session.query(Transaction).filter_by(
                source_file=file_name, source_no=ex['src_no']).first():
            continue
        t = Transaction(
            deposit_dt=ex['dt'], sender_raw=ex['name'],
            supply_amount=0, tax_amount=0, total_amount=ex['tot'],
            customer_id=None, match_status='unmatched', match_note='',
            is_excluded=True,
            exclude_reason=('이미 발행 (홈택스에서 직접 발행함)' if ex['issued']
                            else '부가세 분리행 페어 실패 또는 비매출(국고환급 등)'),
            # '이미 발행'은 끝난 일이라 바로 확인 처리. 페어 실패/비매출만
            # 미확인으로 남겨서 '제외: 확인필요' 목록에 뜨게 한다.
            excl_reviewed=bool(ex['issued']),
            source_file=file_name, source_no=ex['src_no'],
        )
        session.add(t)
    session.commit()
    return {'imported': created, 'duplicate_skipped': dup,
            'pairs': len(pairs), 'excluded': len(excluded)}
