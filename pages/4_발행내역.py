"""발행내역 / 제외건 조회.

탭 1) ✅ 발행됨 — is_issued=True 트랜잭션 (필터/엑셀 다운로드)
탭 2) ⛔ 제외건 — is_excluded=True 트랜잭션 (사유 표시 + 복원 가능)
"""
import datetime
import io

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from sqlalchemy import or_

from core.db import get_session
from core.models import Customer, Transaction


def _build_history_xlsx(txs: list[Transaction]) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = '발행내역'
    headers = ['입금일시', '거래처', '사업자번호', '대표자',
               '입금명', '품목', '공급가액', '세액', '합계',
               '발행일', '배치파일']
    ws.append(headers)
    fill = PatternFill('solid', fgColor='D9E1F2')
    bold = Font(bold=True)
    for c in range(1, len(headers) + 1):
        ws.cell(row=1, column=c).fill = fill
        ws.cell(row=1, column=c).font = bold

    for t in txs:
        c = t.customer
        ws.append([
            t.deposit_dt.strftime('%Y-%m-%d %H:%M'),
            c.name if c else '',
            c.biz_no if c else '',
            (c.rep_name if c else '') or '',
            t.sender_raw,
            (c.default_item if c else '') or '원단',
            t.supply_amount, t.tax_amount, t.total_amount,
            t.issued_at.strftime('%Y-%m-%d %H:%M') if t.issued_at else '',
            t.batch.file_name if t.batch else '',
        ])

    sup = sum(t.supply_amount for t in txs)
    tax = sum(t.tax_amount for t in txs)
    tot = sum(t.total_amount for t in txs)
    ws.append(['', '', '', '', '', '합계', sup, tax, tot, '', ''])
    last = ws.max_row
    sum_fill = PatternFill('solid', fgColor='FFE699')
    for c in range(1, len(headers) + 1):
        ws.cell(row=last, column=c).fill = sum_fill
        ws.cell(row=last, column=c).font = bold

    widths = [16, 24, 14, 10, 22, 10, 14, 12, 14, 16, 30]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w
    ws.freeze_panes = 'A2'

    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


def _build_excluded_xlsx(txs: list[Transaction]) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = '제외건'
    headers = ['입금일시', '입금명', '공급가액', '세액', '합계',
               '거래처(있다면)', '사업자번호', '사유', '원본행']
    ws.append(headers)
    fill = PatternFill('solid', fgColor='F4CCCC')
    bold = Font(bold=True)
    for c in range(1, len(headers) + 1):
        ws.cell(row=1, column=c).fill = fill
        ws.cell(row=1, column=c).font = bold

    for t in txs:
        c = t.customer
        ws.append([
            t.deposit_dt.strftime('%Y-%m-%d %H:%M'),
            t.sender_raw,
            t.supply_amount or '', t.tax_amount or '', t.total_amount,
            c.name if c else '',
            c.biz_no if c else '',
            t.exclude_reason or '',
            t.source_no or '',
        ])
    widths = [16, 24, 14, 12, 14, 22, 14, 28, 10]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w
    ws.freeze_panes = 'A2'

    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


st.set_page_config(page_title='발행내역 / 제외건', page_icon='📜', layout='wide')
st.title('📜 발행내역 / 제외건')

s = get_session()
try:
    tab_issued, tab_excluded = st.tabs(['✅ 발행됨', '⛔ 제외건'])

    # ══════════════════════════════════════════════════════════
    # 탭 1: 발행됨
    # ══════════════════════════════════════════════════════════
    with tab_issued:
        base_q = s.query(Transaction).filter_by(is_issued=True)
        if base_q.count() == 0:
            st.info('아직 발행된 내역이 없습니다.')
        else:
            fc1, fc2, fc3 = st.columns(3)
            date_from = fc1.date_input('시작일 (입금일)', value=None, key='hf')
            date_to = fc2.date_input('종료일 (입금일)', value=None, key='ht')
            search = fc3.text_input('검색 (거래처 / 사업자번호 / 입금명)',
                                    key='hsearch')

            q = base_q
            if date_from:
                q = q.filter(Transaction.deposit_dt >=
                             datetime.datetime.combine(date_from, datetime.time.min))
            if date_to:
                q = q.filter(Transaction.deposit_dt <=
                             datetime.datetime.combine(date_to, datetime.time.max))
            if search.strip():
                like = f'%{search.strip()}%'
                q = q.outerjoin(Customer, Transaction.customer_id == Customer.id) \
                     .filter(or_(Customer.name.like(like),
                                 Customer.biz_no.like(like),
                                 Transaction.sender_raw.like(like)))
            txs = q.order_by(Transaction.deposit_dt.desc()).all()

            sup = sum(t.supply_amount for t in txs)
            tax = sum(t.tax_amount for t in txs)
            tot = sum(t.total_amount for t in txs)
            distinct_cust = len({t.customer_id for t in txs if t.customer_id})
            st.markdown(
                f"<div style='font-size:0.9em; line-height:1.8; padding:6px 10px; "
                f"background:#f6f7fa; border-radius:6px;'>"
                f"<b>건수</b> {len(txs):,} &nbsp;·&nbsp; "
                f"<b>거래처</b> {distinct_cust:,} &nbsp;·&nbsp; "
                f"<b>공급가액 합</b> {sup:,}원 &nbsp;·&nbsp; "
                f"<b>세액 합</b> {tax:,}원 &nbsp;·&nbsp; "
                f"<b>합계</b> {tot:,}원"
                f"</div>", unsafe_allow_html=True)

            if txs:
                ts = datetime.datetime.now().strftime('%Y%m%d_%H%M')
                st.download_button(
                    '⬇ 현재 필터 결과 엑셀 다운로드',
                    data=_build_history_xlsx(txs),
                    file_name=f'발행내역_{ts}.xlsx',
                    mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                    key='dl_hist')

            st.divider()
            rows = [{
                '입금일시': t.deposit_dt.strftime('%Y-%m-%d %H:%M'),
                '거래처': t.customer.name if t.customer else '',
                '사업자번호': t.customer.biz_no if t.customer else '',
                '입금명': t.sender_raw,
                '공급가액': t.supply_amount,
                '세액': t.tax_amount,
                '합계': t.total_amount,
                '발행일': t.issued_at.strftime('%Y-%m-%d %H:%M') if t.issued_at else '',
                '배치': t.batch.file_name if t.batch else '',
            } for t in txs]
            st.dataframe(pd.DataFrame(rows), use_container_width=True,
                         hide_index=True, height=600)

    # ══════════════════════════════════════════════════════════
    # 탭 2: 제외건
    # ══════════════════════════════════════════════════════════
    with tab_excluded:
        ex_q = s.query(Transaction).filter_by(is_excluded=True)
        if ex_q.count() == 0:
            st.info('제외 처리된 건이 없습니다.')
        else:
            fc1, fc2 = st.columns([2, 3])
            ex_search = fc1.text_input('검색 (입금명 / 사유 / 거래처)', key='ex_s')

            q = ex_q
            if ex_search.strip():
                like = f'%{ex_search.strip()}%'
                q = q.outerjoin(Customer, Transaction.customer_id == Customer.id) \
                     .filter(or_(Transaction.sender_raw.like(like),
                                 Transaction.exclude_reason.like(like),
                                 Customer.name.like(like)))
            ex_txs = q.order_by(Transaction.deposit_dt.desc()).all()

            ex_tot = sum(t.total_amount for t in ex_txs)
            st.markdown(
                f"<div style='font-size:0.9em; line-height:1.8; padding:6px 10px; "
                f"background:#fdecea; border-radius:6px;'>"
                f"<b>제외 건수</b> {len(ex_txs):,} &nbsp;·&nbsp; "
                f"<b>제외 합계</b> {ex_tot:,}원"
                f"</div>", unsafe_allow_html=True)

            if ex_txs:
                ts = datetime.datetime.now().strftime('%Y%m%d_%H%M')
                st.download_button(
                    '⬇ 제외건 엑셀 다운로드',
                    data=_build_excluded_xlsx(ex_txs),
                    file_name=f'제외건_{ts}.xlsx',
                    mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                    key='dl_ex')

            st.divider()
            ex_rows = [{
                '입금일시': t.deposit_dt.strftime('%Y-%m-%d %H:%M'),
                '입금명': t.sender_raw,
                '공급가액': t.supply_amount or '',
                '세액': t.tax_amount or '',
                '합계': t.total_amount,
                '거래처': t.customer.name if t.customer else '',
                '사유': t.exclude_reason or '',
                '원본행': t.source_no or '',
            } for t in ex_txs]
            st.dataframe(pd.DataFrame(ex_rows), use_container_width=True,
                         hide_index=True, height=500)

            # ── 복원 (제외 해제) ────────────────────────────
            st.divider()
            st.subheader('🔄 복원 (제외 해제)')
            st.caption('실수로 제외 처리했거나 발행 대상으로 되돌리고 싶을 때.')
            restore_opts = ['(선택 안함)'] + [
                f'#{t.id} · {t.deposit_dt.strftime("%m-%d %H:%M")} · '
                f'{t.sender_raw} · {t.total_amount:,}원 · {t.exclude_reason or "-"}'
                for t in ex_txs]
            pick = st.selectbox('복원할 트랜잭션', restore_opts,
                                key='ex_restore_pick')
            if pick != '(선택 안함)':
                tx_id = int(pick.split('·')[0].strip().lstrip('#'))
                if st.button('🔄 제외 해제하여 발행 대기로 복귀',
                             type='primary', key=f'restore_{tx_id}'):
                    t = s.query(Transaction).get(tx_id)
                    if t:
                        t.is_excluded = False
                        t.exclude_reason = ''
                        s.commit()
                        st.success(f'#{tx_id} 복원됨 (발행 대기로 이동)')
                        st.rerun()
finally:
    s.close()
