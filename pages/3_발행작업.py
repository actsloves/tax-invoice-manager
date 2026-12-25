"""발행 작업 — 미발행 선택 + 양식 export + 발행 배치 관리.

탭 1) 📝 발행 대기   — 미발행 트랜잭션 선택 → 홈택스 양식 export (50건/파일=1배치)
탭 2) 📦 발행 배치   — export 결과를 파일(배치) 단위로 관리.
                        업로드 완료 처리 / 취소(재export 가능) / 양식 재다운로드
                        + 모든 draft 배치를 ZIP으로 일괄 다운로드
"""
import datetime
import io
import os
import zipfile
from collections import defaultdict

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from sqlalchemy import or_

from core.db import get_session
from core.exporters import (export_hometax_bulk_xlsx, export_hometax_xlsx,
                            get_supplier)
from core.models import Alias, Customer, IssuanceBatch, Transaction


def _build_pending_xlsx(txs: list[Transaction]) -> bytes:
    """발행 대기 명세 + 거래처별 요약 2시트."""
    wb = Workbook()

    # ── 시트 1: 명세 (건별) ─────────────────────────────────
    ws = wb.active
    ws.title = '발행대기 명세'
    headers = ['No', '입금일시', '거래처(상호)', '사업자번호', '대표자',
               '입금명', '품목', '공급가액', '세액', '합계']
    ws.append(headers)
    fill = PatternFill('solid', fgColor='D9E1F2')
    bold = Font(bold=True)
    for c in range(1, len(headers) + 1):
        ws.cell(row=1, column=c).fill = fill
        ws.cell(row=1, column=c).font = bold

    for i, t in enumerate(txs, start=1):
        c = t.customer
        ws.append([
            i,
            t.deposit_dt.strftime('%Y-%m-%d %H:%M'),
            c.name if c else '',
            c.biz_no if c else '',
            (c.rep_name if c else '') or '',
            t.sender_raw,
            (c.default_item if c else '') or '원단',
            t.supply_amount, t.tax_amount, t.total_amount,
        ])
    # 합계 행
    sup = sum(t.supply_amount for t in txs)
    tax = sum(t.tax_amount for t in txs)
    tot = sum(t.total_amount for t in txs)
    ws.append(['', '', '', '', '', '', '합계', sup, tax, tot])
    last = ws.max_row
    sum_fill = PatternFill('solid', fgColor='FFE699')
    for c in range(1, len(headers) + 1):
        ws.cell(row=last, column=c).fill = sum_fill
        ws.cell(row=last, column=c).font = bold

    widths = [5, 16, 24, 14, 10, 22, 10, 14, 12, 14]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w
    ws.freeze_panes = 'A2'

    # ── 시트 2: 거래처별 요약 ───────────────────────────────
    ws2 = wb.create_sheet('거래처별 요약')
    headers2 = ['거래처(상호)', '사업자번호', '대표자', '건수',
                '공급가액 합', '세액 합', '합계']
    ws2.append(headers2)
    for c in range(1, len(headers2) + 1):
        ws2.cell(row=1, column=c).fill = fill
        ws2.cell(row=1, column=c).font = bold

    grouped: dict[int, list[Transaction]] = defaultdict(list)
    for t in txs:
        if t.customer_id:
            grouped[t.customer_id].append(t)
    # 거래처명 정렬
    items = sorted(grouped.items(), key=lambda kv: kv[1][0].customer.name)
    for cid, items_ in items:
        c = items_[0].customer
        ws2.append([
            c.name, c.biz_no, c.rep_name or '',
            len(items_),
            sum(t.supply_amount for t in items_),
            sum(t.tax_amount for t in items_),
            sum(t.total_amount for t in items_),
        ])
    ws2.append(['합계', '', '', len(txs), sup, tax, tot])
    last2 = ws2.max_row
    for c in range(1, len(headers2) + 1):
        ws2.cell(row=last2, column=c).fill = sum_fill
        ws2.cell(row=last2, column=c).font = bold
    for i, w in enumerate([24, 14, 10, 6, 14, 12, 14], start=1):
        ws2.column_dimensions[ws2.cell(row=1, column=i).column_letter].width = w
    ws2.freeze_panes = 'A2'

    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()

st.set_page_config(page_title='발행 작업', page_icon='✉️', layout='wide')
st.title('✉️ 홈택스 일괄발급 양식 출력')

s = get_session()
try:
    supplier = get_supplier(s)
    if not supplier['biz_no'] or not supplier['name']:
        st.warning('공급자 정보가 비어 있습니다. ⚙️ 설정에서 먼저 입력하세요.')
        st.page_link('pages/6_설정.py', label='⚙️ 설정으로 이동')
        st.stop()

    tab_pending, tab_batches = st.tabs(['📝 발행 대기', '📦 발행 배치'])

    # ── 탭 1: 발행 대기 ────────────────────────────────────
    with tab_pending:
        with st.expander('공급자 정보 (현재 값)', expanded=False):
            st.json(supplier)

        c1, c2, c3 = st.columns(3)
        only_matched = c1.checkbox('매칭된 건만', value=True)
        date_from = c2.date_input('시작일', value=None, key='df')
        date_to = c3.date_input('종료일', value=None, key='dt')

        q = s.query(Transaction).filter(
            Transaction.is_issued.is_(False),
            Transaction.is_excluded.is_(False),
            Transaction.batch_id.is_(None))      # 이미 배치된 건 제외
        if only_matched:
            q = q.filter(Transaction.customer_id.isnot(None))
        if date_from:
            q = q.filter(Transaction.deposit_dt >=
                         datetime.datetime.combine(date_from, datetime.time.min))
        if date_to:
            q = q.filter(Transaction.deposit_dt <=
                         datetime.datetime.combine(date_to, datetime.time.max))
        txs = q.order_by(Transaction.deposit_dt).all()

        mc1, mc2 = st.columns([1, 2])
        mc1.metric('대상 트랜잭션', f'{len(txs):,}건')
        if txs:
            ts = datetime.datetime.now().strftime('%Y%m%d_%H%M')
            mc2.markdown('**📤 업체 확인용 엑셀 다운로드** — 발행 전 거래처에 보내 검수받기.')
            mc2.download_button(
                '⬇ 발행대기 명세 다운로드 (명세 + 거래처별 요약)',
                data=_build_pending_xlsx(txs),
                file_name=f'발행대기_검수용_{ts}.xlsx',
                mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

        if not txs:
            st.info('발행 대상이 없습니다.')
        else:
            # ── 전체 선택/해제 버튼 (테이블 위, 좌측) ─────
            if 'sel_default' not in st.session_state:
                st.session_state.sel_default = True
            if 'tx_editor_ver' not in st.session_state:
                st.session_state.tx_editor_ver = 0

            bc1, bc2, _ = st.columns([1, 1, 6])
            if bc1.button('☑ 전체 선택'):
                st.session_state.sel_default = True
                st.session_state.tx_editor_ver += 1
                st.rerun()
            if bc2.button('☐ 전체 해제'):
                st.session_state.sel_default = False
                st.session_state.tx_editor_ver += 1
                st.rerun()

            default_sel = st.session_state.sel_default
            rows = [{
                '선택': default_sel, 'id': t.id,
                '입금일시': t.deposit_dt.strftime('%Y-%m-%d %H:%M'),
                '보낸분/받는분': t.sender_raw,
                '거래처': t.customer.name if t.customer else '(없음)',
                '사업자번호': t.customer.biz_no if t.customer else '',
                # 작성일자: override 있으면 ★ 표시
                '작성일자': (f'★ {t.invoice_date}' if t.invoice_date
                          else t.deposit_dt.strftime('%Y-%m-%d')),
                '공급가액': t.supply_amount, '세액': t.tax_amount, '합계': t.total_amount,
                '상태': t.match_status,
            } for t in txs]
            df = pd.DataFrame(rows)
            edited = st.data_editor(
                df, use_container_width=True, hide_index=True,
                disabled=[c for c in df.columns if c != '선택'],
                column_config={
                    '선택': st.column_config.CheckboxColumn(required=True),
                    '작성일자': st.column_config.TextColumn(
                        help='★ 표시는 override된 작성일자. 기본은 입금일.'),
                },
                # 버전 넣어 전체선택/해제 시 위젯 강제 리셋
                key=f'tx_editor_{st.session_state.tx_editor_ver}')
            selected_ids = edited.loc[edited['선택'], 'id'].tolist()
            st.caption(f'선택됨: {len(selected_ids)}건  ·  '
                       '✏️ 기본 작성일자는 입금일자. ★ 표시는 수동 변경된 건.')

            # ── 작성일자 일괄 변경 ───────────────────────
            with st.expander('📅 선택한 건의 작성일자 일괄 변경', expanded=False):
                st.caption(
                    '세금계산서 **작성일자(B열)**를 트랜잭션별로 저장합니다. '
                    '비워두면 입금일자가 자동 사용됩니다.\n\n'
                    '💡 예: 5월 입금 전부 선택 → `2026-05-31`로 일괄 설정 → '
                    '월말 작성일자로 통일.')
                dc1, dc2, dc3 = st.columns([2, 1, 1])
                new_inv_date = dc1.date_input(
                    '새 작성일자', value=None, key='new_inv_date',
                    help='이 날짜로 선택된 모든 트랜잭션의 작성일자가 변경됩니다.')
                if dc2.button(f'✅ 적용 ({len(selected_ids)}건)',
                              disabled=not (selected_ids and new_inv_date),
                              key='apply_inv_date'):
                    n = 0
                    for tid in selected_ids:
                        t = s.query(Transaction).get(tid)
                        if t:
                            t.invoice_date = new_inv_date
                            n += 1
                    s.commit()
                    st.success(f'{n}건 작성일자 → {new_inv_date} 로 변경됨')
                    st.rerun()
                if dc3.button(f'↩ 복원 (입금일로)',
                              disabled=not selected_ids,
                              key='reset_inv_date'):
                    n = 0
                    for tid in selected_ids:
                        t = s.query(Transaction).get(tid)
                        if t and t.invoice_date is not None:
                            t.invoice_date = None
                            n += 1
                    s.commit()
                    st.success(f'{n}건 작성일자 입금일로 복원됨')
                    st.rerun()

            mode = st.radio(
                '발행 모드',
                ['📄 일반 (1~100건 화면, 50건/파일)',
                 '📦 대량 (101~1000건 화면, 1파일·02:00~21:00 신청)'],
                horizontal=False, key='export_mode',
                help='대량 모드는 공급자 정보가 빠진 다른 양식을 씁니다. '
                     '홈택스 일괄발급신청 화면(02:00~21:00 가능)에서 사용.')
            cc1, cc2 = st.columns([2, 1])
            out_dir = cc1.text_input('출력 폴더',
                                     value='output')
            is_bulk = mode.startswith('📦')
            btn_label = ('📤 대량 양식 생성 (1파일 최대 1000건)' if is_bulk
                         else '📤 홈택스 양식 생성 (50건/파일=1배치)')
            if cc2.button(btn_label, type='primary',
                          disabled=not selected_ids):
                with st.spinner('생성 중...'):
                    if is_bulk:
                        files, batches, skipped = export_hometax_bulk_xlsx(
                            s, selected_ids, out_dir)
                    else:
                        files, batches, skipped = export_hometax_xlsx(
                            s, selected_ids, out_dir)
                st.success(f'{len(files)}개 파일 / {len(batches)}개 배치 생성. '
                           f'제외 {len(skipped)}건')
                st.info('파일은 ⬇ "📦 발행 배치" 탭에서 다운로드 + 발행완료 처리하세요.')

            # ── 선택한 건 발행 제외 처리 (홈택스 직접발행 등) ─
            st.divider()
            with st.expander('⛔ 선택한 건 발행 제외 처리', expanded=False):
                st.caption(
                    '홈택스에서 이미 직접 발행했거나 비매출인 입금을 발행 대기에서 빼냅니다.\n\n'
                    '💡 이 제외는 **선택된 트랜잭션 각각에만** 적용되며, '
                    '같은 입금자명이 다음에 들어와도 자동 제외되지 않습니다.')
                bex_cat = st.selectbox(
                    '제외 사유 카테고리',
                    ['이미 발행 (홈택스에서 직접 발행함)',
                     '비매출 (입금이지만 매출 아님)',
                     '환불/오입금',
                     '기타'],
                    key='bex_cat')
                bex_detail = st.text_input('세부 사유 (옵션)',
                                            key='bex_detail',
                                            placeholder='예: 5/30 홈택스에서 직접 발행')
                if st.button(
                        f'⛔ 선택한 {len(selected_ids)}건 제외 처리',
                        disabled=not selected_ids, key='bulk_excl'):
                    reason = bex_cat
                    if bex_detail.strip():
                        reason = f'{bex_cat} — {bex_detail.strip()}'
                    excluded = 0
                    for tid in selected_ids:
                        t = s.query(Transaction).get(tid)
                        if t:
                            t.is_excluded = True
                            t.exclude_reason = reason
                            t.excl_reviewed = True   # 직접 누른 제외 = 이미 본 것
                            excluded += 1
                    s.commit()
                    st.success(f'{excluded}건 제외 처리됨 '
                               f'(📜 발행내역/제외건 탭에서 확인·복원 가능)')
                    st.rerun()

            # ── 매칭 수정 ──────────────────────────────────
            st.divider()
            st.subheader('📝 매칭 수정')
            st.caption('이미 매칭된 트랜잭션의 거래처를 다른 곳으로 바꾸거나 매칭을 해제할 수 있습니다.')

            options = ['(선택 안함)'] + [
                f'#{t.id} · {t.deposit_dt.strftime("%m-%d %H:%M")} · '
                f'{t.sender_raw} → '
                f'{t.customer.name if t.customer else "(미매칭)"}'
                for t in txs]
            pick = st.selectbox('수정할 트랜잭션 (타이핑으로 검색 가능)', options,
                                key='edit_pick')

            if pick != '(선택 안함)':
                tx_id = int(pick.split('·')[0].strip().lstrip('#'))
                t = next(x for x in txs if x.id == tx_id)

                ic1, ic2 = st.columns([2, 1])
                ic1.write(
                    f"**입금명** {t.sender_raw}  ·  "
                    f"**금액** 공급 {t.supply_amount:,} / "
                    f"세액 {t.tax_amount:,} / 합계 {t.total_amount:,}")
                if t.customer:
                    ic2.info(
                        f'현재: **{t.customer.name}** ({t.customer.biz_no}) '
                        f'— {t.customer.rep_name or "-"}')
                else:
                    ic2.warning('현재 미매칭')

                default_q = t.sender_raw.split('(')[0].strip()
                search = st.text_input('새 거래처 검색 (상호 / 사업자번호 / 대표자)',
                                       value=default_q, key=f'esrch_{tx_id}')
                candidates: list[Customer] = []
                if search.strip():
                    like = f'%{search.strip()}%'
                    candidates = s.query(Customer).filter(
                        Customer.is_closed.is_(False),
                        or_(Customer.name.like(like),
                            Customer.biz_no.like(like),
                            Customer.rep_name.like(like))).order_by(
                            Customer.name).limit(30).all()

                if candidates:
                    opts = [f'{c.name} ({c.biz_no}) — {c.rep_name or "-"}'
                            for c in candidates]
                    picked = st.radio('후보 (상위 30개)', opts, key=f'epick_{tx_id}')
                    new_cust = candidates[opts.index(picked)]
                    overwrite_alias = st.checkbox(
                        '입금명을 이 거래처의 별칭으로 등록 '
                        '(기존 별칭이 다른 거래처를 가리키면 덮어씀)',
                        value=True, key=f'ealias_{tx_id}')

                    bc1, bc2 = st.columns(2)
                    if bc1.button('🔗 거래처 변경 적용', type='primary',
                                  key=f'eapply_{tx_id}'):
                        t.customer_id = new_cust.id
                        t.match_status = 'exact'
                        t.match_note = '수동 수정'
                        if overwrite_alias and t.sender_raw:
                            existing = s.query(Alias).filter_by(
                                alias=t.sender_raw).first()
                            if existing and existing.customer_id != new_cust.id:
                                s.delete(existing)
                                s.flush()
                            if not s.query(Alias).filter_by(
                                    alias=t.sender_raw).first():
                                s.add(Alias(customer_id=new_cust.id,
                                            alias=t.sender_raw, source='manual'))
                        s.commit()
                        st.success(f'#{tx_id} → {new_cust.name}')
                        st.rerun()
                else:
                    st.caption('검색어를 입력하세요. (결과 없음 / 최대 30개)')

                if t.customer:
                    if st.button('🔓 매칭 해제 (미매칭으로 되돌리기)',
                                 key=f'eunmatch_{tx_id}'):
                        t.customer_id = None
                        t.match_status = 'unmatched'
                        t.match_note = '수동 해제'
                        s.commit()
                        st.success(f'#{tx_id} 매칭 해제됨')
                        st.rerun()

    # ── 탭 2: 발행 배치 관리 ───────────────────────────────
    with tab_batches:
        st.caption('파일(배치) 단위로 발행 완료를 추적합니다. '
                   '홈택스에 업로드 후 "✅ 업로드 완료" 클릭 → 50건 한꺼번에 발행됨 처리.')

        # ── 미발행 배치 ZIP 일괄 다운로드 ─────────────────
        out_dir = 'output'
        draft_batches = s.query(IssuanceBatch).filter_by(status='draft') \
            .order_by(IssuanceBatch.exported_at).all()
        draft_existing = [b for b in draft_batches
                          if os.path.exists(os.path.join(out_dir, b.file_name))]
        if draft_existing:
            zbio = io.BytesIO()
            with zipfile.ZipFile(zbio, 'w', zipfile.ZIP_DEFLATED) as zf:
                for b in draft_existing:
                    p = os.path.join(out_dir, b.file_name)
                    zf.write(p, b.file_name)
            ts = datetime.datetime.now().strftime('%Y%m%d_%H%M')
            zip_name = f'홈택스_미발행_일괄_{ts}.zip'
            st.download_button(
                f'📦 미발행 배치 {len(draft_existing)}개 ZIP으로 일괄 다운로드',
                data=zbio.getvalue(),
                file_name=zip_name,
                mime='application/zip',
                use_container_width=True)

        status_filter = st.radio('상태', ['전체', '대기(draft)', '완료(uploaded)'],
                                 horizontal=True)
        bq = s.query(IssuanceBatch)
        if status_filter == '대기(draft)':
            bq = bq.filter_by(status='draft')
        elif status_filter == '완료(uploaded)':
            bq = bq.filter_by(status='uploaded')
        batches = bq.order_by(IssuanceBatch.exported_at.desc()).all()
        st.caption(f'{len(batches)}개 배치')

        for b in batches:
            sup_sum = sum(t.supply_amount for t in b.transactions)
            tax_sum = sum(t.tax_amount for t in b.transactions)
            tot_sum = sum(t.total_amount for t in b.transactions)
            status_icon = '✅' if b.status == 'uploaded' else '📝'

            with st.expander(
                    f'{status_icon} #{b.id}  {b.file_name}  '
                    f'({b.count}건, 합계 {tot_sum:,}원, '
                    f'{b.exported_at.strftime("%m-%d %H:%M")})'):
                st.markdown(
                    f'- 상태: **{b.status}**'
                    f'{" — 업로드 " + b.uploaded_at.strftime("%Y-%m-%d %H:%M") if b.uploaded_at else ""}\n'
                    f'- 공급가액 합 {sup_sum:,} / 세액 합 {tax_sum:,} / 합계 {tot_sum:,}')

                # 트랜잭션 목록 (간략)
                trs = [{
                    '일시': t.deposit_dt.strftime('%m-%d %H:%M'),
                    '보낸분/받는분': t.sender_raw,
                    '거래처': t.customer.name if t.customer else '',
                    '합계': t.total_amount,
                    '발행': '✅' if t.is_issued else '',
                } for t in sorted(b.transactions, key=lambda x: x.deposit_dt)]
                st.dataframe(pd.DataFrame(trs), hide_index=True,
                             use_container_width=True)

                # 다운로드
                out_dir = 'output'
                fpath = os.path.join(out_dir, b.file_name)
                ac1, ac2, ac3 = st.columns([1, 1, 1])
                if os.path.exists(fpath):
                    with open(fpath, 'rb') as f:
                        ac1.download_button(
                            f'⬇ {b.file_name}', data=f.read(),
                            file_name=b.file_name,
                            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                            key=f'dl_{b.id}')
                else:
                    ac1.caption(f'파일 없음: {fpath}')

                if b.status == 'draft':
                    if ac2.button('✅ 업로드 완료 (모두 발행됨 처리)',
                                  key=f'up_{b.id}', type='primary'):
                        now = datetime.datetime.now()
                        b.status = 'uploaded'
                        b.uploaded_at = now
                        for t in b.transactions:
                            t.is_issued = True
                            t.issued_at = now
                        s.commit()
                        st.success('업로드 완료 처리됨')
                        st.rerun()
                    if ac3.button('🗑 배치 취소 (트랜잭션 재export 가능)',
                                  key=f'cancel_{b.id}'):
                        for t in b.transactions:
                            t.batch_id = None
                        s.delete(b)
                        s.commit()
                        st.success('배치 취소됨. 트랜잭션은 발행 대기로 돌아갑니다.')
                        st.rerun()
                else:
                    if ac2.button('↩ 업로드 완료 취소', key=f'undo_{b.id}'):
                        b.status = 'draft'
                        b.uploaded_at = None
                        for t in b.transactions:
                            t.is_issued = False
                            t.issued_at = None
                        s.commit()
                        st.success('취소됨 (발행됨 해제)')
                        st.rerun()
finally:
    s.close()
