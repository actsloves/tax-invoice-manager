"""거래처 검색/편집 + 별칭 관리 + 엑셀 일괄 업로드."""
import os
import tempfile

import pandas as pd
import streamlit as st
from sqlalchemy import or_

from core.db import get_session
from core.importers import (upsert_customers_from_excel,
                             upsert_customers_from_hometax_invoices)
from core.models import Alias, Customer, Transaction

st.set_page_config(page_title='거래처 관리', page_icon='🏢', layout='wide')
st.title('🏢 거래처 관리')

s = get_session()
try:
    # ── 엑셀 일괄 업로드 (세무사랑 거래처 엑셀 등) ─────────
    with st.expander('📥 엑셀 일괄 업로드 (세무사랑 거래처 엑셀)', expanded=False):
        st.markdown(
            '세무사랑에서 받은 거래처등록 엑셀(.xls/.xlsx)을 업로드하면 '
            '**사업자번호 기준**으로 처리합니다.\n\n'
            '- **기존 사업자번호**: 빈 값이 아닌 필드만 덮어씀 (예: 이메일·주소 변경분 반영, '
            '기존 값을 빈 새값으로 지우지 않음)\n'
            '- **신규 사업자번호**: 새 거래처로 등록 + 거래처명을 별칭(alias)으로 자동 추가\n'
            '- 사업자번호 자체는 ID로 절대 변경되지 않음 (다른 번호 = 다른 업체)')
        up = st.file_uploader('파일 선택', type=['xls', 'xlsx'], key='cust_upload')
        if up is not None:
            suffix = '.' + up.name.rsplit('.', 1)[-1]
            with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tf:
                tf.write(up.getbuffer())
                tmp_path = tf.name

            if st.button('🔄 업로드 및 업데이트', type='primary',
                         key='cust_upload_btn'):
                try:
                    with st.spinner('처리 중...'):
                        result = upsert_customers_from_excel(s, tmp_path)
                    st.success(
                        f"처리 완료 — 신규 **{result['created']}건** / "
                        f"업데이트 **{result['updated']}건** / "
                        f"변경 없음 **{result['unchanged']}건**")
                    if result['changes']:
                        st.subheader(f"📝 변경 내역 ({len(result['changes'])}건)")
                        for ch in result['changes'][:100]:
                            with st.container(border=True):
                                st.markdown(f"**{ch['name']}** · `{ch['biz_no']}`")
                                for line in ch['changes']:
                                    st.caption(f'• {line}')
                        if len(result['changes']) > 100:
                            st.caption(
                                f"… 외 {len(result['changes']) - 100}건 추가 변경됨 (모두 적용 완료)")
                finally:
                    try:
                        os.unlink(tmp_path)
                    except OSError:
                        pass

    # ── 홈택스 매출 세금계산서 목록 업로드 ─────────────────
    with st.expander('📥 홈택스 매출 세금계산서 목록 업로드 '
                     '(국세청이 source of truth)', expanded=False):
        st.markdown(
            '홈택스에서 다운받은 **매출 전자세금계산서 목록(.xls)**을 '
            '업로드하면 공급받는자(=거래처) 정보를 추출하여 처리합니다.\n\n'
            '- **신규 사업자번호**: 새 거래처로 등록 + 별칭 자동 추가\n'
            '- **기존 사업자번호**: 차이 나는 필드는 **국세청 값으로 덮어씀** '
            '(국세청에 등록된 정보가 가장 정확하다는 전제)\n'
            '- 같은 사업자번호에 invoice가 여러 건이면 **가장 최근 작성일자** 기준\n'
            '- 영향 필드: 상호 / 대표자 / 주소 / 이메일1 / 이메일2 '
            '(업태·종목은 목록에 없어 변경 없음)\n'
            '- ⚠️ 빈 값으로 기존 데이터를 지우지는 않습니다.')
        up2 = st.file_uploader('파일 선택 (.xls/.xlsx)',
                               type=['xls', 'xlsx'], key='ht_upload')
        if up2 is not None:
            suffix = '.' + up2.name.rsplit('.', 1)[-1]
            with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tf:
                tf.write(up2.getbuffer())
                tmp_path = tf.name
            if st.button('🔄 업로드 및 업데이트', type='primary',
                         key='ht_upload_btn'):
                try:
                    with st.spinner('처리 중...'):
                        result = upsert_customers_from_hometax_invoices(
                            s, tmp_path)
                    st.success(
                        f"처리 완료 — 고유 공급받는자 **{result['total_unique_biz']}건** · "
                        f"신규 **{result['created']}** / "
                        f"업데이트 **{result['updated']}** / "
                        f"변경 없음 **{result['unchanged']}**")
                    if result['changes']:
                        st.subheader(f"📝 변경 내역 ({len(result['changes'])}건)")
                        for ch in result['changes'][:100]:
                            with st.container(border=True):
                                st.markdown(f"**{ch['name']}** · `{ch['biz_no']}`")
                                for line in ch['changes']:
                                    st.caption(f'• {line}')
                        if len(result['changes']) > 100:
                            st.caption(
                                f"… 외 {len(result['changes']) - 100}건 추가 변경됨 (모두 적용 완료)")
                finally:
                    try:
                        os.unlink(tmp_path)
                    except OSError:
                        pass

    # ── 신규 거래처 등록 ─────────────────────────────────
    with st.expander('➕ 신규 거래처 등록', expanded=False):
        st.caption('사업자번호가 DB에 없는 새 거래처를 직접 등록합니다. '
                   '거래처명은 자동으로 별칭(alias)에 등록되어 다음 매칭에 사용됩니다.')
        with st.form('new_customer_form', clear_on_submit=True):
            na, nb = st.columns(2)
            with na:
                n_biz = st.text_input('사업자번호 (10자리, "-" 없이) *')
                n_name = st.text_input('상호 *')
                n_rep = st.text_input('대표자')
                n_di = st.text_input('기본 품목', value='원단')
            with nb:
                n_bt = st.text_input('업태')
                n_bi = st.text_input('종목')
                n_e1 = st.text_input('이메일1')
                n_e2 = st.text_input('이메일2 (옵션)')
            n_addr = st.text_input('주소')
            n_memo = st.text_area('메모', height=60)

            if st.form_submit_button('➕ 등록', type='primary'):
                biz = ''.join(ch for ch in n_biz if ch.isdigit())
                nm = n_name.strip()
                if len(biz) != 10:
                    st.error('사업자번호는 숫자 10자리여야 합니다.')
                elif not nm:
                    st.error('상호는 필수입니다.')
                elif s.query(Customer).filter_by(biz_no=biz).first():
                    exist = s.query(Customer).filter_by(biz_no=biz).first()
                    st.error(f'이미 등록된 사업자번호({biz}) — 기존 상호: '
                             f'{exist.name}. 편집으로 변경하세요.')
                else:
                    nc = Customer(
                        biz_no=biz, name=nm,
                        rep_name=n_rep.strip(),
                        address=n_addr.strip(),
                        biz_type=n_bt.strip(),
                        biz_item=n_bi.strip(),
                        email1=n_e1.strip(),
                        email2=n_e2.strip(),
                        default_item=n_di.strip() or '원단',
                        memo=n_memo)
                    s.add(nc); s.flush()
                    # 상호를 alias로. 이미 있으면 새 거래처로 재할당
                    # (폐업 등으로 아이들 상태의 alias 재활용)
                    existing = s.query(Alias).filter_by(alias=nm).first()
                    if existing:
                        existing.customer_id = nc.id
                        existing.source = 'seed'
                    else:
                        s.add(Alias(customer_id=nc.id, alias=nm, source='seed'))
                    s.commit()
                    st.success(f'✅ **{nm}** ({biz}) 등록 완료')
                    st.rerun()

    # ── 검색 / 편집 ────────────────────────────────────────
    c1, c2, c3 = st.columns([3, 1, 1])
    q = c1.text_input('검색 (상호 / 사업자번호 / 대표자)', '')
    only_incomplete = c2.checkbox('정보 미완성만', value=False)
    show_closed = c3.checkbox('폐업 포함', value=False,
                              help='기본은 폐업 거래처를 숨깁니다.')

    qs = s.query(Customer)
    if not show_closed:
        qs = qs.filter(Customer.is_closed.is_(False))
    if q:
        like = f'%{q}%'
        qs = qs.filter(or_(
            Customer.name.like(like),
            Customer.biz_no.like(like),
            Customer.rep_name.like(like)))
    if only_incomplete:
        qs = qs.filter((Customer.address == '')
                       | (Customer.biz_type == '')
                       | (Customer.biz_item == ''))
    customers = qs.order_by(Customer.name).limit(300).all()
    closed_total = s.query(Customer).filter_by(is_closed=True).count()
    st.caption(f'표시: {len(customers)}건 (최대 300)  ·  '
               f'전체 폐업: {closed_total}건')

    # ── 거래처 테이블 (행 클릭 → 편집) ─────────────────────
    if not customers:
        st.info('조건에 맞는 거래처가 없습니다.')
        st.stop()

    def _missing(c: Customer) -> str:
        m = []
        if not c.address: m.append('주소')
        if not c.biz_type: m.append('업태')
        if not c.biz_item: m.append('종목')
        if not c.rep_name: m.append('대표자')
        if not c.email1: m.append('이메일')
        return ' / '.join(m) if m else '✅'

    table_rows = [{
        '상호': ('⛔ ' if c.is_closed else '') + c.name,
        '사업자번호': c.biz_no,
        '대표자': c.rep_name or '',
        '주소': c.address or '',
        '업태': c.biz_type or '',
        '종목': c.biz_item or '',
        '이메일1': c.email1 or '',
        '미완성': _missing(c),
    } for c in customers]
    df = pd.DataFrame(table_rows)
    st.caption('행을 클릭하면 아래에 편집 폼이 나옵니다. '
               '`미완성` 컬럼으로 정보 부족한 거래처를 빠르게 찾을 수 있어요.')
    event = st.dataframe(
        df, use_container_width=True, hide_index=True,
        selection_mode='single-row', on_select='rerun',
        height=420,
        column_config={
            '상호': st.column_config.TextColumn(width='medium'),
            '사업자번호': st.column_config.TextColumn(width='small'),
            '대표자': st.column_config.TextColumn(width='small'),
            '주소': st.column_config.TextColumn(width='large'),
            '업태': st.column_config.TextColumn(width='small'),
            '종목': st.column_config.TextColumn(width='small'),
            '이메일1': st.column_config.TextColumn(width='medium'),
            '미완성': st.column_config.TextColumn(width='medium'),
        },
        key='cust_table',
    )

    selected_rows = event.selection.rows if event else []
    if not selected_rows:
        st.caption('👆 편집하려면 위 테이블에서 행을 클릭하세요.')
        st.stop()

    cust = customers[selected_rows[0]]
    st.divider()
    st.subheader(f'✏️ 편집 — {cust.name}')

    if cust.is_closed:
        st.warning('⛔ **폐업 거래처** — 매칭에서 제외되어 있습니다. '
                   '체크 해제하면 다시 매칭 대상이 됩니다.')

    with st.form(f'edit_{cust.id}'):
        cc1, cc2 = st.columns(2)
        with cc1:
            name = st.text_input('상호 *', cust.name)
            rep = st.text_input('대표자', cust.rep_name or '')
            biz_no = st.text_input('사업자번호 (10자리, 수정시 신중)', cust.biz_no)
            di = st.text_input('기본 품목', cust.default_item or '원단')
        with cc2:
            bt = st.text_input('업태', cust.biz_type or '')
            bi = st.text_input('종목', cust.biz_item or '')
            e1 = st.text_input('이메일1', cust.email1 or '')
            e2 = st.text_input('이메일2 (옵션)', cust.email2 or '')
        addr = st.text_input('주소', cust.address or '')
        is_closed = st.checkbox(
            '⛔ 폐업 (매칭 제외)', value=cust.is_closed,
            help='체크하면 이 거래처는 자동 매칭에서 완전히 빠집니다. '
                 '이미 매칭된 트랜잭션은 영향받지 않음.')
        memo = st.text_area('메모', cust.memo or '', height=80)

        if st.form_submit_button('💾 저장', type='primary'):
            cust.name = name.strip()
            cust.rep_name = rep.strip()
            new_biz = ''.join(ch for ch in biz_no if ch.isdigit())
            if len(new_biz) != 10:
                st.error('사업자번호는 숫자 10자리여야 합니다.')
            else:
                cust.biz_no = new_biz
                cust.default_item = di.strip() or '원단'
                cust.biz_type = bt.strip()
                cust.biz_item = bi.strip()
                cust.email1 = e1.strip()
                cust.email2 = e2.strip()
                cust.address = addr.strip()
                cust.is_closed = is_closed
                cust.memo = memo
                s.commit()
                st.success('저장됨')
                st.rerun()

    st.divider()
    st.subheader('🔖 별칭 (입금명 매칭용)')
    aliases = s.query(Alias).filter_by(customer_id=cust.id).all()
    if aliases:
        for a in aliases:
            ac1, ac2 = st.columns([5, 1])
            ac1.write(f'• `{a.alias}` ({a.source})')
            if ac2.button('삭제', key=f'da_{a.id}'):
                s.delete(a)
                s.commit()
                st.rerun()
    else:
        st.caption('아직 등록된 별칭이 없습니다.')

    with st.form(f'add_alias_{cust.id}'):
        new_alias = st.text_input('새 별칭 추가')
        if st.form_submit_button('+ 추가') and new_alias.strip():
            existing = s.query(Alias).filter_by(alias=new_alias.strip()).first()
            if existing:
                st.error(f'이미 등록된 별칭입니다 → 거래처: {existing.customer.name}')
            else:
                s.add(Alias(customer_id=cust.id, alias=new_alias.strip(),
                            source='manual'))
                s.commit()
                st.success('추가됨')
                st.rerun()

    # ── 거래처 삭제 ───────────────────────────────────
    st.divider()
    with st.expander('🗑 이 거래처 삭제', expanded=False):
        tx_count = s.query(Transaction).filter_by(customer_id=cust.id).count()
        alias_count = s.query(Alias).filter_by(customer_id=cust.id).count()
        issued_count = s.query(Transaction).filter_by(
            customer_id=cust.id, is_issued=True).count()

        st.markdown(
            f'**{cust.name}** · `{cust.biz_no}` · 대표 {cust.rep_name or "-"}')
        if issued_count > 0:
            st.error(
                f'⚠️ 이미 발행된 트랜잭션이 **{issued_count}건** 있습니다. '
                '삭제하면 발행 이력의 거래처 링크가 끊깁니다 (발행 여부는 유지).')
        if tx_count > 0:
            st.warning(
                f'📎 이 거래처와 연결된 트랜잭션 **{tx_count}건**(발행됨 포함)이 '
                '미매칭 상태로 되돌아갑니다. 아직 발행 안 한 건은 매칭을 다시 하셔야 합니다.')
        st.caption(f'별칭 {alias_count}건도 함께 삭제됩니다.')
        st.caption('💡 폐업 처리하고 싶은 것뿐이라면 편집 폼의 "⛔ 폐업" 체크가 안전합니다 '
                   '(데이터 유지, 매칭만 제외).')

        confirm_text = f'{cust.name}/{cust.biz_no}'
        typed = st.text_input(
            f'삭제 확인: 위 상호와 사업자번호를 정확히 입력하세요 → `{confirm_text}`',
            key=f'del_confirm_{cust.id}')
        armed = (typed.strip() == confirm_text)

        if st.button('🗑 영구 삭제', disabled=not armed,
                     type='primary', key=f'del_btn_{cust.id}'):
            # 1) 연결된 트랜잭션 미매칭으로 되돌리기 (발행 상태는 유지)
            s.query(Transaction).filter_by(customer_id=cust.id).update(
                {Transaction.customer_id: None,
                 Transaction.match_status: 'unmatched',
                 Transaction.match_note: '거래처 삭제로 매칭 해제'},
                synchronize_session=False)
            # 2) 별칭 명시적 삭제 (ORM cascade 대체)
            s.query(Alias).filter_by(customer_id=cust.id).delete(
                synchronize_session=False)
            # 3) 거래처 삭제
            s.delete(cust)
            s.commit()
            st.success(f'✅ 거래처 삭제됨 (트랜잭션 {tx_count}건 미매칭 처리)')
            # 테이블 선택 상태 초기화
            for k in list(st.session_state.keys()):
                if k.startswith('cust_table'):
                    del st.session_state[k]
            st.rerun()
finally:
    s.close()
