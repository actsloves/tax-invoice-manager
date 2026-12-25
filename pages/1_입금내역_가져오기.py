"""입금내역(통장) 엑셀 업로드 → 자동 매칭 → DB 저장."""
import os
import tempfile

import pandas as pd
import streamlit as st

from core.db import get_session
from core.importers import import_deposits_from_excel
from core.matcher import MatcherIndex
from core.models import Transaction

st.set_page_config(page_title='입금내역 가져오기', page_icon='📥', layout='wide')
st.title('📥 입금내역 가져오기')
st.write('통장 입금내역 엑셀(.xls/.xlsx)을 업로드하면 거래처 DB와 자동 매칭하여 발행 대기 목록에 추가합니다.')
st.caption('• 같은 파일/같은 No는 중복 임포트되지 않습니다.\n'
           '• 부가세가 별도 행으로 분리된 입금은 자동 페어링하여 한 건의 invoice로 합칩니다.')

up = st.file_uploader('통장내역 파일 선택', type=['xls', 'xlsx'])

if up is not None:
    suffix = '.' + up.name.rsplit('.', 1)[-1]
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tf:
        tf.write(up.getbuffer())
        tmp_path = tf.name

    s = get_session()
    try:
        # dry-run으로 미리보기
        mi = MatcherIndex(s)
        try:
            preview = import_deposits_from_excel(s, tmp_path, mi, file_name=up.name, dry_run=True)
        except Exception as e:
            st.error(f'엑셀 파싱 실패: {e}')
            st.stop()

        st.info(f"미리보기 — invoice {preview['invoices']}건, 페어 {preview['pairs']}건, "
                f"제외 가능 {preview['excluded']}건")

        if st.button('💾 DB에 임포트', type='primary'):
            with st.spinner('매칭 + 저장 중...'):
                res = import_deposits_from_excel(s, tmp_path, mi, file_name=up.name)
            st.success(f"완료: {res}")

            new_tx = s.query(Transaction).filter_by(source_file=up.name) \
                .order_by(Transaction.deposit_dt).all()
            if new_tx:
                rows = [{
                    'id': t.id,
                    '일시': t.deposit_dt.strftime('%Y-%m-%d %H:%M'),
                    '보낸분/받는분': t.sender_raw,
                    '공급가액': t.supply_amount,
                    '세액': t.tax_amount,
                    '합계': t.total_amount,
                    '거래처': t.customer.name if t.customer else '(미매칭)',
                    '사업자번호': t.customer.biz_no if t.customer else '',
                    '상태': t.match_status,
                    '메모': t.match_note,
                    '발행': '✅' if t.is_issued else ('⛔' if t.is_excluded else ''),
                } for t in new_tx]
                df = pd.DataFrame(rows)
                st.subheader(f'임포트된 트랜잭션 ({len(df)}건)')
                st.dataframe(df, use_container_width=True, hide_index=True)

                unmatched_cnt = sum(1 for t in new_tx if t.customer is None and not t.is_excluded)
                if unmatched_cnt:
                    st.warning(f'미매칭 {unmatched_cnt}건이 있습니다. "🔗 미매칭 정리"에서 처리하세요.')

                # 제외건은 '이미 발행'(끝난 일)과 '페어 실패'(확인 필요)가 섞여
                # 들어옵니다. 뒤엣것은 놓치면 발행이 통째로 빠지므로 따로 셉니다.
                ex_cnt = sum(1 for t in new_tx if t.is_excluded)
                ex_need = sum(1 for t in new_tx if t.is_excluded and not t.excl_reviewed)
                if ex_need:
                    st.error(
                        f'⛔ 제외 {ex_cnt}건 중 **확인이 필요한 {ex_need}건**이 있습니다 '
                        '(부가세 페어 실패 / 비매출). '
                        '"🔗 미매칭 정리 → 제외: 확인필요"에서 꼭 확인하세요.')
                elif ex_cnt:
                    st.info(f'제외 {ex_cnt}건 — 전부 "이미 발행"이라 확인할 것 없습니다.')

                if unmatched_cnt or ex_need:
                    st.page_link('pages/2_미매칭_정리.py', label='🔗 미매칭 정리로 이동')
    finally:
        s.close()
        try:
            os.unlink(tmp_path)
        except OSError:
            pass
