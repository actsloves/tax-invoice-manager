"""세금계산서 관리 프로그램 (Tax Invoice Manager) — 입금내역 기반 전자세금계산서 일괄발행 도구.

실행:
    streamlit run app.py

st.navigation으로 사이드바 라벨을 한글로 정의하고,
대시보드 화면은 이 파일의 dashboard() 함수에 둡니다.
"""
import streamlit as st

from core.db import init_db, get_session
from core.models import Customer, Transaction


init_db()


def _needs_seed() -> bool:
    s = get_session()
    try:
        return s.query(Customer).count() == 0
    finally:
        s.close()


def _run_seed():
    """sample_data/ 의 가짜 거래처·입금내역(9·10월)으로 데모 DB를 채운다."""
    from seed_demo import seed

    s = get_session()
    try:
        seed(s, log=st.info)
    finally:
        s.close()


def dashboard():
    """대시보드 페이지."""
    st.set_page_config(page_title='세금계산서 관리 프로그램', page_icon='🧾', layout='wide')

    if _needs_seed():
        st.title('🧾 세금계산서 관리 프로그램')
        st.info('아직 등록된 거래처가 없습니다. 아래 둘 중 하나로 시작하세요.')
        c1, c2 = st.columns(2)
        with c1, st.container(border=True):
            st.markdown('#### 실제로 쓰기\n'
                        '1. ⚙️ **설정**에서 내 공급자 정보 입력\n'
                        '2. 🏢 **거래처 관리**에서 거래처 엑셀 가져오기\n'
                        '3. 📥 **입금내역 가져오기**에서 통장 엑셀 업로드')
            st.page_link('pages/6_설정.py', label='⚙️ 설정으로 이동')
        with c2, st.container(border=True):
            st.markdown('#### 체험해 보기\n'
                        '가짜 거래처 25곳과 9·10월 입금내역을 넣습니다. '
                        '11월분(`sample_data/입금내역_2026-11.xlsx`)은 직접 올려 보세요.\n\n'
                        '체험 후 실제로 쓰려면 `invoice.db` 파일을 지우고 다시 켜면 됩니다.')
            if st.button('🌱 체험용 데이터 넣기', type='primary'):
                with st.spinner('시드 처리 중...'):
                    _run_seed()
                st.rerun()
        return

    st.title('🧾 세금계산서 관리 프로그램')

    s = get_session()
    try:
        total_cust = s.query(Customer).count()
        total_tx = s.query(Transaction).count()
        pending_matched = s.query(Transaction).filter(
            Transaction.is_issued.is_(False), Transaction.is_excluded.is_(False),
            Transaction.customer_id.isnot(None)).count()
        unmatched = s.query(Transaction).filter(
            Transaction.customer_id.is_(None), Transaction.is_excluded.is_(False)).count()
        issued = s.query(Transaction).filter_by(is_issued=True).count()
        excluded = s.query(Transaction).filter_by(is_excluded=True).count()
        incomplete = s.query(Customer).filter(
            (Customer.address == '') | (Customer.biz_type == '') | (Customer.biz_item == '')
        ).count()

        c = st.columns(4)
        c[0].metric('총 거래처', f'{total_cust:,}')
        c[1].metric('정보 미완성 거래처', f'{incomplete:,}')
        c[2].metric('총 트랜잭션', f'{total_tx:,}')
        c[3].metric('이미 발행됨', f'{issued:,}')

        st.divider()
        c2 = st.columns(3)
        c2[0].metric('🟢 발행 가능 (매칭 OK)', f'{pending_matched:,}')
        c2[1].metric('🟡 미매칭', f'{unmatched:,}')
        c2[2].metric('⛔ 제외건', f'{excluded:,}')
    finally:
        s.close()


# ── 사이드바 네비게이션 (한글 라벨) ─────────────────────────
pg = st.navigation([
    st.Page(dashboard, title='대시보드', icon='🧾', default=True),
    st.Page('pages/1_입금내역_가져오기.py', title='입금내역 가져오기', icon='📥'),
    st.Page('pages/2_미매칭_정리.py', title='미매칭 정리/수정', icon='🔗'),
    st.Page('pages/3_발행작업.py', title='발행 작업', icon='✉️'),
    st.Page('pages/4_발행내역.py', title='발행내역 / 제외건', icon='📜'),
    st.Page('pages/5_거래처관리.py', title='거래처 관리', icon='🏢'),
    st.Page('pages/6_설정.py', title='설정', icon='⚙️'),
])
pg.run()
