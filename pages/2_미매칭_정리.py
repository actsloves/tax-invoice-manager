"""미매칭/모호/추정 트랜잭션을 1건씩 처리.

이전엔 모든 미매칭 건을 한꺼번에 렌더했더니 위젯이 너무 많아
페이지가 무거워졌습니다 (네비게이션 막힘). 이제는 한 건씩만 보여줍니다.

- 거래처 검색은 텍스트로 필터 → 상위 30개만 후보 표시
- 한 건 처리 후 자동으로 다음 건으로 이동
- 상단에서 현재 목록을 엑셀로 다운로드 가능 (거래처 정보 요청용)
"""
import io
from datetime import datetime

import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from sqlalchemy import func, or_

from core.db import get_session
from core.models import Alias, Customer, Transaction


def _build_request_xlsx(txs: list[Transaction]) -> bytes:
    """미매칭 리스트 + 요청자가 채울 빈 컬럼 포함 xlsx."""
    wb = Workbook()
    ws = wb.active
    ws.title = '거래처 정보 요청'

    info_cols = ['입금일', '입금시각', '보낸분/받는분(입금명)',
                 '공급가액', '세액', '합계', '현재상태', '매칭메모']
    request_cols = ['사업자번호 (10자리, "-" 없이)', '상호', '대표자',
                    '업태', '종목', '주소', '이메일']
    headers = info_cols + request_cols
    ws.append(headers)

    # 헤더 스타일
    info_fill = PatternFill('solid', fgColor='D9E1F2')      # 정보(파랑)
    req_fill = PatternFill('solid', fgColor='FFE699')       # 요청(주황)
    bold = Font(bold=True)
    for c in range(1, len(info_cols) + 1):
        ws.cell(row=1, column=c).fill = info_fill
        ws.cell(row=1, column=c).font = bold
    for c in range(len(info_cols) + 1, len(headers) + 1):
        ws.cell(row=1, column=c).fill = req_fill
        ws.cell(row=1, column=c).font = bold

    for t in txs:
        ws.append([
            t.deposit_dt.strftime('%Y-%m-%d'),
            t.deposit_dt.strftime('%H:%M'),
            t.sender_raw,
            t.supply_amount, t.tax_amount, t.total_amount,
            t.match_status, t.match_note or '',
            '', '', '', '', '', '', '',
        ])

    # 컬럼 너비
    widths = [12, 9, 22, 12, 10, 12, 10, 24,
              18, 22, 10, 14, 18, 28, 22]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w
    ws.freeze_panes = 'A2'

    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()

st.set_page_config(page_title='미매칭 정리', page_icon='🔗', layout='wide')
st.title('🔗 미매칭 정리')

# ── 필터 ────────────────────────────────────────────────
# '미매칭만'은 없앴습니다 — 그것만 보고 엑셀을 보내면 추정/모호 건이 조용히
# 빠져서 요청 누락이 생겼습니다. 확인이 필요한 건은 한 덩어리로 보여줍니다.
#
# 제외건도 같은 이유로 둘로 쪼갰습니다. '이미 발행'·수동 제외는 끝난 일이라
# 계속 쌓이기만 하는데, 그 사이에 섞인 '부가세 페어 실패' 한두 건을 놓치면
# 발행이 통째로 빠집니다.
T_NEED = '확인필요 (미매칭·추정·모호)'
T_WAIT = '전체 발행대기'
T_EX_NEED = '제외: 확인필요'
T_EX_ALL = '제외: 전체'
TARGETS = [T_NEED, T_WAIT, T_EX_NEED, T_EX_ALL]
if st.session_state.get('um_target') not in TARGETS:
    st.session_state.pop('um_target', None)   # 옛 선택값 잔재 정리

s = get_session()
try:
    from core.models import Customer  # local import to avoid top-level cycle

    # 미확인 제외건 수 → 라디오 라벨에 배지로 붙여 평소에도 눈에 띄게
    ex_need_cnt = s.query(Transaction).filter(
        Transaction.is_excluded.is_(True),
        Transaction.is_issued.is_(False),
        Transaction.excl_reviewed.is_(False)).count()
    labels = dict.fromkeys(TARGETS)
    labels[T_EX_NEED] = f'⚠️ {T_EX_NEED} ({ex_need_cnt})' if ex_need_cnt else T_EX_NEED

    fc1, fc2 = st.columns([3, 2])
    target = fc1.radio('대상', TARGETS, horizontal=True, key='um_target',
                       format_func=lambda x: labels.get(x) or x)
    search = fc2.text_input('🔍 검색 (입금명 / 거래처명 / 사업자번호)',
                            key='um_search')

    # 가져온 파일 필터 — 이번에 올린 것만 보고 싶을 때.
    # 파일명순이 아니라 임포트 시각 역순이라야 방금 올린 게 맨 위에 온다.
    files = [r[0] for r in s.query(Transaction.source_file)
             .filter(Transaction.source_file != '')
             .group_by(Transaction.source_file)
             .order_by(func.max(Transaction.created_at).desc()).all()]
    FILE_ALL = '전체 파일'
    src_file = st.selectbox('가져온 파일', [FILE_ALL] + files, key='um_file')

    if target in (T_EX_NEED, T_EX_ALL):
        # 제외 처리된 것 중 아직 발행되지 않은 건 (사후 정정용)
        q = s.query(Transaction).filter(Transaction.is_excluded.is_(True),
                                        Transaction.is_issued.is_(False))
        if target == T_EX_NEED:
            q = q.filter(Transaction.excl_reviewed.is_(False))
    else:
        q = s.query(Transaction).filter(Transaction.is_issued.is_(False),
                                        Transaction.is_excluded.is_(False),
                                        Transaction.batch_id.is_(None))
        if target == T_NEED:
            q = q.filter(or_(Transaction.customer_id.is_(None),
                             Transaction.match_status == 'estimate',
                             Transaction.match_status == 'ambiguous'))
        # '전체 발행대기' → 별도 필터 없음

    if src_file != FILE_ALL:
        q = q.filter(Transaction.source_file == src_file)

    if search.strip():
        like = f'%{search.strip()}%'
        q = q.outerjoin(Customer, Transaction.customer_id == Customer.id) \
             .filter(or_(Transaction.sender_raw.like(like),
                         Customer.name.like(like),
                         Customer.biz_no.like(like)))
    txs = q.order_by(Transaction.deposit_dt).all()
    total = len(txs)

    # 필터가 바뀌면 인덱스 리셋
    filter_sig = (target, search.strip(), src_file)
    if st.session_state.get('um_filter_sig') != filter_sig:
        st.session_state.um_idx = 0
        st.session_state.um_filter_sig = filter_sig

    if total == 0:
        if target == T_EX_NEED:
            st.success('확인이 필요한 제외건이 없습니다 🎉')
        else:
            st.success('정리할 건이 없습니다 🎉')
        st.stop()

    # ── 엑셀 다운로드 (거래처 정보 요청용) ────────────────
    with st.container(border=True):
        dc1, dc2 = st.columns([3, 2])
        dc1.markdown(
            f'**📤 거래처 정보 요청용 엑셀 다운로드** — 현재 {total}건. '
            '주황색 컬럼(사업자번호/상호/대표자/업태/종목/주소/이메일)을 '
            '받아오는 분이 채워서 회신할 수 있는 양식입니다.')
        ts = datetime.now().strftime('%Y%m%d_%H%M')
        dc2.download_button(
            '⬇ 엑셀 다운로드',
            data=_build_request_xlsx(txs),
            file_name=f'미매칭_거래처정보요청_{ts}.xlsx',
            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            use_container_width=True)

    st.divider()

    # ── 현재 인덱스 ─────────────────────────────────────────
    if 'um_idx' not in st.session_state:
        st.session_state.um_idx = 0
    idx = st.session_state.um_idx
    if idx >= total:
        idx = 0
        st.session_state.um_idx = 0

    t = txs[idx]

    # 진행 표시 + 네비게이션
    nc1, nc2, nc3, nc4 = st.columns([1, 1, 1, 4])
    if nc1.button('◀ 이전', disabled=(idx == 0)):
        st.session_state.um_idx = max(0, idx - 1)
        st.rerun()
    if nc2.button('다음 ▶', disabled=(idx >= total - 1)):
        st.session_state.um_idx = min(total - 1, idx + 1)
        st.rerun()
    if nc3.button('처음으로'):
        st.session_state.um_idx = 0
        st.rerun()
    nc4.progress((idx + 1) / total, text=f'{idx + 1} / {total}')

    st.divider()

    # ── 현재 트랜잭션 ───────────────────────────────────────
    cc1, cc2 = st.columns([2, 1])
    with cc1:
        st.markdown(f"### #{t.id} · **{t.sender_raw}**")
        st.markdown(
            f"- 일시: {t.deposit_dt.strftime('%Y-%m-%d %H:%M:%S')}\n"
            f"- 공급가액 **{t.supply_amount:,}** / 세액 **{t.tax_amount:,}** / "
            f"합계 **{t.total_amount:,}**\n"
            f"- 상태: `{t.match_status}` {t.match_note}")
        if t.is_excluded:
            st.error(f'⛔ **제외됨** — {t.exclude_reason or "(사유 없음)"}')
    with cc2:
        if t.customer_id:
            c = t.customer
            st.info(f'현재 매칭(미확정):\n\n**{c.name}** ({c.biz_no})\n\n대표 {c.rep_name}')

    st.divider()

    # ── 액션 ────────────────────────────────────────────────
    action_opts = ['기존 거래처에 연결', '새 거래처 생성', '건너뛰기']
    if t.is_excluded:
        # 제외건 → 복원 옵션. "제외 처리"는 숨김 (이미 제외됨)
        action_opts.insert(2, '제외 해제 (발행 대기로 복원)')
        if not t.excl_reviewed:
            action_opts.insert(3, '확인함 (제외 그대로 두기)')
    else:
        action_opts.insert(2, '제외 처리')
    if t.customer_id:
        action_opts.insert(-1, '매칭 해제 (미매칭으로 되돌리기)')
    action = st.radio('처리 방법', action_opts,
                      horizontal=True, key=f'act_{t.id}')

    def advance():
        st.session_state.um_idx = idx + 1 if idx < total - 1 else 0

    # ── 액션 1: 기존 거래처에 연결 ──────────────────────────
    if action == '기존 거래처에 연결':
        st.write('**거래처 검색** (상호 / 사업자번호 / 대표자 일부 입력)')
        search = st.text_input('검색어',
                               value=t.sender_raw.split('(')[0].strip(),
                               key=f'srch_{t.id}')
        candidates: list[Customer] = []
        if search.strip():
            like = f'%{search.strip()}%'
            candidates = s.query(Customer).filter(
                Customer.is_closed.is_(False),
                or_(Customer.name.like(like),
                    Customer.biz_no.like(like),
                    Customer.rep_name.like(like))).order_by(Customer.name).limit(30).all()

        if not candidates:
            st.caption('검색어를 입력하세요. (결과 없음 / 최대 30개)')
        else:
            options = [f'{c.name} ({c.biz_no}) — {c.rep_name or "-"}' for c in candidates]
            pick = st.radio('후보', options, key=f'pick_{t.id}')
            cust = candidates[options.index(pick)]
            also_alias = st.checkbox('입금명을 별칭으로 등록 (다음부터 자동 매칭)',
                                     value=True, key=f'alopt_{t.id}')
            if st.button('🔗 연결 + 다음', type='primary', key=f'lk_{t.id}'):
                t.customer_id = cust.id
                t.match_status = 'exact'
                t.match_note = '수동 연결'
                # 제외건이었으면 자동 해제 (거래처에 연결한다는 건 발행 대상이라는 뜻)
                if t.is_excluded:
                    t.is_excluded = False
                    t.exclude_reason = ''
                    t.excl_reviewed = True
                if also_alias and t.sender_raw:
                    existing = s.query(Alias).filter_by(alias=t.sender_raw).first()
                    if existing and existing.customer_id != cust.id:
                        s.delete(existing)
                        s.flush()
                    if not s.query(Alias).filter_by(alias=t.sender_raw).first():
                        s.add(Alias(customer_id=cust.id, alias=t.sender_raw,
                                    source='manual'))
                s.commit()
                advance()
                st.rerun()

    # ── 액션 2: 새 거래처 생성 ──────────────────────────────
    elif action == '새 거래처 생성':
        with st.form(f'new_{t.id}'):
            f1, f2 = st.columns(2)
            new_biz = f1.text_input('사업자번호 (10자리, "-" 없이) *', key=f'b_{t.id}')
            new_name = f2.text_input('상호 *', value=t.sender_raw, key=f'n_{t.id}')
            new_rep = f1.text_input('대표자', key=f'r_{t.id}')
            new_email = f2.text_input('이메일', key=f'e_{t.id}')
            new_addr = st.text_input('주소', key=f'ad_{t.id}')
            f3, f4 = st.columns(2)
            new_bt = f3.text_input('업태', key=f'bt_{t.id}')
            new_bi = f4.text_input('종목', key=f'bi_{t.id}')
            if st.form_submit_button('🆕 생성 + 연결 + 다음', type='primary'):
                biz = ''.join(ch for ch in new_biz if ch.isdigit())
                if len(biz) != 10:
                    st.error('사업자번호는 숫자 10자리.')
                elif s.query(Customer).filter_by(biz_no=biz).first():
                    st.error('이미 등록된 사업자번호. "기존 거래처에 연결" 사용.')
                elif not new_name.strip():
                    st.error('상호 필수.')
                else:
                    nc = Customer(
                        biz_no=biz, name=new_name.strip(),
                        rep_name=new_rep.strip(), address=new_addr.strip(),
                        biz_type=new_bt.strip(), biz_item=new_bi.strip(),
                        email1=new_email.strip(),
                        default_item='원단')
                    s.add(nc); s.flush()

                    # alias 이미 있으면 (예: 폐업한 동명 거래처에 걸려있던 것)
                    # 새 활성 거래처로 재할당. 없으면 새로 생성.
                    def _upsert_alias(alias_text: str, source: str):
                        if not alias_text:
                            return
                        existing = s.query(Alias).filter_by(alias=alias_text).first()
                        if existing:
                            existing.customer_id = nc.id
                            existing.source = source
                        else:
                            s.add(Alias(customer_id=nc.id, alias=alias_text,
                                        source=source))

                    _upsert_alias(new_name.strip(), 'seed')
                    if t.sender_raw and t.sender_raw != new_name.strip():
                        _upsert_alias(t.sender_raw, 'manual')

                    t.customer_id = nc.id
                    t.match_status = 'exact'
                    t.match_note = '새 거래처 생성'
                    if t.is_excluded:
                        t.is_excluded = False
                        t.exclude_reason = ''
                        t.excl_reviewed = True
                    s.commit()
                    advance()
                    st.rerun()

    # ── 액션 3: 제외 처리 ──────────────────────────────────
    elif action == '제외 처리':
        st.caption(
            '💡 이 제외는 **이 트랜잭션 한 건에만** 적용됩니다. '
            '같은 입금자명이 다음에 들어와도 자동 제외되지 않습니다.')
        ex_cat = st.selectbox(
            '제외 사유 카테고리',
            ['이미 발행 (홈택스에서 직접 발행함)',
             '비매출 (입금이지만 매출 아님)',
             '환불/오입금',
             '기타'],
            key=f'excat_{t.id}')
        ex_detail = st.text_input('세부 사유 (옵션)',
                                  key=f'exdet_{t.id}',
                                  placeholder='예: 5/30 홈택스에서 직접 발행')
        if st.button('⛔ 제외 + 다음', key=f'exb_{t.id}'):
            reason = ex_cat
            if ex_detail.strip():
                reason = f'{ex_cat} — {ex_detail.strip()}'
            t.is_excluded = True
            t.exclude_reason = reason
            t.excl_reviewed = True      # 직접 누른 제외 = 이미 본 것
            s.commit()
            advance()
            st.rerun()

    # ── 제외 해제 (복원) — 제외건일 때만 표시 ─────────────
    elif action == '제외 해제 (발행 대기로 복원)':
        st.caption('이 제외를 취소하고 발행 대기 상태로 되돌립니다. '
                   '현재 매칭 상태(customer_id)는 유지됩니다.\n\n'
                   '💡 부가세 분리행 페어 실패로 제외된 건을 다시 매칭 대상으로 되돌리거나, '
                   '실제로는 매출인데 실수로 제외했을 때 사용하세요.')
        if st.button('🔓 제외 해제 + 다음', type='primary', key=f'unex_{t.id}'):
            t.is_excluded = False
            t.exclude_reason = ''
            t.excl_reviewed = True
            s.commit()
            advance()
            st.rerun()

    # ── 확인함 — 미확인 제외건일 때만 표시 ────────────────
    elif action == '확인함 (제외 그대로 두기)':
        st.caption('제외 상태는 그대로 두고 "확인필요" 목록에서만 빼냅니다. '
                   '`제외: 전체` 에서는 계속 보입니다.')
        if st.button('✅ 확인함 + 다음', type='primary', key=f'rev_{t.id}'):
            t.excl_reviewed = True
            s.commit()
            advance()
            st.rerun()

    # ── 액션 4: 매칭 해제 ──────────────────────────────────
    elif action == '매칭 해제 (미매칭으로 되돌리기)':
        st.caption('현재 거래처 연결만 끊습니다. 별칭(alias)은 유지하려면 옆 체크박스 해제.')
        also_remove_alias = st.checkbox('이 입금명의 별칭도 함께 삭제',
                                        value=False, key=f'rmal_{t.id}')
        if st.button('🔓 매칭 해제 + 다음', key=f'um_{t.id}'):
            if also_remove_alias and t.sender_raw:
                existing = s.query(Alias).filter_by(alias=t.sender_raw).first()
                if existing:
                    s.delete(existing)
            t.customer_id = None
            t.match_status = 'unmatched'
            t.match_note = '수동 해제'
            s.commit()
            advance()
            st.rerun()

    # ── 액션 5: 건너뛰기 ────────────────────────────────────
    else:
        if st.button('⏭ 건너뛰기', key=f'sk_{t.id}'):
            advance()
            st.rerun()
finally:
    s.close()
