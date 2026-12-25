"""공급자(=발행 주체) 정보 설정. 홈택스 양식 출력에 사용."""
import streamlit as st

from core.db import get_session
from core.models import Setting

KEYS = [
    ('supplier_biz_no', '공급자 등록번호 (10자리, "-" 없이)', True),
    ('supplier_name', '공급자 상호', True),
    ('supplier_rep', '공급자 성명(대표자)', True),
    ('supplier_address', '공급자 사업장주소', False),
    ('supplier_biz_type', '공급자 업태', False),
    ('supplier_biz_item', '공급자 종목', False),
    ('supplier_email', '공급자 이메일', False),
]

st.set_page_config(page_title='설정', page_icon='⚙️', layout='wide')
st.title('⚙️ 설정')

s = get_session()
try:
    current = {row.key: row.value for row in s.query(Setting).all()}

    st.subheader('공급자 정보')
    st.caption('홈택스 양식의 C~J열에 매 행 채워집니다. 한 번만 입력하면 영구 사용.')

    with st.form('supplier'):
        vals = {}
        for key, label, required in KEYS:
            vals[key] = st.text_input(label + (' *' if required else ''),
                                      value=current.get(key, ''))
        if st.form_submit_button('💾 저장', type='primary'):
            missing = [label for k, label, req in KEYS
                       if req and not vals[k].strip()]
            if missing:
                st.error('필수 항목 누락: ' + ', '.join(missing))
            else:
                biz = ''.join(ch for ch in vals['supplier_biz_no'] if ch.isdigit())
                if len(biz) != 10:
                    st.error('공급자 등록번호는 숫자 10자리여야 합니다.')
                else:
                    vals['supplier_biz_no'] = biz
                    for k, v in vals.items():
                        row = s.query(Setting).filter_by(key=k).first()
                        if row:
                            row.value = v.strip()
                        else:
                            s.add(Setting(key=k, value=v.strip()))
                    s.commit()
                    st.success('저장됨')
                    st.rerun()
finally:
    s.close()
