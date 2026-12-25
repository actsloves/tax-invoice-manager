"""데모용 가짜 데이터 생성 + DB 시드.

모든 거래처·사업자번호·이메일·주소는 지어낸 값입니다.
사업자번호는 실제로 발급되지 않는 `000-00-000NN` 꼴만 씁니다.

    python seed_demo.py            # sample_data/ 엑셀만 다시 만들기
    python seed_demo.py --reset    # invoice.db 지우고 처음부터 시드

앱(app.py)은 DB가 비어 있으면 '데모 데이터 넣기' 버튼으로 seed()를 부릅니다.
"""
import os
import random
import sys
from datetime import datetime, timedelta

from openpyxl import Workbook

HERE = os.path.dirname(os.path.abspath(__file__))
SAMPLE_DIR = os.path.join(HERE, 'sample_data')
CUST_FILE = os.path.join(SAMPLE_DIR, '거래처등록_샘플.xlsx')
DEPOSIT_FILES = {   # 월 → 파일. 앞의 두 달은 시드로 넣고, 마지막 달은 직접 업로드해 보는 용도.
    9: os.path.join(SAMPLE_DIR, '입금내역_2026-09.xlsx'),
    10: os.path.join(SAMPLE_DIR, '입금내역_2026-10.xlsx'),
    11: os.path.join(SAMPLE_DIR, '입금내역_2026-11.xlsx'),
}

SUPPLIER = {
    'supplier_biz_no': '0000000000',
    'supplier_name': '(주)샘플원단',
    'supplier_rep': '홍길동',
    'supplier_address': '서울특별시 데모구 예시로 1',
    'supplier_biz_type': '도소매',
    'supplier_biz_item': '원단',
    'supplier_email': 'tax@sample-fabric.example',
}

# (상호, 대표자, 업태, 종목, 주소)  — 빈 값은 '정보 미완성' 거래처 예시
CUSTOMERS = [
    ('(주)가온텍스', '김민준', '제조', '의류', '서울특별시 데모구 가상로 10'),
    ('나래섬유산업', '이서연', '제조', '섬유', '경기도 샘플시 예시대로 22'),
    ('(주)다온패브릭', '정민호', '도소매', '원단', '서울특별시 데모구 가상로 31'),
    ('라온어패럴', '박지훈', '제조', '의류', '부산광역시 예시구 데모길 5'),
    ('마루봉제', '최수아', '제조', '봉제', '서울특별시 샘플구 테스트로 7'),
    ('바름니트', '박지훈', '제조', '니트', '경기도 샘플시 예시대로 48'),
    ('새솔디자인', '윤하은', '서비스', '디자인', '서울특별시 데모구 가상로 77'),
    ('(주)아라무역', '장도윤', '도소매', '무역', '인천광역시 예시구 샘플로 3'),
    ('자람패션', '한지우', '도소매', '의류', '서울특별시 샘플구 테스트로 19'),
    ('차오름텍스타일', '오현우', '제조', '원단', '대구광역시 데모구 예시길 8'),
    ('카이스타일', '서예린', '도소매', '잡화', ''),
    ('타래공방', '신유준', '', '', '서울특별시 데모구 가상로 102'),
    ('파랑물산', '권나윤', '도소매', '섬유', '경기도 샘플시 예시대로 61'),
    ('하늬커튼', '황시우', '제조', '커튼', '서울특별시 샘플구 테스트로 33'),
    ('(주)온새미로', '문서준', '제조', '침구', '충청남도 예시시 데모로 14'),
    ('가람교복', '배지아', '제조', '교복', '광주광역시 샘플구 예시로 2'),
    ('누리유니폼', '조은우', '제조', '유니폼', ''),
    ('(주)도담리빙', '임채원', '도소매', '생활용품', '서울특별시 데모구 가상로 55'),
    ('로아핸드메이드', '강하준', '', '', ''),
    ('미르스포츠', '유다인', '제조', '스포츠의류', '경기도 샘플시 예시대로 90'),
    ('보람인테리어', '노승현', '건설', '인테리어', '서울특별시 샘플구 테스트로 41'),
    ('(주)솔빛상사', '전소율', '도소매', '무역', '부산광역시 예시구 데모길 27'),
    ('아름드리공예', '홍예준', '제조', '공예품', '강원도 샘플군 예시면 9'),
    ('찬별의상실', '송지유', '서비스', '수선', '서울특별시 데모구 가상로 8'),
    ('한결가방', '양태윤', '제조', '가방', '서울특별시 샘플구 테스트로 66'),
]


def biz_no(i: int) -> str:
    """000-00-000NN 꼴 (하이픈 없이 저장)."""
    return f'00000000{i:02d}'


def _email(i: int) -> str:
    return f'tax{i:02d}@customer.example'


def _sender_variants(name: str, rep: str) -> list[str]:
    """통장에 찍히는 입금명 변형들 — 매칭 엔진이 다루는 실제 패턴을 흉내 냄."""
    plain = name.replace('(주)', '㈜')   # 통장엔 보통 ㈜ 한 글자로 찍힘
    out = [name, f'{rep}({plain})', plain + '부가세포함']
    if len(plain) >= 6:
        out.append(plain[:5])            # 은행 글자수 제한으로 잘린 이름
    return out


def _amount(rng: random.Random) -> int:
    return rng.randrange(150, 4800) * 1000 + rng.choice([0, 0, 0, 500, 370])


def _deposits_for_month(rng: random.Random, month: int) -> list[dict]:
    rows = []
    day0 = datetime(2026, month, 1, 9, 0)
    for _ in range(rng.randint(34, 40)):
        name, rep, *_ = rng.choice(CUSTOMERS)
        sender = rng.choice(_sender_variants(name, rep))
        dt = day0 + timedelta(days=rng.randrange(0, 28),
                              minutes=rng.randrange(0, 9 * 60))
        sup = _amount(rng)
        rows.append({'dt': dt, 'name': sender, 'sup': sup, 'tax': sup // 10})

    def at(day, h, m=0):
        return datetime(2026, month, day, h, m)

    # 본액·부가세를 따로 보낸 입금 → 자동 페어링 대상
    rows += [
        {'dt': at(12, 10, 2), 'name': '차오름텍스타일', 'split': 1_830_000},
        {'dt': at(12, 10, 5), 'name': '차오름텍스타일부가세', 'split': 183_000},
    ]
    if month == 9:      # 9월은 이미 다 발행된 달 — 정리할 건 없이 둔다
        rows.sort(key=lambda r: r['dt'])
        return rows
    # 대표자 이름만 찍힌 입금 (동명이인 거래처 2곳 → '모호')
    rows.append({'dt': at(15, 14), 'name': '박지훈', 'sup': 720_000, 'tax': 72_000})
    # 대표자 이름만 (유일) → '추정' 매칭
    rows.append({'dt': at(16, 11), 'name': '윤하은', 'sup': 450_000, 'tax': 45_000})
    # DB에 없는 별칭 → 사람이 한 번 연결하면 다음 달부터 자동 매칭
    rows.append({'dt': at(18, 15), 'name': '다온에프앤비', 'sup': 960_000, 'tax': 96_000})
    # 처음 보는 거래처 → '새 거래처 생성' 흐름
    rows.append({'dt': at(20, 13), 'name': '새벽인쇄소', 'sup': 380_000, 'tax': 38_000})
    # 짝 없는 단독 분리행 (국고환급 등 비매출) → 자동 제외, '확인필요'
    rows.append({'dt': at(25, 9, 30), 'name': '국고환급', 'split': 12_340})
    rows.sort(key=lambda r: r['dt'])
    return rows


def _write_deposits(path: str, rows: list[dict], issued: bool):
    wb = Workbook()
    ws = wb.active
    ws.title = '입금내역'
    ws.append(['[데모] 거래내역 조회 — 가짜 데이터'])
    ws.append([])
    ws.append(['No', '거래일시', '보낸분/받는분', '공급가액', '세액', '입금액', '비고'])
    for i, r in enumerate(rows, start=1):
        mark = '발행' if issued else ''
        if 'split' in r:
            ws.append([i, r['dt'], r['name'], None, None, r['split'], mark])
        else:
            ws.append([i, r['dt'], r['name'], r['sup'], r['tax'],
                       r['sup'] + r['tax'], mark])
    for col, w in zip('ABCDEFG', [6, 20, 24, 12, 10, 12, 8]):
        ws.column_dimensions[col].width = w
    wb.save(path)


def _write_customers(path: str):
    """세무 프로그램의 '거래처등록 간편엑셀'과 같은 열 배치(B=상호, D=사업자번호, G=대표자…)."""
    wb = Workbook()
    ws = wb.active
    ws.title = '일반거래처'
    ws.append(['코드', '거래처명', '구분', '사업자번호', '', '', '대표자',
               '업태', '종목', '우편번호', '주소', '주소상세'])
    for i, (name, rep, bt, bi, addr) in enumerate(CUSTOMERS, start=1):
        bn = biz_no(i)
        ws.append([f'{i:05d}', name, '일반',
                   f'{bn[:3]}-{bn[3:5]}-{bn[5:]}', '', '', rep, bt, bi, '', addr, ''])
    wb.save(path)


def generate_sample_files():
    os.makedirs(SAMPLE_DIR, exist_ok=True)
    rng = random.Random(20261225)
    _write_customers(CUST_FILE)
    for month, path in DEPOSIT_FILES.items():
        _write_deposits(path, _deposits_for_month(rng, month), issued=(month == 9))


def seed(session, log=print):
    """빈 DB에 공급자 + 거래처 + 9·10월 입금내역을 넣는다. 11월 파일은 직접 업로드용."""
    from core.importers import import_customers_from_excel, import_deposits_from_excel
    from core.matcher import MatcherIndex
    from core.models import Customer, Setting

    if not os.path.exists(CUST_FILE):
        generate_sample_files()

    for k, v in SUPPLIER.items():
        session.merge(Setting(key=k, value=v))
    session.commit()
    log(f'공급자: {SUPPLIER["supplier_name"]}')

    created, _ = import_customers_from_excel(session, CUST_FILE)
    for i, (name, *_rest) in enumerate(CUSTOMERS, start=1):
        c = session.query(Customer).filter_by(biz_no=biz_no(i)).first()
        if c and c.address:      # 정보가 다 있는 거래처만 이메일 채움
            c.email1 = _email(i)
    session.commit()
    log(f'거래처 {created}곳')

    mi = MatcherIndex(session)
    for month in (9, 10):
        res = import_deposits_from_excel(session, DEPOSIT_FILES[month], mi)
        log(f'{month}월 입금내역: {res}')


if __name__ == '__main__':
    generate_sample_files()
    print(f'샘플 엑셀 생성: {SAMPLE_DIR}')
    if '--reset' in sys.argv:
        from core.db import DB_PATH, get_session, init_db
        if os.path.exists(DB_PATH):
            os.remove(DB_PATH)
        init_db()
        s = get_session()
        try:
            seed(s)
        finally:
            s.close()
