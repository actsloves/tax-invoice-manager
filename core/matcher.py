"""입금자명 ↔ 거래처 매칭 엔진.

우선순위:
  0) 학습된 alias 정확 일치
  A) `이름(상호)` → 상호+대표자명 동시 일치
  B) 상호 정확 일치 (canon name, 단일 후보)
  C) 상호 잘림 추정 (deposit candidate가 거래처명의 prefix)
  E) 대표자명 일치 (이름만 있는 입금)

(주)/㈜/주식회사 구분은 보존(마커 치환)하여 동명 다른 사업자 충돌 방지.
"""
import re
from collections import defaultdict
from .models import Customer, Alias

MARK = '㈟'
CORP = ['주식회사', '(주)', '（주）', '㈜', '(주식회사)', '주)']
SUFFIX = ['부가세포함', '부가세', '부포', '세액포함', '세액', '세포',
          'vat', 'VAT', '감사합니다', '항상감사합니다']


def canon(s: str) -> str:
    s = str(s).replace('　', '').replace(' ', '').strip()
    for t in CORP:
        if s.startswith(t):
            return MARK + s[len(t):]
    for t in CORP:
        s = s.replace(t, '')
    return s


def norm_person(s) -> str:
    if s is None:
        return ''
    return str(s).replace('　', '').replace(' ', '').strip()


def strip_suffix(s: str) -> str:
    changed = True
    while changed:
        changed = False
        for suf in SUFFIX:
            if s.endswith(suf) and len(s) > len(suf):
                s = s[:-len(suf)]
                changed = True
    return s


def candidates(raw: str) -> list[str]:
    """입금명에서 매칭 후보 키들을 생성."""
    out = []
    n = canon(raw)
    out.append(strip_suffix(n))
    body = n[1:] if n.startswith(MARK) else n
    pm = MARK if n.startswith(MARK) else ''
    if '(' in body:
        out.append(pm + strip_suffix(body.split('(')[0]))
    for p in re.split(r'[()]', raw):
        pn = strip_suffix(canon(p))
        if pn:
            out.append(pn)
    base = strip_suffix(n)
    nd = re.sub(r'[\d/~\-．.￣　 ]+$', '', base)
    if nd:
        out.append(nd)
    seen = set()
    o = []
    for x in out:
        if x and x not in seen:
            seen.add(x)
            o.append(x)
    return o


class MatcherIndex:
    """DB에서 거래처/별칭을 읽어 메모리 인덱스 구성.

    거래처/별칭이 바뀌면 refresh() 호출 필요.
    """

    def __init__(self, session):
        self.session = session
        self.refresh()

    def refresh(self):
        self.alias_map: dict[str, int] = {}
        self.full2cids: dict[str, set[int]] = defaultdict(set)
        self.pre2cids: dict[str, set[int]] = defaultdict(set)
        self.rep2cids: dict[str, set[int]] = defaultdict(set)
        self.cust_rep: dict[int, str] = {}

        # 폐업 거래처는 매칭에서 완전히 제외 (alias 포함)
        closed_ids = {c.id for c in self.session.query(Customer)
                      .filter(Customer.is_closed.is_(True)).all()}

        for a in self.session.query(Alias).all():
            if a.customer_id not in closed_ids:
                self.alias_map[a.alias] = a.customer_id

        for c in self.session.query(Customer) \
                .filter(Customer.is_closed.is_(False)).all():
            self.cust_rep[c.id] = norm_person(c.rep_name)
            k = canon(c.name)
            if not k:
                continue
            self.full2cids[k].add(c.id)
            body = k[1:] if k.startswith(MARK) else k
            if '(' in body:
                pre = body.split('(')[0]
                if pre:
                    pk = (MARK if k.startswith(MARK) else '') + pre
                    self.pre2cids[pk].add(c.id)
            if c.rep_name:
                self.rep2cids[norm_person(c.rep_name)].add(c.id)

    def match(self, raw: str):
        """Returns (customer_id|None, status, note)."""
        # 0) alias exact (학습된 별칭)
        for cd in [raw, raw.strip()]:
            if cd in self.alias_map:
                return self.alias_map[cd], 'exact', f'별칭:{cd}'

        # A) 상호 + 대표자
        has_paren = '(' in raw
        if has_paren:
            person = strip_suffix(canon(raw.split('(')[0]))
        else:
            person = strip_suffix(canon(raw))
        if person.startswith(MARK):
            person = person[1:]
        sc = candidates(raw)

        if person:
            cids: set[int] = set()
            for cd in sc:
                cids |= self.full2cids.get(cd, set())
                cids |= self.pre2cids.get(cd, set())
            with_rep = {cid for cid in cids if self.cust_rep.get(cid) == person}
            if len(with_rep) == 1:
                return list(with_rep)[0], 'exact', '상호+대표자 일치'

        # B) 상호 정확 (단일)
        for cd in sc:
            cs = self.full2cids.get(cd, set())
            if len(cs) == 1:
                return list(cs)[0], 'exact', f'상호:{cd.replace(MARK, "(주)")}'
        for cd in sc:
            cs = self.pre2cids.get(cd, set())
            if len(cs) == 1:
                return list(cs)[0], 'exact', f'상호:{cd.replace(MARK, "(주)")}'

        # 모호 (상호 동명 다수) 우선 체크 — 마지막에 ambiguous로 표기
        amb = None
        for cd in sc:
            cs = self.full2cids.get(cd, set())
            if len(cs) > 1:
                amb = cd
                break

        # C) 잘림 추정 (deposit이 거래처명의 prefix)
        for cd in sc:
            if len(cd) < 3:
                continue
            matches = []
            for k, cids in self.full2cids.items():
                if len(cids) == 1 and k.startswith(cd) and k != cd:
                    matches.extend(cids)
            if len(set(matches)) == 1:
                return matches[0], 'estimate', f'잘림추정:{cd.replace(MARK, "(주)")}'

        # E) 대표자명 (이름만 있는 입금)
        if person and len(person) >= 2:
            cs = self.rep2cids.get(person, set())
            if len(cs) == 1:
                return list(cs)[0], 'estimate', f'대표자명:{person}'
            elif len(cs) > 1:
                return None, 'ambiguous', f'대표자 {person} 동명 다수'

        if amb:
            return None, 'ambiguous', f'상호 {amb.replace(MARK, "(주)")} 동명 다수'
        return None, 'unmatched', ''
