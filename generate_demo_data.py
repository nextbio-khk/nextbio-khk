# -*- coding: utf-8 -*-
"""데모용 가짜 데이터 생성기.
실제 고객정보(이름·전화번호·상호·아이디)는 전부 무작위로 생성한다.
상품명·회원등급·시트/컬럼 구조는 실제와 동일하게 맞춰 대시보드가 그대로 작동하게 한다.
실행: python generate_demo_data.py  →  회원데이터.xlsx 생성
"""
import random, datetime
from pathlib import Path
import pandas as pd

random.seed(20260622)                      # 재현 가능
HERE  = Path(__file__).parent
TODAY = datetime.date(2026, 6, 20)
JUNE  = datetime.date(2026, 6, 1)

# ── 상품: 기준표의 실제 대표명 사용 (상품명은 개인정보 아님) ──────────
kb = pd.read_excel(HERE / '기준표.xlsx')
repcol = next(c for c in kb.columns if '대표' in str(c))
PRODS = [str(p).strip() for p in kb[repcol].dropna().unique()
         if str(p).strip() and str(p).strip().lower() != 'nan' and '#' not in str(p)]
def price_of(p):
    s = str(p)
    if '이용권' in s: return 50000
    if '선물' in s or 'SET' in s.upper(): return random.choice([32000, 39000, 45000, 52000])
    if '원두' in s and '1kg' in s: return random.choice([28000, 32000, 38000])
    if '원두' in s: return random.choice([12000, 15000, 18000])
    if '커피' in s and '개입' in s: return random.choice([15330, 19800, 22000, 25750])
    if '원액' in s: return random.choice([6875, 7700, 8500, 9900])
    if any(k in s for k in ['글라스', '머들러', '계량컵']): return random.choice([4575, 6000, 8000])
    if any(k in s for k in ['토마토', '주스', '과채']): return random.choice([9900, 14900, 29400])
    return random.choice([6900, 9900, 12000])
PRICE = {p: price_of(p) for p in PRODS}
PROMO_PRODS = [p for p in PRODS if ('커피' in p or '원액' in p or '선물' in p)] or PRODS

# ── 가짜 이름/상호/전화 ────────────────────────────────────────────
SUR = list('김이박최정강조윤장임한오서신권황안송류홍전고문손양배백허남')
GIV = ['민준','서연','도윤','하윤','지우','서윤','지호','하은','준서','수아','지훈','예린','현우','유진',
       '상현','다은','정우','채원','시윤','은서','태현','지원','승현','보경','영호','미경','성수','희정',
       '동현','소율','재민','가은','우진','나윤','준혁','지아','선우','예준','하준','시현','수빈','지민']
B1 = ['해밀','온누리','수아','달빛','아침','초록','마루','다온','루아','벨라','노을','담다','오름','한울','가온','써니','블루','그린']
B2 = ['카페','커피','로스터리','베이커리','브런치','티하우스','다방','스토어','마켓','컴퍼니','에프앤비','푸드']
UPTAE = ['음식점업','도소매','제조업','휴게음식점','카페','도매 및 소매업','농작물재배','서비스업']
def fname(): return random.choice(SUR) + random.choice(GIV)
def bname(): return random.choice(['(주)','','','㈜']) + random.choice(B1) + random.choice(B2)
_ph_used = set()
def phone():
    # 진짜 번호와 절대 안 겹치게 '8'로 시작하는 11자리 가짜 번호 (010 아님 → 대시보드에 숫자 그대로 표시).
    while True:
        p = "8" + "".join(random.choice("0123456789") for _ in range(10))
        if p not in _ph_used:
            _ph_used.add(p); return p

_used = set()
def mkid(base):
    i, n = base, 1
    while i in _used: i = f"{base}{n}"; n += 1
    _used.add(i); return i
def rand_date(a, b):
    return a + datetime.timedelta(days=random.randint(0, max(0, (b - a).days)))

members = []   # 회원 레코드
orders  = []   # 주문 라인
_seq = {}
def ordno(d):
    k = d.strftime('%Y%m%d'); _seq[k] = _seq.get(k, 0) + random.randint(1, 3)
    return f"{k}-{_seq[k]:07d}"
def sheet_for(d, ch):
    if d < JUNE: return '전체 주문 내역'
    return '사업자몰 주문내역' if ch == '사업자몰' else '자사몰 주문내역'
def add_order(mid, grade, ph, uptae, sang, recip, d, ch, prod_list):
    no = ordno(d)
    for pr in prod_list:
        qty = random.choice([1,1,1,2,2,3,5])
        pay = int(PRICE[pr] * qty * random.choice([1,1,1,0.9,0.85]))
        orders.append({'__sheet__': sheet_for(d, ch),
                       '주문번호': no, '주문상품명(옵션포함)': pr, '수량': qty, '수령인': recip,
                       '쿠폰 할인금액': 0, '사용한 적립금액(최종)': 0, '실결제': pay,
                       '주문일': pd.Timestamp(d), '아이디': mid, '회원등급': grade,
                       '전화번호': ph, '업태': uptae, '상호': sang})

FAM_DTS  = (datetime.date(2026,4,20), datetime.date(2026,4,26))   # 패밀리세일(자사몰)
SEOL_DTS = (datetime.date(2026,1,26), datetime.date(2026,2,13))   # 설맞이(임직원)

# ── 1) 일반 소비자 (자사몰) ── 단골/이탈/단발 섞기 ──────────────────
for _ in range(42):
    nm, ph = fname(), phone()
    mid = mkid(random.choice(['kim','lee','park','choi','brew','daily','cafe','bean']) + str(random.randint(100,999)))
    signup = rand_date(datetime.date(2024,1,1), datetime.date(2025,9,1))
    members.append(dict(id=mid, name=nm, grade='일반회원', age=random.randint(23,58),
                        phone=ph, uptae='', sang='', signup=signup, sheets=['회원정보']))
    roll = random.random()
    if roll < 0.18:                              # 단발(신규 미전환): 1회, 1~5개월 전
        d = rand_date(datetime.date(2026,2,1), datetime.date(2026,5,15))
        add_order(mid,'일반회원',ph,'','',nm,d,'자사몰',random.sample(PRODS,1))
        continue
    churn = roll < 0.55                          # 이탈: 마지막 주문 오래됨
    d = signup + datetime.timedelta(days=random.randint(5,30))
    last_end = datetime.date(2025,11,30) if churn else TODAY
    n = random.randint(3,9)
    for _k in range(n):
        if d > last_end: break
        # 패밀리세일 기간이면 할인상품 위주
        infam = FAM_DTS[0] <= d <= FAM_DTS[1]
        pl = random.sample(PROMO_PRODS, random.choice([1,2])) if infam else random.sample(PRODS, random.choice([1,1,2]))
        add_order(mid,'일반회원',ph,'','',nm,d,'자사몰',pl)
        d = d + datetime.timedelta(days=random.randint(22,70))
    if not churn:                                # 최근 주문 보장(이탈 아님)
        add_order(mid,'일반회원',ph,'','',nm,rand_date(datetime.date(2026,4,15),TODAY),'자사몰',random.sample(PRODS,1))
    # 패밀리세일 참여(첫구매→재구매 케이스 일부)
    if random.random() < 0.3:
        add_order(mid,'일반회원',ph,'','',nm,rand_date(*FAM_DTS),'자사몰',random.sample(PROMO_PRODS,random.choice([1,2])))

# ── 2) 사업자(B2B) ── 정기 발주, 일부 사업자몰 6월 발주 ─────────────
biz_migrate = []   # (자사몰 회원, 사업자몰 새 아이디) 같은 전화 → 통합 테스트
for i in range(22):
    nm, ph = fname(), phone()
    sang, uptae = bname(), random.choice(UPTAE)
    grade = random.choice(['파워 사업자','파워 사업자','일반 사업자'])
    mid = mkid(random.choice(['biz','shop','store','corp','mart']) + str(random.randint(100,999)))
    signup = rand_date(datetime.date(2024,1,1), datetime.date(2025,6,1))
    on_bizmall = i < 14
    members.append(dict(id=mid, name=nm, grade=grade, age=random.randint(30,60),
                        phone=ph, uptae=uptae, sang=sang, signup=signup,
                        sheets=(['회원정보','사업자몰 회원정보'] if on_bizmall else ['회원정보'])))
    churn = random.random() < 0.4
    d = signup + datetime.timedelta(days=random.randint(5,25))
    last_end = datetime.date(2025,12,15) if churn else datetime.date(2026,5,31)
    while d <= last_end:
        add_order(mid,grade,ph,uptae,sang,nm,d,'자사몰',random.sample(PRODS,random.choice([1,2,3])))
        d = d + datetime.timedelta(days=random.randint(25,55))
    # 6월 사업자몰 발주 (이주)
    if on_bizmall and not churn:
        for _j in range(random.randint(1,4)):
            add_order(mid,grade,ph,uptae,sang,nm,rand_date(JUNE,TODAY),'사업자몰',random.sample(PRODS,random.choice([1,2])))
        # 일부는 사업자몰에서 '다른 아이디'로 재가입(같은 전화) → 통합 대상
        if random.random() < 0.35:
            nid = mkid('bz' + str(random.randint(1000,9999)))
            biz_migrate.append((nid, nm, ph, sang, uptae, signup))

# 사업자몰 재가입(같은 전화, 새 아이디) — 사업자몰 회원정보에만 + 사업자몰 주문
for nid, nm, ph, sang, uptae, signup in biz_migrate:
    members.append(dict(id=nid, name=nm, grade='일반 사업자', age=random.randint(30,60),
                        phone=ph, uptae=uptae, sang=sang, signup=rand_date(JUNE,datetime.date(2026,6,10)),
                        sheets=['사업자몰 회원정보']))
    for _j in range(random.randint(1,3)):
        add_order(nid,'일반 사업자',ph,uptae,sang,nm,rand_date(JUNE,TODAY),'사업자몰',random.sample(PRODS,random.choice([1,2])))

# ── 3) 임직원 ── 설맞이 이벤트 기간 다회 구매 ──────────────────────
for _ in range(10):
    nm, ph = fname(), phone()
    mid = mkid('emp' + str(random.randint(100,999)))
    signup = rand_date(datetime.date(2023,6,1), datetime.date(2024,12,1))
    members.append(dict(id=mid, name=nm, grade='임직원', age=random.randint(25,50),
                        phone=ph, uptae='', sang='', signup=signup, sheets=['회원정보']))
    # 평소 가끔 구매
    d = signup + datetime.timedelta(days=random.randint(10,40))
    while d <= TODAY:
        if random.random() < 0.5:
            add_order(mid,'임직원',ph,'','',nm,d,'자사몰',random.sample(PRODS,1))
        d = d + datetime.timedelta(days=random.randint(40,90))
    # 설맞이 이벤트: 여러 번 구매(상품권 순위)
    for _j in range(random.randint(1,7)):
        add_order(mid,'임직원',ph,'','',nm,rand_date(*SEOL_DTS),'자사몰',random.sample(PRODS,random.choice([1,2])))

# ── 4) 명예회원 / 서포터즈 (등급 → 일반 매핑) ──────────────────────
for _ in range(12):
    nm, ph = fname(), phone()
    grade = random.choice(['명예회원','패밀리 서포터즈','나눔 서포터즈'])
    mid = mkid(random.choice(['mem','fan','sup']) + str(random.randint(100,999)))
    signup = rand_date(datetime.date(2024,1,1), datetime.date(2025,10,1))
    members.append(dict(id=mid, name=nm, grade=grade, age=random.randint(25,55),
                        phone=ph, uptae='', sang='', signup=signup, sheets=['회원정보']))
    for _j in range(random.randint(1,5)):
        add_order(mid,grade,ph,'','',nm,rand_date(signup,TODAY),'자사몰',random.sample(PRODS,1))

# ── 5) 비회원 게스트 주문 ──────────────────────────────────────────
for _ in range(12):
    nm, ph = fname(), phone()
    d = rand_date(datetime.date(2025,1,1), TODAY)
    add_order('', '비회원', ph, '', '', nm, d, ('사업자몰' if d>=JUNE and random.random()<0.3 else '자사몰'),
              random.sample(PRODS, random.choice([1,2])))

# ════════════════════════════════════════════════════════════════
# 시트로 정리해 엑셀 저장
# ════════════════════════════════════════════════════════════════
odf = pd.DataFrame(orders)
ORD_COLS = ['주문번호','주문상품명(옵션포함)','수량','수령인','쿠폰 할인금액',
            '사용한 적립금액(최종)','실결제','주문일','아이디','회원등급','전화번호','업태','상호']

def member_rows(sheet):
    rows = []
    for mm in members:
        if sheet not in mm['sheets']:
            continue
        base = dict(이름=mm['name'], 나이=mm['age'], 아이디=mm['id'],
                    휴대폰번호=mm['phone'], 업태=mm['uptae'], 상호=mm['sang'],
                    최종접속일=pd.Timestamp(rand_date(datetime.date(2026,1,1), TODAY)),
                    회원가입일=pd.Timestamp(mm['signup']))
        if sheet == '회원정보':
            base['회원등급'] = mm['grade']
        else:  # 사업자몰 회원정보: 회원등급 없음, 최종주문일 있음
            base['최종주문일'] = pd.Timestamp(rand_date(JUNE, TODAY))
        rows.append(base)
    return pd.DataFrame(rows)

MEM_COLS  = ['이름','회원등급','나이','아이디','휴대폰번호','업태','상호','최종접속일','회원가입일']
BMEM_COLS = ['아이디','이름','나이','휴대폰번호','업태','상호','최종접속일','최종주문일','회원가입일']

out = HERE / '회원데이터.xlsx'
with pd.ExcelWriter(out, engine='openpyxl') as xw:
    for sh in ['전체 주문 내역','자사몰 주문내역','사업자몰 주문내역']:
        part = odf[odf['__sheet__'] == sh][ORD_COLS].sort_values('주문일').reset_index(drop=True)
        part.to_excel(xw, sheet_name=sh, index=False)
    member_rows('사업자몰 회원정보')[BMEM_COLS].to_excel(xw, sheet_name='사업자몰 회원정보', index=False)
    member_rows('회원정보')[MEM_COLS].to_excel(xw, sheet_name='회원정보', index=False)

print("✅ 회원데이터.xlsx 생성 완료 (가짜 데이터)")
print(f"   회원 {len(members)}명  ·  주문 라인 {len(orders)}건")
for sh in ['전체 주문 내역','자사몰 주문내역','사업자몰 주문내역']:
    print(f"   {sh}: {int((odf['__sheet__']==sh).sum())}줄")
print(f"   회원정보: {sum('회원정보' in m['sheets'] for m in members)}명  ·  사업자몰 회원정보: {sum('사업자몰 회원정보' in m['sheets'] for m in members)}명")
