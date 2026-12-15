# -*- coding: utf-8 -*-
"""전산장비 구매 분석 엔진: 네 개의 엑셀을 품번·사업장으로 연결해 의견을 만든다."""
import datetime as dt, math, os, re
from collections import defaultdict
from openpyxl import load_workbook

FILES = {'구매이력': '전산장비_구매이력_샘플데이터.xlsx', '재고현황': '전산장비_재고현황_샘플데이터.xlsx',
         'EOS정보': '전산장비_EOS정보_Cisco_HPE.xlsx', '시장자료': '시장자료.xlsx'}
NETSRV = {'서버', '스토리지', '스위치', '코어스위치', '산업용스위치', '스위치부품', '라우터/보안', '무선AP'}
won = lambda v: '-' if v is None else format(int(round(v)), ',') + '원'
r3 = lambda v: None if v is None else (round(v, -3) if v >= 50000 else round(v, -2))


def med(v):
    v = sorted(v); n = len(v)
    return v[n // 2] if n % 2 else (v[n // 2 - 1] + v[n // 2]) / 2


class DataError(Exception):
    pass


def _rows(path, sheet):
    if not os.path.exists(path):
        raise DataError('파일이 없습니다: ' + path)
    try:
        wb = load_workbook(path, data_only=True, read_only=True)
    except PermissionError:
        raise DataError('파일이 잠겨 있습니다. 엑셀에서 닫고 다시 시도하세요: ' + os.path.basename(path))
    try:
        if sheet not in wb.sheetnames:
            raise DataError("'%s' 시트가 없습니다: %s" % (sheet, os.path.basename(path)))
        it = wb[sheet].iter_rows(values_only=True)
        head = [str(h or '').strip() for h in next(it)]
        return head, [dict(zip(head, r)) for r in it if any(v is not None for v in r)]
    finally:
        wb.close()


def _need(head, cols, name):
    miss = [c for c in cols if c not in head]
    if miss:
        raise DataError('%s에 필요한 열이 없습니다: %s' % (name, ', '.join(miss)))


def _date(v):
    if isinstance(v, dt.datetime): return v.date()
    if isinstance(v, dt.date): return v
    if isinstance(v, str):
        m = re.match(r'\s*(\d{4})[-./](\d{1,2})[-./](\d{1,2})', v)
        if m: return dt.date(*map(int, m.groups()))
    return None


def add_months(d, n):
    y, m = divmod(d.year * 12 + d.month - 1 + int(n), 12)
    return dt.date(y, m + 1, min(d.day, 28))


def quarter(d):
    return '%d-Q%d' % (d.year, (d.month + 2) // 3)


class Engine:
    def __init__(self, folder, fx=None, online=None):
        """fx=(환율, 기준일, 출처), online=온라인 조회 결과 목록(조사시세 시트와 같은 열)"""
        self.warn = []
        self.fx_src = '시장자료.xlsx'
        self._load(folder)
        if fx:
            self.fx, self.fx_src = fx[0], '%s (%s)' % (fx[2], fx[1])
        new = defaultdict(list)
        for r in online or []: new[r['품번'], r['출처']].append(r)
        for (pn, src), R in new.items():  # 같은 판매처의 옛 조사값은 새 값으로 교체
            self.market[pn] = [x for x in self.market[pn] if x['출처'] != src] + R
        self.analyze()

    # ---------------------------------------------------------------- 불러오기
    def _load(self, folder):
        p = lambda k: os.path.join(folder, FILES[k])
        self.cfg = {r['항목']: r['값'] for r in _rows(p('시장자료'), '설정')[1]}
        self.today = _date(self.cfg.get('기준일')) or dt.date.today()
        self.fx = float(self.cfg['원달러환율'])
        self.item = {str(r['품번']): r for r in _rows(p('시장자료'), '품목기준')[1]}
        self.cat = {r['분류']: r for r in _rows(p('시장자료'), '분류기준')[1]}
        self.site = {r['사업장']: r for r in _rows(p('시장자료'), '사업장환경')[1]}
        self.idx = {r['분기']: r for r in _rows(p('시장자료'), '지수')[1]}
        self.market = defaultdict(list)
        for r in _rows(p('시장자료'), '조사시세')[1]: self.market[str(r['품번'])].append(r)
        self.sources = _rows(p('시장자료'), '자료출처')[1]

        h, rows = _rows(p('구매이력'), '구매이력')
        _need(h, ['품명', '품번', '청구 금액', '구매 일자', '발주 부서', '청구명', '세부 스펙'], '구매이력')
        self.buys = []
        for i, r in enumerate(rows, 2):
            d, amt = _date(r['구매 일자']), r['청구 금액']
            m = re.search(r'\((\d+)\s*([^\d)]*)\)\s*$', str(r['청구명'] or ''))
            q = r.get('수량') or (int(m.group(1)) if m else None)
            if not d or not isinstance(amt, (int, float)) or not q or not r['발주 부서']:
                self.warn.append('구매이력 %d행 제외: 날짜, 금액, 수량, 부서 중 읽을 수 없는 값이 있습니다.' % i); continue
            self.buys.append(dict(no=r.get('순번'), pn=str(r['품번']), name=r['품명'], amt=amt, q=int(q), u=amt / q, d=d, dept=r['발주 부서'],
                                  site=str(r['발주 부서']).split()[0], title=r['청구명'], spec=r['세부 스펙'], urgent='긴급' in str(r['청구명'])))
        if not self.buys: raise DataError('구매이력에서 읽을 수 있는 행이 없습니다.')
        h, rows = _rows(p('재고현황'), '재고현황')
        _need(h, ['사업장', '품명', '품번', '사용 중', '예비품', '고장·수리 중', '적정재고', '최근 실사일'], '재고현황')
        self.stock = {}
        for r in rows:
            r['품번'] = str(r['품번'])
            for k in ('사용 중', '예비품', '고장·수리 중', '적정재고'): r[k] = int(r[k] or 0)
            self.stock[r['사업장'], r['품번']] = r
        self.eos = {}
        for r in _rows(p('EOS정보'), 'EOS정보')[1]:
            self.eos[str(r['품번'])] = dict(sale=_date(r['판매 종료일']), off=_date(r['지원 종료일 (제조사 공식)']), ref=_date(r['참고 지원 종료일 (비공식)']),
                                          res=r['조사 결과'], nxt=r['후속 모델'], basis=r['근거'], note=r['비고'], url=r['출처'])
        self.info = {b['pn']: b for b in self.buys}
        for pn in sorted({k[1] for k in self.stock} - set(self.item)):
            self.warn.append('%s: 시장자료.xlsx의 품목기준 시트에 없어 분석에서 제외했습니다. 한 줄 추가하면 분석됩니다.' % pn)

    # ---------------------------------------------------------------- 기준값
    def catof(self, pn): return self.item[pn]['분류']
    def C(self, pn): return self.cat[self.catof(pn)]
    def nameof(self, pn): return self.item[pn]['품명']

    def maker(self, pn):
        n = self.nameof(pn)
        for a, b in (('HPE', 'HPE'), ('HP', 'HP'), ('Cisco', 'Cisco'), ('NVIDIA', 'NVIDIA'), ('LG', 'LG'), ('LS', 'LS전선'), ('삼성', '삼성전자')):
            if n.startswith(a): return b
        return n.split()[0]

    def life(self, site, pn):
        """가동시간과 설치 환경을 반영한 예상 수명(년), 하루 가동시간, 환경 계수"""
        c, s = self.C(pn), self.site.get(site, {})
        h = 24 if c['하루 가동시간(사무)'] == 24 else float(s.get('하루 가동시간') or 24)
        env = float(s.get('현장 환경 계수') or 1) if c['설치 환경'] != '전산실' else 1.0
        return c['24시간 가동 수명(년)'] * (24 / h) ** .3 * env, h, env

    def fail(self, site, pn, age):
        """향후 1년 고장 확률: 기본 고장률 + 노후 고장(와이블 분포, 예상 수명까지 누적 30%)"""
        L = self.life(site, pn)[0]
        R = lambda t: math.exp(math.log(.7) * (t / L) ** 2)
        return min(.9, self.C(pn)['기본 연간 고장률'] + 1 - R(age + 1) / R(age))

    def _ix(self, d, col):
        ks = sorted(self.idx); q = min(max(quarter(d), ks[0]), ks[-1])
        return float(self.idx[q][col])

    def factor(self, pn, d0, d1=None):
        """d0 시점 가격을 d1(기본 오늘) 가격으로 바꾸는 배수와 요인별 값. 미래 환율은 현재 수준 유지."""
        c = self.C(pn); d1 = d1 or self.today
        fx0 = self._ix(d0, '원/달러') if quarter(d0) < quarter(self.today) else self.fx
        g = lambda col, k: (self._ix(d1, col) / self._ix(d0, col)) ** float(c[k] or 0)
        parts = {'환율': (self.fx / fx0) ** float(c['환율 반영'] or 0), '물가': g('소비자물가(2020=100)', '물가 반영'), 'DRAM': g('DRAM 계약가(2019=100)', 'DRAM 반영'),
                 'NAND': g('NAND 계약가(2019=100)', 'NAND 반영'), '서버지수': g('서버 가격지수(2025.1=100)', '서버지수 반영')}
        return math.prod(parts.values()), parts

    def disc(self, q): return self.cfg['대량할인30'] if q >= 30 else self.cfg['대량할인10'] if q >= 10 else 0

    def _norm(self, b):
        """긴급 할증과 수량 할인을 뺀 1개 기준 단가"""
        return b['u'] / (1 + self.cfg['긴급할증'] if b['urgent'] else 1) / (1 - self.disc(b['q']))

    # ---------------------------------------------------------------- 적정가
    def price(self, pn, qty=1):
        out = dict(pn=pn, qty=qty, internal=None, dom=None, ovs=None, used=None, fair=None, low=None, high=None, lines=[], links=[], conf='낮음', n=0, flag='')
        src = pn; H = [b for b in self.buys if b['pn'] == pn]
        if not H and self.item[pn].get('가격 참조 품번'):
            src = self.item[pn]['가격 참조 품번']; H = [b for b in self.buys if b['pn'] == src]
        lim = add_months(self.today, -int(self.cfg['이력반영개월']))
        R = [b for b in H if b['d'] >= lim] or H
        if R:
            A = sorted((self._norm(b) * self.factor(src, b['d'])[0], .5 ** ((self.today - b['d']).days / 365)) for b in R)
            half, acc = sum(w for _, w in A) / 2, 0
            for v, w in A:
                acc += w
                if acc >= half: out['internal'] = v; break
            out['n'] = len(R); last = max(R, key=lambda b: b['d']); f, parts = self.factor(src, last['d'])
            out['lines'].append('사내 구매이력 %d건을 오늘 가치로 환산한 값(최근 구매일수록 크게 반영): %s%s' % (len(R), won(r3(out['internal'])), '' if src == pn else ' (비슷한 품목 %s의 이력)' % src))
            out['lines'].append('가장 최근 구매 %s, 단가 %s → 오늘 가치 %s (%s)' % (last['d'], won(last['u']), won(r3(self._norm(last) * f)), ', '.join('%s %+.0f%%' % (k, (v - 1) * 100) for k, v in parts.items() if abs(v - 1) >= .005) or '변동 거의 없음'))
        D, S, O, U, refs = [], [], [], [], []
        for r in self.market.get(pn, []):
            usd = r['통화'] == 'USD'
            k = float(r['가격']) * (self.fx * (1 + self.cfg['수입부대비율']) if usd else 1) / (1.1 if r['부가세 포함'] == 'Y' else 1)
            out['links'].append(r)
            (U if r['신품/중고'] == '중고' else refs if r['일치 수준'] == '참고' else O if usd else D if r['일치 수준'] == '정확' else S).append(k)
        base = []  # (값, 가중치)
        if D: out['dom'] = med(D); base.append((out['dom'], .6)); out['lines'].append('국내 판매가(같은 품번, 부가세 제외): %s' % won(r3(out['dom'])))
        elif S: out['dom'] = med(S); base.append((out['dom'], .4)); out['lines'].append('국내 판매가(비슷한 사양 %d건의 중앙값, 부가세 제외): %s' % (len(S), won(r3(out['dom']))))
        if O: out['ovs'] = med(O); base.append((out['ovs'], .1 if D else .3)); out['lines'].append('해외 신품 시세(환율 %s원, 부대비용 %.0f%% 포함): %s' % (format(self.fx, ',.0f'), self.cfg['수입부대비율'] * 100, won(r3(out['ovs']))))
        if U: out['used'] = med(U); out['lines'].append('해외 중고 시세: %s (계산에는 미반영, 협상과 매각 참고)' % won(r3(out['used'])))
        if refs: out['lines'].append('사양이 다른 판매가 %s ~ %s (참고만, 계산에는 미반영)' % (won(r3(min(refs))), won(r3(max(refs)))))
        if out['internal']: base.append((out['internal'], 1 - sum(w for _, w in base)))
        if not base:
            out['lines'].append('가격 자료가 없어 견적이 필요합니다.'); return out
        fair = sum(v * w for v, w in base) / sum(w for _, w in base); dq = self.disc(qty); vals = [v for v, _ in base]
        if dq: out['lines'].append('전사 구매 수량 %d개 → 대량 구매 할인 %.0f%% 가정' % (qty, dq * 100))
        out['fair'] = r3(fair * (1 - dq)); out['low'] = r3(max(min(vals), fair * .6) * (1 - dq)); out['high'] = r3(fair * 1.1 * (1 - dq))
        mk = out['dom'] or out['ovs']
        if mk and out['internal']:
            q = out['internal'] / mk
            if q > 1.6: out['flag'] = '사내 구매가가 시장가의 %.1f배입니다. 2곳 이상에서 비교견적을 받으세요.' % q
            elif q < .65: out['flag'] = '시장가가 사내 구매가보다 크게 올라 과거 단가로는 사기 어려울 수 있습니다.'
        out['conf'] = '높음' if D and out['n'] >= 2 and not out['flag'] else '보통' if (mk and out['internal'] and src == pn) or out['n'] >= 4 and src == pn else '낮음'
        return out

    def P(self, pn):
        if pn not in self.prices: self.prices[pn] = self.price(pn, max(1, self.total_buy.get(pn, 0)))
        return self.prices[pn]

    def forecast(self, pn):
        """3, 6, 12개월 뒤 예상 가격 변화율"""
        return {m: self.factor(pn, self.today, add_months(self.today, m))[0] - 1 for m in (3, 6, 12)}

    # ---------------------------------------------------------------- 단종, 범용성
    def eos_state(self, pn):
        e = self.eos.get(pn)
        if not e: return dict(text='EOS 조사 자료 없음', sale_end=False, sale=None, end=None, off=False, level='자료 없음', nxt=None, note=None, url=None)
        end, off = (e['off'], True) if e['off'] else (e['ref'], False)
        sale_end = bool(e['sale'] and e['sale'] <= self.today) or '단종' in (e['res'] or '')
        t = []
        if e['sale']: t.append('판매 종료일 %s%s' % (e['sale'], '' if sale_end else ' (예정)'))
        elif sale_end: t.append('단종 (날짜 비공개)')
        if end: t.append('지원 종료일 %s%s, %s' % (end, '' if off else ' (비공식)', '%s일 남음' % format((end - self.today).days, ',') if end >= self.today else '%s일 지남' % format((self.today - end).days, ',')))
        if not t: t.append('종료 공지를 찾지 못함' if e['res'] == '종료 공지 미발견' else '확인 필요')
        lv = '공지 미발견' if e['res'] == '종료 공지 미발견' else '확인 필요'
        if end: lv = '지원 종료' if end < self.today else '임박' if (end - self.today).days <= self.cfg['EOS임박일수'] else '지원 중'
        return dict(text=', '.join(t), sale_end=sale_end, sale=e['sale'], end=end, off=off, level=lv, nxt=e['nxt'], note=e['note'], url=e['url'])

    def discontinued(self, pn):
        return self.eos_state(pn)['sale_end'] or bool(self.item[pn].get('대체 구매 품번'))

    def versatility(self, pn):
        ss = {s for (s, p), r in self.stock.items() if p == pn and r['사용 중'] + r['예비품'] > 0}
        mk = {r['출처'] for r in self.market.get(pn, []) if r['일치 수준'] != '참고'}
        v = 40 * len(ss) / max(1, len(self.site)) + min(20, 10 * len(mk)) + float(self.item[pn]['표준성(0~40)'] or 0) - (15 if self.discontinued(pn) else 0)
        return dict(score=max(0, round(v)), grade='높음' if v >= 65 else '보통' if v >= 40 else '낮음', sites=len(ss), market=len(mk))

    # ---------------------------------------------------------------- 분석
    def _lots(self):
        """최근에 산 것부터 남아 있다고 보고 보유 수량을 구매 건에 연결한다."""
        L = defaultdict(list)
        for b in sorted(self.buys, key=lambda b: b['d'], reverse=True): L[b['site'], b['pn']].append(b)
        self.units = {}
        for k, s in self.stock.items():
            if k[1] not in self.item: continue
            tot = s['사용 중'] + s['예비품'] + s['고장·수리 중']; U = []
            for b in L.get(k, []):
                U += [dict(d=b['d'], u=b['u'], no=b['no'], age=(self.today - b['d']).days / 365) for _ in range(min(b['q'], tot - len(U)))]
            if len(U) < tot:
                self.warn.append('%s %s: 보유 %d개 중 %d개만 구매이력과 연결됩니다. 나머지는 가장 오래된 구매와 같은 나이로 계산했습니다.' % (k[0], k[1], tot, len(U)))
                old = U[-1] if U else dict(d=None, u=0, no=None, age=0)
                U += [dict(old) for _ in range(tot - len(U))]
            n = s['예비품']; m = len(U) - s['고장·수리 중']
            self.units[k] = dict(spare=U[:n], use=U[n:m], bad=U[m:])

    def target(self, site, pn, use):
        """예비품 목표(회사 적정재고와 계산값 중 큰 값), 설명, 연간 예상 고장 또는 사용량"""
        c, comp = self.C(pn), self.stock[site, pn]['적정재고']
        if c['소모품'] == 'Y':
            lim = add_months(self.today, -24)
            y = sum(b['q'] for b in self.buys if b['site'] == site and b['pn'] == pn and b['d'] >= lim) / 2
            calc = math.ceil(y * (c['조달기간(월)'] + 2) / 12)
            return max(comp, calc), '최근 2년 평균 사용량 연 %.0f개 기준 %d개, 회사 적정재고 %d개 중 큰 값' % (y, calc, comp), y
        if not use: return 0, '사용 중인 장비가 없어 예비품이 필요 없음', 0
        L = self.life(site, pn)[0]; lam = sum(self.fail(site, pn, 0 if u['age'] >= L else u['age']) for u in use)  # 노후 장비는 교체한 뒤를 가정
        if c['예비품 운영'] != 'Y': return comp, '예비품을 따로 두지 않는 분류여서 회사 적정재고만 적용', lam
        x = lam * c['조달기간(월)'] / 12; s, p = 0, math.exp(-x); cum = p
        while cum < self.cfg['예비품서비스수준'] and s < 99: s += 1; p *= x / s; cum += p
        return max(comp, s), '교체 후 고장 예상 연 %.1f대, 조달 %g개월을 %.0f%% 확률로 버티는 데 %d대, 회사 적정재고 %d대 중 큰 값' % (lam, c['조달기간(월)'], self.cfg['예비품서비스수준'] * 100, s, comp), lam

    def analyze(self):
        self.prices = {}; self.disposal = []
        self._lots(); N = {}
        for (site, pn), g in self.units.items():
            E, c = self.eos_state(pn), self.C(pn); L, h, env = self.life(site, pn)
            cons = c['소모품'] == 'Y'; hard = self.catof(pn) in NETSRV
            tgt, why, lam = self.target(site, pn, g['use'])
            eosr = hard and E['level'] in ('지원 종료', '임박')
            rep = list(g['use']) if eosr else [] if cons else [u for u in g['use'] if u['age'] >= L]
            if eosr: tgt = 0
            ok = [u for u in g['spare'] if cons or (u['age'] < L and not (hard and E['level'] == '지원 종료'))]
            N[site, pn] = dict(site=site, pn=pn, E=E, L=L, hours=h, env=env, cons=cons, tgt=tgt, tgt_why=why, lam=lam, now=0 if cons else sum(self.fail(site, pn, u['age']) for u in g['use']), rep=rep, eosr=eosr, spare_ok=ok,
                               short=max(0, tgt - len(ok)), free=0 if eosr else max(0, len(ok) - tgt), own=0, inn=[], out=[], keep=0, g=g)
        # 1) 사업장 안의 여유 예비품으로 노후 장비 교체
        for n in N.values():
            if n['rep'] and not n['eosr']: n['own'] = min(n['free'], len(n['rep'])); n['free'] -= n['own']
        # 2) 공장 간 이동: 예비품 부족을 먼저, 그다음 노후 교체
        by = defaultdict(list)
        for n in N.values(): by[n['pn']].append(n)
        got = lambda n, w: sum(m['q'] for m in n['inn'] if m['why'] == w)
        self.moves = []
        for pn, G in by.items():
            for stage in ('예비품 부족', '노후 교체'):
                for n in sorted(G, key=lambda n: -len(n['g']['use'])):
                    if n['eosr']: continue
                    need = (n['short'] if stage == '예비품 부족' else len(n['rep']) - n['own'])
                    for m in sorted(G, key=lambda m: -m['free']):
                        q = 0 if m is n else min(need, m['free'])
                        if q > 0:
                            mv = dict(pn=pn, frm=m['site'], to=n['site'], q=q, why=stage)
                            n['inn'].append(mv); m['out'].append(mv); self.moves.append(mv); m['free'] -= q; need -= q
        # 2-1) 대체 모델의 여유 예비품으로 구형 교체(같은 사업장 먼저)
        for n in sorted(N.values(), key=lambda n: (not n['eosr'], -len(n['rep']))):
            nx = self.item[n['pn']].get('대체 구매 품번'); need = len(n['rep']) - n['own'] - got(n, '노후 교체'); n['alt'] = 0
            if not nx or need <= 0 or not self.discontinued(n['pn']): continue
            for m in sorted(by.get(nx, []), key=lambda m: (m['site'] != n['site'], -m['free'])):
                q = min(need, m['free'])
                if q <= 0: continue
                m['free'] -= q; need -= q
                if m['site'] == n['site']: n['alt'] += q; continue
                mv = dict(pn=nx, frm=m['site'], to=n['site'], q=q, why='구형을 대체 모델로 교체'); n['inn'].append(mv); m['out'].append(mv); self.moves.append(mv)
        # 3) 임시 예비품 보관, 남은 부족분은 구매
        self.total_buy = defaultdict(int)
        for n in N.values():
            s, r = n['short'] - got(n, '예비품 부족'), len(n['rep']) - n['own'] - n['alt'] - got(n, '노후 교체') - got(n, '구형을 대체 모델로 교체')
            if not n['eosr'] and n['rep'] and s > 0:
                n['keep'] = min(s, sum(u['age'] < n['L'] * self.cfg['수명초과허용'] for u in n['rep'])); s -= n['keep']
            if n['cons'] and s > 0: s = max(s, math.ceil(n['lam'] / 2))  # 소모품은 반년 사용량 단위로 주문
            nxt, dis = self.item[n['pn']].get('대체 구매 품번'), self.discontinued(n['pn'])
            n.update(b_spare=s, b_rep=r, buy=s + r, buy_pn=nxt if dis and nxt else n['pn'], nosub=dis and not nxt)
            self.total_buy[n['buy_pn']] += n['buy']
        self.ops = sorted((self._opinion(n) for n in N.values()), key=lambda o: (-o['score'], -o['amount']))
        self._disposal(N)
        self._abnormal()

    def _opinion(self, n):
        T, pn, site, E = self.today, n['pn'], n['site'], n['E']; s = self.stock[site, pn]; c = self.C(pn)
        buy, bp = n['buy'], n['buy_pn']; P = self.P(bp); inq = sum(m['q'] for m in n['inn']); outq = sum(m['q'] for m in n['out'])
        fc = self.forecast(bp); lead = c['조달기간(월)']; use = n['g']['use']; nuse = len(use)
        why, start, due, urg = [], None, None, 0
        if n['eosr'] and buy:
            if E['level'] == '지원 종료':
                start, due, urg = T, add_months(T, 3), 3 if E['off'] else 2
                why.append('지원이 이미 끝나 보안 패치와 부품 공급을 기대하기 어렵습니다.' if E['off'] else '지원이 끝난 것으로 추정됩니다(비공식 날짜). 시리얼 번호로 확인한 뒤 발주하세요.')
            else:
                due = max(add_months(E['end'], -int(math.ceil(lead + self.cfg['교체준비월수']))), add_months(T, 1)); start = max(T, add_months(due, -2)); urg = 2
                why.append('지원 종료일 %s 전에 교체를 끝내려면 조달 %g개월과 설치 준비 %d개월이 필요합니다.' % (E['end'], lead, self.cfg['교체준비월수']))
        elif buy:
            if n['b_spare']:
                if not n['spare_ok'] and not inq and s['고장·수리 중']: due, urg = add_months(T, 1), 3; why.append('쓸 수 있는 예비품이 없고 수리 중인 장비가 있어 바로 필요합니다.')
                elif not n['spare_ok'] and not inq and not n['keep']: due, urg = add_months(T, 2), 2; why.append('쓸 수 있는 예비품이 없습니다.')
                else: due, urg = add_months(T, 4), 1; why.append('예비품이 목표보다 부족하지만 일부는 확보되어 있습니다.')
            if n['b_rep']:
                mx = max(u['age'] for u in n['rep']); hot = mx / n['L'] >= 1.25; d2 = add_months(T, 3 if hot else 6)
                due = min(due or d2, d2); urg = max(urg, 2 if hot else 1)
                why.append('예상 수명 %.1f년을 넘긴 장비가 %d대 있습니다(가장 오래된 장비 %.1f년).' % (n['L'], len(n['rep']), mx))
            start = T if urg == 3 else add_months(T, 1)
            if fc[3] >= .015: start = T; why.append('3개월 뒤 가격이 약 %.1f%% 오를 전망이라 앞당겨 사는 편이 유리합니다.' % (fc[3] * 100))
            elif fc[3] <= -.005 and urg == 1: start = min(add_months(T, 3), due); why.append('3개월 뒤 가격이 약 %.1f%% 내릴 전망이라 급하지 않으면 기다리는 편이 낫습니다.' % abs(fc[3] * 100))
            else: why.append('3개월 안의 가격 변화 전망이 %+.1f%%로 작아, 필요 시점에 맞춰 사면 됩니다.' % (fc[3] * 100))
        if buy:
            ns = self.eos_state(bp)['sale']
            if ns and T < ns <= add_months(T, 12): due = min(due, ns); why.append('구매할 모델의 판매 종료일이 %s이므로 그 전에 주문해야 합니다.' % ns)
            start = min(start, due)
        last = None  # 판매 종료 예정 모델의 마지막 구매
        if not n['eosr'] and E['sale'] and T < E['sale'] <= add_months(T, 12) and nuse:
            yrs = ((E['end'] or add_months(E['sale'], 60)) - T).days / 365
            q = math.ceil(sum(self.fail(site, pn, u['age'] + yrs / 2) for u in use) * yrs) - len(n['spare_ok']) - buy
            if q > 0: last = dict(date=E['sale'], q=q)
        if buy and n['b_rep']: act = '이동 후 교체 구매' if inq else '교체 구매'
        elif buy: act = '이동 후 부족분 구매' if inq else '예비품 구매'
        elif inq: act = '구매하지 않고 이동'
        elif last: act = '마지막 구매 검토'
        elif n['own'] or n['alt']: act = '자체 예비품으로 교체'
        elif outq: act = '여유분을 다른 공장에 지원'
        elif n['free'] > 0: act = '구매 중지(여유 있음)'
        else: act = '구매하지 않음'
        amount = (P['fair'] or 0) * buy
        chk = _date(s['최근 실사일']); L24 = c['24시간 가동 수명(년)']
        o = dict(n=n, site=site, pn=pn, name=self.nameof(pn), cat=self.catof(pn), maker=self.maker(pn), act=act, buy=buy, buy_pn=bp, buy_name=self.nameof(bp), start=start, due=due,
                 unit=P['fair'], price=P, amount=amount, eos=E, fc=fc, vers=self.versatility(pn), why=why, urg=urg, inq=inq, outq=outq, last=last, stale=(T - chk).days if chk else None, use=nuse, spare=s['예비품'], bad=s['고장·수리 중'],
                 age=sum(u['age'] for u in use) / nuse if nuse else None, dur='높음' if L24 >= 8 else '보통' if L24 >= 5 else '낮음')
        o['score'] = urg * 100 + (40 if buy or inq else 0) + min(40, amount / 2e6) + (15 if act == '마지막 구매 검토' else 0)
        o['pri'] = {3: '긴급', 2: '높음', 1: '보통'}.get(urg, '높음' if act == '마지막 구매 검토' else '보통' if inq else '-')
        f = lambda d: '%d년 %d월' % (d.year, d.month)
        o['when'] = '-' if not buy else '즉시' if urg == 3 else f(start) if f(start) == f(due) else '%s ~ %s' % (f(start), f(due))
        return o

    def unitof(self, site, pn): return self.stock[site, pn].get('단위') or '개'

    def describe(self, o):
        """화면과 문서에 쓰는 의견 전문"""
        n, P, E, c = o['n'], o['price'], o['eos'], self.C(o['pn']); u = self.unitof(o['site'], o['pn']); L = []
        L.append('[결론] %s%s' % (o['act'], ' (우선순위 %s)' % o['pri'] if o['pri'] != '-' else ''))
        for m in n['inn']: L.append('· %s의 여유 예비품 %s%d%s를 받아 %s에 씁니다.' % (m['frm'], '' if m['pn'] == o['pn'] else self.nameof(m['pn']) + ' ', m['q'], u, '예비품 보충' if m['why'] == '예비품 부족' else '노후 장비 교체'))
        if n['own']: L.append('· 사업장 안의 여유 예비품 %d%s로 노후 장비를 먼저 교체합니다.' % (n['own'], u))
        if n['alt']: L.append('· 같은 사업장의 대체 모델(%s) 여유 예비품 %d%s로 먼저 교체합니다.' % (self.item[o['pn']]['대체 구매 품번'], n['alt'], u))
        for m in n['out']: L.append('· 여유 예비품 %d%s를 %s에 보냅니다.' % (m['q'], u, m['to']))
        if o['buy']:
            L.append('· 구매: %s (%s), 메이커 %s, %d%s (교체용 %d, 예비품용 %d)' % (o['buy_name'], o['buy_pn'], self.maker(o['buy_pn']), o['buy'], u, n['b_rep'], n['b_spare']))
            L.append('· 발주 시점: %s%s' % (o['when'], ' (늦어도 %s)' % o['due']))
            L.append('· 적정 단가 %s, 예상 금액 %s (부가세 별도)' % (won(P['fair']), won(o['amount'])) if P['fair'] else '· 가격 자료가 없어 견적이 필요합니다.')
            if o['buy_pn'] != o['pn']: L.append('· 지금 쓰는 모델은 단종되었거나 구형이어서 대체 모델로 제안합니다. 포트 구성, 라이선스, 기존 장비와의 호환을 확인하세요.')
            if n['nosub']: L.append('· 이 품번은 단종되었고 대체 품번이 정해지지 않았습니다. 재고 보유 업체나 후속 모델 견적을 확인하세요.')
        if n['keep']: L.append('· 교체 대상 중 상태가 괜찮은 %d%s는 임시 예비품으로 남겨 구매를 줄입니다.' % (n['keep'], u))
        if o['last']: L.append('· 판매 종료일 %s 전에 마지막 구매를 검토하세요. 지원 종료까지의 고장에 대비하려면 예비품이 약 %d%s 더 필요합니다(구매 수량에는 미포함).' % (o['last']['date'], o['last']['q'], u))
        if o['act'] in ('구매하지 않음', '구매 중지(여유 있음)', '여유분을 다른 공장에 지원'): L.append('· 예비품과 장비 상태가 기준을 충족해 지금은 살 필요가 없습니다.')
        L += ['', '[현재 상황]', '· %s: 사용 중 %d, 예비품 %d, 수리 중 %d' % (o['site'], o['use'], o['spare'], o['bad'])]
        oth = ['%s 사용 %d, 예비 %d' % (k[0], s['사용 중'], s['예비품']) for k, s in self.stock.items() if k[1] == o['pn'] and k[0] != o['site'] and s['사용 중'] + s['예비품'] > 0]
        L.append('· 다른 사업장: ' + (' / '.join(oth) or '없음'))
        L.append('· 예비품 목표 %d%s: %s' % (n['tgt'], u, '지원이 끝나는 모델이라 예비품을 늘리지 않음' if n['eosr'] else n['tgt_why']))
        if (o['stale'] or 0) > 365: L.append('· 마지막 실사가 %d일 전입니다. 구매나 이동 전에 실물을 확인하세요.' % o['stale'])
        if o['why']: L += ['', '[시점 판단 근거]'] + ['· ' + w for w in o['why']]
        if o['buy'] or o['inq'] or o['last']:
            L += ['', '[금액 산출 근거] %s' % o['buy_pn']] + ['· ' + x for x in P['lines']]
            if P['fair']: L.append('· 적정 단가 %s (협상 범위 %s ~ %s), 신뢰도 %s' % (won(P['fair']), won(P['low']), won(P['high']), P['conf']))
            if P['flag']: L.append('· 주의: ' + P['flag'])
            L.append('· 가격 전망(환율 유지 가정): 3개월 %+.1f%%, 6개월 %+.1f%%, 12개월 %+.1f%%' % tuple(o['fc'][m] * 100 for m in (3, 6, 12)))
        L += ['', '[수명·내구성·범용성]']
        if n['cons']: L.append('· 소모품이라 수명 대신 사용량으로 판단합니다.')
        else:
            L.append('· 하루 %g시간 가동%s 기준 예상 수명 %.1f년 (내구성 %s)' % (n['hours'], '' if n['env'] == 1 else ', 현장 환경 계수 %.2f' % n['env'], n['L'], o['dur']))
            if o['age'] is not None: L.append('· 평균 사용 기간 %.1f년, 평균 남은 수명 약 %.1f년, 지금 상태로 계속 쓸 때 1년 예상 고장 %.1f대' % (o['age'], max(0, n['L'] - o['age']), n['now']))
        v = o['vers']; L.append('· 범용성 %s (%d점): 사업장 %d곳에서 사용, 온라인 판매처 %d곳에서 확인' % (v['grade'], v['score'], v['sites'], v['market']))
        L += ['', '[EOS]', '· ' + E['text']]
        if E['nxt'] and E['nxt'] != '-': L.append('· 후속 모델: ' + E['nxt'])
        if E['note'] and E['note'] != '-': L.append('· ' + E['note'])
        if 'Windows 10' in str(self.info.get(o['pn'], {}).get('spec', '')): L.append('· Windows 10 일반 지원은 2025-10-14에 끝났습니다. Windows 11 업그레이드 여부를 확인하세요.')
        D = [d for d in self.disposal if (d['site'], d['pn']) == (o['site'], o['pn'])]
        if D: L += ['', '[폐기 제안]'] + ['· %s 구매분 %d%s: 취득가 %s, 추정 장부가 %s, 예상 매각가 %s (%s)' % (d['d'] or '날짜 미상', d['q'], u, won(d['acq']), won(d['book']), won(d['sell']), d['why']) for d in D]
        return '\n'.join(L)

    # ---------------------------------------------------------------- 폐기
    def _disposal(self, N):
        R = defaultdict(list)
        for k, n in N.items():
            if n['cons']: continue
            ended = n['E']['level'] == '지원 종료' and self.catof(k[1]) in NETSRV
            keep = {id(u) for u in sorted((u for u in n['rep'] if u['age'] < n['L'] * self.cfg['수명초과허용']), key=lambda u: u['age'])[:n['keep']]}
            for u in n['rep']:
                if id(u) not in keep: R[k, u['no'], u['d'], '지원이 끝나 교체' if ended else '지원 종료 전 교체' if n['eosr'] else '수명 초과로 교체', '교체 완료 후'].append(u)
            for u in n['g']['spare']:
                if u['age'] >= n['L'] or ended: R[k, u['no'], u['d'], '지원이 끝난 예비품' if ended else '수명을 넘긴 예비품', '교체 완료 후' if n['rep'] else '즉시 가능'].append(u)
                elif n['eosr']: R[k, u['no'], u['d'], '교체 후 쓸 곳이 없는 예비품', '교체 완료 후'].append(u)
            for u in n['g']['bad']:
                if u['age'] >= n['L'] * .8 or n['eosr']: R[k, u['no'], u['d'], '노후·단종으로 수리 실익이 낮은 고장품', '즉시 가능'].append(u)
        for (k, no, d, why, when), U in R.items():
            site, pn = k; a, q, acq = U[0]['age'], len(U), U[0]['u']; c, P = self.C(pn), self.P(pn)
            book = max(min(self.cfg['비망가액'], acq), acq * (1 - a / self.cfg['내용연수']))
            if P['used']: sell, how = P['used'] * self.cfg['중고매입비율'], '중고 시세'
            else:
                sell, how = min(P['fair'] or acq, acq * 1.5) * float(c['중고 잔존률'] or 0) * .5 ** (a / 2.5), '잔존률 추정'
                if '지원이 끝' in why: sell *= .6
            if '고장품' in why: sell *= .1
            self.disposal.append(dict(site=site, pn=pn, name=self.nameof(pn), maker=self.maker(pn), cat=self.catof(pn), d=d, age=a, q=q, unit=acq, acq=acq * q, book=round(book * q), sell=r3(min(sell, acq) * q), how=how, why=why, when=when,
                                      wipe=c['데이터 삭제'] == 'Y', new=N[k]['buy_pn'] if N[k]['b_rep'] and '교체' in why and '예비품' not in why else None, no=no))
        so = list(self.site)
        self.disposal.sort(key=lambda d: (so.index(d['site']) if d['site'] in so else 99, d['cat'], d['pn'], str(d['d'])))

    def _abnormal(self):
        """같은 품목의 가까운 시기(1년 6개월) 구매와 비교해 비싸게 청구된 건"""
        self.abn = []; G = defaultdict(list)
        for b in self.buys: G[b['pn']].append(b)
        for pn, H in G.items():
            if pn not in self.item: continue
            now = [(b, self._norm(b) * self.factor(pn, b['d'])[0]) for b in H]
            for b, v in now:
                o = [x for c, x in now if c is not b and abs((c['d'] - b['d']).days) <= 550] or [x for c, x in now if c is not b]
                if len(H) < 3: continue
                e = med(o) / v
                if 1 / e - 1 >= self.cfg['고가청구기준']: self.abn.append(dict(b, exp=b['u'] * e, over=1 / e - 1, loss=b['u'] * (1 - e) * b['q']))
        self.abn.sort(key=lambda x: -x['loss'])

    # ---------------------------------------------------------------- 요약, 질문
    def move_value(self, m):
        nx = self.item[m['pn']].get('대체 구매 품번')
        return (self.P(nx if nx and self.discontinued(m['pn']) else m['pn'])['fair'] or 0) * m['q']

    def summary(self):
        B = [o for o in self.ops if o['buy']]; D = self.disposal
        return dict(sites=len({o['site'] for o in self.ops}), rows=len(self.ops), buy_n=len(B), buy_q=sum(o['buy'] for o in B), buy_amt=sum(o['amount'] for o in B), urgent=sum(o['pri'] == '긴급' for o in B),
                    noprice=sum(not o['unit'] for o in B), move_n=len(self.moves), move_q=sum(m['q'] for m in self.moves), save=sum(map(self.move_value, self.moves)),
                    hold=sum(not o['buy'] and not o['inq'] for o in self.ops), dis_q=sum(d['q'] for d in D), dis_acq=sum(d['acq'] for d in D), dis_book=sum(d['book'] for d in D), dis_sell=sum(d['sell'] for d in D),
                    stale=sum((o['stale'] or 0) > 365 for o in self.ops), abn=len(self.abn))

    SYN = {'피씨': 'PC', '컴퓨터': 'PC', '데스크톱': 'PC', '랩탑': '노트북', '그램': '노트북', 'AP': '무선AP', '와이파이': '무선AP', '방화벽': '라우터/보안', '라우터': '라우터/보안', '키보드': '키보드마우스', '마우스': '키보드마우스',
           '메모리': '메모리', '그래픽카드': 'GPU', '테이프': '백업미디어', '태블릿': '산업용태블릿', '디스크': '디스크', '랜선': 'UTP케이블', '광점퍼': '광케이블', '서버랙': '랙'}
    STOP = ('구매', '사야', '살', '이동', '폐기', '얼마', '언제', '몇', '가격', '금액', '적정', '있', '어때', '해줘', '알려', '목록', '리스트', '의견', '장비', '공장', '교체', '재고', '예비품', '필요', '긴급', '지원', '종료', '실사', '지금', '해야', '하나', '할까', '어디', '보여', 'EOS')

    def search(self, text):
        """문장에서 사업장, 분류, 품번, 의도를 찾아 해당 의견을 고른다."""
        t = text.strip(); U = t.upper(); R = self.ops; self.found = 0
        short = {s: re.sub('공장|물류센터|연구소', '', s) for s in self.site}
        sites = [s for s in self.site if s in t or short[s] in t]
        pns = [p for p in self.item if p.upper() in U]; pns = [p for p in pns if not any(p != q and p.upper() in q.upper() for q in pns)]
        hit, cats = [], set()
        if pns: R = [o for o in R if o['pn'] in pns or o['buy_pn'] in pns]
        else:
            txt = lambda o: (o['name'] + ' ' + o['pn'] + ' ' + o['maker']).upper()
            keys = {**{c: c for c in self.cat}, **self.SYN}
            words = [w for w in re.findall(r'[A-Z0-9][A-Z0-9\-/+]*|[가-힣]+', U)]
            rest = []
            for w in words:
                k = max((k for k in keys if (w == k.upper() if k in ('PC', 'AP') else k.upper() in w)), key=len, default=None)
                if any(short[s] in w for s in sites): continue
                if k: cats.add(keys[k])
                elif len(w) > 1 and not w.startswith(self.STOP): rest.append(w)
            hit = [w for w in rest if any(w in txt(o) for o in self.ops)]
            if rest and not hit and not (sites or cats): return []
            if hit: R = [o for o in R if all(w in txt(o) for w in hit)]
            if cats: R = [o for o in R if any(c == o['cat'] or c in ('메모리', '디스크', '스위치') and c in o['cat'] for c in cats)]
        if sites: R = [o for o in R if o['site'] in sites]
        want = False; self.found = len(R) if (pns or hit or cats or sites) else 0
        def cut(pat, f):
            nonlocal R, want
            if re.search(pat, U): R = [o for o in R if f(o)]; want = True
        K = {(d['site'], d['pn']) for d in self.disposal}
        cut('긴급', lambda o: o['pri'] == '긴급'); cut('이동', lambda o: o['inq'] or o['outq']); cut('폐기', lambda o: (o['site'], o['pn']) in K)
        cut('실사', lambda o: (o['stale'] or 0) > 365); cut('EOS|지원 ?종료', lambda o: o['eos']['level'] in ('지원 종료', '임박'))
        if re.search('사야|구매|살 것', t): want = True; R = [o for o in R if o['buy']] or R
        return R if (pns or hit or cats or sites or want) else []

    def answer(self, text):
        R = self.search(text)
        if not R and self.found: return '말씀하신 장비는 %d건 있지만, 그 가운데 질문한 조건(폐기, 이동, 긴급, 지원 종료, 실사)에 해당하는 것은 없습니다.' % self.found, R
        if not R: return '조건에 맞는 장비를 찾지 못했습니다. 사업장 이름, 장비 종류, 품번 중 하나를 넣어 다시 물어보세요.\n\n예) 구미공장 스위치 사야 해?\n예) C9200L-24T-4G-E 얼마가 적정해?\n예) 평택공장 PC 폐기할 것', R
        B = [o for o in R if o['buy']]; K = {(o['site'], o['pn']) for o in R}; D = [d for d in self.disposal if (d['site'], d['pn']) in K]
        L = ['%d건을 찾았습니다.' % len(R)]; np = sum(not o['unit'] for o in B); m = sum(o['inq'] for o in R)
        if B: L.append('· 구매 제안 %d건, %d개, 예상 %s%s' % (len(B), sum(o['buy'] for o in B), won(sum(o['amount'] for o in B)), ' (견적 필요 %d건 제외)' % np if np else ''))
        else: L.append('· 지금 구매할 것은 없습니다.')
        if m: L.append('· 다른 사업장에서 받아 쓸 수 있는 예비품 %d개' % m)
        if D: L.append('· 폐기 제안 %d개, 취득가 %s, 추정 장부가 %s, 예상 매각가 %s' % (sum(d['q'] for d in D), won(sum(d['acq'] for d in D)), won(sum(d['book'] for d in D)), won(sum(d['sell'] for d in D))))
        L.append('')
        if len(R) <= 2:
            for o in R: L += ['■ %s | %s (%s)' % (o['site'], o['name'], o['pn']), self.describe(o), '']
        else:
            for o in R[:15]:
                x = ', %d개, %s, %s' % (o['buy'], o['when'], won(o['amount']) if o['unit'] else '견적 필요') if o['buy'] else ', %d개 받기' % o['inq'] if o['inq'] else ''
                L.append('■ %s | %s | %s%s' % (o['site'], o['name'], o['act'], x))
            if len(R) > 15: L.append('… 나머지 %d건은 의견 목록에서 볼 수 있습니다.' % (len(R) - 15))
        return '\n'.join(L), R
