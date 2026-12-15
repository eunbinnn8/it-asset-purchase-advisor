# -*- coding: utf-8 -*-
"""분석 결과를 엑셀 문서로 만든다. 파워포인트는 deck.py."""
import os, re, shutil, zipfile
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as CL
from engine import won, NETSRV

FONT = '맑은 고딕'
DARK, LIGHT, LINE = '0F3D3E', 'E8F1F0', 'C9D6D5'
FILLS = {'긴급': 'F8D3C5', '높음': 'FCE9C8', '보통': 'E8F1F0'}
WON, DAY, PCT = '#,##0', 'yyyy-mm-dd', '0.0%'
side = Side(style='thin', color=LINE); BOX = Border(left=side, right=side, top=side, bottom=side)


class F:
    """수식과 그 계산값. 엑셀을 열기 전에도(미리보기, 제한된 보기) 값이 보이도록 함께 저장한다."""
    def __init__(self, f, v): self.f, self.v = f, v


class Book:
    def __init__(self): self.wb = Workbook(); self.wb.remove(self.wb.active); self.cache = {}

    def put(self, ws, r, c, v, fmt=None, bold=False, color='000000', fill=None, wrap=False, align=None, box=True, size=10):
        x = ws.cell(r, c)
        if isinstance(v, F): self.cache[ws.title, x.coordinate] = v.v; v = v.f
        x.value = v; x.font = Font(name=FONT, size=size, bold=bold, color=color); x.alignment = Alignment(vertical='center', wrap_text=wrap, horizontal=align, indent=1 if isinstance(v, str) and not align and box else 0)
        if fmt: x.number_format = fmt
        if fill: x.fill = PatternFill('solid', fgColor=fill)
        if box: x.border = BOX
        return x

    def title(self, name, title, note, color=None):
        ws = self.wb.create_sheet(name); ws.sheet_view.showGridLines = False
        self.put(ws, 1, 1, title, bold=True, size=16, color=DARK, box=False); ws.row_dimensions[1].height = 28
        self.put(ws, 2, 1, note, color='595959', box=False)
        return ws

    def table(self, ws, r0, cols, rows, total=(), prio=None, freeze=True, filt=True):
        """cols: (제목, 너비, 서식, 줄바꿈). total: 합계를 낼 열 번호(1부터)"""
        for c, (h, w, *_) in enumerate(cols, 1):
            self.put(ws, r0, c, h, bold=True, color='FFFFFF', fill=DARK, wrap=True, align='center')
            if w: ws.column_dimensions[CL(c)].width = w
        ws.row_dimensions[r0].height = 30
        for i, row in enumerate(rows, r0 + 1):
            for c, v in enumerate(row, 1):
                fmt = cols[c - 1][2] if len(cols[c - 1]) > 2 else None; wrap = len(cols[c - 1]) > 3 and cols[c - 1][3]
                self.put(ws, i, c, v, fmt, wrap=wrap, align='center' if fmt == DAY else None, fill=FILLS.get(v) if prio == c else None)
            n = max([1] + [str(v.v if isinstance(v, F) else v).count('\n') + 1 + int(sum(2 if ord(ch) > 255 else 1 for ch in str(v)) / max(1, cols[c][1] or 10)) for c, v in enumerate(row) if len(cols[c]) > 3 and v])
            ws.row_dimensions[i].height = min(400, max(18, 15.5 * n))
        last = r0 + len(rows)
        if total and rows:
            for c in range(1, len(cols) + 1): self.put(ws, last + 1, c, '합계' if c == 1 else None, bold=True, fill=LIGHT)
            for c in total:
                v = sum((x.v if isinstance(x, F) else x) or 0 for x in (row[c - 1] for row in rows))
                self.put(ws, last + 1, c, F('=SUM(%s%d:%s%d)' % (CL(c), r0 + 1, CL(c), last), v), WON, bold=True, fill=LIGHT)
        if not rows: self.put(ws, r0 + 1, 1, '해당 항목이 없습니다.', box=False)
        if freeze: ws.freeze_panes = ws.cell(r0 + 1, 1)
        if filt and rows: ws.auto_filter.ref = 'A%d:%s%d' % (r0, CL(len(cols)), last)
        ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = 9; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.print_title_rows = '%d:%d' % (r0, r0)
        return last

    def save(self, path):
        self.wb.calculation.fullCalcOnLoad = True
        tmp = path + '.tmp'
        try:
            self.wb.save(tmp)
            names = {'xl/worksheets/sheet%d.xml' % i: ws.title for i, ws in enumerate(self.wb.worksheets, 1)}
            out = path + '.new'
            with zipfile.ZipFile(tmp) as a, zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as b:
                for n in a.namelist():
                    d = a.read(n)
                    if n in names:
                        t = names[n]
                        d = re.sub(r'(<c r="([A-Z]+\d+)"[^>]*>)(<f>.*?</f>)<v\s*/?>(?:</v>)?', lambda m: '%s%s<v>%r</v>' % (m[1], m[3], self.cache.get((t, m[2]), 0)), d.decode('utf-8'), flags=re.S).encode('utf-8')
                    b.writestr(n, d)
            os.replace(out, path)
        finally:
            for p in (tmp, path + '.new'):
                if os.path.exists(p): os.remove(p)
        return path


def mv_text(n):
    return '\n'.join(['%s에서 %s%d개 받기' % (m['frm'], '' if m['pn'] == n['pn'] else m['pn'] + ' ', m['q']) for m in n['inn']] + ['%s에 %d개 보내기' % (m['to'], m['q']) for m in n['out']])


def brief(o):
    """한 칸에 들어가는 짧은 의견"""
    t = []; n = o['n']
    if mv_text(n): t.append(mv_text(n).replace('\n', ', ') + '.')
    if n['alt']: t.append('같은 사업장의 대체 모델 여유분 %d개로 먼저 교체.' % n['alt'])
    if o['buy']: t.append('%s %d개를 %s에 발주.' % (o['buy_pn'], o['buy'], o['when']))
    if n['keep']: t.append('구형 %d개는 임시 예비품으로 보관.' % n['keep'])
    if o['last']: t.append('%s 판매 종료 전 예비품 약 %d개 추가 확보 검토.' % (o['last']['date'], o['last']['q']))
    t += o['why']
    if (o['stale'] or 0) > 365: t.append('실사 %d일 경과, 실물 확인 필요.' % o['stale'])
    return ' '.join(t) or '예비품과 장비 상태가 기준을 충족합니다.'


def opinion(e, path):
    """구매 검토 의견서"""
    b = Book(); S = e.summary(); ws = b.title('요약', '전산장비 구매 검토 의견서', '기준일 %s, 금액은 부가세 별도, 환율 %s원 (%s)' % (e.today, format(e.fx, ',.2f'), e.fx_src))
    d = b.title('품목별 의견', '품목별 의견', '사업장과 품번마다 한 줄입니다. 적정 단가는 추정값이므로 발주 전에 견적으로 확인하세요.')
    cols = [('우선순위', 9), ('결론', 22), ('사업장', 14), ('품명', 38), ('현재 품번', 20), ('메이커', 11), ('사용 중', 8, WON), ('예비품', 8, WON), ('수리 중', 8, WON), ('예비품 목표', 8, WON), ('평균 사용 기간(년)', 10, '0.0'), ('예상 수명(년)', 9, '0.0'),
            ('구매 품번', 20), ('구매 수량', 8, WON), ('적정 단가', 13, WON), ('예상 금액', 15, WON), ('협상 하한', 13, WON), ('협상 상한', 13, WON), ('가격 신뢰도', 9), ('발주 시점', 22), ('발주 기한', 12, DAY), ('공장 간 이동', 26, None, True), ('EOS', 32, None, True), ('범용성', 8), ('의견', 70, None, True)]
    rows = []
    for i, o in enumerate(e.ops, 5):
        n, P = o['n'], o['price']; y = o['buy']
        rows.append([o['pri'], o['act'], o['site'], o['name'], o['pn'], o['maker'], o['use'], o['spare'], o['bad'], n['tgt'], o['age'], None if n['cons'] else n['L'], o['buy_pn'] if y else None, y, P['fair'] if y else None, F('=N%d*O%d' % (i, i), o['amount']) if y else 0,
                     P['low'] if y else None, P['high'] if y else None, P['conf'] if y else None, o['when'], o['due'] if y else None, mv_text(n) or None, o['eos']['text'], o['vers']['grade'], brief(o)])
    last = b.table(d, 4, cols, rows, (14, 16), prio=1); d.freeze_panes = 'E5'; rng = lambda c: "'품목별 의견'!$%s$5:$%s$%d" % (c, c, last)
    # 요약
    R = [('구매 제안 건수', F('=COUNTIF(%s,">0")' % rng('N'), S['buy_n']), '건'), ('구매 제안 수량', F('=SUM(%s)' % rng('N'), S['buy_q']), '개'), ('예상 구매 금액', F('=SUM(%s)' % rng('P'), S['buy_amt']), '원'),
         ('긴급 건수', F('=COUNTIF(%s,"긴급")' % rng('A'), sum(o['pri'] == '긴급' for o in e.ops)), '건'), ('공장 간 이동 수량', S['move_q'], '개'), ('이동으로 줄인 구매 금액(추정)', S['save'], '원'), ('폐기 제안 수량', S['dis_q'], '개'), ('폐기 대상 취득가', S['dis_acq'], '원'), ('폐기 대상 추정 장부가', S['dis_book'], '원'), ('예상 중고 매각가', S['dis_sell'], '원'), ('마지막 실사가 1년을 넘은 항목', S['stale'], '건')]
    b.table(ws, 4, [('항목', 34), ('값', 20, WON), ('단위', 16)], R, freeze=False, filt=False)
    r = 18; b.put(ws, r - 1, 1, '사업장별 구매 제안', bold=True, size=12, box=False); g = []
    for i, s in enumerate(e.site, r + 1):
        O = [o for o in e.ops if o['site'] == s]
        g.append([s, F('=SUMIFS(%s,%s,A%d)' % (rng('P'), rng('C'), i), sum(o['amount'] for o in O)), F('=SUMIFS(%s,%s,A%d)' % (rng('N'), rng('C'), i), sum(o['buy'] for o in O))])
    b.table(ws, r, [('사업장', 34), ('예상 금액(원)', 20, WON), ('수량(개)', 16, WON)], g, (2, 3), freeze=False, filt=False)
    r = r + len(g) + 4; b.put(ws, r - 1, 1, '결론별 항목 수', bold=True, size=12, box=False); acts = defaultdict(int)
    for o in e.ops: acts[o['act']] += 1
    b.table(ws, r, [('결론', 34), ('항목 수', 20, WON)], [[k, F('=COUNTIF(%s,A%d)' % (rng('B'), i), v)] for i, (k, v) in enumerate(sorted(acts.items(), key=lambda x: -x[1]), r + 1)], (2,), freeze=False, filt=False)
    ws.page_setup.orientation = 'portrait'; ws.page_setup.fitToHeight = 1
    # 산출 근거
    w = b.title('금액 산출 근거', '금액 산출 근거', '사내 이력, 국내 시세, 해외 시세를 섞어 계산했습니다. 중고 시세와 사양이 다른 판매가는 계산에 넣지 않았습니다.'); rows = []
    for pn in sorted((p for p, q in e.total_buy.items() if q), key=lambda p: -(e.P(p)['fair'] or 0) * e.total_buy[p]):
        P, f = e.P(pn), e.forecast(pn); i = len(rows) + 5
        rows.append([e.nameof(pn), pn, e.maker(pn), e.total_buy[pn], P['fair'], F('=D%d*E%d' % (i, i), (P['fair'] or 0) * e.total_buy[pn]), P['internal'] and round(P['internal']), P['dom'] and round(P['dom']), P['ovs'] and round(P['ovs']), P['used'] and round(P['used']), P['conf'], f[3], f[6], f[12], P['flag'] or None, '\n'.join(P['lines']), '\n'.join(dict.fromkeys(x['링크'] for x in P['links'] if x['링크'])) or None])
    b.table(w, 4, [('품명', 36), ('구매 품번', 20), ('메이커', 11), ('전사 구매 수량', 9, WON), ('적정 단가', 13, WON), ('예상 금액', 15, WON), ('사내 이력 환산', 13, WON), ('국내 시세', 13, WON), ('해외 신품 시세', 13, WON), ('해외 중고 시세', 13, WON), ('신뢰도', 8), ('3개월 전망', 9, PCT), ('6개월 전망', 9, PCT), ('12개월 전망', 9, PCT), ('주의', 36, None, True), ('산출 과정', 80, None, True), ('시세 링크', 60, None, True)], rows, (4, 6)); w.freeze_panes = 'C5'
    # EOS
    w = b.title('EOS 현황', 'EOS 현황', '보유 중인 장비 가운데 EOS 조사 자료가 있는 품번입니다. 비공식 날짜는 제조사에 확인이 필요합니다.'); rows = []; pns = {p for _, p in e.stock if p in e.item and p in e.eos}
    for pn in sorted(pns, key=lambda p: str(e.eos_state(p)['end'] or '9999')):
        x = e.eos_state(pn); h = [(s, r) for (s, p), r in e.stock.items() if p == pn]
        rows.append([x['level'], e.nameof(pn), pn, e.maker(pn), sum(r['사용 중'] for _, r in h), sum(r['예비품'] for _, r in h), x['sale'], x['end'], '공식' if x['off'] else '비공식' if x['end'] else None, x['nxt'], ', '.join(s for s, r in h if r['사용 중']), x['note'], x['url']])
    b.table(w, 4, [('상태', 12), ('품명', 40), ('품번', 20), ('메이커', 10), ('사용 중', 8, WON), ('예비품', 8, WON), ('판매 종료일', 12, DAY), ('지원 종료일', 12, DAY), ('날짜 구분', 9), ('후속 모델', 24, None, True), ('사용 사업장', 34, None, True), ('비고', 46, None, True), ('출처', 50, None, True)], rows)
    w = b.title('고가 청구 점검', '같은 품목의 다른 구매보다 비싸게 청구된 건', '환율, 메모리 시세, 긴급 할증, 수량 할인을 보정한 뒤 %.0f%% 이상 비싼 건입니다. 사양 차이나 납기 조건이 원인일 수 있으니 견적서를 확인하세요.' % (e.cfg['고가청구기준'] * 100))
    b.table(w, 4, [('구매이력 순번', 10), ('품명', 38), ('품번', 20), ('구매 일자', 12, DAY), ('발주 부서', 22), ('수량', 8, WON), ('청구 단가', 14, WON), ('예상 단가', 14, WON), ('초과율', 9, PCT), ('초과 금액', 15, WON), ('청구명', 46, None, True)],
            [[a['no'], a['name'], a['pn'], a['d'], a['dept'], a['q'], round(a['u']), round(a['exp'], -2), F('=G%d/H%d-1' % (i, i), a['u'] / round(a['exp'], -2) - 1), F('=(G%d-H%d)*F%d' % (i, i, i), (round(a['u']) - round(a['exp'], -2)) * a['q']), a['title']] for i, a in enumerate(e.abn, 5)], (10,))
    w = b.title('기준과 출처', '계산 기준과 자료 출처', '가정값은 데이터 폴더의 시장자료.xlsx에서 바꿀 수 있습니다.')
    x = b.table(w, 4, [('기준', 26), ('값', 18), ('설명', 90, None, True)], [[k, str(v)[:10] if k == '기준일' else v, next((q for q in [CFG_NOTE.get(k)] if q), None)] for k, v in e.cfg.items()], freeze=False, filt=False)
    b.table(w, x + 3, [('자료', 26), ('구분', 18), ('내용', 90, None, True), ('링크', 60)], [[s['자료'], s['구분'], s['내용'], s['링크']] for s in e.sources], freeze=False, filt=False)
    return b.save(path)


CFG_NOTE = {'내용연수': '정액법 상각 연수. 회계 기준에 맞게 바꾸세요.', '원달러환율': '온라인으로 갱신하지 않았을 때 쓰는 값', '예비품서비스수준': '조달기간 동안 예비품이 모자라지 않을 확률 목표', 'EOS임박일수': '지원 종료까지 이 일수 이하로 남으면 교체 대상',
            '교체준비월수': '납품 뒤 설치와 전환에 걸리는 기간', '수명초과허용': '예상 수명의 몇 배까지 임시 예비품으로 둘지', '수입부대비율': '해외 시세에 더하는 운송, 통관 등 비용', '중고매입비율': '중고 판매가 대비 매입 업체가 주는 값의 비율', '비망가액': '상각이 끝난 자산의 장부가',
            '이력반영개월': '가격 계산에 쓰는 사내 구매이력 기간', '대량할인10': '10개 이상 구매 할인 가정', '대량할인30': '30개 이상 구매 할인 가정', '긴급할증': '긴급 구매 건에서 빼는 할증 가정', '고가청구기준': '예상 단가보다 이 비율 이상 비싸면 점검 대상', '기준일': '분석 기준 날짜'}


def request(e, path):
    """구매 청구 리스트: 구매이력과 같은 8개 열 뒤에 검토용 열을 붙인다."""
    b = Book(); w = b.title('구매 청구 리스트', '구매 청구 리스트(안)', '기준일 %s, 부가세 별도. 앞 8개 열은 구매이력과 같은 형식입니다. 청구 금액은 추정값이므로 견적을 받은 뒤 확정하세요.' % e.today); rows = []
    B = sorted((o for o in e.ops if o['buy']), key=lambda o: (o['start'], -o['score']))
    for i, o in enumerate(B, 5):
        s = e.stock[o['site'], o['pn']]; spec = e.info.get(o['buy_pn'], {}).get('spec') or '구매이력이 없는 대체 모델입니다. 견적 요청 때 사양을 확정하세요.'; dep = str(s.get('관리 부서') or '')
        why = '노후·지원 종료 교체' if o['n']['b_rep'] else '예비품 확보'
        rows.append([i - 4, o['buy_name'], o['buy_pn'], F('=I%d*J%d' % (i, i), o['amount']), o['start'], dep if dep.startswith(o['site']) else (o['site'] + ' ' + dep).strip(), '%s %s (%d%s)' % (o['buy_name'], why, o['buy'], e.unitof(o['site'], o['pn'])), spec, o['buy'], o['unit'], e.maker(o['buy_pn']), o['pri'], o['due'], o['price']['low'], o['price']['high'], brief(o)])
    b.table(w, 4, [('순번', 6), ('품명', 38), ('품번', 20), ('청구 금액', 15, WON), ('구매 일자(예정)', 12, DAY), ('발주 부서', 24), ('청구명', 48, None, True), ('세부 스펙', 60, None, True), ('수량', 7, WON), ('적정 단가', 13, WON), ('메이커', 11), ('우선순위', 9), ('발주 기한', 12, DAY), ('협상 하한', 13, WON), ('협상 상한', 13, WON), ('사유', 60, None, True)], rows, (4, 9), prio=12); w.freeze_panes = 'D5'
    return b.save(path)


def moves(e, path):
    """공장 간 이동 요청서"""
    b = Book(); w = b.title('이동 요청 리스트', '공장 간 예비품 이동 요청서(안)', '기준일 %s. 새로 사는 대신 여유 예비품을 옮기는 제안입니다. 운송비는 반영하지 않았습니다.' % e.today); rows = []
    for m in sorted(e.moves, key=lambda m: (m['frm'], m['to'], m['pn'])):
        a, c = e.stock[m['frm'], m['pn']], e.stock.get((m['to'], m['pn'])) or {'예비품': 0, '적정재고': 0, '관리 부서': next((s.get('관리 부서') for (k, _), s in e.stock.items() if k == m['to']), None)}; i = len(rows) + 5; u = e.move_value(m) / m['q']
        rows.append([i - 4, m['frm'], m['to'], e.nameof(m['pn']), m['pn'], m['q'], {'예비품 부족': '예비품 부족 보충', '노후 교체': '노후 장비 교체용'}.get(m['why'], m['why']), u, F('=F%d*H%d' % (i, i), u * m['q']), a['예비품'], a['적정재고'], c['예비품'], c['적정재고'], a.get('예비품 보관 위치'), a.get('관리 부서'), c.get('관리 부서'), a['최근 실사일'], None, None, None])
    b.table(w, 4, [('순번', 6), ('보내는 곳', 14), ('받는 곳', 14), ('품명', 38), ('품번', 20), ('이동 수량', 8, WON), ('사유', 24), ('새로 살 때 단가', 13, WON), ('줄어드는 구매 금액', 15, WON), ('보내는 곳 예비품', 9, WON), ('보내는 곳 적정재고', 9, WON), ('받는 곳 예비품', 9, WON), ('받는 곳 적정재고', 9, WON), ('보관 위치', 22), ('보내는 부서', 20), ('받는 부서', 20), ('보내는 곳 최근 실사일', 12, DAY), ('실물 확인', 10), ('발송일', 12), ('인수 확인', 12)], rows, (6, 9)); w.freeze_panes = 'E5'
    return b.save(path)


def disposal(e, path):
    """폐기 제안 리스트"""
    b = Book(); ws = b.title('사업장 요약', '폐기 제안 리스트(안)', '기준일 %s. 장부가는 %s년 정액법 추정이며 회계 장부와 다를 수 있습니다. 매각가는 추정값입니다.' % (e.today, e.cfg['내용연수']))
    w = b.title('폐기 리스트', '폐기 리스트', '구매 건별로 나눈 목록입니다. 교체 완료 후로 표시된 장비는 새 장비가 정상 가동한 뒤 폐기하세요.'); rows = []
    for i, d in enumerate(e.disposal, 5):
        rows.append([i - 4, d['site'], d['cat'], d['name'], d['pn'], d['maker'], d['q'], d['d'], d['age'], round(d['unit']), F('=G%d*J%d' % (i, i), round(d['unit']) * d['q']), d['book'], d['sell'], F('=M%d-L%d' % (i, i), d['sell'] - d['book']), d['how'], d['why'], d['when'], '필요' if d['wipe'] else '-', d['new'], d['no']])
    last = b.table(w, 4, [('순번', 6), ('사업장', 14), ('분류', 12), ('품명', 38), ('품번', 20), ('메이커', 11), ('수량', 7, WON), ('구매 일자', 12, DAY), ('사용 기간(년)', 9, '0.0'), ('취득 단가', 13, WON), ('취득가', 15, WON), ('추정 장부가', 13, WON), ('예상 매각가', 13, WON), ('예상 처분 손익', 13, '#,##0;[Red]-#,##0'), ('매각가 근거', 12), ('폐기 사유', 30), ('폐기 시기', 13), ('데이터 삭제', 9), ('대체 구매 품번', 20), ('구매이력 순번', 9)], rows, (7, 11, 12, 13, 14)); w.freeze_panes = 'E5'
    rng = lambda c: "'폐기 리스트'!$%s$5:$%s$%d" % (c, c, last); g = []
    for i, s in enumerate(e.site, 5):
        D = [d for d in e.disposal if d['site'] == s]
        g.append([s] + [F('=SUMIFS(%s,%s,$A%d)' % (rng(c), rng('B'), i), sum(v(d) for d in D)) for c, v in (('G', lambda d: d['q']), ('K', lambda d: round(d['unit']) * d['q']), ('L', lambda d: d['book']), ('M', lambda d: d['sell']))])
    b.table(ws, 4, [('사업장', 20), ('수량', 12, WON), ('취득가', 18, WON), ('추정 장부가', 18, WON), ('예상 매각가', 18, WON)], g, (2, 3, 4, 5), freeze=False, filt=False)
    w = b.title('폐기 전 확인', '폐기 전 확인 목록', '빈칸은 담당자가 채웁니다.')
    C = ['자산 번호와 시리얼 번호가 실물과 같은지 확인', '회계 장부의 취득가와 잔존가 확인', '새 장비로 교체를 마치고 정상 가동 확인', '저장장치 데이터 삭제 또는 파기, 확인서 보관', '네트워크 장비 설정 초기화, 라이선스와 유지보수 계약 해지', '다른 사업장에서 쓸 곳이 있는지 마지막 확인', '매각 업체 견적 2곳 이상 비교', '폐기물 처리 업체의 처리 확인서 보관', '자산 대장과 재고현황 파일에서 수량 차감']
    b.table(w, 4, [('순번', 8), ('확인 내용', 64), ('담당자', 14), ('완료일', 14), ('비고', 30)], [[i, c, None, None, None] for i, c in enumerate(C, 1)], freeze=False, filt=False)
    return b.save(path)


def single(e, o, path):
    """품목 하나의 의견서(A4 한 장)"""
    b = Book(); w = b.title('의견서', '구매 검토 의견서', '기준일 %s, 금액은 부가세 별도' % e.today); w.column_dimensions['A'].width = 18; w.column_dimensions['B'].width = 88; r = 4
    for k, v in (('사업장', o['site']), ('품명', o['name']), ('품번', o['pn']), ('메이커', o['maker'])):
        b.put(w, r, 1, k, bold=True, fill=LIGHT); b.put(w, r, 2, v); r += 1
    r += 1; head = None
    for s in e.describe(o).split('\n'):
        if not s: continue
        if s.startswith('['):
            head, s = s[1:].split(']', 1); s = s.strip()
            b.put(w, r, 1, head, bold=True, color='FFFFFF', fill=DARK); b.put(w, r, 2, s or None, bold=True, fill=LIGHT)
        else:
            b.put(w, r, 2, s[2:], wrap=True, box=False); w.row_dimensions[r].height = 16 * (1 + sum(2 if ord(c) > 255 else 1 for c in s) // 102)
        r += 1
    w.page_setup.paperSize = 9; w.page_setup.fitToHeight = 1; w.sheet_properties.pageSetUpPr.fitToPage = True
    return b.save(path)


def safe(s): return re.sub(r'[\\/:*?"<>|]', '_', s)


def make_all(e, folder):
    import deck
    os.makedirs(folder, exist_ok=True); out = []
    for name, fn in (('1. 구매 검토 의견서.xlsx', opinion), ('2. 구매 청구 리스트.xlsx', request), ('3. 공장 간 이동 요청서.xlsx', moves), ('4. 폐기 제안 리스트.xlsx', disposal), ('5. 종합 보고.pptx', deck.build)):
        p = os.path.join(folder, name)
        try: out.append(fn(e, p))
        except PermissionError: raise PermissionError('파일이 열려 있어 저장할 수 없습니다. 닫고 다시 시도하세요: ' + name)
    return out
