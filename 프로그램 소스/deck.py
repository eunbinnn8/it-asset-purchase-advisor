# -*- coding: utf-8 -*-
"""종합 보고.pptx: 빈 양식(template.pptx)에 슬라이드 XML을 직접 추가한다(추가 라이브러리 없음)."""
import io, os, re, sys, zipfile
from collections import defaultdict
from xml.sax.saxutils import escape
from openpyxl import Workbook

E = lambda v: int(round(v * 914400))
NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
res = lambda n: os.path.join(getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__))), n)
col = lambda c: '<a:solidFill><a:schemeClr val="%s"/></a:solidFill>' % c


def money(v):
    return '%.1f억 원' % (v / 1e8) if abs(v) >= 1e8 else '%s만 원' % format(round(v / 1e4), ',')


class Slide:
    def __init__(self, layout): self.layout, self.x, self.id, self.charts = layout, [], 1, []

    def nid(self): self.id += 1; return self.id

    def ph(self, typ, text, idx=None):
        self.x.append('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="%s"%s/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p>%s</a:p></p:txBody></p:sp>' % (
            self.nid(), typ, typ, ' idx="%d"' % idx if idx else '', text if text.startswith('<') else '<a:r><a:rPr lang="ko-KR"/><a:t>%s</a:t></a:r>' % escape(text)))

    def box(self, name, x, y, w, h, paras, fill=None, geom='rect', anchor='t', pad=0, gap=5):
        """paras: (글, 크기, 색, 굵게, 정렬) 목록"""
        P = ''
        for t, sz, c, b, al in paras:
            P += '<a:p><a:pPr algn="%s"><a:spcAft><a:spcPts val="%d"/></a:spcAft></a:pPr><a:r><a:rPr lang="ko-KR" sz="%d" b="%d">%s</a:rPr><a:t>%s</a:t></a:r></a:p>' % (al, gap * 100, sz * 100, b, col(c), escape(t))
        self.x.append('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr%s/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="%s"><a:avLst/></a:prstGeom>%s<a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr wrap="square" lIns="%d" tIns="%d" rIns="%d" bIns="%d" anchor="%s"><a:noAutofit/></a:bodyPr><a:lstStyle/>%s</p:txBody></p:sp>' % (
            self.nid(), escape(name), '' if fill else ' txBox="1"', E(x), E(y), E(w), E(h), geom, col(fill) if fill else '<a:noFill/>', *[E(pad)] * 4, anchor, P or '<a:p><a:endParaRPr lang="ko-KR"/></a:p>'))

    def table(self, x, y, widths, rows, right=(), rh=.4, sz=12):
        def cell(v, i, j):
            head = i == 0; line = ''.join('<a:%s w="0"><a:noFill/></a:%s>' % (k, k) for k in ('lnL', 'lnR', 'lnT')) + '<a:lnB w="6350">%s</a:lnB>' % col('accent5')
            return '<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="%s"/><a:r><a:rPr lang="ko-KR" sz="%d" b="%d">%s</a:rPr><a:t>%s</a:t></a:r></a:p></a:txBody><a:tcPr marL="72000" marR="72000" marT="36000" marB="36000" anchor="ctr">%s%s</a:tcPr></a:tc>' % (
                'r' if j in right else 'l', sz * 100, head, col('bg1' if head else 'tx1'), escape(str(v)), line, col('tx2') if head else '<a:noFill/>')
        T = ''.join('<a:tr h="%d">%s</a:tr>' % (E(rh), ''.join(cell(v, i, j) for j, v in enumerate(r))) for i, r in enumerate(rows))
        self.x.append('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="%d" name="표"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"/><a:tblGrid>%s</a:tblGrid>%s</a:tbl></a:graphicData></a:graphic></p:graphicFrame>' % (
            self.nid(), E(x), E(y), E(sum(widths)), E(rh * len(rows)), ''.join('<a:gridCol w="%d"/>' % E(w) for w in widths), T))

    def chart(self, x, y, w, h, kind, cats, series, fmt='#,##0', alt=''):
        """kind: bar(가로), col(세로), line. series: (이름, 값, 색)"""
        self.charts.append((kind, cats, series, fmt))
        self.x.append('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="%d" name="차트" descr="%s"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rIdC%d"/></a:graphicData></a:graphic></p:graphicFrame>' % (self.nid(), escape(alt), E(x), E(y), E(w), E(h), len(self.charts)))

    def xml(self): return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:sld %s><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>%s</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>' % (NS, ''.join(self.x))


def chart_xml(kind, cats, series, fmt):
    tx = lambda s=1200, c='tx1': '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="%d">%s</a:defRPr></a:pPr><a:endParaRPr lang="ko-KR"/></a:p></c:txPr>' % (s, col(c)); n = len(cats); S = ''; line = kind == 'line'
    for i, (name, vals, c) in enumerate(series):
        L = chr(66 + i)
        S += '<c:ser><c:idx val="%d"/><c:order val="%d"/><c:tx><c:strRef><c:f>Sheet1!$%s$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>%s</c:v></c:pt></c:strCache></c:strRef></c:tx>' % (i, i, L, escape(name))
        S += '<c:spPr><a:ln w="31750" cap="rnd">%s<a:round/></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker>' % col(c) if line else '<c:spPr>%s</c:spPr><c:invertIfNegative val="0"/>' % col(c)
        if not line: S += '<c:dLbls><c:numFmt formatCode="%s" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>%s<c:dLblPos val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>' % (escape(fmt, {'"': '&quot;'}), tx())
        S += '<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$%d</c:f><c:strCache><c:ptCount val="%d"/>%s</c:strCache></c:strRef></c:cat>' % (n + 1, n, ''.join('<c:pt idx="%d"><c:v>%s</c:v></c:pt>' % (j, escape(v)) for j, v in enumerate(cats)))
        S += '<c:val><c:numRef><c:f>Sheet1!$%s$2:$%s$%d</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="%d"/>%s</c:numCache></c:numRef></c:val>%s</c:ser>' % (L, L, n + 1, n, ''.join('<c:pt idx="%d"><c:v>%s</c:v></c:pt>' % (j, v) for j, v in enumerate(vals)), '<c:smooth val="0"/>' if line else '')
    body = '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>%s<c:marker val="1"/><c:axId val="111"/><c:axId val="222"/></c:lineChart>' % S if line else '<c:barChart><c:barDir val="%s"/><c:grouping val="clustered"/><c:varyColors val="0"/>%s<c:gapWidth val="45"/><c:axId val="111"/><c:axId val="222"/></c:barChart>' % (kind, S)
    h = kind == 'bar'; none = '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>'
    ax = '<c:catAx><c:axId val="111"/><c:scaling><c:orientation val="%s"/></c:scaling><c:delete val="0"/><c:axPos val="%s"/><c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/>%s%s<c:crossAx val="222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>' % ('maxMin' if h else 'minMax', 'l' if h else 'b', none, tx())
    ax += '<c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/><c:min val="0"/></c:scaling><c:delete val="%d"/><c:axPos val="%s"/>%s<c:numFmt formatCode="#,##0" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>%s%s<c:crossAx val="111"/><c:crosses val="autoZero"/></c:valAx>' % (0 if line else 1, 't' if h else 'l', '<c:majorGridlines><c:spPr><a:ln w="6350">%s</a:ln></c:spPr></c:majorGridlines>' % col('bg2') if line else '', none, tx())
    leg = '<c:legend><c:legendPos val="t"/><c:overlay val="0"/>%s</c:legend>' % tx() if len(series) > 1 else ''
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="%s"><c:roundedCorners val="0"/><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/>%s%s</c:plotArea>%s<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>' % (REL, body, ax, leg)


def write(slides, path):
    """양식을 복사하면서 슬라이드, 차트, 차트 데이터를 등록한다."""
    src = zipfile.ZipFile(res('template.pptx')); files = {n: src.read(n) for n in src.namelist()}; src.close()
    lay = {}
    for n in files:
        m = re.fullmatch(r'ppt/slideLayouts/(slideLayout\d+\.xml)', n)
        if m: lay[re.search(r'<p:cSld name="([^"]+)"', files[n].decode('utf-8'))[1]] = m[1]
    ct, pr, rl = (files[n].decode('utf-8') for n in ('[Content_Types].xml', 'ppt/presentation.xml', 'ppt/_rels/presentation.xml.rels')); add = ids = rels = ''; k = 0
    if 'Extension="xlsx"' not in ct: add += '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>'
    head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'; over = ''
    for i, s in enumerate(slides, 1):
        files['ppt/slides/slide%d.xml' % i] = s.xml().encode('utf-8')
        over += '<Override PartName="/ppt/slides/slide%d.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' % i
        ids += '<p:sldId id="%d" r:id="rIdS%d"/>' % (255 + i, i); rels += '<Relationship Id="rIdS%d" Type="%s/slide" Target="slides/slide%d.xml"/>' % (i, REL, i)
        R = '<Relationship Id="rId1" Type="%s/slideLayout" Target="../slideLayouts/%s"/>' % (REL, lay[s.layout])
        for j, c in enumerate(s.charts, 1):
            k += 1; R += '<Relationship Id="rIdC%d" Type="%s/chart" Target="../charts/chart%d.xml"/>' % (j, REL, k)
            files['ppt/charts/chart%d.xml' % k] = chart_xml(*c).encode('utf-8'); over += '<Override PartName="/ppt/charts/chart%d.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>' % k
            files['ppt/charts/_rels/chart%d.xml.rels' % k] = (head + '<Relationship Id="rId1" Type="%s/package" Target="../embeddings/chart%d.xlsx"/></Relationships>' % (REL, k)).encode()
            wb = Workbook(); ws = wb.active; ws.title = 'Sheet1'; ws.append([None] + [x[0] for x in c[2]])
            for r in zip(c[1], *[x[1] for x in c[2]]): ws.append(r)
            b = io.BytesIO(); wb.save(b); files['ppt/embeddings/chart%d.xlsx' % k] = b.getvalue()
        files['ppt/slides/_rels/slide%d.xml.rels' % i] = (head + R + '</Relationships>').encode()
    ct = re.sub(r'(<Types[^>]*>)', lambda m: m[1] + add, ct).replace('</Types>', over + '</Types>')
    pr = re.sub(r'<p:sldIdLst\s*/>|<p:sldIdLst>.*?</p:sldIdLst>', '', pr, flags=re.S).replace('</p:sldMasterIdLst>', '</p:sldMasterIdLst><p:sldIdLst>%s</p:sldIdLst>' % ids)
    files['[Content_Types].xml'], files['ppt/presentation.xml'], files['ppt/_rels/presentation.xml.rels'] = ct.encode('utf-8'), pr.encode('utf-8'), rl.replace('</Relationships>', rels + '</Relationships>').encode('utf-8')
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        for n in sorted(files, key=lambda n: n != '[Content_Types].xml'): z.writestr(n, files[n])
    return path


def cut(s, n): return s if len(s) <= n else s[:n - 1].rstrip() + '…'


def build(e, path):
    S = e.summary(); D = []; B = [o for o in e.ops if o['buy']]

    def page(title):
        s = Slide('Title Only'); s.ph('title', title); s.ph('sldNum', '<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="ko-KR"/><a:t>%d</a:t></a:fld>' % (len(D) + 1), 12); D.append(s); return s
    note = lambda s, t, y=6.95: s.box('기준', .5, y, 11, .3, [(t, 11, 'accent4', 0, 'l')])
    s = Slide('Title Slide'); s.ph('ctrTitle', '전산장비 구매·이동·폐기 제안'); s.ph('subTitle', '기준일 %s · 사업장 %d곳, %d개 항목 분석' % (e.today, S['sites'], S['rows']), 1); D.append(s)

    s = page('%d개를 사고, %d개는 공장끼리 옮기고, %d개는 폐기합니다' % (S['buy_q'], S['move_q'], S['dis_q']))
    for i, (v, l, c) in enumerate(((money(S['buy_amt']), '예상 구매 금액 (%d건)' % S['buy_n'], 'tx2'), (money(S['save']), '이동으로 줄이는 구매 금액', 'accent1'), (money(S['dis_acq']), '폐기 대상 취득가', 'accent6'), ('%d건' % S['urgent'], '바로 발주가 필요한 긴급 건', 'accent2'))):
        s.box('수치 %d' % (i + 1), .5 + i * 3.11, 1.6, 3, 1.75, [(v, 30, 'bg1', 1, 'l'), (l, 14, 'bg1', 0, 'l')], fill=c, geom='rect', anchor='ctr', pad=.2)
    tops = sorted(((c, sum(o['amount'] for o in B if o['cat'] == c)) for c in {o['cat'] for o in B}), key=lambda x: -x[1])
    hot = [o for o in B if o['pri'] == '긴급']
    s.box('요점', .5, 3.65, 12.3, 3.2, [x for h, t in (
        ('사는 이유', '지원이 끝났거나 1년 안에 끝나는 장비 교체, 예상 수명을 넘긴 장비 교체, 모자란 예비품 보충입니다.'),
        ('금액이 큰 분류', ', '.join('%s %s' % (c, money(v)) for c, v in tops[:3]) + ' 순입니다.'),
        ('사지 않는 항목', '전체 %d개 항목 가운데 %d개는 새로 사지 않아도 됩니다.' % (S['rows'], S['rows'] - S['buy_n'])),
        ('먼저 확인할 것', '마지막 실사가 1년을 넘은 %d개 항목은 구매나 이동 전에 실물을 확인해야 합니다.' % S['stale'])) for x in ((h, 14, 'accent1', 1, 'l'), (t, 16, 'tx1', 0, 'l'))])
    note(s, '금액은 부가세 별도 추정값이며 견적으로 확정해야 합니다.')

    top2 = sum(v for _, v in tops[:2]) / max(1, S['buy_amt'])
    s = page('구매 금액의 %.0f%%는 %s입니다' % (top2 * 100, ', '.join(c for c, _ in tops[:2]))); T = tops[:9]; rest = sum(v for _, v in tops[9:])
    if rest: T = T + [('그 밖의 분류', rest)]
    s.box('차트 제목', .5, 1.4, 7.6, .35, [('분류별 예상 구매 금액 (만 원)', 14, 'accent4', 1, 'l')])
    s.chart(.5, 1.75, 7.7, 5.1, 'bar', [c for c, _ in T], [('예상 금액(만 원)', [round(v / 1e4) for _, v in T], 'accent1')], alt='분류별 예상 구매 금액 막대 차트')
    big = sorted(B, key=lambda o: -o['amount'])[:4]
    s.box('큰 구매', 8.6, 1.6, 4.23, 5.1, [('금액이 큰 구매', 18, 'tx2', 1, 'l')] + [x for o in big for x in ((cut(o['site'] + ' · ' + o['buy_pn'], 30), 14, 'tx1', 1, 'l'), ('%d개, %s, %s' % (o['buy'], money(o['amount']), o['when'].replace(' ~ 2027년 ', '~')), 14, 'tx1', 0, 'l'))], fill='bg2', pad=.25, gap=9)

    s = page('긴급 %d건은 지금 발주해야 합니다' % len(hot) if hot else '긴급 구매는 없고, 아래 건을 먼저 검토합니다'); L = (hot or B)[:11]
    s.table(.5, 1.5, [1.6, 4.6, 2.3, .8, 1.6, 1.43], [['사업장', '구매 품목', '품번', '수량', '예상 금액', '기한']] + [[o['site'], cut(o['buy_name'], 38), o['buy_pn'], o['buy'], money(o['amount']), str(o['due'])] for o in L], right=(3, 4), rh=.43)
    note(s, '긴급은 공식 지원 종료일이 지났거나, 예비품 없이 수리 중인 장비가 있는 경우입니다.' + (' 전체 %d건 중 %d건 표시.' % (len(hot), len(L)) if len(hot) > len(L) else ''))

    M = defaultdict(float)
    for o in B: M[o['start'].strftime('%Y-%m')] += o['amount']
    ks = sorted(M); pk = max(ks, key=lambda k: M[k]) if ks else None
    s = page('%d년 %d월에 발주 금액이 가장 많이 몰립니다' % tuple(map(int, pk.split('-'))) if pk else '발주 일정')
    if ks:
        s.box('차트 제목', .5, 1.4, 7.6, .35, [('발주를 시작할 달의 예상 금액 (만 원)', 14, 'accent4', 1, 'l')])
        s.chart(.5, 1.75, 7.7, 5, 'col', ks, [('예상 금액(만 원)', [round(M[k] / 1e4) for k in ks], 'accent1')], alt='월별 발주 예상 금액')
    up = [o for o in B if o['fc'][3] >= .015]
    s.box('시점 기준', 8.6, 1.6, 4.23, 5.1, [('발주 시점을 정한 기준', 18, 'tx2', 1, 'l'), ('지원 종료일에서 조달 기간과 설치 준비 기간을 뺐습니다.', 16, 'tx1', 0, 'l'), ('3개월 뒤 가격이 1.5%% 이상 오를 품목은 앞당겼습니다 (%d건, %s).' % (len(up), money(sum(o['amount'] for o in up))), 16, 'tx1', 0, 'l'), ('값이 내릴 전망이고 급하지 않으면 늦췄습니다.', 16, 'tx1', 0, 'l')], fill='bg2', pad=.25, gap=12)

    s = page('여유 예비품 %d개를 옮기면 약 %s을 덜 씁니다' % (S['move_q'], money(S['save'])))
    s.table(.5, 1.5, [1.8, 1.8, 4.9, 2.3, .6, .93], [['보내는 곳', '받는 곳', '품목', '품번', '수량', '절감(원)']] + [[m['frm'], m['to'], cut(e.nameof(m['pn']), 34), m['pn'], m['q'], money(e.move_value(m)).replace(' 원', '')] for m in sorted(e.moves, key=lambda m: -e.move_value(m))[:11]], right=(4, 5), rh=.43)
    note(s, '절감 금액이 큰 순서로 최대 11건. 전체 %d건은 이동 요청서에 있습니다. 운송비는 빠져 있습니다.' % S['move_n'])

    s = page('폐기 대상 %d개는 취득가 %s, 예상 매각가 %s입니다' % (S['dis_q'], money(S['dis_acq']), money(S['dis_sell']))); R = [['사업장', '수량', '취득가', '추정 장부가', '예상 매각가']]
    for st in e.site:
        d = [x for x in e.disposal if x['site'] == st]
        if d: R.append([st, sum(x['q'] for x in d)] + [money(sum(x[k] for x in d)) for k in ('acq', 'book', 'sell')])
    s.table(.5, 1.6, [1.9, .9, 1.65, 1.65, 1.65], R, right=(1, 2, 3, 4), rh=.5, sz=14)
    s.box('폐기 원칙', 8.6, 1.6, 4.23, 5.1, [('폐기 원칙', 18, 'tx2', 1, 'l'), ('새 장비가 정상 가동한 뒤에 폐기합니다.', 16, 'tx1', 0, 'l'), ('상태가 괜찮은 구형 %d개는 예비품이 모자란 만큼만 남깁니다.' % sum(o['n']['keep'] for o in e.ops), 16, 'tx1', 0, 'l'), ('저장장치가 있는 %d개는 데이터를 먼저 지웁니다.' % sum(x['q'] for x in e.disposal if x['wipe']), 16, 'tx1', 0, 'l'), ('장부가는 %s년 정액법 추정입니다. 회계 장부로 확인해야 합니다.' % e.cfg['내용연수'], 16, 'tx1', 0, 'l')], fill='bg2', pad=.25, gap=12)

    ks = [k for k in sorted(e.idx) if k >= '2025-Q1']; g = lambda c: [float(e.idx[k][c]) / float(e.idx['2025-Q1'][c]) * 100 for k in ks]; dr = 'DRAM 계약가(2019=100)'
    import engine
    far = engine.add_months(e.today, 6); trend = [(k, e._ix(far, c) / e._ix(e.today, c) - 1) for k, c in (('DRAM 계약가', dr), ('NAND 계약가', 'NAND 계약가(2019=100)'), ('서버 가격', '서버 가격지수(2025.1=100)'))]
    now = engine.quarter(e.today); x = float(e.idx[now][dr]) / float(e.idx['2025-Q1'][dr]) if now in e.idx else None
    s = page('메모리 값이 2025년 초의 %.1f배로 올랐습니다' % x if x else '메모리와 서버 가격 동향')
    s.box('차트 제목', .5, 1.4, 7.6, .35, [('가격 지수 (2025년 1분기 = 100, 2027년은 전망)', 14, 'accent4', 1, 'l')])
    s.chart(.5, 1.75, 7.9, 5.1, 'line', [k[2:] for k in ks], [('DRAM 계약가', g(dr), 'accent2'), ('NAND 계약가', g('NAND 계약가(2019=100)'), 'accent3'), ('서버 가격', g('서버 가격지수(2025.1=100)'), 'accent1')], alt='DRAM, NAND, 서버 가격지수 추이')
    s.box('해석', 8.6, 1.6, 4.23, 5.1, [('구매 판단에 주는 뜻', 18, 'tx2', 1, 'l'), *[('%s는 6개월 뒤 %+.0f%% 전망입니다. %s' % (k, v * 100, '관련 품목은 앞당겨 사는 편이 낫습니다.' if v >= .05 else '급하지 않으면 기다려도 됩니다.' if v <= -.005 else '시점에 따른 차이가 작습니다.'), 16, 'tx1', 0, 'l') for k, v in trend], ('환율은 %s원을 그대로 유지한다고 봤습니다.' % format(e.fx, ',.0f'), 16, 'tx1', 0, 'l'), ('출처: TrendForce 분기 변동률, Servnet 서버 지수', 12, 'accent4', 0, 'l')], fill='bg2', pad=.25, gap=12)

    s = page('승인 전에 네 가지를 확인해야 합니다')
    for i, (h, t) in enumerate((('견적 비교', '적정 단가는 추정값입니다. 신뢰도가 낮거나 시장가와 차이가 큰 품목은 2곳 이상에서 견적을 받습니다.'), ('실물 확인', '마지막 실사가 1년을 넘은 %d개 항목은 공장 담당자가 수량과 상태를 확인합니다.' % S['stale']), ('호환성 검토', '단종 모델을 대체할 때는 포트, 모듈, 라이선스가 기존 환경과 맞는지 확인합니다.'), ('회계 확인', '폐기 자산의 취득가와 잔존가를 장부와 맞추고 처분 방법을 정합니다.'))):
        x, y = .5 + (i % 2) * 6.27, 1.6 + (i // 2) * 2.6
        s.box('확인 %d' % (i + 1), x, y, 6.06, 2.35, [('%d. %s' % (i + 1, h), 20, 'tx2', 1, 'l'), (t, 16, 'tx1', 0, 'l')], fill='bg2', pad=.3)
    note(s, '수명, 고장률, 조달 기간, 할인율에는 가정값이 들어 있습니다. 시장자료.xlsx에서 회사 기준으로 바꿀 수 있습니다.')
    return write(D, path)
