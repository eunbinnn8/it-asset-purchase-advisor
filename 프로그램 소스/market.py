# -*- coding: utf-8 -*-
"""온라인 시세·환율 조회. 외부로는 품번 또는 제품명 검색어만 보낸다(수량·공장·금액은 보내지 않음)."""
import html, json, re, statistics, urllib.parse, urllib.request

UA = {'User-Agent': 'AssetAdvisor/1.0'}
NT = 'https://www.networktigers.com'
CZ = 'https://www.compuzone.co.kr'
BAD = ('중고', '리퍼', '호환', '케이스', '필름', '거치대', '브라켓', '조립', '가이드', '커버', '렌탈')


def _get(url, timeout=15):
    with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=timeout) as r:
        return r.read()


def _norm(s):
    return re.sub(r'[\s\-_/().\[\]]', '', s).upper()


def has_pn(text, pn):
    return re.search(r'(?<![A-Z0-9\-])' + re.escape(pn.upper()) + r'(?![A-Z0-9\-/])', text.upper()) is not None


def fx_now():
    """(원/달러, 기준일, 출처)"""
    err = None
    for url, f in (
        ('https://api.frankfurter.dev/v1/latest?base=USD&symbols=KRW', lambda d: (d['rates']['KRW'], d['date'])),
        ('https://open.er-api.com/v6/latest/USD', lambda d: (d['rates']['KRW'], d['time_last_update_utc'][5:16])),
    ):
        try:
            v, day = f(json.loads(_get(url)))
            return float(v), day, urllib.parse.urlparse(url).netloc
        except Exception as e:
            err = e
    raise RuntimeError('환율 조회 실패: %s' % err)


def networktigers(pn, maker=''):
    """품번이 제목에 정확히 있는 상품만. 신품·중고(리퍼) 최저가, USD."""
    q = urllib.parse.urlencode({'q': pn, 'resources[type]': 'product', 'resources[limit]': 10})
    d = json.loads(_get(NT + '/search/suggest.json?' + q))
    out = []
    for p in d['resources']['results'].get('products', []):
        price = float(p.get('price') or 0)
        if price > 1 and has_pn(p['title'], pn) and maker.upper() in p['title'].upper():
            new = p['title'].upper().startswith('NEW ') or p['url'].split('?')[0].endswith('-new')
            out.append(dict(kind='신품' if new else '중고', price=price, cur='USD', title=p['title'],
                            url=NT + p['url'].split('?')[0], src='NetworkTigers'))
    return out


def compuzone(query, must, ban=()):
    """검색 결과 중 must 단어가 모두 들어 있는 상품만. 신품, KRW."""
    u = CZ + '/search/search_list.php?' + urllib.parse.urlencode(dict(
        actype='list', SearchType='', SearchText=query, PreOrder='recommand', PageCount=20, StartNum=0,
        PageNum=1, ListType=0, BigDivNo='', MediumDivNo='', DivNo=''))
    t = _get(u).decode('cp949', 'replace')
    out = []
    for b in re.split(r'id="prd_info_main_img_', t)[1:]:
        no = re.match(r'\d+', b).group()
        m = re.search(r'class="prd_price"[^>]*?data-price="([\d,]+)"[^>]*?data-discountprice="([\d,]*)"', b, re.S)
        names = re.findall(r'class="prd_info_name prdTxt"[^>]*>(.*?)</a>', b, re.S)
        subs = re.findall(r'class="prd_subTxt">.*?<a[^>]*>(.*?)</a>', b, re.S)
        if not m or not names:
            continue
        clean = lambda x: re.sub(r'\s+', ' ', html.unescape(re.sub(r'<[^>]+>', ' ', x))).strip()
        title, text = clean(names[0]), clean(names[0] + ' ' + (subs[0] if subs else ''))
        price = int((m.group(2) or m.group(1)).replace(',', '') or 0)
        n = _norm(text)
        if price > 1000 and all(_norm(w) in n for w in must) and not any(w in title for w in BAD) \
                and not any(_norm(w) in n for w in ban):
            out.append(dict(kind='신품', price=price, cur='KRW', title=text[:120],
                            url=CZ + '/product/product_detail.htm?ProductNo=' + no, src='컴퓨존'))
    return out


def lookup(pn, query='', must=(), ban=(), maker=''):
    """반환: (결과 목록, 오류 목록)"""
    res, errs = [], []
    jobs = [('NetworkTigers', lambda: networktigers(pn, maker))]
    if query:
        jobs.append(('컴퓨존', lambda: compuzone(query, must, ban)))
    for name, f in jobs:
        try:
            res += f()
        except Exception as e:
            errs.append('%s: %s' % (name, e))
    return res, errs
