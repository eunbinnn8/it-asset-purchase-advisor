# -*- coding: utf-8 -*-
"""전산장비 구매 도우미 화면"""
import datetime as dt, json, os, queue, shutil, sys, threading, time, tkinter as tk, webbrowser
from tkinter import filedialog, messagebox, ttk
import docs, market
from engine import DataError, Engine, FILES, won

NAME = '전산장비 구매 도우미'
DARK, TEAL, ORANGE, BROWN, PALE, INK, GRAY = '#0F3D3E', '#1F7A6E', '#C4521F', '#54433A', '#E8F1F0', '#1D2B2B', '#5A6B6A'
FONT = '맑은 고딕'
FROZEN = getattr(sys, 'frozen', False)
HERE = os.path.dirname(os.path.abspath(sys.executable if FROZEN else __file__))
RES = getattr(sys, '_MEIPASS', os.path.dirname(HERE))


def writable(d):
    try:
        os.makedirs(d, exist_ok=True); p = os.path.join(d, '.쓰기확인'); open(p, 'w').close(); os.remove(p); return True
    except OSError: return False


def home():
    """데이터와 결과를 둘 폴더. 실행 파일 옆에 쓸 수 없으면 문서 폴더를 쓴다. 없는 파일만 샘플로 채운다."""
    if not FROZEN: return os.path.dirname(HERE)
    base = HERE if writable(os.path.join(HERE, '데이터')) else os.path.join(os.path.expanduser('~'), 'Documents', NAME)
    data = os.path.join(base, '데이터'); os.makedirs(data, exist_ok=True)
    for f in FILES.values():
        if not os.path.exists(os.path.join(data, f)): shutil.copy(os.path.join(RES, '데이터', f), data)
    g = os.path.join(base, '사용 설명서.txt')
    if not os.path.exists(g): shutil.copy(os.path.join(RES, '사용 설명서.txt'), g)
    return base


class App(tk.Tk):
    def __init__(self, base):
        super().__init__()
        self.base, self.data = base, os.path.join(base, '데이터'); self.e = None; self.q = queue.Queue(); self.busy = False; self.stop = False
        self.title(NAME); self.configure(bg='white')
        k = self.winfo_fpixels('1i') / 96; self.k = k
        w, h = min(int(1240 * k), self.winfo_screenwidth() - 40), min(int(800 * k), self.winfo_screenheight() - 90)
        self.geometry('%dx%d+%d+10' % (w, h, max(0, (self.winfo_screenwidth() - w) // 2))); self.minsize(int(900 * k), int(560 * k))
        self.style(); self.build(); self.after(100, self.poll); self.after(50, self.reload)

    # ------------------------------------------------------------ 화면 틀
    def style(self):
        s = ttk.Style(self); s.theme_use('clam'); s.configure('.', font=(FONT, 10), background='white', foreground=INK)
        s.configure('TNotebook', background='white', borderwidth=0); s.configure('TNotebook.Tab', padding=(16, 8), background=PALE, borderwidth=0)
        s.map('TNotebook.Tab', background=[('selected', TEAL)], foreground=[('selected', 'white')], padding=[('selected', (16, 8))], expand=[('selected', (0, 0, 0, 0))])
        s.configure('Treeview', rowheight=int(26 * self.k), fieldbackground='white', background='white', borderwidth=0); s.configure('Treeview.Heading', background=DARK, foreground='white', font=(FONT, 10, 'bold'), padding=5, relief='flat')
        s.map('Treeview.Heading', background=[('active', TEAL)]); s.map('Treeview', background=[('selected', '#BFDDD7')], foreground=[('selected', INK)])
        s.configure('TButton', background=PALE, padding=(12, 6), borderwidth=0); s.map('TButton', background=[('disabled', '#F2F2F2'), ('active', '#CFE3E0')], foreground=[('disabled', '#9AA5A4')])
        s.configure('Main.TButton', background=TEAL, foreground='white'); s.map('Main.TButton', background=[('disabled', '#B8C9C6'), ('active', DARK)], foreground=[('disabled', 'white')])

    def build(self):
        top = tk.Frame(self, bg=DARK); top.pack(fill='x')
        tk.Label(top, text=NAME, bg=DARK, fg='white', font=(FONT, 15, 'bold')).pack(side='left', padx=16, pady=12)
        self.btn = []
        for t, f, st in (('문서 만들기', self.make, 'Main.TButton'), ('온라인 시세 조회', self.online_all, 'TButton'), ('환율 갱신', self.fx_update, 'TButton'), ('데이터 불러오기', self.reload, 'TButton')):
            b = ttk.Button(top, text=t, command=f, style=st); b.pack(side='right', padx=(0, 10), pady=10); self.btn.append(b)
        bar = tk.Frame(self, bg='white'); bar.pack(side='bottom', fill='x')
        self.msg = tk.Label(bar, text='', bg='white', fg=GRAY, anchor='w', font=(FONT, 9)); self.msg.pack(side='left', fill='x', expand=True, padx=12, pady=5)
        self.cancel = ttk.Button(bar, text='중지', command=lambda: setattr(self, 'stop', True))
        self.nb = ttk.Notebook(self); self.nb.pack(fill='both', expand=True, padx=12, pady=(10, 0)); self.tab = {}
        for t in ('요약', '의견 목록', '이동 제안', '폐기 제안', '질문하기', '설정·자료'):
            f = tk.Frame(self.nb, bg='white'); self.nb.add(f, text=t); self.tab[t] = f
        self.build_list(); self.build_ask()
        self.t_move = self.tree(self.tab['이동 제안'], [('보내는 곳', 95), ('받는 곳', 95), ('품명', 250), ('품번', 150), ('수량', 50), ('사유', 155), ('줄어드는 구매 금액', 140), ('보관 위치', 150), ('최근 실사일', 100)], right=(4, 6))
        self.t_dis = self.tree(self.tab['폐기 제안'], [('사업장', 100), ('품명', 280), ('품번', 160), ('수량', 50), ('구매 일자', 95), ('취득가', 115), ('추정 장부가', 105), ('예상 매각가', 105), ('사유', 210), ('시기', 90), ('데이터 삭제', 80)], right=(3, 5, 6, 7))

    def tree(self, parent, cols, right=(), **pk):
        f = tk.Frame(parent, bg='white'); f.pack(fill='both', expand=True, pady=8, **pk)
        t = ttk.Treeview(f, columns=list(range(len(cols))), show='headings', selectmode='browse')
        sy = ttk.Scrollbar(f, orient='vertical', command=t.yview); sx = ttk.Scrollbar(f, orient='horizontal', command=t.xview); t.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        f.rowconfigure(0, weight=1); f.columnconfigure(0, weight=1); t.grid(row=0, column=0, sticky='nsew'); sy.grid(row=0, column=1, sticky='ns'); sx.grid(row=1, column=0, sticky='ew')
        for i, (h, w) in enumerate(cols):
            t.heading(i, text=h, command=lambda i=i, t=t: self.sort(t, i)); t.column(i, width=int(w * self.k), minwidth=40, stretch=w >= 200, anchor='e' if i in right else 'w')
        t.tag_configure('긴급', foreground=ORANGE); t.rev = {}
        return t

    def sort(self, t, i):
        def key(k):
            v = t.set(k, i); n = v.replace(',', '').replace('원', '').replace('개', '')
            try: return (0, float(n), '')
            except ValueError: return (1, 0, {'긴급': '0', '높음': '1', '보통': '2', '-': '힣'}.get(v, v))
        t.rev[i] = not t.rev.get(i, True)
        for n, k in enumerate(sorted(t.get_children(), key=key, reverse=t.rev[i])): t.move(k, '', n)

    def textbox(self, parent):
        f = tk.Frame(parent, bg='white'); x = tk.Text(f, wrap='word', font=(FONT, 10), bg='white', fg=INK, relief='flat', padx=14, pady=10, spacing1=2, spacing3=2, state='disabled', highlightthickness=1, highlightbackground='#D5E2E0')
        s = ttk.Scrollbar(f, command=x.yview); x.configure(yscrollcommand=s.set); s.pack(side='right', fill='y'); x.pack(fill='both', expand=True)
        x.tag_configure('h', font=(FONT, 10, 'bold'), foreground=TEAL, spacing1=8); x.tag_configure('b', font=(FONT, 12, 'bold'), foreground=DARK, spacing1=6)
        return f, x

    def show(self, x, text):
        x.configure(state='normal'); x.delete('1.0', 'end')
        for l in text.split('\n'): x.insert('end', l + '\n', 'h' if l.startswith('[') else 'b' if l.startswith('■') else '')
        x.configure(state='disabled'); x.yview_moveto(0)

    # ------------------------------------------------------------ 의견 목록
    def build_list(self):
        p = self.tab['의견 목록']; bar = tk.Frame(p, bg='white'); bar.pack(fill='x', pady=(10, 0)); self.flt = {}
        for k, w in (('사업장', 13), ('분류', 13), ('결론', 22), ('우선순위', 7)):
            tk.Label(bar, text=k, bg='white').pack(side='left', padx=(6, 4)); c = ttk.Combobox(bar, state='readonly', width=w); c.pack(side='left', padx=(0, 8)); c.bind('<<ComboboxSelected>>', lambda _: self.fill_list()); self.flt[k] = c
        tk.Label(bar, text='검색', bg='white').pack(side='left', padx=(6, 4)); self.find = tk.StringVar(); self.find.trace_add('write', lambda *_: self.fill_list()); ttk.Entry(bar, textvariable=self.find, width=18).pack(side='left')
        ttk.Button(bar, text='조건 지우기', command=self.clear).pack(side='left', padx=8)
        pw = tk.PanedWindow(p, orient='vertical', bg='#D5E2E0', sashwidth=5, bd=0); pw.pack(fill='both', expand=True); a, b = tk.Frame(pw, bg='white'), tk.Frame(pw, bg='white'); pw.add(a, height=int(300 * self.k), minsize=120); pw.add(b, minsize=150)
        self.t_ops = self.tree(a, [('우선순위', 70), ('사업장', 100), ('품명', 235), ('품번', 145), ('결론', 160), ('구매 수량', 72), ('적정 단가', 95), ('예상 금액', 105), ('발주 시점', 168), ('EOS', 78)], right=(5, 6, 7))
        self.t_ops.bind('<<TreeviewSelect>>', self.pick)
        r = tk.Frame(b, bg='white'); r.pack(fill='x', pady=(6, 4)); self.cnt = tk.Label(r, text='', bg='white', fg=GRAY); self.cnt.pack(side='left', padx=6)
        self.b1 = ttk.Button(r, text='의견서 저장', command=self.save_one); self.b2 = ttk.Button(r, text='이 품목 온라인 시세 조회', command=self.online_one); self.b1.pack(side='right', padx=4); self.b2.pack(side='right', padx=4)
        f, self.detail = self.textbox(b); f.pack(fill='both', expand=True)

    def clear(self):
        for c in self.flt.values(): c.set('전체')
        self.find.set(''); self.fill_list()

    def fill_list(self):
        if not self.e: return
        t = self.t_ops; t.delete(*t.get_children()); V = {k: c.get() for k, c in self.flt.items()}; s = self.find.get().strip().upper(); n = amt = 0
        for i, o in enumerate(self.e.ops):
            if any(V[k] != '전체' and V[k] != o[f] for k, f in (('사업장', 'site'), ('분류', 'cat'), ('결론', 'act'), ('우선순위', 'pri'))): continue
            if s and s not in (o['name'] + ' ' + o['pn'] + ' ' + o['maker'] + ' ' + o['buy_pn']).upper(): continue
            t.insert('', 'end', iid=str(i), tags=(o['pri'],), values=(o['pri'], o['site'], o['name'], o['pn'], o['act'], o['buy'] or '-', won(o['unit']) if o['buy'] else '-', won(o['amount']) if o['buy'] else '-', o['when'], o['eos']['level'])); n += 1; amt += o['amount']
        self.cnt.configure(text='%d건, 예상 구매 금액 %s' % (n, won(amt)))
        k = t.get_children()
        if k: t.selection_set(k[0])
        else: self.show(self.detail, '조건에 맞는 항목이 없습니다.')

    def cur(self):
        s = self.t_ops.selection(); return self.e.ops[int(s[0])] if s and self.e else None

    def pick(self, _=None):
        o = self.cur()
        if o: self.show(self.detail, '■ %s | %s (%s)\n%s' % (o['site'], o['name'], o['pn'], self.e.describe(o)))

    def save_one(self):
        o = self.cur()
        if not o: return
        p = filedialog.asksaveasfilename(parent=self, defaultextension='.xlsx', filetypes=[('엑셀', '*.xlsx')], initialdir=self.base, initialfile=docs.safe('의견서_%s_%s.xlsx' % (o['site'], o['pn'])))
        if p: self.work('의견서를 저장하는 중입니다.', lambda: docs.single(self.e, o, p), lambda r: self.opened(r, '의견서를 저장했습니다.'))

    # ------------------------------------------------------------ 질문
    def build_ask(self):
        p = self.tab['질문하기']; tk.Label(p, text='사업장, 장비 종류, 품번을 넣어 물어보세요. 정해진 규칙으로 찾아 답합니다.', bg='white', fg=GRAY).pack(anchor='w', padx=6, pady=(12, 4))
        r = tk.Frame(p, bg='white'); r.pack(fill='x', padx=6); self.ask = ttk.Entry(r, font=(FONT, 12)); self.ask.pack(side='left', fill='x', expand=True, ipady=4); self.ask.bind('<Return>', lambda _: self.reply()); ttk.Button(r, text='물어보기', style='Main.TButton', command=self.reply).pack(side='left', padx=(8, 0))
        r = tk.Frame(p, bg='white'); r.pack(fill='x', padx=6, pady=8)
        for t in ('구미공장 스위치 사야 해?', 'C9300-48P-A 얼마가 적정해?', '평택공장 PC 폐기할 것', '긴급 구매 목록', '지원 종료된 장비', '실사 필요한 장비'):
            ttk.Button(r, text=t, command=lambda t=t: (self.ask.delete(0, 'end'), self.ask.insert(0, t), self.reply())).pack(side='left', padx=(0, 6))
        f, self.ans = self.textbox(p); f.pack(fill='both', expand=True, padx=6, pady=(0, 8))

    def reply(self):
        if self.e and self.ask.get().strip(): self.show(self.ans, self.e.answer(self.ask.get())[0])

    # ------------------------------------------------------------ 내용 채우기
    def fill(self):
        e = self.e
        for k, f in (('사업장', 'site'), ('분류', 'cat'), ('결론', 'act'), ('우선순위', 'pri')):
            old = self.flt[k].get(); v = ['전체'] + sorted({o[f] for o in e.ops}); self.flt[k]['values'] = v; self.flt[k].set(old if old in v else '전체')
        self.fill_list(); self.show(self.ans, '위의 예시를 누르거나 질문을 입력하세요.')
        t = self.t_move; t.delete(*t.get_children())
        for m in sorted(e.moves, key=lambda m: -e.move_value(m)):
            s = e.stock[m['frm'], m['pn']]; d = s['최근 실사일']; t.insert('', 'end', values=(m['frm'], m['to'], e.nameof(m['pn']), m['pn'], m['q'], m['why'], won(e.move_value(m)), s.get('예비품 보관 위치') or '-', str(d)[:10] if d else '-'))
        t = self.t_dis; t.delete(*t.get_children())
        for d in e.disposal: t.insert('', 'end', values=(d['site'], d['name'], d['pn'], d['q'], str(d['d'] or '-'), won(d['acq']), won(d['book']), won(d['sell']), d['why'], d['when'], '필요' if d['wipe'] else '-'))
        self.fill_summary(); self.fill_cfg()

    def fill_summary(self):
        e, p, S = self.e, self.tab['요약'], self.e.summary()
        for w in p.winfo_children(): w.destroy()
        r = tk.Frame(p, bg='white'); r.pack(fill='x', pady=(12, 6))
        for i, (v, l, s, c, go) in enumerate(((won(S['buy_amt']), '예상 구매 금액', '%d건, %d개' % (S['buy_n'], S['buy_q']), DARK, '의견 목록'), ('%d건' % S['urgent'], '긴급 구매', '지금 발주가 필요한 건', ORANGE, '긴급'), (won(S['save']), '공장 간 이동으로 절감', '%d건, %d개' % (S['move_n'], S['move_q']), TEAL, '이동 제안'), (won(S['dis_acq']), '폐기 제안 취득가', '%d개, 예상 매각가 %s' % (S['dis_q'], won(S['dis_sell'])), BROWN, '폐기 제안'))):
            f = tk.Frame(r, bg=c, cursor='hand2'); f.grid(row=0, column=i, sticky='nsew', padx=(0 if i == 0 else 10, 0)); r.columnconfigure(i, weight=1, uniform='a')
            L = [tk.Label(f, text=x, bg=c, fg='white', font=(FONT, z, b), anchor='w') for x, z, b in ((l, 10, 'normal'), (v, 17, 'bold'), (s, 9, 'normal'))]
            for j, x in enumerate(L): x.pack(fill='x', padx=14, pady=(12 if j == 0 else 0, 12 if j == 2 else 2))
            for x in [f] + L: x.bind('<Button-1>', lambda _, g=go: self.goto(g))
        g = tk.Frame(p, bg='white'); g.pack(fill='both', expand=True); g.columnconfigure(0, weight=3); g.columnconfigure(1, weight=2); g.rowconfigure(0, weight=1)
        a, b = tk.Frame(g, bg='white'), tk.Frame(g, bg='white'); a.grid(row=0, column=0, sticky='nsew', padx=(0, 12)); b.grid(row=0, column=1, sticky='nsew'); H = lambda q, t: tk.Label(q, text=t, bg='white', fg=DARK, font=(FONT, 12, 'bold')).pack(anchor='w', pady=(8, 0))
        H(a, '먼저 검토할 구매'); t = self.tree(a, [('우선순위', 70), ('사업장', 90), ('구매 품목', 240), ('수량', 50), ('예상 금액', 110), ('발주 시점', 170)], right=(3, 4))
        for i, o in enumerate(e.ops):
            if o['buy'] and o['urg'] >= 2: t.insert('', 'end', iid=str(i), tags=(o['pri'],), values=(o['pri'], o['site'], o['buy_name'], o['buy'], won(o['amount']), o['when']))
        t.bind('<Double-1>', lambda _, t=t: t.selection() and self.jump(t.selection()[0]))
        H(b, '사업장별'); t = self.tree(b, [('사업장', 110), ('구매 금액', 120), ('구매', 50), ('받기', 50), ('폐기', 50)], right=(1, 2, 3, 4))
        for s in e.site:
            O = [o for o in e.ops if o['site'] == s]; t.insert('', 'end', values=(s, won(sum(o['amount'] for o in O)), sum(o['buy'] for o in O), sum(o['inq'] for o in O), sum(d['q'] for d in e.disposal if d['site'] == s)))
        N = ['환율 %s원, 출처 %s' % (format(e.fx, ',.2f'), e.fx_src), '마지막 실사가 1년을 넘은 항목 %d건' % S['stale'], '비싸게 청구된 것으로 의심되는 과거 구매 %d건 (의견서의 고가 청구 점검 시트)' % S['abn']] + (['읽지 못한 자료 %d건 (설정·자료 탭)' % len(e.warn)] if e.warn else [])
        tk.Label(b, text='\n'.join('· ' + x for x in N), bg=PALE, fg=INK, justify='left', anchor='w', padx=12, pady=10, wraplength=int(430 * self.k)).pack(fill='x', pady=(0, 10))

    def goto(self, g):
        self.clear()
        if g == '긴급': self.flt['우선순위'].set('긴급') if '긴급' in self.flt['우선순위']['values'] else None; self.fill_list(); g = '의견 목록'
        self.nb.select(self.tab[g])

    def jump(self, i): self.goto('의견 목록'); self.t_ops.selection_set(i); self.t_ops.see(i)

    def fill_cfg(self):
        p = self.tab['설정·자료']; e = self.e
        for w in p.winfo_children(): w.destroy()
        p.columnconfigure(0, weight=2); p.columnconfigure(1, weight=3); p.rowconfigure(0, weight=1); a, b = tk.Frame(p, bg='white'), tk.Frame(p, bg='white'); a.grid(row=0, column=0, sticky='nsew', padx=(4, 14)); b.grid(row=0, column=1, sticky='nsew')
        tk.Label(a, text='계산 기준', bg='white', fg=DARK, font=(FONT, 12, 'bold')).grid(row=0, column=0, sticky='w', pady=(10, 4)); self.ent = {}; UNIT = {'내용연수': '년', '비망가액': '원', '원달러환율': '원', 'EOS임박일수': '일', '교체준비월수': '개월', '이력반영개월': '개월', '수명초과허용': '배', '기준일': '비우면 오늘'}
        for i, (k, v) in enumerate(e.cfg.items(), 1):
            tk.Label(a, text=k, bg='white').grid(row=i, column=0, sticky='w', pady=2); x = ttk.Entry(a, width=13); x.insert(0, '' if v is None else str(v)[:10]); x.grid(row=i, column=1, padx=8); self.ent[k] = x; tk.Label(a, text=UNIT.get(k, '비율'), bg='white', fg=GRAY, font=(FONT, 9)).grid(row=i, column=2, sticky='w')
        ttk.Button(a, text='저장하고 다시 계산', style='Main.TButton', command=self.save_cfg).grid(row=len(e.cfg) + 1, column=0, columnspan=2, sticky='w', pady=10)
        tk.Label(a, text='수명, 조달 기간, 공장 환경, 품목별 대체 품번은\n데이터 폴더의 시장자료.xlsx에서 바꿉니다.', bg='white', fg=GRAY, justify='left', font=(FONT, 9)).grid(row=len(e.cfg) + 2, column=0, columnspan=3, sticky='w')
        tk.Label(b, text='자료 출처 (두 번 누르면 사이트를 엽니다)', bg='white', fg=DARK, font=(FONT, 12, 'bold')).pack(anchor='w', pady=(10, 0)); t = self.tree(b, [('자료', 150), ('구분', 130), ('내용', 380)])
        for i, s in enumerate(e.sources): t.insert('', 'end', iid=str(i), values=(s['자료'], s['구분'], s['내용']))
        t.bind('<Double-1>', lambda _: t.selection() and str(e.sources[int(t.selection()[0])]['링크'] or '').startswith('https://') and webbrowser.open(e.sources[int(t.selection()[0])]['링크']))
        if e.warn:
            f, x = self.textbox(b); f.pack(fill='x'); x.configure(height=6); self.show(x, '[읽지 못하거나 확인이 필요한 자료]\n' + '\n'.join(e.warn))
        r = tk.Frame(b, bg='white'); r.pack(fill='x', pady=8)
        for s, f in (('데이터 폴더 열기', lambda: os.startfile(self.data)), ('사용 설명서', lambda: os.startfile(os.path.join(self.base, '사용 설명서.txt')))): ttk.Button(r, text=s, command=f).pack(side='left', padx=(0, 8))

    def save_cfg(self):
        new = {}
        for k, x in self.ent.items():
            s = x.get().strip().replace(',', '')
            try:
                if k == '기준일': new[k] = dt.datetime.strptime(s, '%Y-%m-%d') if s else None
                else:
                    v = float(s); assert 0 <= v < 1e9 and (v > 0 or k not in ('내용연수', '원달러환율', '이력반영개월')) and (k != '예비품서비스수준' or v < 1); new[k] = int(v) if v == int(v) else v
            except (ValueError, AssertionError): return messagebox.showerror(NAME, "'%s' 값을 확인하세요: %s" % (k, x.get()), parent=self)

        def f():
            from openpyxl import load_workbook
            p = os.path.join(self.data, FILES['시장자료']); wb = load_workbook(p)
            for r in wb['설정'].iter_rows(min_row=2):
                if r[0].value in new: r[1].value = new[r[0].value]
            wb.save(p); return self.load()
        self.work('설정을 저장하고 다시 계산하는 중입니다.', f, self.loaded)

    # ------------------------------------------------------------ 작업
    def work(self, msg, f, done):
        """시간이 걸리는 일은 별도 스레드에서 하고 결과만 화면으로 넘긴다."""
        if self.busy: return
        self.busy, self.stop = True, False; self.msg.configure(text=msg, fg=GRAY); [b.state(['disabled']) for b in self.btn + [self.b1, self.b2]]

        def run():
            try: self.q.put(('ok', done, f()))
            except (DataError, PermissionError, RuntimeError) as x: self.q.put(('err', None, '파일을 사용할 수 없습니다. 엑셀이나 파워포인트에서 닫고 다시 시도하세요.\n\n%s' % x if isinstance(x, PermissionError) else str(x)))
            except Exception as x: self.q.put(('err', None, '처리하지 못했습니다. 데이터 파일의 형식을 확인하세요.\n\n%s: %s' % (type(x).__name__, x)))
        threading.Thread(target=run, daemon=True).start()

    def poll(self):
        try:
            while True:
                k, done, r = self.q.get_nowait()
                if k == 'msg': self.msg.configure(text=r); continue
                self.busy = False; self.cancel.pack_forget(); [b.state(['!disabled']) for b in self.btn + [self.b1, self.b2]]
                if k == 'ok': done(r)
                else: self.msg.configure(text='작업을 마치지 못했습니다.', fg=ORANGE); messagebox.showerror(NAME, r, parent=self)
        except queue.Empty: pass
        self.after(100, self.poll)

    def cache(self):
        try:
            with open(os.path.join(self.data, '온라인시세.json'), encoding='utf-8') as f: c = json.load(f)
            lim = str(dt.date.today() - dt.timedelta(90)); c['rows'] = [r for r in c['rows'] if r['조사일'] >= lim]; return c  # 석 달 지난 시세는 버린다
        except (OSError, ValueError, KeyError): return dict(fx=None, rows=[])

    def put_cache(self, c):
        with open(os.path.join(self.data, '온라인시세.json'), 'w', encoding='utf-8') as f: json.dump(c, f, ensure_ascii=False, indent=1)

    def load(self): c = self.cache(); return Engine(self.data, c['fx'], c['rows'])
    def reload(self): self.work('데이터를 읽고 분석하는 중입니다.', self.load, self.loaded)

    def loaded(self, e, extra=''):
        self.e = e; self.fill(); self.msg.configure(text='%s%d개 항목을 분석했습니다. 기준일 %s, 데이터 폴더 %s' % (extra, len(e.ops), e.today, self.data), fg=GRAY)

    def fx_update(self):
        def f(): c = self.cache(); c['fx'] = market.fx_now(); self.put_cache(c); return self.load()
        self.work('환율을 조회하는 중입니다.', f, lambda e: self.loaded(e, '환율을 %s원으로 갱신했습니다. ' % format(e.fx, ',.2f')))

    def fetch(self, pns):
        c, err, n = self.cache(), [], 0; today = str(dt.date.today()); sp = lambda s: [x for x in str(s or '').split(',') if x]
        for i, pn in enumerate(pns):
            if self.stop: break
            self.q.put(('msg', None, '온라인 시세 조회 중 %d/%d: %s' % (i + 1, len(pns), pn)))
            if i: time.sleep(1)
            it = self.e.item[pn]; R, er = market.lookup(pn, it.get('컴퓨존 검색어') or '', sp(it.get('필수 단어')), sp(it.get('제외 단어')), it.get('제조사 단어') or ''); err += er; n += bool(R)
            new = [{'품번': pn, '신품/중고': r['kind'], '가격': r['price'], '통화': r['cur'], '부가세 포함': 'Y' if r['cur'] == 'KRW' else 'N', '일치 수준': '정확' if r['src'] == 'NetworkTigers' else it.get('일치 수준') or '참고', '상품명': r['title'], '출처': r['src'], '링크': r['url'], '조사일': today} for r in R]
            S = {(r['품번'], r['출처']) for r in new}; c['rows'] = [r for r in c['rows'] if (r['품번'], r['출처']) not in S] + new
            if len(err) >= 6 and not n: raise RuntimeError('온라인 조회에 계속 실패해 멈췄습니다. 인터넷 연결이나 사내 보안 정책을 확인하세요. 저장된 시세로는 계속 사용할 수 있습니다.\n\n' + err[-1])
        self.put_cache(c); return self.load(), n, len(pns), err, self.stop

    def online(self, pns, text):
        if not self.e or self.busy or not messagebox.askokcancel(NAME, text + '\n\n품번과 제품명이 networktigers.com과 compuzone.co.kr로 전송됩니다. 수량, 공장, 금액은 보내지 않습니다.', parent=self): return

        def done(r):
            e, n, t, err, st = r; self.loaded(e, '%s %d개 중 %d개의 시세를 찾았습니다. ' % ('중지했습니다.' if st else '조회를 마쳤습니다.', t, n))
            if err: messagebox.showwarning(NAME, '일부 조회에 실패했습니다(%d건). 실패한 품목은 저장된 시세로 계산했습니다.\n\n%s' % (len(err), '\n'.join(list(dict.fromkeys(err))[:3])), parent=self)
        self.work('온라인 시세를 조회하는 중입니다.', lambda: self.fetch(pns), done); self.cancel.pack(side='right', padx=12, pady=3)

    def online_all(self):
        if self.e: p = sorted({o['buy_pn'] for o in self.e.ops if o['buy']}); self.online(p, '구매 제안 품목 %d개의 시세를 조회합니다. 약 %d분 걸립니다.' % (len(p), max(1, round(len(p) * 3 / 60))))

    def online_one(self):
        o = self.cur()
        if o: self.online([o['buy_pn']], '%s의 시세를 조회합니다.' % o['buy_pn'])

    def make(self):
        if not self.e: return
        d = os.path.join(self.base, '만든 문서', dt.datetime.now().strftime('%Y-%m-%d %H%M'))
        self.work('문서를 만드는 중입니다.', lambda: docs.make_all(self.e, d), lambda r: self.opened(d, '문서 %d개를 만들었습니다.' % len(r)))

    def opened(self, p, t):
        self.msg.configure(text='%s %s' % (t, p), fg=GRAY)
        if messagebox.askyesno(NAME, t + ' 지금 열어 볼까요?\n\n' + p, parent=self): os.startfile(p)


if __name__ == '__main__':
    base = home()
    if len(sys.argv) > 1 and sys.argv[1] == '--docs':  # 화면 없이 문서만 만들기
        docs.make_all(Engine(os.path.join(base, '데이터')), os.path.join(base, '만든 문서', '자동')); sys.exit()
    try:
        import ctypes; ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except (AttributeError, OSError): pass
    App(base).mainloop()
