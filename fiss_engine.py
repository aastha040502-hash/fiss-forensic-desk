"""FISS engine: turns annual financial statements of ANY company into forensic metrics, pillar scores and the
Financial Integrity & Sustainability Score (FISS). Works on (a) Yahoo Finance data via yfinance and (b) Screener.in Excel exports.
Where a field is missing (e.g. gross profit or current assets in Screener data) the documented proxy is used; where a pillar
cannot be computed it is dropped and weights are re-normalised. Governance evidence is an optional analyst input."""
import numpy as np, pandas as pd
W0 = dict(EQ=.30, CASH=.20, DIST=.25, GOV=.15, BEN=.10)
NAMES = dict(EQ='Earnings quality', CASH='Cash & liquidity', DIST='Distress & leverage', GOV='Governance & audit', BEN='Benford digits')
COLS = ['Sales','GP','OI','Dep','Int','PBT','Tax','PAT','Emp','SGA','TA','CA','CL','NB','CWIP','Rec','Inv','Cash','Debt','Res','Eq','OthL','CFO','Shares','MCap']

def lin(x, worst, best):
    if x is None or (isinstance(x, float) and np.isnan(x)): return np.nan
    return float(max(0, min(100, 100 * (x - worst) / (best - worst))))
def _nm(vals): 
    v = [x for x in vals if x is not None and not (isinstance(x, float) and np.isnan(x))]
    return float(np.mean(v)) if v else np.nan

# ---------------------------------------------------------------- adapters
def _pick(df, names):
    for n in names:
        if n in df.index and df.loc[n].notna().any(): return df.loc[n].astype(float)
    return pd.Series(np.nan, index=df.columns)
def from_yahoo(inc, bal, cf, mcap=None):
    """inc/bal/cf = yfinance DataFrames (line items as index, period-end dates as columns)."""
    yrs = sorted(set(pd.to_datetime(inc.columns).year) & set(pd.to_datetime(bal.columns).year))
    def ser(df, names):
        s = _pick(df, names); s.index = pd.to_datetime(s.index).year; s = s[~s.index.duplicated()]; return s.reindex(yrs)
    f = pd.DataFrame(index=yrs)
    f['Sales'] = ser(inc, ['Total Revenue','Operating Revenue']); f['GP'] = ser(inc, ['Gross Profit'])
    f['OI'] = ser(inc, ['Other Non Operating Income Expenses','Other Income Expense'])
    f['Dep'] = ser(inc, ['Reconciled Depreciation']).fillna(ser(cf, ['Depreciation And Amortization','Depreciation Amortization Depletion']))
    f['Int'] = ser(inc, ['Interest Expense','Interest Expense Non Operating']).abs()
    f['PBT'] = ser(inc, ['Pretax Income']); f['Tax'] = ser(inc, ['Tax Provision'])
    f['PAT'] = ser(inc, ['Net Income','Net Income Common Stockholders']); f['Emp'] = np.nan
    f['SGA'] = ser(inc, ['Selling General And Administration'])
    f['TA'] = ser(bal, ['Total Assets']); f['CA'] = ser(bal, ['Current Assets']); f['CL'] = ser(bal, ['Current Liabilities'])
    f['NB'] = ser(bal, ['Net PPE']); f['CWIP'] = ser(bal, ['Construction In Progress']).fillna(0)
    f['Rec'] = ser(bal, ['Accounts Receivable','Receivables']); f['Inv'] = ser(bal, ['Inventory'])
    f['Cash'] = ser(bal, ['Cash And Cash Equivalents','Cash Cash Equivalents And Short Term Investments'])
    f['Debt'] = ser(bal, ['Total Debt']); f['Res'] = ser(bal, ['Retained Earnings'])
    f['Eq'] = ser(bal, ['Stockholders Equity','Common Stock Equity']); tl = ser(bal, ['Total Liabilities Net Minority Interest'])
    f['OthL'] = tl - f['Debt']; f['CFO'] = ser(cf, ['Operating Cash Flow','Cash Flow From Continuing Operating Activities'])
    f['Shares'] = ser(bal, ['Ordinary Shares Number','Share Issued']); f['MCap'] = np.nan
    if mcap: f.loc[f.index.max(), 'MCap'] = mcap
    vals = [abs(float(v)) for d in (inc, bal, cf) for v in d.values.ravel() if pd.notna(v) and abs(float(v)) >= 1]
    return f.dropna(subset=['Sales','TA'], how='all'), vals
def from_screener(path):
    from openpyxl import load_workbook
    ws = load_workbook(path, data_only=True)['Data Sheet']; rows = [list(r) for r in ws.iter_rows(values_only=True)]
    meta = {r[0]: r[1] for r in rows[:9] if r[0]}; sec = {}; cur = None
    for r in rows:
        if r[0] in ('PROFIT & LOSS','Quarters','BALANCE SHEET','CASH FLOW:','PRICE:','DERIVED:'): cur = r[0]; sec[cur] = [r] if cur == 'PRICE:' else []; continue
        if cur and r[0] not in (None, ''): sec[cur].append(r)
    def tbl(rs):
        yrs = [pd.to_datetime(x).year if x is not None else None for x in rs[0][1:]]; d = {}
        for r in rs[1:]:
            k = r[0]; i = 2
            while k in d: k = f'{r[0]}#{i}'; i += 1
            d[k] = [float(x) if isinstance(x, (int, float)) else np.nan for x in r[1:]]
        return pd.DataFrame(d, index=yrs)
    a = pd.concat([tbl(sec['PROFIT & LOSS']), tbl(sec['BALANCE SHEET']), tbl(sec['CASH FLOW:'])], axis=1)
    g = lambda c: a[c] if c in a else pd.Series(np.nan, index=a.index)
    price = pd.Series([float(x) for x in sec['PRICE:'][0][1:]], index=a.index)
    f = pd.DataFrame(index=a.index)
    f['Sales']=g('Sales'); f['GP']=np.nan; f['OI']=g('Other Income'); f['Dep']=g('Depreciation'); f['Int']=g('Interest'); f['PBT']=g('Profit before tax')
    f['Tax']=g('Tax'); f['PAT']=g('Net profit'); f['Emp']=g('Employee Cost'); f['SGA']=g('Selling and admin'); f['TA']=g('Total#2'); f['CA']=np.nan; f['CL']=np.nan
    f['NB']=g('Net Block').fillna(0); f['CWIP']=g('Capital Work in Progress').fillna(0); f['Rec']=g('Receivables').fillna(0); f['Inv']=g('Inventory').fillna(0)
    f['Cash']=g('Cash & Bank').fillna(0); f['Debt']=g('Borrowings'); f['Res']=g('Reserves'); f['Eq']=g('Equity Share Capital')+g('Reserves')
    f['OthL']=g('Other Liabilities'); f['CFO']=g('Cash from Operating Activity'); f['Shares']=g('No. of Equity Shares'); f['MCap']=price*f['Shares']/1e7
    vals = []
    for c in a.columns:
        if c in ('No. of Equity Shares','Face value','New Bonus Shares','Total#2'): continue
        vals += [abs(float(v)) for v in a[c].dropna() if abs(float(v)) >= 1]
    for r in sec['Quarters'][1:]: vals += [abs(float(x)) for x in r[1:] if isinstance(x,(int,float)) and abs(x) >= 1]
    return f, vals, meta

# ---------------------------------------------------------------- metrics
def metrics(f):
    d = f.copy(); L = lambda s: s.shift(1); z = lambda s: s.fillna(0)
    d['EBIT'] = d.PBT + z(d.Int) - z(d.OI); d['EBITDA'] = d.EBIT + z(d.Dep); d['EBITDAt'] = d.PBT + z(d.Int) + z(d.Dep)
    d['AvgTA'] = (d.TA + L(d.TA)) / 2; d['Sloan'] = (d.PAT - d.CFO) / d.AvgTA
    d['BTL'] = (d.PAT - (d.PBT - d.Tax)) / d.PAT.abs()
    ebm = d.EBITDA / d.Sales; gm = (d.GP / d.Sales) if d.GP.notna().any() else ebm
    d['EBM'] = ebm
    soft = (1 - (d.CA + d.NB) / d.TA) if d.CA.notna().any() else (1 - (d.NB + d.CWIP + d.Rec + d.Inv + d.Cash) / d.TA)
    sgr = (z(d.Emp) + z(d.SGA)) / d.Sales; sgr = sgr.where((d.Emp.notna()) | (d.SGA.notna()))
    d['DSRI'] = (d.Rec / d.Sales) / (L(d.Rec) / L(d.Sales)); d['GMI'] = L(gm) / gm; d['AQI'] = soft / L(soft)
    d['SGI'] = d.Sales / L(d.Sales); d['DEPI'] = (L(d.Dep) / (L(d.Dep) + L(d.NB))) / (d.Dep / (d.Dep + d.NB))
    d['SGAI'] = (sgr / L(sgr)).fillna(1.0); d['LVGI'] = ((d.Debt + d.OthL) / d.TA) / ((L(d.Debt) + L(d.OthL)) / L(d.TA))
    d['TATA'] = (d.PAT - d.CFO) / d.TA
    d['M'] = (-4.84 + .92*d.DSRI + .528*d.GMI + .404*d.AQI + .892*d.SGI + .115*d.DEPI - .172*d.SGAI + 4.679*d.TATA - .327*d.LVGI)
    wc = (d.CA - d.CL) if d.CA.notna().any() and d.CL.notna().any() else (d.Rec + d.Inv + d.Cash - d.OthL)
    d['Z'] = 6.56*wc/d.TA + 3.26*d.Res/d.TA + 6.72*d.EBIT/d.TA + 1.05*d.MCap/(d.Debt + d.OthL) + 3.25
    roa = d.PAT / d.AvgTA; cr = (d.CA / d.CL) if d.CA.notna().any() and d.CL.notna().any() else ((d.Rec + d.Inv + d.Cash) / d.OthL); at = d.Sales / d.AvgTA
    sig = pd.DataFrame({'F1': roa > 0, 'F2': d.CFO > 0, 'F3': roa > L(roa), 'F4': d.CFO > d.PAT, 'F5': d.Debt/d.TA < L(d.Debt)/L(d.TA), 'F6': cr > L(cr),
        'F7': d.Shares <= L(d.Shares) * 1.0001, 'F8': gm > L(gm), 'F9': at > L(at)}).astype(float)
    need = pd.DataFrame({'F1': roa, 'F2': d.CFO, 'F3': L(roa), 'F4': d.PAT, 'F5': L(d.Debt), 'F6': L(cr), 'F7': L(d.Shares), 'F8': L(gm), 'F9': L(at)})
    sig = sig.where(need.notna()); d['F'] = 9 * sig.mean(axis=1, skipna=True); d['Fn'] = sig.notna().sum(axis=1)
    d['RD'] = d.Rec / d.Sales * 365
    return d
def benford(vals):
    v = np.array([x for x in vals if x >= 1]); n = len(v)
    if n < 100: return None
    dig = np.array([int(f'{x:.6e}'[0]) for x in v]); e = np.log10(1 + 1/np.arange(1, 10)); o = np.array([(dig == i).sum() for i in range(1, 10)]) / n
    return dict(n=n, mad=float(np.abs(o - e).mean()), chi2=float(n * ((o - e)**2 / e).sum()), obs=o.tolist(), exp=e.tolist())

# ---------------------------------------------------------------- scoring
def pillars(d, y):
    r = d.loc[y]; i = list(d.index).index(y); h = d.iloc[max(0, i-2):i+1]; s = {}
    ok = h[['PAT','CFO']].dropna(); pat3, cfo3 = ok.PAT.sum(), ok.CFO.sum(); nyr = len(ok)
    sl = h.Sloan.dropna().mean() if h.Sloan.notna().any() else np.nan
    s['Sloan'] = lin(sl, .10, 0.0)
    s['CFOPAT'] = (lin(cfo3/pat3, 0, 1.0) if pat3 > 0 else (100.0 if cfo3 > 0 else 0.0)) if nyr else np.nan
    s['Beneish'] = lin(r.M, -1.0, -2.5)
    oi = (lin(r.OI/r.PBT, 1.0, .2) if r.PBT > 0 else 0.0) if pd.notna(r.OI) else np.nan
    btl = lin(abs(r.BTL), .8, .2) if pd.notna(r.BTL) else np.nan
    s['EQ'] = _nm([s['Sloan'], s['CFOPAT'], s['Beneish'], _nm([oi, btl])])
    eb = h.EBITDAt.dropna().sum() if h.EBITDAt.notna().any() else np.nan
    s['CFOEB'] = (lin(cfo3/eb, 0, .8) if eb > 0 else 0.0) if nyr and pd.notna(eb) else np.nan
    back = d.RD.iloc[i-2] if i >= 2 else (d.RD.iloc[i-1] if i >= 1 else np.nan)
    s['RecDays'] = lin(r.RD - back, 60, 0) if pd.notna(back) else np.nan
    s['CashDebt'] = (100.0 if r.Debt <= 0 else lin(r.Cash/r.Debt, 0, 1.0)) if pd.notna(r.Debt) and pd.notna(r.Cash) else np.nan
    s['CASH'] = _nm([s['CFOEB'], s['RecDays'], s['CashDebt']])
    s['Z'] = lin(r.Z, 1.75, 5.85)
    s['IntCov'] = (100.0 if r.Int <= 0 else lin((r.PBT + r.Int)/r.Int, 1, 4)) if pd.notna(r.Int) else np.nan
    nd = r.Debt - r.Cash; et = r.EBITDAt
    s['NDE'] = (100.0 if nd <= 0 else (0.0 if et <= 0 else lin(nd/et, 6, 0))) if pd.notna(nd) and pd.notna(et) else np.nan
    s['F'] = 100 * r.F / 9 if pd.notna(r.F) else np.nan
    s['NW'] = lin(r.Eq / r.TA, 0, .3)
    s['DIST'] = _nm([s['Z'], s['IntCov'], s['NDE'], s['F'], s['NW']])
    return s
CAP = {'Unmodified': 100, 'Qualified': 40, 'Disclaimer': 20, 'Adverse': 20}
def gov_score(g):
    if not g or g.get('opinion') in (None, 'Not assessed'): return np.nan
    return float(max(0, CAP[g['opinion']] - min(40, 20*g.get('severe', 0) + 10*g.get('other', 0)) - 10*g.get('resigned', 0) - 20*g.get('fraud143', 0)))
SIGNALS = [('Beneish M above −1.78 (indicative)', lambda m,r: r.M > -1.78, 'High'), ('Altman Z″ below 1.75 (distress zone)', lambda m,r: r.Z < 1.75, 'High'),
 ('Interest cover below 1.5×', lambda m,r: (r.PBT + r.Int)/r.Int < 1.5 if r.Int > 0 else False, 'High'), ('Negative net worth', lambda m,r: r.Eq <= 0, 'High'),
 ('Piotroski F ≤ 3', lambda m,r: r.F <= 3, 'Medium'), ('Other income above 50% of PBT', lambda m,r: (r.OI/r.PBT > .5) if (r.PBT > 0 and pd.notna(r.OI)) else False, 'Medium'),
 ('Below-the-line items above 40% of PAT', lambda m,r: abs(r.BTL) > .4 if pd.notna(r.BTL) else False, 'Medium'), ('Sales change beyond ±30%', lambda m,r: abs(r.Sales/m.Sales.shift(1).loc[r.name] - 1) > .3, 'Medium')]
def analyse(f, benford_vals=None, gov=None, weights=None, name='Company'):
    d = metrics(f); y = d.index[-1]; s = pillars(d, y); w = dict(weights or W0); r = d.loc[y]
    bf = benford(benford_vals) if benford_vals else None
    s['BEN'] = lin(bf['mad'], .030, .006) if bf else np.nan; s['GOV'] = gov_score(gov)
    use = {k: w[k] for k in w if pd.notna(s.get(k))}; tot = sum(use.values())
    fiss = sum(use[k] * s[k] for k in use) / tot if tot else np.nan
    ov = bool(gov and (gov.get('opinion') in ('Disclaimer', 'Adverse') or gov.get('fraud143')))
    tier = 'High (override)' if ov else ('Low' if fiss >= 75 else 'Moderate' if fiss >= 60 else 'Elevated' if fiss >= 45 else 'High')
    cfo3 = d.CFO.dropna().tail(3).sum(); pat3 = d.PAT.dropna().tail(3).sum()
    sigs = []
    for t, fn, sev in SIGNALS:
        try:
            if bool(fn(d, r)): sigs.append((t, sev))
        except Exception: pass
    if pat3 > 0 and cfo3 / pat3 < .5: sigs.append(('3-yr CFO÷PAT below 0.5', 'High'))
    if bf and bf['mad'] > .015: sigs.append(('Benford digits non-conforming', 'Medium'))
    if ov: sigs.insert(0, ('Auditor disclaimer / adverse opinion / fraud report', 'Critical'))
    pil = {k: s[k] for k in W0 if pd.notna(s.get(k))}; weakest = min(pil, key=pil.get) if pil else None
    notes = []
    if f.GP.notna().sum() == 0: notes.append('No gross profit: Beneish GMI uses EBITDA margin.')
    if f.CA.notna().sum() == 0: notes.append('No current assets/liabilities: Altman working capital and Piotroski liquidity use proxies.')
    if np.isnan(s['GOV']): notes.append('Governance not assessed: pillar excluded and weights re-normalised. Enter auditor evidence to include it.')
    if f.CFO.notna().sum() == 0: notes.append('No operating cash flow: cash-conversion measures are unavailable, so treat this score with caution.')
    if not bf: notes.append('Too few values for a Benford test.')
    if len(d) < 4: notes.append('Fewer than 4 years of data: some 3-year measures use fewer years.')
    return dict(name=name, year=int(y), fiss=fiss, tier=tier, override=ov, pillars=s, weakest=weakest, signals=sigs, metrics=d, benford=bf, notes=notes,
                latest={k: (None if pd.isna(r[k]) else float(r[k])) for k in ['M','Z','F','Sloan','RD','Sales','PAT','CFO','Debt','Cash']}, cfo_pat3=(cfo3/pat3 if pat3 else np.nan))
def brief(a):
    """Deterministic, number-faithful brief (used when no LLM key is configured)."""
    p = a['pillars']; wk = a['weakest']; L = a['latest']
    t = f"{a['name']} scores {a['fiss']:.1f}/100 ({a['tier']}) on FY{a['year']} data, covering {len([k for k in W0 if pd.notna(p.get(k))])} of 5 pillars. "
    if wk: t += f"Weakest pillar: {NAMES[wk]} ({p[wk]:.0f}/100). "
    if a['signals']: t += 'Flags: ' + '; '.join(s for s, _ in a['signals'][:4]) + '. '
    else: t += 'No rule-based flags raised. '
    t += f"Beneish M {L['M']:.2f}, Altman Z″ {L['Z']:.2f}, Piotroski F {L['F']:.0f}/9. " if all(L[k] is not None for k in ('M','Z','F')) else ''
    return t + 'This is a screening signal, not an allegation; verify against the annual report.'
