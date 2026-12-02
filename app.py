"""FISS Live Forensic Screening Desk (Streamlit). Search ANY listed company by name (Yahoo Finance) or upload Screener.in exports.
Run:  pip install -r requirements.txt  &&  streamlit run app.py"""
import json, numpy as np, pandas as pd, streamlit as st
import fiss_engine as E
st.set_page_config(page_title='FISS Live Forensic Screening Desk', page_icon='🔎', layout='wide')
ss = st.session_state; ss.setdefault('watch', {}); ss.setdefault('gov', {})
TCOL = {'Low': '🟢', 'Moderate': '🟡', 'Elevated': '🟠', 'High': '🔴', 'High (override)': '🔴*'}

@st.cache_data(ttl=3600, show_spinner=False)
def search_names(q):
    import yfinance as yf
    try: return [(x['symbol'], f"{x['symbol']} — {x.get('shortname') or x.get('longname','')} ({x.get('exchDisp', x.get('exchange',''))})") for x in yf.Search(q, max_results=10).quotes if x.get('quoteType') == 'EQUITY']
    except Exception as e: return []
@st.cache_data(ttl=3600, show_spinner=False)
def fetch_yahoo(ticker):
    import yfinance as yf
    tk = yf.Ticker(ticker); info = tk.info or {}
    mcap = info.get('marketCap'); f, vals = E.from_yahoo(tk.income_stmt, tk.balance_sheet, tk.cashflow, mcap)
    return f, vals, dict(name=info.get('longName') or ticker, sector=info.get('sector'), currency=info.get('currency'))

with st.sidebar:
    st.header('Settings')
    src = st.radio('Data source', ['Yahoo Finance (search by name)', 'Screener.in Excel export (upload)'])
    st.subheader('Pillar weights')
    W = {k: st.slider(E.NAMES[k], 0, 50, int(v * 100)) / 100 for k, v in E.W0.items()}
    st.caption('Weights re-normalise; pillars without data are dropped automatically.')
    st.subheader('Governance evidence (optional)')
    st.caption('Not available from price/financial APIs. Enter what you find in the audit report; leave "Not assessed" otherwise.')
    g_op = st.selectbox('Audit opinion', ['Not assessed', 'Unmodified', 'Qualified', 'Disclaimer', 'Adverse'])
    g_sev = st.number_input('Severe emphasis-of-matter items (going concern / recoverability / fraud)', 0, 5, 0)
    g_oth = st.number_input('Other emphasis-of-matter items', 0, 5, 0)
    g_res = st.checkbox('Auditor resigned mid-term'); g_fr = st.checkbox('Sec 143(12) fraud report filed'); g_src = st.text_input('Evidence source (URL)')

st.title('🔎 FISS Live Forensic Screening Desk')
st.caption('For a bank/fund forensic analyst: which company deserves a forensic review first, and what should I probe? Screening signal only; not an allegation of fraud.')
cands = []; analysed = None
if src.startswith('Yahoo'):
    q = st.text_input('Search any company by name or ticker', placeholder='e.g. Larsen & Toubro, DLF, Tata Motors, Apple, RELIANCE.NS')
    if q:
        cands = search_names(q)
        pick = st.selectbox('Matches', [c[1] for c in cands]) if cands else None
        direct = st.text_input('No match? Type the exact Yahoo ticker (e.g. NCC.NS)') if not cands else ''
        ticker = dict((c[1], c[0]) for c in cands).get(pick) if pick else (direct or None)
        if ticker and st.button('Analyse', type='primary'):
            try:
                with st.spinner('Fetching statements from Yahoo Finance…'): f, vals, meta = fetch_yahoo(ticker)
                ss['cur'] = dict(f=f, vals=vals, meta=meta, key=ticker, unit='millions (reporting currency)', scale=1e6)
            except Exception as e: st.error(f'Could not fetch data for {ticker}: {e}')
else:
    ups = st.file_uploader('Upload one or more Screener "Export to Excel" files (any company)', type=['xlsx'], accept_multiple_files=True)
    if ups:
        names = {u.name: u for u in ups}; sel = st.selectbox('Company file', list(names))
        if st.button('Analyse', type='primary'):
            try:
                f, vals, meta = E.from_screener(names[sel]); nm = str(meta.get('COMPANY NAME', sel))
                ss['cur'] = dict(f=f, vals=vals, meta=dict(name=nm, sector=None, currency='INR'), key=nm, unit='₹ crore', scale=1)
            except Exception as e: st.error(f'Could not read this file as a Screener export: {e}')

cur = ss.get('cur')
if cur:
    gov = None if g_op == 'Not assessed' else dict(opinion=g_op, severe=g_sev, other=g_oth, resigned=int(g_res), fraud143=int(g_fr), source=g_src)
    a = E.analyse(cur['f'], cur['vals'], gov, W, name=cur['meta']['name']); m = a['metrics']; unit = cur['unit']
    if cur['meta'].get('sector') in ('Financial Services',): st.warning('Banks, NBFCs and insurers: Beneish, Altman and working-capital measures are built for non-financial firms and can mislead. Interpret with great care.')
    c1, c2, c3, c4 = st.columns(4)
    c1.metric('FISS (0–100)', f"{a['fiss']:.1f}" if pd.notna(a['fiss']) else 'n/a'); c2.metric('Risk tier', f"{TCOL.get(a['tier'], '')} {a['tier']}")
    c3.metric('Latest fiscal year', a['year']); c4.metric('Red flags', len(a['signals']))
    if a['weakest']: st.info(f"**Probe first:** {E.NAMES[a['weakest']]} ({a['pillars'][a['weakest']]:.0f}/100) is the weakest pillar.")
    L, R = st.columns([1, 1])
    with L:
        st.subheader('Pillar scores'); pdf = pd.DataFrame({'Score': {E.NAMES[k]: a['pillars'][k] for k in E.W0 if pd.notna(a['pillars'].get(k))}}); st.bar_chart(pdf, horizontal=True)
        st.subheader('Red-flag signals')
        for t, sev in a['signals']: st.markdown(f"- **{sev}** — {t}")
        if not a['signals']: st.caption('No rule-based flags raised.')
        for n in a['notes']: st.caption('ℹ️ ' + n)
    with R:
        st.subheader('Key measures'); lt = a['latest']
        st.dataframe(pd.DataFrame({'Measure': ['Beneish M (−1.78 ref.)', 'Altman Z″ (<1.75 distress)', 'Piotroski F', 'Sloan ratio (latest yr)', '3-yr CFO ÷ PAT', 'Receivable days', 'Benford MAD (>0.015 non-conforming)'],
            'Value': [lt['M'], lt['Z'], lt['F'], lt['Sloan'], a['cfo_pat3'], lt['RD'], a['benford']['mad'] if a['benford'] else np.nan]}).round(3), hide_index=True, use_container_width=True)
        st.subheader(f'Profit versus cash ({unit})'); ts = (m[['Sales', 'PAT', 'CFO']] / cur['scale']).copy(); ts.index = ts.index.astype(str); st.bar_chart(ts[['PAT', 'CFO']])
    if a['benford']:
        with st.expander("Benford's Law first-digit test"):
            st.line_chart(pd.DataFrame({'Observed': a['benford']['obs'], 'Benford expected': a['benford']['exp']}, index=range(1, 10)))
    st.subheader('Analyst brief'); txt = E.brief(a); st.write(txt)
    key = st.secrets.get('ANTHROPIC_API_KEY') if hasattr(st, 'secrets') else None
    if key and st.button('Ask Claude for a fresh brief'):
        try:
            import anthropic
            payload = json.dumps(dict(company=a['name'], fiss=round(a['fiss'], 1), tier=a['tier'], pillars={E.NAMES[k]: round(v) for k, v in a['pillars'].items() if k in E.NAMES and pd.notna(v)}, signals=[s for s, _ in a['signals']], notes=a['notes']))
            r = anthropic.Anthropic(api_key=key).messages.create(model=st.secrets.get('CLAUDE_MODEL', 'claude-sonnet-5-5'), max_tokens=500, messages=[{'role': 'user', 'content': 'You are a forensic analyst assistant. Using ONLY the JSON below, write a 5-sentence brief: top risk, evidence, what to investigate first, what would change your view. Do not introduce numbers not in the JSON. JSON: ' + payload}])
            st.write(r.content[0].text); st.caption('Generated live by Claude from the numbers above; verify before use.')
        except Exception as e: st.error(f'Claude call failed: {e}')
    elif not key: st.caption('Add ANTHROPIC_API_KEY to Streamlit secrets to enable live Claude briefs.')
    if st.button('➕ Add to watchlist'): ss['watch'][a['name']] = dict(FISS=round(a['fiss'], 1), Tier=a['tier'], Flags=len(a['signals']), Weakest=E.NAMES.get(a['weakest'], ''), Year=a['year'], Override=a['override'])
if ss['watch']:
    st.divider(); st.subheader('Watchlist — priority queue (investigate top-down)')
    wl = pd.DataFrame(ss['watch']).T.reset_index().rename(columns={'index': 'Company'}); wl['_k'] = np.where(wl.Override, -1, wl.FISS); wl = wl.sort_values('_k').drop(columns=['_k', 'Override']); wl.insert(0, 'Priority', range(1, len(wl) + 1))
    st.dataframe(wl, hide_index=True, use_container_width=True); st.download_button('Download watchlist (CSV)', wl.to_csv(index=False), 'fiss_watchlist.csv')
    if st.button('Clear watchlist'): ss['watch'] = {}
st.caption('Data: Yahoo Finance (via yfinance) or Screener.in exports. Yahoo typically provides ~4 annual periods, so 3-year measures use fewer years. Method adaptations and limitations are documented in the project report.')
