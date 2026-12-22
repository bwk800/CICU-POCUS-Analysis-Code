"""
POCUS in the CICU (PCICS/PALISI survey) - statistical analysis
================================================================

Reproduces every statistic reported in the manuscript, Tables 1-4 and
Supplemental Tables S1-S3, plus the supporting checks described in the
Methods (within-center APP-physician comparison, center-clustered logistic
regression for experience, center-level summaries, McNemar comparisons).

Usage
-----
    python pocus_analysis.py <survey_data.xlsx> [output_dir]

<survey_data.xlsx> is the study data file ("CURRENT DATA FILE - Survey of
POCUS in CICU Data ... NEW.xlsx"); the analysis reads its "Data" sheet.
Columns are referred to by their spreadsheet letters (e.g. "AE"), which is
how the file is organized.

Outputs (written to output_dir, default ./output):
    POCUS_analysis_results.xlsx  - one sheet per table / analysis
    analysis_log.txt             - every number cited in the text

Requirements: Python >= 3.10, pandas, numpy, scipy, openpyxl.
(Analyses for the manuscript were run with Python 3.13, pandas 3.0,
NumPy 2.5 and SciPy 1.18.)

Analytic decisions (see manuscript Methods)
-------------------------------------------
* Exclusions: ID 1 (test entry before the survey opened) and IDs 11 and 14
  (earlier submissions of two respondents who submitted twice from the same
  email address; the most recent response was kept). n = 116.
* ID 6 entered a non-U.S. country but named a U.S. institution and U.S.
  state; recoded to USA.
* Institution names were harmonized to centers (two pairs of spelling
  variants of the same institution merged; the mapping is read from a local
  file, center_merge.json, which is not distributed) -> 66 centers. Respondents who
  did not name an institution (n = 7) are excluded from center-level
  analyses.
* Respondent-level items (own use, endorsement by provider type,
  feasibility/relevance, competency options) use respondents as the unit;
  respondents who skipped a question are excluded from its denominator.
* Center-level items (barriers, chest tube practice): each respondent's
  answer is coded 1/0 ("I don't know" and blanks excluded), the median is
  taken within each center (an evenly split center = 0.5), and the
  center-level percentage is the mean across centers.
* Program components (Table 4) have four mutually exclusive categories
  (present & adequate; present & needs improvement; absent & needed;
  absent & not needed). Each center is assigned its respondents' most
  common category; a tie is divided equally among the tied categories
  (e.g., 1-1 split = 0.5 to each). The center-level percentage is the
  mean across centers, so each row sums to 100%. For two-category items
  (barriers), this is identical to the within-center median rule.
* Within-center agreement (supplementary): among centers with >=2 usable
  answers to an item, % of centers where all respondents agreed, % of
  same-center respondent pairs agreeing, and % of different-center pairs
  agreeing (baseline).
* Subgroup comparisons: Fisher's exact test (two-sided), Benjamini-Hochberg
  FDR across all items within each comparison.
* Own use vs. endorsement for intensivists: exact McNemar test,
  Benjamini-Hochberg across the eight applications.
* Clustering checks: (1) APP vs. physician repeated among centers with both;
  (2) experience comparisons repeated with logistic regression and
  center-clustered (CR1) standard errors.
"""
import sys
import os
import numpy as np
import pandas as pd
from scipy.stats import fisher_exact, binomtest, norm
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Constants: survey structure (spreadsheet column letters in the Data sheet)
# ---------------------------------------------------------------------------
EXCLUDE_IDS = [1, 11, 14]

# Spelling variants of the same institution, as {"variant": "canonical name"}.
# Kept in a local file (center_merge.json, next to this script) so that
# participating institutions are not named in the public code. See
# center_merge_example.json for the format. Without the file, no names are
# merged and the center count is 68 instead of 66.
def _load_center_merge():
    import json
    f = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'center_merge.json')
    if os.path.exists(f):
        with open(f, encoding='utf-8') as fh:
            return json.load(fh)
    print('NOTE: center_merge.json not found; institution spellings are not merged.')
    return {}

CENTER_MERGE = _load_center_merge()

APPS8 = ['Central vascular access', 'Peripheral venous access', 'Peripheral arterial access',
         'Thoracentesis', 'Paracentesis', 'Limited cardiac assessment',
         'Cardiac arrest evaluation', 'Airway/pulmonary/abdominal/other']

def cols(first, n=8):
    from openpyxl.utils import column_index_from_string as ci
    s = ci(first)
    return [get_column_letter(s + k) for k in range(n)]

# Q11 own use and Q12-Q17 "should [provider] perform POCUS ..." blocks:
# (label, question column holding the raw multi-select answer, first 0/1 item column)
BLOCKS = [
    ('Own POCUS use (Q11)', 'AD', 'AE'),
    ('APPs should perform (Q12)', 'AP', 'AQ'),
    ('Surgeons should perform (Q13)', 'BC', 'BD'),
    ('Anesthesiologists should perform (Q14)', 'BN', 'BO'),
    ('Intensivists should perform (Q15)', 'BY', 'BZ'),
    ('Non-ICU cardiologists should perform (Q16)', 'CJ', 'CK'),
    ('Rotating residents should perform (Q17)', 'CU', 'CV'),
]
NONE_COL = {'AP': 'AY', 'BC': 'BL', 'BN': 'BW', 'BY': 'CH', 'CJ': 'CS', 'CU': 'DD'}

Q18 = ('Other CICU personnel should perform POCUS (Q18)', 'DF',
       [('Nurses', 'DG'), ('Respiratory therapists', 'DH'), ('Perfusionists', 'DI')])

Q19 = ('Acceptable competency/credentialing options (Q19)', 'DJ', [
    ('No specific requirement', 'DK'), ('Case log, unreviewed', 'DL'),
    ('Case log with image review', 'DM'), ('Institutional/society 2-3 day course', 'DN'),
    ('Institutional/society longitudinal program', 'DO'), ('National board/certifying exam', 'DP'),
    ('ACGME imaging training (Cards/Rads)', 'DQ'),
    ('POCUS curriculum in non-imaging ACGME training', 'DR'),
    ('POCUS fellowship/instructorship', 'DS')])

FR_ITEMS = [  # Q24 feasibility/relevance: codes F&R, F, R, N (blank = skipped)
    ('Central vascular access', 'EK', 'P'), ('Peripheral venous access', 'EL', 'P'),
    ('Peripheral arterial access', 'EM', 'P'), ('Thoracentesis', 'EN', 'P'),
    ('Paracentesis', 'EO', 'P'), ('Basic cardiac US (fluid, function)', 'EP', 'D'),
    ('Advanced cardiac POCUS', 'EQ', 'D'), ('Lung US', 'ER', 'D'), ('Abdominal US', 'ES', 'D'),
    ('Neurological US/nerve block', 'ET', 'D'), ('Airway US', 'EU', 'D'),
    ('Vascular US for thrombosis', 'EV', 'D'), ('ECMO cannula position', 'EW', 'D')]

COMPONENTS = [  # Q25 program components (codes Y/Adq, Y/NI, No/NI, No/ may NI, No/NN, IDK)
    ('Dedicated CICU US machines', 'EX'),
    ('Process for permanent storage of POCUS images', 'EY'),
    ('Process for reporting POCUS findings', 'EZ'),
    ('Process for image review', 'FA'),
    ('Process for echo lab to access/review images', 'FB'),
    ('Educational partnership with echo lab', 'FC'),
    ('QI process for POCUS', 'FD'),
    ('Process for billing for POCUS guided procedures', 'FE'),
    ('Process for billing for diagnostic POCUS', 'FF')]

BARRIERS = [  # Q30 multi-select (column FW), option text as recorded
    'Lack of time for development', 'Lack of available education',
    'Lack of quality assurance for POCUS', 'Lack of credentialing pathway',
    'Lack of workflow for clinical implementation',
    'Limitations imposed by other, imaging specialty peers (vascular, radiology, echocardiography)',
    'Lack of personnel', 'Institutional policy limitations',
    'Limitations imposed by same-specialty peers',
    'Deficiency in equipment availability or capabilities',
    'Limitations imposed by other, non-imaging specialty peers']
PEER_BARRIERS = [b for b in BARRIERS if b.startswith('Limitations imposed')]

CHEST_TUBE_LIKELIHOOD = [('Anesthesia', 'EE'), ('Cardiac surgery', 'EF'), ('General surgery', 'EG'),
                         ('Interventional cardiology', 'EH'), ('Intensivist', 'EI'),
                         ('Interventional radiology', 'EJ')]


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def blank(x):
    return x is None or (isinstance(x, float) and np.isnan(x)) or (isinstance(x, str) and not x.strip())

def bh(p):
    """Benjamini-Hochberg adjusted p-values (q)."""
    p = np.asarray(p, float); m = len(p); o = np.argsort(p)
    q = np.empty(m); q[o] = np.minimum.accumulate((p[o] * m / np.arange(1, m + 1))[::-1])[::-1]
    return np.minimum(q, 1)

def num(x):
    """Parse free-text counts: leading number; a range 'a-b' gives its midpoint; 'One' = 1."""
    import re
    if blank(x): return np.nan
    s = str(x).strip().lower().replace('one', '1')
    m = re.match(r'\s*(\d+(?:\.\d+)?)\s*-\s*(\d+(?:\.\d+)?)', s)
    if m: return (float(m.group(1)) + float(m.group(2))) / 2
    m = re.match(r'\s*(\d+(?:\.\d+)?)', s)
    return float(m.group(1)) if m else np.nan

def pct(x):
    return 100 * np.nanmean(x)

def fisher(y, g):
    """y: 0/1 Series (NaN = excluded); g: boolean Series (group 1). Returns pct1, pct0, p."""
    g = g.astype(float); ok = y.notna() & g.notna()
    a = y[ok & (g == 1)]; b = y[ok & (g == 0)]
    t = [[a.sum(), len(a) - a.sum()], [b.sum(), len(b) - b.sum()]]
    return 100 * a.mean(), 100 * b.mean(), fisher_exact(t)[1], len(a), len(b)

def center_level(y, center):
    """Median of 0/1 answers within each center (NaN excluded), then mean across centers."""
    df = pd.DataFrame({'c': center, 'y': y}).dropna()
    med = df.groupby('c').y.median()
    return dict(pct=100 * med.mean(), n_centers=len(med), split=int((med == 0.5).sum()),
                pct_split_as_1=100 * (med >= 0.5).mean(), pct_split_as_0=100 * (med > 0.5).mean())

def logit_cluster(y, x, cl):
    """Logistic regression y ~ x with CR1 cluster-robust SEs. Returns (beta, se)."""
    X = np.column_stack([np.ones_like(x), x]); b = np.zeros(2)
    for _ in range(100):
        p = 1 / (1 + np.exp(-X @ b)); W = p * (1 - p)
        step = np.linalg.solve(X.T @ (X * W[:, None]), X.T @ (y - p)); b += step
        if np.abs(step).max() < 1e-12: break
    p = 1 / (1 + np.exp(-X @ b)); Hinv = np.linalg.inv(X.T @ (X * (p * (1 - p))[:, None]))
    sc = pd.DataFrame(X * (y - p)[:, None]).groupby(np.asarray(cl)).sum().values
    n, k, g = len(y), 2, sc.shape[0]
    V = Hinv @ (sc.T @ sc) @ Hinv * (g / (g - 1)) * ((n - 1) / (n - k))
    return b[1], np.sqrt(V[1, 1])


# ---------------------------------------------------------------------------
# Load and prepare
# ---------------------------------------------------------------------------
def load(path):
    d = pd.read_excel(path, sheet_name='Data', header=0)
    d.columns = [get_column_letter(i + 1) for i in range(d.shape[1])]
    d = d[pd.to_numeric(d['A'], errors='coerce').notna()].copy()
    d['ID'] = d['A'].astype(int)
    n_raw = len(d)
    d = d[~d.ID.isin(EXCLUDE_IDS)].copy()
    d.loc[d.ID == 6, 'M'] = 'USA'
    # derived variables
    d['MD'] = d['D'].eq('Phys'); d['APP'] = d['D'].eq('APP')
    d['Cards'] = d['MD'] & d['G'].eq('Ca'); d['PCCM'] = d['MD'] & d['H'].eq('CC')
    d['Yrs'] = d['Q'].astype(str).str.strip()
    d['Gt10'] = d['Yrs'].isin(['11-15 y', '16-20 y', '21+ y'])
    inst = d['L'].map(lambda s: None if blank(s) else str(s).strip())
    d['Center'] = inst.map(lambda s: CENTER_MERGE.get(s, s) if s else None)
    return d, n_raw

def item01(d, qcol, icol):
    """0/1 item from a multi-select block; NaN if the respondent skipped the question."""
    v = pd.to_numeric(d[icol], errors='coerce').fillna(0).clip(0, 1)
    return v.where(d[qcol].map(lambda s: not blank(s)), np.nan)


# ---------------------------------------------------------------------------
# Analyses
# ---------------------------------------------------------------------------
def main(path, outdir):
    os.makedirs(outdir, exist_ok=True)
    d, n_raw = load(path)
    log = []
    def say(*a):
        s = ' '.join(str(x) for x in a); log.append(s); print(s)
    N = len(d)
    say(f'Records in data file: {n_raw}; excluded IDs {EXCLUDE_IDS}; analyzed n = {N}')
    sheets = {}

    # ---------------- Table 1 / S1: respondent characteristics ----------------
    md = d[d.MD]
    t1 = []
    def row(lbl, n, den): t1.append((lbl, int(n), round(100 * n / den)))
    row('Physician', d.MD.sum(), N); row('Advanced practice provider (APP)', d.APP.sum(), N)
    row('Pediatric cardiology (physicians)', md.Cards.sum(), len(md))
    row('Pediatric critical care medicine (physicians)', md.PCCM.sum(), len(md))
    row('Both cardiology and critical care', (md.Cards & md.PCCM).sum(), len(md))
    row('Cardiac critical care (fourth-year) fellowship', md['J'].eq('4Y').sum(), len(md))
    row('Neonatology', md['I'].eq('Neo').sum(), len(md))
    row('Other fellowship', md['K'].notna().sum(), len(md))
    for k, lbl in [('T', 'In training'), ('0-5 y', '0–5'), ('6-10 y', '6–10'), ('11-15 y', '11–15'),
                   ('16-20 y', '16–20'), ('21+ y', '≥21')]:
        row(f'Years of CICU practice: {lbl}', d.Yrs.eq(k).sum(), N)
    P = d['P'].map(lambda s: '' if blank(s) else str(s))
    row('Medical director or APP lead', P.str.contains('Director (APP Lead', regex=False).sum(), N)
    row('CICU POCUS lead', P.str.contains('CICU POCUS lead', regex=False).sum(), N)
    row('Critical care division/section head', P.str.contains('Division/Section Head', regex=False).sum(), N)
    row('Physically independent pediatric/neonatal CICU', d['Z'].eq('Indep').sum(), N)
    row('Mixed-specialty PICU or NICU', d['AA'].eq('M').sum(), N)
    row('Pediatric CICU within an adult ICU', d['AB'].eq('A').sum(), N)
    beds = d['AC'].map(num).dropna()
    say(f'CICU beds: median {beds.median():.0f} (IQR {beds.quantile(.25):.0f}-{beds.quantile(.75):.0f}), n = {len(beds)}')
    for lbl, c in [('Cardiac neonates', 'R'), ('ACHD', 'S'), ('HF/transplant', 'T'), ('ECMO', 'U'),
                   ('VAD', 'V'), ('Lymphatic', 'W'), ('Lung transplant', 'X'), ('Airway reconstruction', 'Y')]:
        row(f'Patient population: {lbl}', d[c].notna().sum(), N)
    us = d['M'].astype(str).str.strip().eq('USA')
    row('Country: United States', us.sum(), N); row('Country: other', (~us).sum(), N)
    say('Countries:', sorted(d['M'].dropna().astype(str).str.strip().unique()))
    states = sorted(d.loc[us, 'O'].dropna().astype(str).str.strip().unique())
    say(f'U.S. states (incl. DC): {len(states)} {states}')
    cen = d.dropna(subset=['Center']).groupby('Center').size()
    say(f'Centers: {len(cen)}; respondents per center median {cen.median():.0f} (range {cen.min()}-{cen.max()}); '
        f'centers with >1 respondent: {(cen > 1).sum()} ({cen[cen > 1].sum()} respondents); '
        f'respondents without a center: {d.Center.isna().sum()}')
    sheets['Table1_S1'] = pd.DataFrame(t1, columns=['Characteristic', 'n', '%'])

    # ---------------- Respondent-level items ----------------
    items = []   # (section, label, Series 0/1 with NaN)
    for sec, q, first in BLOCKS:
        for lbl, c in zip(APPS8, cols(first)):
            items.append((sec, lbl, item01(d, q, c)))
    for lbl, c in Q18[2]:  # Q18 has no "none" option: a blank answer means none selected
        items.append((Q18[0], lbl, pd.to_numeric(d[c], errors='coerce').fillna(0).clip(0, 1)))
    for lbl, c in Q19[2]:
        items.append((Q19[0], lbl, item01(d, Q19[1], c)))
    FR = {}
    for lbl, c, _ in FR_ITEMS:
        v = d[c].map(lambda s: None if blank(s) else str(s).strip())
        FR[lbl] = v
        items.append(('Rated feasible and/or relevant (Q24)', lbl,
                      v.map(lambda s: np.nan if blank(s) else float(s in ('F&R', 'F', 'R')))))
    strict = [('Rated “feasible and relevant” only (Q24; sensitivity analysis)', lbl,
               FR[lbl].map(lambda s: np.nan if blank(s) else float(s == 'F&R'))) for lbl, _, _ in FR_ITEMS]

    # Supplemental Table S2: own use and endorsement by provider type
    s2 = {}
    for sec, q, first in BLOCKS:
        vals = [pct(item01(d, q, c)) for c in cols(first)]
        n = int(d[q].map(lambda s: not blank(s)).sum())
        s2[f'{sec} (n={n})'] = [round(v) for v in vals]
    s2 = pd.DataFrame(s2, index=APPS8)
    # McNemar: own use vs endorsement for intensivists
    own = [item01(d, 'AD', c) for c in cols('AE')]; icu = [item01(d, 'BY', c) for c in cols('BZ')]
    pm = []
    for a, b in zip(own, icu):
        ok = a.notna() & b.notna(); a1, b1 = a[ok], b[ok]
        n01 = int(((a1 == 0) & (b1 == 1)).sum()); n10 = int(((a1 == 1) & (b1 == 0)).sum())
        pm.append(binomtest(min(n01, n10), n01 + n10, 0.5).pvalue if n01 + n10 else 1.0)
    s2['McNemar p'] = pm; s2['McNemar q (BH)'] = bh(pm)
    s2_none = {sec: round(pct(pd.to_numeric(d[NONE_COL[q]], errors='coerce').where(d[q].map(lambda s: not blank(s)))))
               for sec, q, _ in BLOCKS[1:]}
    say('S2 "none of these" (%):', s2_none)
    sheets['S2_use_vs_endorsement'] = s2.reset_index().rename(columns={'index': 'Application'})

    # Table 2: competency options, % of all respondents
    t2 = [(lbl, int(pd.to_numeric(d[c], errors='coerce').fillna(0).sum())) for lbl, c in Q19[2]]
    n_q19 = int(d['DJ'].map(lambda s: not blank(s)).sum())  # respondents answering Q19 (115)
    t2 = pd.DataFrame(t2, columns=['Option', 'n']); t2[f'% of {n_q19} answering'] = (100 * t2.n / n_q19).round()
    sheets['Table2_competency'] = t2.sort_values('n', ascending=False)

    # Supplemental Table S3: subgroup comparisons (Fisher + BH within comparison)
    comps = [('APP vs. physician', d.APP, None),
             ('>10 vs. ≤10 years', d.Gt10, None),
             ('Cardiology (any) vs. PCCM only (physicians)', d.Cards, d.MD),
             ('PCCM (any) vs. cardiology only (physicians)', d.PCCM, d.MD)]
    s3 = []
    for cname, g, restrict in comps:
        for family, rows_ in [('main', items), ('strict', strict)]:
            res = []
            for sec, lbl, y in rows_:
                gg = g.astype(float) if restrict is None else g.astype(float).where(restrict)
                p1, p0, p, n1, n0 = fisher(y, gg)
                res.append([cname, sec, lbl, p1, p0, p, n1, n0])
            q = bh([r[5] for r in res])
            for r, qq in zip(res, q): s3.append(r + [qq])
    s3 = pd.DataFrame(s3, columns=['Comparison', 'Section', 'Item', '% group 1', '% group 0', 'p', 'n1', 'n0', 'q (BH)'])
    sheets['S3_subgroups'] = s3
    sig = s3[s3['q (BH)'] < 0.05]
    say('Significant subgroup differences (q < 0.05):')
    for _, r in sig.iterrows():
        say(f"  {r.Comparison} | {r.Section} | {r.Item}: {r['% group 1']:.0f}% vs {r['% group 0']:.0f}% (q = {r['q (BH)']:.3f})")

    # Within-center APP vs physician check (own use)
    both = [c for c, g in d.dropna(subset=['Center']).groupby('Center') if g.APP.any() and g.MD.any()]
    sub = d[d.Center.isin(both)]
    say(f'Within-center check: {len(both)} centers with both APP and physician respondents '
        f'({sub.APP.sum()} APPs, {sub.MD.sum()} physicians)')
    for lbl, c in zip(APPS8, cols('AE')):
        y = item01(sub, 'AD', c)
        say(f'  {lbl}: APP {pct(y[sub.APP]):.0f}% vs physician {pct(y[sub.MD]):.0f}%')

    # Center-clustered logistic regression for experience (own use)
    cl = d.Center.where(d.Center.notna(), 'anon_' + d.ID.astype(str))
    x = d.Gt10.astype(float).values; ec = []
    for lbl, c in zip(APPS8, cols('AE')):
        y = item01(d, 'AD', c).values
        b, se = logit_cluster(y, x, cl)
        ec.append([lbl, np.exp(b), np.exp(b - 1.96 * se), np.exp(b + 1.96 * se), 2 * norm.sf(abs(b / se))])
    ec = pd.DataFrame(ec, columns=['Application', 'OR (>10 vs ≤10 y)', 'CI low', 'CI high', 'p (cluster-robust)'])
    ec['q (BH)'] = bh(ec['p (cluster-robust)'])
    sheets['Experience_clustered'] = ec
    say(f'Clustered logistic regression: {cl.nunique()} clusters')
    for _, r in ec.iterrows():
        say(f"  {r.Application}: OR {r.iloc[1]:.2f} ({r['CI low']:.2f}-{r['CI high']:.2f}), q = {r['q (BH)']:.3f}")

    # Feasibility / relevance distribution (Figure 3)
    fr = []
    for lbl, c, grp in FR_ITEMS:
        v = FR[lbl][FR[lbl].map(lambda s: not blank(s))]; n = len(v)
        fr.append([lbl, grp, n] + [100 * (v == k).sum() / N for k in ('F&R', 'F', 'R', 'N')] +
                  [100 * (N - n) / N, 100 * v.isin(['F&R', 'F', 'R']).sum() / N])
    fr = pd.DataFrame(fr, columns=['Application', 'Group (P/D)', 'n answered', 'F&R % (of 116)', 'F only %',
                                   'R only %', 'Neither %', 'No response %', 'Any endorsement % (of 116)'])
    sheets['Feasibility_relevance'] = fr

    # ---------------- Center-level items ----------------
    answered = d['FW'].map(lambda s: not blank(s))
    sel = d['FW'].map(lambda s: '' if blank(s) else str(s))
    t3 = []
    def barrier(lbl, y):
        c = center_level(y[d.Center.notna()], d.Center[d.Center.notna()])
        t3.append([lbl, c['pct'], c['n_centers'], c['split'], c['pct_split_as_1'], c['pct_split_as_0'],
                   int(y.sum()), int(y.notna().sum()), 100 * y.mean()])
    B = {}
    for b in BARRIERS:
        B[b] = sel.map(lambda s: float(b in [o.strip() for o in s.split(';')])).where(answered)
        barrier(b, B[b])
    barrier('Any peer-imposed limitation', pd.concat([B[b] for b in PEER_BARRIERS], axis=1).max(axis=1, skipna=False))
    t3 = pd.DataFrame(t3, columns=['Barrier', 'Centers %', 'n centers', 'split centers', '% if split=1', '% if split=0',
                                   'Respondents n', 'Respondents answering', 'Respondents %'])
    sheets['Table3_barriers'] = t3

    # Program components: four mutually exclusive categories; each center = its most common category (ties divided equally)
    CAT4 = {'Y/Adq': 'Present, adequately developed', 'Y/NI': 'Present, needs improvement',
            'No/NI': 'Absent, needed', 'No/ may NI': 'Absent, needed', 'No/NN': 'Absent, not needed'}
    order4 = ['Present, adequately developed', 'Present, needs improvement', 'Absent, needed', 'Absent, not needed']
    t4 = []
    for lbl, c in COMPONENTS:
        k = d[c].map(lambda s: None if blank(s) or str(s).strip() == 'IDK' else CAT4[str(s).strip()])
        df = pd.DataFrame({'c': d.Center, 'k': k}).dropna()
        def plurality(g):  # most common category; ties divided equally among the tied categories
            vc = g.value_counts(); top = vc[vc == vc.max()].index
            return pd.Series({o: (1 / len(top) if o in top else 0.0) for o in order4})
        props = df.groupby('c').k.apply(plurality).unstack()[order4]
        m = 100 * props.mean()
        t4.append([lbl, len(props)] + [m[o] for o in order4] + [m[order4[0]] + m[order4[1]]])
    t4 = pd.DataFrame(t4, columns=['Component', 'n centers'] + [o + ' %' for o in order4] + ['Present (total) %'])
    sheets['Table4_components'] = t4
    say('Program components (center level, 4 categories): ' + '; '.join(
        f"{r.Component}: adequate {r.iloc[2]:.0f}%, present {r.iloc[6]:.0f}%, absent-needed {r.iloc[4]:.0f}%" for _, r in t4.iterrows()))

    # Within-center agreement (supplementary): unanimity, same-center vs different-center pair agreement
    from itertools import combinations
    def agreement(lbl, group, v):
        df = pd.DataFrame({'c': d.Center, 'v': v}).dropna()
        cnt = df.groupby('c').v.count(); df = df[df.c.isin(cnt[cnt > 1].index)]
        if df.c.nunique() == 0: return None
        unan = df.groupby('c').v.agg(lambda s: s.nunique() == 1).mean()
        w = [a == b for _, g in df.groupby('c') for a, b in combinations(g.v.tolist(), 2)]
        vals, cs = df.v.values, df.c.values
        bt = [vals[i] == vals[j] for i in range(len(vals)) for j in range(i + 1, len(vals)) if cs[i] != cs[j]]
        return [group, lbl, df.c.nunique(), len(df), 100 * unan, 100 * np.mean(w), 100 * np.mean(bt)]
    ag = []
    top = d['ED'].map(lambda s: None if blank(s) else str(s).split(';')[0].strip())
    ag.append(agreement('Service that most often places chest tubes', 'Chest tubes', top))
    for lbl, c in CHEST_TUBE_LIKELIHOOD:
        ag.append(agreement(f'Ultrasound likely: {lbl}', 'Chest tubes',
                            d[c].map(lambda s: np.nan if blank(s) or str(s).strip() == 'IDK' else float(str(s).strip() in ('VL', 'SwL')))))
    for lbl, c in COMPONENTS:
        ag.append(agreement(lbl, 'Program component (present/absent)',
                            d[c].map(lambda s: np.nan if blank(s) or str(s).strip() == 'IDK' else float(str(s).strip().startswith('Y')))))
    for lbl, c in COMPONENTS:
        ag.append(agreement(lbl, 'Program component (4 categories)',
                            d[c].map(lambda s: None if blank(s) or str(s).strip() == 'IDK' else CAT4[str(s).strip()])))
    for b in BARRIERS:
        ag.append(agreement(b, 'Barrier (selected or not)', B[b]))
    ag = pd.DataFrame([a for a in ag if a], columns=['Group', 'Item', 'Centers (>=2 usable answers)', 'Respondents',
                                                     'Unanimous % of centers', 'Same-center pairs agreeing %',
                                                     'Different-center pairs agreeing %'])
    ag['Difference (points)'] = ag['Same-center pairs agreeing %'].round() - ag['Different-center pairs agreeing %'].round()  # from displayed (rounded) values
    sheets['Within_center_agreement'] = ag

    # Agreement within multi-respondent centers (image review present)
    v = d['FA'].map(lambda s: None if blank(s) else str(s).strip()); v = v.map(lambda s: None if blank(s) or s == 'IDK' else s)
    pr = v.map(lambda s: np.nan if blank(s) else float(s.startswith('Y')))
    g = pd.DataFrame({'c': d.Center, 'y': pr}).dropna().groupby('c').y
    multi = g.count()[g.count() > 1].index
    agree = g.agg(lambda s: s.nunique() == 1)[multi]
    say(f'Image review process present: respondents agreed at {100 * agree.mean():.0f}% of {len(multi)} multi-respondent centers')

    # Machines per bed (center median)
    cm = pd.DataFrame({'c': d.Center, 'beds': d['AC'].map(num), 'mach': d['FV'].map(num)}).dropna(subset=['c']).groupby('c').median()
    bpm = (cm.beds / cm.mach).dropna()
    say(f'Beds per US machine: median {bpm.median():.0f} across {len(bpm)} centers (center medians)')

    # Chest tubes (Q22 top-ranked service; Q23 likelihood of US use), center level
    top = d['ED'].map(lambda s: None if blank(s) else str(s).split(';')[0].strip())
    for svc in ['Intensivist', 'Cardiac Surgery']:
        y = top.map(lambda s: np.nan if blank(s) else float(s == svc))
        c = center_level(y[d.Center.notna()], d.Center[d.Center.notna()])
        say(f'Chest tubes most often placed by {svc}: {c["pct"]:.0f}% of {c["n_centers"]} centers')
    for lbl, c in CHEST_TUBE_LIKELIHOOD:
        v = d[c].map(lambda s: None if blank(s) else str(s).strip())
        y = v.map(lambda s: np.nan if blank(s) or s == 'IDK' else float(s in ('VL', 'SwL')))
        cc = center_level(y[d.Center.notna()], d.Center[d.Center.notna()])
        say(f'US for chest tube rated very/somewhat likely, {lbl}: {cc["pct"]:.0f}% of {cc["n_centers"]} centers '
            f'({100 * np.nanmean(y):.0f}% of {int(y.notna().sum())} respondents)')

    # ---------------- write ----------------
    with pd.ExcelWriter(os.path.join(outdir, 'POCUS_analysis_results.xlsx')) as xw:
        for name, df in sheets.items():
            df.to_excel(xw, sheet_name=name[:31], index=False)
    open(os.path.join(outdir, 'analysis_log.txt'), 'w').write('\n'.join(log) + '\n')
    return d, sheets


if __name__ == '__main__':
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else 'output')
