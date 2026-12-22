"""
Figures 2 and 3 for "The State of Point-of-Care Ultrasound in Pediatric
Cardiac Critical Care".

Usage
-----
    python make_figures.py <survey_data.xlsx> [output_dir]

Writes Figure_1 (POCUS use) and Figure_2 (feasibility/relevance) as EPS (vector,
for journal submission), plus PDF copies for viewing.
Uses the same data loading and exclusions as pocus_analysis.py (n = 116).

Figure 1: % of all respondents using POCUS for each application (Q11).
Figure 2: distribution of feasibility/relevance ratings (Q24), as % of all
          respondents; applications ordered within the procedural and
          diagnostic groups by "any endorsement" (feasible, relevant, or both),
          with displayed ties broken by the share rating "feasible and relevant".
"""
import sys
import os
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from pocus_analysis import load, item01, cols, FR_ITEMS, blank

plt.rcParams.update({'font.family': 'sans-serif',
                     'font.sans-serif': ['Arial', 'Liberation Sans', 'DejaVu Sans'],
                     'pdf.fonttype': 42, 'ps.fonttype': 42, 'font.size': 8})
BLUE, GREEN, ORANGE, GREY, LIGHT = '#2A78D6', '#1BAF7A', '#EB6834', '#8A8984', '#E9E8E4'
INK, MUTED, RULE = '#222222', '#555555', '#BBBBBB'


def save(fig, outdir, name):
    fig.savefig(os.path.join(outdir, name + '.eps'), format='eps')
    fig.savefig(os.path.join(outdir, name + '.pdf'))
    plt.close(fig)


def figure2(d, outdir):
    labels = ['Central\nvascular\naccess', 'Peripheral\nvenous\naccess', 'Peripheral\narterial\naccess',
              'Thoracentesis', 'Paracentesis', 'Limited\ncardiac\nassessment', 'Cardiac\narrest\nevaluation',
              'Pulmonary,\nabdominal,\nother']
    pct = [100 * item01(d, 'AD', c).mean() for c in cols('AE')]
    x = np.r_[np.arange(5), np.arange(3) + 6]
    fig, ax = plt.subplots(figsize=(7, 3.6))
    ax.bar(x, pct, width=0.6, color=BLUE)
    for xi, p in zip(x, pct):
        ax.text(xi, p + 1.5, f'{p:.0f}%', ha='center', va='bottom', fontsize=8, color=INK)
    ax.set_xticks(x, labels, fontsize=7.5)
    ax.set_ylim(0, 100); ax.set_yticks(range(0, 101, 20), [f'{v}%' for v in range(0, 101, 20)])
    ax.set_ylabel('Respondents using POCUS (%)', color=MUTED)
    for s in ('top', 'right'): ax.spines[s].set_visible(False)
    ax.spines['left'].set_color(RULE); ax.spines['bottom'].set_color(RULE)
    ax.tick_params(colors=MUTED, length=0)
    for (a, b), lbl in [((-0.4, 4.4), 'Procedural'), ((5.6, 8.4), 'Diagnostic')]:
        ax.annotate('', xy=(a, 1.06), xytext=(b, 1.06), xycoords=('data', 'axes fraction'),
                    arrowprops=dict(arrowstyle='-', color=INK, lw=0.8))
        ax.text((a + b) / 2, 1.08, lbl, transform=ax.get_xaxis_transform(), ha='center',
                va='bottom', fontweight='bold', fontsize=8, color=INK)
    fig.tight_layout(rect=(0, 0, 1, 0.95))
    save(fig, outdir, 'Figure_1')
    return dict(zip([l.replace('\n', ' ') for l in labels], np.round(pct)))


def figure3(d, outdir):
    N = len(d)
    names = ['Central vascular access', 'Peripheral venous access', 'Peripheral arterial access', 'Thoracentesis',
             'Paracentesis', 'Basic cardiac (fluid, function)', 'Advanced cardiac', 'Lung', 'Abdominal',
             'Neurological / nerve block', 'Airway', 'Vascular (thrombosis)', 'ECMO cannula position']
    C = {k: [] for k in ('F&R', 'F', 'R', 'N', 'NR')}
    for _, c, _ in FR_ITEMS:
        v = d[c].map(lambda s: None if blank(s) else str(s).strip())
        for k in ('F&R', 'F', 'R', 'N'):
            C[k].append(100 * (v == k).sum() / N)
        C['NR'].append(100 * v.map(blank).sum() / N)
    C = {k: np.array(v) for k, v in C.items()}
    anyp = C['F&R'] + C['F'] + C['R']
    order = (sorted(range(5), key=lambda i: (-round(anyp[i]), -C['F&R'][i])) +
             sorted(range(5, 13), key=lambda i: (-round(anyp[i]), -C['F&R'][i])))
    names = [names[i] for i in order]; C = {k: v[order] for k, v in C.items()}; anyp = anyp[order]

    pos = list(np.arange(5) * 1.0) + list(5.6 + np.arange(8) * 1.0)
    fig, ax = plt.subplots(figsize=(7, 4.6))
    left = np.zeros(13)
    for k, col, lbl in [('F&R', BLUE, 'Feasible and relevant'), ('F', GREEN, 'Feasible only'),
                        ('R', ORANGE, 'Relevant only'), ('N', GREY, 'Neither'), ('NR', LIGHT, 'No response')]:
        ax.barh(pos, C[k], left=left, height=0.62, color=col, label=lbl)
        left += C[k]
    for p, v in zip(pos, C['F&R']):
        ax.text(1.2, p, f'{v:.0f}%', va='center', ha='left', color='white', fontweight='bold', fontsize=7)
    for p, v in zip(pos, anyp):
        ax.text(102, p, f'{v:.0f}%', va='center', ha='left', color=INK, fontsize=7.5)
    ax.text(102, -1.05, 'Any\nendorsement', va='bottom', ha='left', color=MUTED, fontsize=6.5)
    ax.set_yticks(pos, names, fontsize=7.5); ax.invert_yaxis()
    ax.set_xlim(0, 100); ax.set_xticks(range(0, 101, 20), [f'{v}%' for v in range(0, 101, 20)])
    ax.set_xlabel('Respondents (%)', color=MUTED)
    for s in ('top', 'right', 'left'): ax.spines[s].set_visible(False)
    ax.spines['bottom'].set_color(RULE); ax.tick_params(colors=MUTED, length=0)
    ax.tick_params(axis='y', colors=INK)
    for (a, b), lbl in [((-0.4, 4.4), 'Procedural'), ((5.2, 12.98), 'Diagnostic')]:
        ax.annotate('', xy=(-0.47, a), xytext=(-0.47, b), xycoords=('axes fraction', 'data'),
                    arrowprops=dict(arrowstyle='-', color=INK, lw=0.8))
        ax.text(-0.5, (a + b) / 2, lbl, transform=ax.get_yaxis_transform(), rotation=90,
                ha='right', va='center', fontsize=8, color=INK)
    ax.legend(ncol=5, loc='lower left', bbox_to_anchor=(-0.5, 1.02), frameon=False, fontsize=7,
              handlelength=1, handleheight=1, columnspacing=1.2)
    fig.subplots_adjust(left=0.33, right=0.88, top=0.875, bottom=0.11)
    save(fig, outdir, 'Figure_2')
    return dict(zip(names, np.round(anyp)))


if __name__ == '__main__':
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    outdir = sys.argv[2] if len(sys.argv) > 2 else 'output'
    os.makedirs(outdir, exist_ok=True)
    d, _ = load(sys.argv[1])
    print('Figure 1 (% using):', figure2(d, outdir))
    print('Figure 2 (any endorsement, %):', figure3(d, outdir))
