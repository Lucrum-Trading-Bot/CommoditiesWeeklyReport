"""Futures-curve chart drawn only from validated contract settlements; missing points stay gaps (no interpolation)."""
from io import BytesIO

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.lines import Line2D
from matplotlib.ticker import MaxNLocator

from calculations import CURVES, MATURITIES, PRICES

NAVY = '#0A0870'; GRAY = '#62656D'; PREVIOUS = '#9A9DAE'
TITLES = {'brent': 'Brent crude', 'gold': 'Gold', 'copper': 'Copper'}
SIZE = (6.9, 1.314)   # the bulletin's chart frame (inches)


def _style(ax, title, unit):
    ax.set_title(title, fontsize=8.5, color=NAVY, fontweight='bold', loc='left', pad=4)
    ax.grid(axis='y', color='#E6E7EE', linewidth=.6)
    ax.spines[['top', 'right']].set_visible(False)
    ax.spines[['left', 'bottom']].set_color('#C9CBD4')
    ax.tick_params(labelsize=6.5, colors=GRAY, length=2.5, pad=2)
    ax.set_ylabel(unit, fontsize=6.5, color=GRAY, labelpad=2)
    ax.set_xticks(range(len(MATURITIES)), [label for label, _ in MATURITIES])
    ax.set_xlim(-.05, len(MATURITIES) - .95)


def _shared_legend(fig):
    """One compact legend centred below the three panels."""
    handles = [Line2D([], [], color=NAVY, lw=1.6, marker='o', ms=2.5), Line2D([], [], color=PREVIOUS, lw=1.6, ls='--', marker='o', ms=2.5)]
    fig.legend(handles, ['Latest', 'Previous week'], loc='outside lower center', ncol=2, fontsize=6.5, frameon=False,
               handlelength=2.2, columnspacing=2.0, borderaxespad=0)


def _save(fig):
    out = BytesIO(); fig.savefig(out, format='png', dpi=300, facecolor='white'); plt.close(fig); out.seek(0); return out


def futures_curves(curves):
    """M1/M3/M6/M12 settlements of the latest and previous-week observation dates for Brent, gold and copper."""
    fig, axes = plt.subplots(1, len(CURVES), figsize=SIZE, layout='constrained')
    fig.get_layout_engine().set(w_pad=.06, h_pad=.02, wspace=.08)
    x = list(range(len(MATURITIES)))
    for ax, key in zip(axes, CURVES):
        _style(ax, TITLES[key], PRICES[key]['unit'])
        r = curves.get(key) or {}
        drawn = False
        for name, color, style in (('previous', PREVIOUS, '--'), ('latest', NAVY, '-')):
            points = ((r.get(name) or {}).get('points') or {})
            y = [(points.get(label) or {}).get('price') for label, _ in MATURITIES]
            if any(v is not None for v in y):
                ax.plot(x, [float('nan') if v is None else v for v in y], color=color, ls=style, lw=1.4, marker='o', ms=2.5,
                        zorder=3 if name == 'latest' else 2)
                drawn = True
        if not drawn:
            ax.text(.5, .5, 'Awaiting data', transform=ax.transAxes, ha='center', va='center', color=GRAY, fontsize=7)
            ax.set_yticks([])
        else:
            ax.yaxis.set_major_locator(MaxNLocator(3))
    _shared_legend(fig)
    return _save(fig)
