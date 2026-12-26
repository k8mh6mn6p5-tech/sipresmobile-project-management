import sys, math
sys.path.insert(0, '/Users/yonan/Downloads/Tugas2_SipresMobile')
import data as D
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, Polygon, FancyArrowPatch
from matplotlib.lines import Line2D
import numpy as np

OUT = '/Users/yonan/Downloads/Tugas2_SipresMobile'

COLS = [
    ['A01', 'M1', 'A02', 'A03', 'A04'],
    ['A05', 'A07', 'A06', 'A08', 'A09', 'M2'],
    ['A10', 'A11', 'A12', 'A14', 'A15', 'A13', 'A16', 'M3'],
    ['A17', 'A18', 'A21', 'A19', 'A20', 'A22'],
    ['A23', 'A24', 'A25', 'A26', 'M4'],
    ['A27', 'A28', 'A29', 'A30', 'A31', 'M5'],
    ['A32', 'A33', 'M6', 'A34', 'A35', 'A36'],
    ['M7'],
]
SHORT = {
 'A01':'Charter & kickoff','A02':'Baseline terpadu','A03':'Monitoring & laporan','A04':'Perubahan & penutupan',
 'A05':'SRS & elisitasi','A06':'UX/UI & prototipe','A07':'Arsitektur & data','A08':'Aturan geofence','A09':'DPIA & privasi',
 'A10':'Infrastruktur & CI/CD','A11':'SSO & device binding','A12':'Sesi & geofence','A13':'QR & mock location',
 'A14':'Integrasi SIAKAD','A15':'API rekap & ekspor','A16':'RBAC & audit log','A17':'Setup Android','A18':'Login & profil Android',
 'A19':'Jadwal & riwayat','A20':'Check-in GPS & QR','A21':'Izin & unggah surat','A22':'Hardening & release',
 'A23':'Setup dashboard web','A24':'Dashboard dosen','A25':'Dashboard admin','A26':'Laporan real-time','A27':'Test plan & test case',
 'A28':'Uji fungsional & regresi','A29':'Uji lapangan GPS','A30':'UAT','A31':'Uji keamanan','A32':'Deployment & cut-over',
 'A33':'Pelatihan dosen/admin','A34':'Sosialisasi mahasiswa','A35':'Pilot dua fakultas','A36':'Serah terima & penutupan',
 'M1':'Charter disetujui','M2':'Baseline & desain','M3':'Backend siap staging','M4':'Feature complete',
 'M5':'UAT & keamanan lolos','M6':'Go-live pilot','M7':'Serah terima proyek',
}

def pos():
    P = {}
    for ci, col in enumerate(COLS):
        for ri, nid in enumerate(col):
            P[nid] = (ci * 1.38, -ri * 0.86)
    return P

def is_driving(p, s, t, lag):
    if t == 'FS':
        return abs(D.ES[s] - (D.EF[p] + lag)) < 1e-9
    if t == 'SS':
        return abs(D.ES[s] - (D.ES[p] + lag)) < 1e-9
    if t == 'FF':
        return abs(D.EF[s] - (D.EF[p] + lag)) < 1e-9
    return abs(D.EF[s] - (D.ES[p] + lag)) < 1e-9

def draw_network(path, only_critical=False):
    import textwrap
    P = pos()
    nodes = [n for n in D.NODES if (not only_critical or abs(D.TF.get(n, 0)) < 1e-9)]
    fig, ax = plt.subplots(figsize=(23.5, 13.4) if not only_critical else (22, 12))
    ax.set_xlim(-0.72, 10.42)
    ax.set_ylim(-7.0, 0.95)
    ax.axis('off')
    boxpatches = {}
    for ci, col in enumerate(COLS):
        if col[0].startswith('M') and len(col) == 1:
            ph = 'Akhir proyek'
        else:
            wbs = D.WBS[col[0]]
            ph = 'Fase ' + wbs[:3] + '\n' + '\n'.join(textwrap.wrap(D.PHASE[wbs[:3]], 20))
        ax.text(ci * 1.38, 0.58, ph, ha='center', va='center', fontsize=8.8, fontweight='bold',
                color='#17365D', linespacing=1.05)
    for nid in nodes:
        x, y = P[nid]
        crit = abs(D.TF[nid]) < 1e-9
        edge = '#C00000' if crit else '#7F8FA6'
        fill = '#FDECEC' if crit and nid in D.AH else ('#FFF3D6' if nid in D.MH and crit else ('#FFF7E6' if nid in D.MH else '#F5F8FC'))
        if nid in D.MH:
            w, h = 0.78, 0.58
            pts = [(x, y + h/2), (x + w/2, y), (x, y - h/2), (x - w/2, y)]
            patch = Polygon(pts, closed=True, facecolor=fill, edgecolor='#C00000' if crit else '#B7791F', linewidth=2.0 if crit else 1.7, zorder=3)
            ax.add_patch(patch)
            boxpatches[nid] = patch
            fs = 8.2
            ax.text(x, y + 0.10, nid, ha='center', va='center', fontsize=fs + 1, fontweight='bold', color='#7A4B00', zorder=5)
            dt = D.MH[nid][4]
            ax.text(x, y - 0.12, dt.strftime('%d/%m'), ha='center', va='center', fontsize=fs - 0.5, color='#4A3200', zorder=5)
        else:
            w, h = 1.02, 0.62
            patch = FancyBboxPatch((x - w/2, y - h/2), w, h, boxstyle='round,pad=0.015,rounding_size=0.06',
                                   facecolor=fill, edgecolor=edge, linewidth=1.9 if crit else 1.1, zorder=3)
            ax.add_patch(patch)
            boxpatches[nid] = patch
            ax.text(x, y + 0.16, f"{nid} · {D.WBS[nid]}", ha='center', va='center', fontsize=8.3, fontweight='bold',
                    color='#8B0000' if crit else '#17365D', zorder=5)
            ax.text(x, y + 0.02, SHORT[nid], ha='center', va='center', fontsize=6.3, color='#222222', zorder=5)
            ax.text(x, y - 0.17, f"ES{D.ES[nid]} EF{D.EF[nid]} | TF{D.TF[nid]:g}", ha='center', va='center', fontsize=6.0,
                    color='#444444', zorder=5)
    for p, s, t, lag, nat in D.DEPS:
        if p not in nodes or s not in nodes:
            continue
        drv = is_driving(p, s, t, lag)
        crit_edge = drv and abs(D.TF[p]) < 1e-9 and abs(D.TF[s]) < 1e-9
        if only_critical and not crit_edge:
            continue
        rad = 0.10 if abs(P[s][1] - P[p][1]) > 0.5 else 0.0
        if P[s][0] < P[p][0]:
            rad = -0.35
        arr = FancyArrowPatch(P[p], P[s], patchA=boxpatches[p], patchB=boxpatches[s],
                              arrowstyle='-|>', mutation_scale=8 if crit_edge else 6,
                              linewidth=1.35 if crit_edge else 0.6,
                              color='#C00000' if crit_edge else '#AAB4C0',
                              connectionstyle=f'arc3,rad={rad}', shrinkA=0, shrinkB=0,
                              zorder=2 if not crit_edge else 2.5, alpha=0.95 if crit_edge else 0.62)
        ax.add_patch(arr)
        if (t != 'FS' or lag != 0) and not only_critical:
            mx = (P[p][0] + P[s][0]) / 2
            my = (P[p][1] + P[s][1]) / 2
            lbl = f"{t}" + (f"+{lag}" if lag else "")
            ax.text(mx, my + (0.08 if rad >= 0 else -0.08), lbl, fontsize=5.4, ha='center', va='center',
                    color='#6B2C00' if crit_edge else '#555555',
                    bbox=dict(boxstyle='round,pad=0.12', fc='white', ec='none', alpha=0.82), zorder=4)
    h1 = Line2D([0], [0], color='#C00000', lw=2, label='Jalur kritis (TF = 0, dependensi penggerak)')
    h2 = Line2D([0], [0], color='#AAB4C0', lw=1, label='Dependensi lain')
    h3 = Line2D([0], [0], marker='D', color='w', markerfacecolor='#FFF7E6', markeredgecolor='#B7791F', markersize=10, label='Milestone')
    h4 = Line2D([0], [0], color='none', label='Garis tanpa label = FS+0; label lain = SS/FF/SF atau lag')
    ax.legend(handles=[h1, h2, h3, h4], loc='lower center', bbox_to_anchor=(0.5, -0.03), ncol=4, frameon=False, fontsize=9)
    title = 'Diagram Jaringan PDM SipresMobile — seluruh aktivitas' if not only_critical else 'Sub-jaringan Jalur Kritis SipresMobile (23 aktivitas + M2, M5, M7)'
    ax.set_title(title, fontsize=15, fontweight='bold', color='#17365D', pad=10)
    fig.tight_layout()
    fig.savefig(path, dpi=200, bbox_inches='tight', facecolor='white')
    plt.close(fig)

def draw_hist():
    before = D.before_loads()
    after = D.weekly_loads()
    weeks = list(range(1, 18))
    labels = [f"W{w}" for w in weeks]
    for tag, load, capcolor in [('before', before, '#C00000'), ('after', after, '#2E7D32')]:
        fig, axes = plt.subplots(5, 1, figsize=(12, 12.5), sharex=True)
        for ax, r in zip(axes, D.RES):
            vals = [load[r][w] for w in weeks]
            colors = ['#C00000' if v > D.CAP[r] + 1e-6 else '#2F6FD6' for v in vals]
            ax.bar(weeks, vals, color=colors, width=0.72, edgecolor='white')
            ax.axhline(D.CAP[r], color=capcolor, linestyle='--', linewidth=1.6)
            ax.text(0.55, D.CAP[r] + 1.2, f"kapasitas {D.CAP[r]:g} jam/pekan", color=capcolor, va='bottom', ha='left', fontsize=8)
            ax.set_ylabel(D.RES_NAME[r], rotation=0, ha='right', va='center', fontsize=8.5, labelpad=12)
            ax.set_ylim(0, 70)
            ax.set_yticks([0, 20, 40, 60])
            ax.grid(axis='y', alpha=0.25)
            ax.set_axisbelow(True)
            mx = max(vals)
            ax.text(0.995, 0.90, f"puncak {mx:.1f} jam/pekan", transform=ax.transAxes, ha='right', va='top', fontsize=8,
                    color='#C00000' if mx > D.CAP[r] + 1e-6 else '#2E7D32', fontweight='bold')
        axes[0].set_title('Resource Histogram Sebelum Leveling (rencana awal, PIC Tugas 1)' if tag == 'before'
                          else 'Resource Histogram Sesudah Leveling (schedule baseline)', fontsize=14, fontweight='bold', color='#17365D')
        axes[-1].set_xticks(weeks)
        axes[-1].set_xticklabels(labels)
        axes[-1].set_xlabel('Pekan proyek (2027)')
        fig.tight_layout(rect=[0.10, 0, 0.92, 1])
        fig.savefig(f'{OUT}/hist_{tag}.png', dpi=180, bbox_inches='tight', facecolor='white')
        plt.close(fig)

def draw_scurve():
    weeks = list(range(1, 17))
    weekly = [D.WEEKLY_BASE[w] / 1e6 for w in weeks]
    cum, c = [], 0.0
    for v in D.WEEKLY_BASE.values():
        c += v
        cum.append(c / 1e6)
    cum = cum[:16]
    fig, ax = plt.subplots(figsize=(12, 5.6))
    ax.bar(weeks, weekly, color='#8EA9C1', edgecolor='white', width=0.68, label='Biaya baseline per pekan (juta Rp)', zorder=2)
    ax.set_xlabel('Pekan proyek (2027)', fontsize=10)
    ax.set_ylabel('Biaya per pekan (juta Rp)', fontsize=10)
    ax.set_xticks(weeks)
    ax.set_xticklabels([f'W{w}' for w in weeks], fontsize=8.5)
    ax.grid(axis='y', alpha=0.25)
    ax.set_axisbelow(True)
    ax.set_ylim(0, 5.4)
    ax2 = ax.twinx()
    ax2.plot(weeks, cum, color='#C00000', marker='o', markersize=4.5, linewidth=2.4, label='Kumulatif baseline (juta Rp)', zorder=6)
    ax2.set_ylabel('Kumulatif (juta Rp)', fontsize=10)
    ax2.set_ylim(0, 32)
    for w in [3, 8, 12, 13, 16]:
        ax2.annotate(f'{cum[w-1]:.2f}', (w, cum[w-1]), textcoords='offset points',
                     xytext=(0, 9 if w not in (12, 13) else 10), ha='center', fontsize=7.6, color='#8B0000', fontweight='bold',
                     bbox=dict(boxstyle='round,pad=0.12', fc='white', ec='none', alpha=0.85), zorder=7)
    ax2.axhline(24.5, color='#555555', linestyle=':', linewidth=1.2)
    ax2.axhline(24.44, color='#2E7D32', linestyle='--', linewidth=1.2)
    ax2.text(6.2, 27.0, 'Garis titik: anggaran Charter Rp24,50 juta  ·  garis putus-putus: cost baseline Rp24,44 juta  ·  selisih Rp0,06 juta = management reserve',
             fontsize=7.6, color='#444444')
    lines1, labels1 = ax.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax.legend(lines1 + lines2, labels1 + labels2, loc='upper left', frameon=False, fontsize=8.2)
    ax.set_title('Kurva S Biaya Baseline SipresMobile — Total Rp24.440.000', fontsize=13.5, fontweight='bold', color='#17365D', pad=12)
    ax2.set_zorder(ax.get_zorder() + 1)
    ax.patch.set_visible(False)
    fig.tight_layout()
    fig.savefig(f'{OUT}/scurve.png', dpi=190, bbox_inches='tight', facecolor='white')
    plt.close(fig)

def draw_gantt():
    import matplotlib.dates as mdates
    import datetime as dt
    from matplotlib.patches import Patch
    x0 = dt.date(2027, 2, 1)
    x1 = dt.date(2027, 5, 25)
    holidays = set(D.HOL)
    for part, acts, with_ms in [('1', [a[0] for a in D.ACTS[:22]], False),
                                 ('2', [a[0] for a in D.ACTS[22:]], True)]:
        rows = []
        if with_ms:
            for m in D.MILS:
                rows.append({'kind': 'M', 'id': m[0], 'name': SHORT[m[0]], 'owner': 'Milestone',
                             'date': m[4], 'crit': abs(D.TF[m[0]]) < 1e-9})
        for aid in acts:
            a = D.AH[aid]
            start = D.WD[D.ES[aid]]
            end = D.WD[D.EF[aid] - 1]
            rows.append({'kind': 'A', 'id': aid, 'name': SHORT[aid], 'owner': D.OWNER[aid],
                         'start': start, 'end': end, 'dur': D.DUR[aid], 'eff': D.EFF[aid],
                         'crit': abs(D.TF[aid]) < 1e-9})
        n = len(rows)
        fig, ax = plt.subplots(figsize=(15.5, 1.25 + n * 0.285))
        fig.subplots_adjust(left=0.365, right=0.988, top=0.915, bottom=0.11)
        # weekend and holiday shading
        d = x0
        while d <= x1:
            if d.weekday() >= 5:
                ax.axvspan(d, d + dt.timedelta(days=1), color='#E9EDF2', zorder=0)
            elif d in holidays:
                ax.axvspan(d, d + dt.timedelta(days=1), color='#F2D7D5', zorder=0.5)
            d += dt.timedelta(days=1)
        for monday in [x0 + dt.timedelta(days=7 * i) for i in range(18)]:
            if monday <= x1:
                ax.axvline(monday, color='#C9D3DE', linewidth=0.55, zorder=0.8)
        ylabels = []
        for i, r in enumerate(rows):
            y = n - 1 - i
            if r['kind'] == 'M':
                ax.scatter([r['date']], [y], marker='D', s=62, color='#B7791F' if not r['crit'] else '#C00000',
                           edgecolor='white', linewidth=0.8, zorder=5)
                ax.annotate(r['date'].strftime('%d/%m'), (r['date'], y), xytext=(7, 0), textcoords='offset points',
                            va='center', fontsize=6.6, color='#6B4A12')
                ylabels.append(f"{r['id']}   {r['name']}   ◆ {r['date'].strftime('%d %b')}")
            else:
                color = '#C00000' if r['crit'] else '#2F6FD6'
                start_dt = dt.datetime.combine(r['start'], dt.time())
                end_dt = dt.datetime.combine(r['end'] + dt.timedelta(days=1), dt.time())
                ax.barh(y, end_dt - start_dt, left=start_dt, height=0.64, color=color, alpha=0.92,
                        edgecolor='white', linewidth=0.5, zorder=3)
                ax.annotate(f"{r['dur']} hk", (end_dt, y), xytext=(4, 0), textcoords='offset points',
                            va='center', fontsize=6.2, color='#333333')
                ylabels.append(f"{r['id']}   {r['name']}   [{r['owner']}, {r['eff']:.0f} jam]")
        ax.set_yticks(range(n))
        ax.set_yticklabels(ylabels[::-1], fontsize=6.8)
        ax.set_xlim(x0, x1)
        ax.set_ylim(-0.65, n - 0.35)
        ax.xaxis.set_major_locator(mdates.WeekdayLocator(byweekday=mdates.MO))
        ax.xaxis.set_major_formatter(mdates.DateFormatter('%d %b'))
        ax.xaxis.set_minor_locator(mdates.DayLocator(interval=1))
        ax.tick_params(axis='x', labelsize=7.5)
        ax.tick_params(axis='y', length=0)
        ax.grid(False)
        for sp in ['top', 'right', 'left']:
            ax.spines[sp].set_visible(False)
        title = 'Gantt Chart Schedule Baseline — Fase 1.1–1.4 (A01–A22)' if part == '1' else 'Gantt Chart Schedule Baseline — Fase 1.5–1.7 (A23–A36) dan Milestone M1–M7'
        ax.set_title(title, fontsize=12.5, fontweight='bold', color='#17365D', loc='left', pad=12)
        legend = [Patch(facecolor='#C00000', label='Kritis (TF = 0)'),
                  Patch(facecolor='#2F6FD6', label='Tidak kritis'),
                  Line2D([0], [0], marker='D', color='w', markerfacecolor='#B7791F', markersize=8, label='Milestone'),
                  Patch(facecolor='#F2D7D5', label='Hari libur nasional'),
                  Patch(facecolor='#E9EDF2', label='Sabtu/Minggu')]
        ax.legend(handles=legend, loc='lower center', bbox_to_anchor=(0.5, -0.135), ncol=5, frameon=False, fontsize=7.5)
        fig.savefig(f'{OUT}/gantt_{part}.png', dpi=210, bbox_inches='tight', facecolor='white')
        plt.close(fig)

if __name__ == '__main__':
    draw_network(f'{OUT}/network_full.png', only_critical=False)
    draw_network(f'{OUT}/network_critical.png', only_critical=True)
    draw_hist()
    draw_scurve()
    draw_gantt()
    print('figures done')
