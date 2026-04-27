import pandas as pd
import seaborn as sns
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import os
import openpyxl

BASE_DIR  = os.path.dirname(os.path.abspath(__file__))
GRAPH_DIR = os.path.join(BASE_DIR, "static", "graphs")
os.makedirs(GRAPH_DIR, exist_ok=True)

def graph_path(name, sfx=""):
    base, ext = os.path.splitext(name)
    return os.path.join(GRAPH_DIR, f"{base}{sfx}{ext}")


def _safe_int(val):
    if val is None:
        return None
    s = str(val).strip()
    clean = s.rstrip("EFABCDOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz").strip()
    try:
        return int(clean)
    except (ValueError, TypeError):
        return None


def _parse_complex_excel(filepath):
    """
    Parse the university result sheet (4-row-per-student format).
    Returns:
      students      : list of dicts  {seat_no, name, total, sgpi, result, <subj>: marks, grades: {<subj>: grade}}
      subject_map   : {subject_name: col_index}
      max_marks     : {subject_name: max_possible_marks}
    """
    wb = openpyxl.load_workbook(filepath, data_only=True)

    target_sheet = None
    for shname in wb.sheetnames:
        ws = wb[shname]
        for row in ws.iter_rows(max_row=20, values_only=True):
            if row[1] == 'MarksO':
                target_sheet = ws
                break
        if target_sheet:
            break

    if target_sheet is None:
        return None, {}, {}

    ws       = target_sheet
    all_rows = list(ws.iter_rows(values_only=True))

    # ── Locate header rows ─────────────────────────────────────────
    subj_name_row_idx = None
    component_row_idx = None
    maxm_row_idx      = None

    for i, row in enumerate(all_rows):
        if any(isinstance(c, str) and 'Seat No' in str(c) for c in row):
            component_row_idx = i
            subj_name_row_idx = i - 1
            maxm_row_idx      = i + 1
            break

    if subj_name_row_idx is None:
        return None, {}, {}

    row6 = all_rows[subj_name_row_idx]
    row7 = all_rows[component_row_idx]
    row8 = all_rows[maxm_row_idx]

    # ── Build subject → TOT/TW column index ───────────────────────
    subject_map  = {}
    max_marks    = {}
    current_subj = None

    for i, (r6, r7, r8) in enumerate(zip(row6, row7, row8)):
        if r6 and str(r6).strip():
            current_subj = str(r6).strip()
        if current_subj and r7 in ('TOT', 'TW') and current_subj not in subject_map:
            subject_map[current_subj] = i
            try:
                max_marks[current_subj] = int(r8) if r8 is not None else 100
            except (ValueError, TypeError):
                max_marks[current_subj] = 100

    # ── Detect TOTAL, SGPI, RESULT columns ────────────────────────
    total_col  = None
    sgpi_col   = None
    result_col = None

    course_row_idx = subj_name_row_idx - 1
    if course_row_idx >= 0:
        course_row = all_rows[course_row_idx]
        for i, val in enumerate(course_row):
            if val is None:
                continue
            sv = str(val).strip().upper()
            if 'TOTAL' in sv and total_col is None:
                total_col = i
            elif 'SGPI' in sv and sgpi_col is None:
                sgpi_col = i
            elif 'RESULT' in sv and result_col is None:
                result_col = i

    if total_col is None:
        for i in range(len(row8) - 1, -1, -1):
            if isinstance(row8[i], (int, float)):
                total_col = i
                break

    # ── Parse student data blocks ──────────────────────────────────
    data_start = maxm_row_idx + 1
    students   = []

    for i in range(data_start, len(all_rows)):
        row = all_rows[i]
        if row[1] != 'MarksO':
            continue
        if not isinstance(row[0], (int, float)):
            continue

        marks_row = row
        grade_row = all_rows[i + 1] if i + 1 < len(all_rows) else [None] * len(row)

        seat_no    = int(marks_row[0])
        raw_name   = str(grade_row[0]).strip() if grade_row[0] else ''
        clean_name = raw_name.lstrip('/').strip()
        if not clean_name:
            continue

        total = None
        if total_col is not None:
            total = _safe_int(marks_row[total_col])

        sgpi = None
        if sgpi_col is not None:
            try:
                sgpi = float(marks_row[sgpi_col])
            except (ValueError, TypeError):
                sgpi = None

        result = 'F'
        if result_col is not None and marks_row[result_col] is not None:
            result = str(marks_row[result_col]).strip()

        student = {
            'seat_no': seat_no,
            'name':    clean_name,
            'total':   total,
            'sgpi':    sgpi,
            'result':  result,
            'grades':  {},   # subject -> grade letter from Grade row
        }

        for subj, col in subject_map.items():
            # Marks from MarksO row
            student[subj] = _safe_int(marks_row[col])
            # Grade letter from Grade row (same column index)
            g = grade_row[col]
            student['grades'][subj] = str(g).strip() if g and str(g).strip() not in ('None','') else None

        students.append(student)

    return students, subject_map, max_marks


def _parse_simple_excel(filepath):
    if filepath.endswith(".csv"):
        data = pd.read_csv(filepath)
    else:
        data = pd.read_excel(filepath)
    original_count = len(data)
    data.dropna(inplace=True)
    return data, original_count - len(data)


def _is_complex_format(filepath):
    if not (filepath.endswith(".xlsx") or filepath.endswith(".xls")):
        return False
    try:
        wb = openpyxl.load_workbook(filepath, data_only=True, read_only=True)
        for shname in wb.sheetnames:
            ws = wb[shname]
            for row in ws.iter_rows(max_row=15, values_only=True):
                if row[1] == 'MarksO':
                    return True
    except Exception:
        pass
    return False


def generate_graphs(filepath, suffix=""):
    if _is_complex_format(filepath):
        return _generate_from_complex(filepath, suffix)
    else:
        return _generate_from_simple(filepath, suffix)


# ══════════════════════════════════════════════════════════════════
#  SUBJECT-WISE RESULT ANALYSIS  (NEW FEATURE)
#  Returns list of dicts, one per subject:
#  {
#    subject, appear, pass, fail, pass_pct,
#    grade_dist: {O:n, A:n, B:n, C:n, D:n, E:n, P:n, F:n}
#  }
# ══════════════════════════════════════════════════════════════════
GRADE_ORDER = ['O', 'A', 'B', 'C', 'D', 'E', 'P', 'F']

def _compute_subject_analysis(students, subject_cols):
    result = []
    for subj in subject_cols:
        dist      = {g: 0 for g in GRADE_ORDER}
        appear    = 0
        pass_cnt  = 0
        fail_cnt  = 0

        for s in students:
            g = s.get('grades', {}).get(subj) if isinstance(s.get('grades'), dict) else None
            if g and g in GRADE_ORDER:
                dist[g] += 1
                appear  += 1
                if g == 'F':
                    fail_cnt += 1
                else:
                    pass_cnt += 1

        # Remove zero-count grades for cleanliness but keep order
        grade_dist = {g: dist[g] for g in GRADE_ORDER if dist[g] > 0}

        result.append({
            'subject':    subj,
            'appear':     appear,
            'pass':       pass_cnt,
            'fail':       fail_cnt,
            'pass_pct':   round(pass_cnt / appear * 100, 1) if appear else 0,
            'grade_dist': grade_dist,
        })
    return result


def _generate_from_complex(filepath, suffix=""):
    students, subject_map, max_marks_map = _parse_complex_excel(filepath)

    if not students:
        return _empty_stats(suffix)

    total_students = len(students)
    totals_list    = [s['total'] for s in students if s['total'] is not None]
    sgpi_list      = [s['sgpi']  for s in students if s['sgpi']  is not None]
    results_list   = [s['result'] for s in students]

    avg_score  = round(sum(totals_list) / len(totals_list), 2) if totals_list else None
    top_score  = max(totals_list)                               if totals_list else None
    pass_count = sum(1 for r in results_list if r == 'P')
    pass_rate  = round(pass_count / total_students * 100, 1)    if total_students else None
    avg_sgpi   = round(sum(sgpi_list) / len(sgpi_list), 2)      if sgpi_list else None

    result_counts   = {}
    for r in results_list:
        result_counts[r] = result_counts.get(r, 0) + 1

    sorted_students = sorted(students, key=lambda s: s['total'] or 0, reverse=True)
    top5 = [[s['name'], s['total']] for s in sorted_students[:5] if s['total']]

    at_risk_list = []
    for s in students:
        is_fail  = s['result'] not in ('P',)
        low_sgpi = s['sgpi'] is not None and s['sgpi'] < 6.0
        if is_fail or low_sgpi:
            if is_fail and low_sgpi:
                severity, reason = 'critical', 'Failed & Low SGPI'
            elif is_fail:
                severity, reason = 'danger', f"Result: {s['result']}"
            else:
                severity, reason = 'warning', f"Low SGPI ({s['sgpi']})"
            at_risk_list.append({
                'name':       s['name'],
                'total':      s['total'] if s['total'] is not None else 'N/A',
                'attendance': s['sgpi']  if s['sgpi']  is not None else 'N/A',
                'reason':     reason,
                'severity':   severity,
            })

    sev_order = {'critical': 0, 'danger': 1, 'warning': 2}
    at_risk_list.sort(key=lambda x: sev_order[x['severity']])

    subj_names = list(subject_map.keys())

    subject_toppers = []
    for subj in subj_names:
        vals = [(s['name'], s[subj]) for s in students if s.get(subj) is not None]
        if not vals:
            continue
        vals_sorted  = sorted(vals, key=lambda x: x[1], reverse=True)
        topper_name, topper_marks = vals_sorted[0]
        lowest_name, lowest_marks = vals_sorted[-1]
        class_avg = round(sum(v for _, v in vals) / len(vals), 1)
        subject_toppers.append({
            'subject':      subj,
            'topper_name':  topper_name,
            'topper_marks': topper_marks,
            'class_avg':    class_avg,
            'lowest_name':  lowest_name,
            'lowest_marks': lowest_marks,
            'max_possible': max_marks_map.get(subj, 100),
        })

    # ── NEW: Subject-wise result analysis ──────────────────────────
    subject_analysis = _compute_subject_analysis(students, subj_names)

    stats = {
        'total_students':   total_students,
        'rows_removed':     0,
        'avg_score':        avg_score,
        'top_score':        top_score,
        'pass_rate':        pass_rate,
        'avg_attendance':   avg_sgpi,
        'avg_sgpi':         avg_sgpi,
        'grade_counts':     result_counts,
        'top5':             top5,
        'subjects':         subj_names,
        'at_risk':          at_risk_list,
        'at_risk_count':    len(at_risk_list),
        'subject_toppers':  subject_toppers,
        'subject_analysis': subject_analysis,   # NEW
        'suffix':           suffix,
        'format':           'complex',
        'max_total':        775,
    }

    _draw_graphs(students, subj_names, at_risk_list, subject_toppers,
                 subject_analysis, max_marks_map, suffix, fmt='complex')
    return stats


def _generate_from_simple(filepath, suffix=""):
    data, rows_removed = _parse_simple_excel(filepath)

    exclude      = {'Total', 'Attendance (%)', 'Name', 'Grade', 'Roll No', 'Roll', 'Rank'}
    num_cols     = [c for c in data.select_dtypes(include='number').columns if c not in exclude]
    subject_cols = [c for c in num_cols if any(x in c.lower() for x in ['subject', 'sub', 'marks'])]
    if not subject_cols:
        subject_cols = num_cols[:3]

    if 'Total' not in data.columns and subject_cols:
        data['Total'] = data[subject_cols].sum(axis=1)

    total_students = len(data)
    avg_score      = round(data['Total'].mean(), 2)             if 'Total' in data else None
    top_score      = int(data['Total'].max())                   if 'Total' in data else None
    pass_rate      = round((data['Total'] >= 40).mean()*100, 1) if 'Total' in data else None
    avg_attendance = round(data['Attendance (%)'].mean(), 1)    if 'Attendance (%)' in data else None
    grade_counts   = data['Grade'].value_counts().to_dict()     if 'Grade' in data else {}

    top5 = []
    if 'Total' in data and 'Name' in data:
        top5 = data.sort_values('Total', ascending=False).head(5)[['Name','Total']].values.tolist()

    at_risk_list = []
    for _, row in data.iterrows():
        low_marks  = row.get('Total', 100) < 40
        low_attend = row.get('Attendance (%)', 100) < 75
        if low_marks or low_attend:
            severity = 'critical' if (low_marks and low_attend) else ('danger' if low_marks else 'warning')
            reason   = ('Low Marks & Attendance' if (low_marks and low_attend)
                        else 'Low Marks' if low_marks else 'Low Attendance')
            at_risk_list.append({
                'name':       str(row.get('Name', 'Unknown')),
                'total':      int(row.get('Total', 0)),
                'attendance': float(row.get('Attendance (%)', 0)),
                'reason':     reason,
                'severity':   severity,
            })

    subject_toppers = []
    if 'Name' in data.columns:
        for sub in subject_cols:
            if sub not in data.columns:
                continue
            top_idx = data[sub].idxmax()
            low_idx = data[sub].idxmin()
            subject_toppers.append({
                'subject':      sub,
                'topper_name':  str(data.loc[top_idx, 'Name']),
                'topper_marks': int(data.loc[top_idx, sub]),
                'class_avg':    round(float(data[sub].mean()), 1),
                'lowest_name':  str(data.loc[low_idx, 'Name']),
                'lowest_marks': int(data.loc[low_idx, sub]),
                'max_possible': 100,
            })

    # Simple format: compute pass/fail per subject based on marks >= 40
    subject_analysis = []
    for sub in subject_cols:
        if sub not in data.columns:
            continue
        appear   = len(data[sub].dropna())
        pass_cnt = int((data[sub] >= 40).sum())
        fail_cnt = appear - pass_cnt
        subject_analysis.append({
            'subject':    sub,
            'appear':     appear,
            'pass':       pass_cnt,
            'fail':       fail_cnt,
            'pass_pct':   round(pass_cnt / appear * 100, 1) if appear else 0,
            'grade_dist': {},   # no grade letters in simple format
        })

    stats = {
        'total_students':   total_students,
        'rows_removed':     rows_removed,
        'avg_score':        avg_score,
        'top_score':        top_score,
        'pass_rate':        pass_rate,
        'avg_attendance':   avg_attendance,
        'avg_sgpi':         None,
        'grade_counts':     grade_counts,
        'top5':             top5,
        'subjects':         subject_cols,
        'at_risk':          at_risk_list,
        'at_risk_count':    len(at_risk_list),
        'subject_toppers':  subject_toppers,
        'subject_analysis': subject_analysis,   # NEW
        'suffix':           suffix,
        'format':           'simple',
        'max_total':        None,
    }

    students = []
    for _, row in data.iterrows():
        s = {'name': str(row.get('Name','')), 'total': row.get('Total'),
             'result': 'P' if row.get('Total',0) >= 40 else 'F', 'grades': {}}
        for sub in subject_cols:
            s[sub] = row.get(sub)
        students.append(s)

    max_marks_map = {sub: 100 for sub in subject_cols}
    _draw_graphs(students, subject_cols, at_risk_list, subject_toppers,
                 subject_analysis, max_marks_map, suffix, fmt='simple')
    return stats


def _empty_stats(suffix):
    return {
        'total_students': 0, 'rows_removed': 0, 'avg_score': None,
        'top_score': None, 'pass_rate': None, 'avg_attendance': None,
        'avg_sgpi': None, 'grade_counts': {}, 'top5': [], 'subjects': [],
        'at_risk': [], 'at_risk_count': 0, 'subject_toppers': [],
        'subject_analysis': [], 'suffix': suffix, 'format': 'complex', 'max_total': None,
    }


# ══════════════════════════════════════════════════════════════════
#  GRAPH DRAWING
# ══════════════════════════════════════════════════════════════════

def _draw_graphs(students, subject_cols, at_risk_list, subject_toppers,
                 subject_analysis, max_marks_map, suffix, fmt):

    BG      = '#0d1117'
    CARD    = '#161b22'
    ACCENT  = '#58a6ff'
    ACCENT2 = '#f78166'
    TEXT    = '#e6edf3'
    GRID    = '#21262d'

    plt.rcParams.update({
        'figure.facecolor': BG, 'axes.facecolor': CARD,
        'axes.edgecolor':   GRID, 'axes.labelcolor': TEXT,
        'axes.titlecolor':  TEXT, 'xtick.color':     TEXT,
        'ytick.color':      TEXT, 'text.color':       TEXT,
        'grid.color':       GRID, 'grid.linewidth':   0.8,
    })

    # ── Graph 2: Subject Averages ──────────────────────────────────
    if subject_cols:
        avgs = {}
        for sub in subject_cols:
            vals = [s[sub] for s in students if s.get(sub) is not None]
            if vals:
                avgs[sub] = round(sum(vals)/len(vals), 1)
        if avgs:
            short_labels = [s[:14]+'…' if len(s)>15 else s for s in avgs.keys()]
            fig_w = max(8, len(avgs)*1.2)
            fig, ax = plt.subplots(figsize=(fig_w, 5))
            colors = sns.color_palette('cool', len(avgs))
            bars   = ax.bar(short_labels, list(avgs.values()), color=colors, edgecolor=BG, linewidth=0.8, width=0.6)
            for bar, val in zip(bars, avgs.values()):
                ax.text(bar.get_x()+bar.get_width()/2, bar.get_height()+0.3,
                        f'{val:.1f}', ha='center', va='bottom', fontsize=8, color=TEXT)
            ax.set_title('Average Marks Per Subject', fontsize=14, fontweight='bold', pad=15)
            ax.set_ylabel('Average Marks')
            ax.grid(axis='y', alpha=0.3)
            ax.set_ylim(0, max(avgs.values())*1.18)
            plt.xticks(rotation=25, ha='right', fontsize=8)
            fig.tight_layout(pad=1.5)
            fig.savefig(graph_path('graph2.png', suffix), dpi=130, bbox_inches='tight')
            plt.close(fig)

    # ── Graph 3: Result/Grade Distribution ────────────────────────
    result_counts = {}
    for s in students:
        r = s.get('result', 'F')
        result_counts[r] = result_counts.get(r, 0) + 1

    if result_counts:
        labels  = list(result_counts.keys())
        counts  = list(result_counts.values())
        palette = {'P': '#34d399', 'F': '#f87171', 'Ab': '#fbbf24'}
        colors  = [palette.get(l, ACCENT) for l in labels]
        fig, ax = plt.subplots(figsize=(max(5, len(labels)*1.2), 5))
        bars = ax.bar(labels, counts, color=colors, edgecolor=BG, linewidth=0.8, width=0.5)
        for bar, val in zip(bars, counts):
            ax.text(bar.get_x()+bar.get_width()/2, bar.get_height()+0.2,
                    str(val), ha='center', va='bottom', fontsize=10, fontweight='bold', color=TEXT)
        ax.set_title('Result Distribution', fontsize=14, fontweight='bold', pad=15)
        ax.set_xlabel('Result'); ax.set_ylabel('Number of Students')
        ax.grid(axis='y', alpha=0.3)
        fig.tight_layout(pad=1.5)
        fig.savefig(graph_path('graph3.png', suffix), dpi=130, bbox_inches='tight')
        plt.close(fig)

    # ── Graph 6: Top 10 Students ───────────────────────────────────
    sorted_stu = sorted([s for s in students if s.get('total')],
                        key=lambda s: s['total'], reverse=True)[:10]
    if sorted_stu:
        n     = len(sorted_stu)
        fig_h = max(5, n*0.55+1.5)
        fig, ax = plt.subplots(figsize=(10, fig_h))
        colors  = sns.color_palette('cool', n)
        names   = [s['name'][:22]+'…' if len(s['name'])>22 else s['name'] for s in sorted_stu]
        totals  = [s['total'] for s in sorted_stu]
        x_max   = max(totals)*1.18
        bars = ax.barh(names, totals, color=list(reversed(colors)), edgecolor=BG, linewidth=0.5, height=0.6)
        for bar, val in zip(bars, totals):
            ax.text(min(bar.get_width()+2, x_max*0.97),
                    bar.get_y()+bar.get_height()/2, f'{val}', va='center', fontsize=9, color=TEXT)
        ax.set_title('Top 10 Students by Total Marks', fontsize=14, fontweight='bold', pad=15)
        ax.set_xlabel('Total Marks')
        ax.invert_yaxis(); ax.grid(axis='x', alpha=0.3)
        ax.set_xlim(0, x_max); ax.tick_params(axis='y', labelsize=9)
        fig.tight_layout(pad=1.5)
        fig.savefig(graph_path('graph6.png', suffix), dpi=130, bbox_inches='tight')
        plt.close(fig)

    # ── Graph 7: At-Risk Students ──────────────────────────────────
    risk_sample = at_risk_list[:15]
    n_risk = len(risk_sample)
    fig_h  = max(4, n_risk*0.6+1.5)
    fig, ax = plt.subplots(figsize=(10, fig_h))

    if risk_sample:
        short_names = [s['name'][:20]+'…' if len(s['name'])>20 else s['name'] for s in risk_sample]
        totals      = [s['total'] if isinstance(s['total'], int) else 0 for s in risk_sample]
        bar_colors  = ['#f87171' if s['severity']=='critical' else
                       '#fb923c' if s['severity']=='danger' else '#fbbf24' for s in risk_sample]
        x_max = max(totals+[50])*1.18
        bars  = ax.barh(short_names, totals, color=bar_colors, edgecolor=BG, linewidth=0.5, height=0.6)
        ax.axvline(x=40, color='#f87171', linestyle='--', linewidth=1.5, label='Fail threshold (40)')
        for bar, val in zip(bars, totals):
            ax.text(min(bar.get_width()+2, x_max*0.95),
                    bar.get_y()+bar.get_height()/2, f'{val}', va='center', fontsize=9, color=TEXT)
        ax.set_title('At-Risk / Failed Students — Total Marks', fontsize=14, fontweight='bold', pad=15)
        ax.set_xlabel('Total Marks')
        ax.invert_yaxis(); ax.grid(axis='x', alpha=0.3)
        ax.legend(fontsize=8, facecolor=CARD, edgecolor=GRID, labelcolor=TEXT)
        ax.set_xlim(0, x_max); ax.tick_params(axis='y', labelsize=9)
    else:
        ax.text(0.5, 0.5, 'No At-Risk Students!\nAll students passed.',
                ha='center', va='center', fontsize=14, color='#34d399',
                transform=ax.transAxes, fontweight='bold', linespacing=1.8)
        ax.set_title('At-Risk / Failed Students', fontsize=14, fontweight='bold', pad=15)
        ax.axis('off')

    fig.tight_layout(pad=1.5)
    fig.savefig(graph_path('graph7.png', suffix), dpi=130, bbox_inches='tight')
    plt.close(fig)

    # ── Graph 8: Subject Topper Comparison ────────────────────────
    n_subs  = len(subject_toppers)
    fig_w   = max(8, n_subs*1.4+2)
    fig, ax = plt.subplots(figsize=(fig_w, 6))

    if subject_toppers:
        x      = np.arange(n_subs)
        width  = 0.25
        tops   = [s['topper_marks'] for s in subject_toppers]
        avgs_v = [s['class_avg']    for s in subject_toppers]
        lows   = [s['lowest_marks'] for s in subject_toppers]
        labels = [s['subject'][:12]+'…' if len(s['subject'])>13 else s['subject'] for s in subject_toppers]

        b1 = ax.bar(x-width, tops,   width, label='Topper',        color=ACCENT,    edgecolor=BG, linewidth=0.5)
        b2 = ax.bar(x,       avgs_v, width, label='Class Average', color='#a78bfa', edgecolor=BG, linewidth=0.5)
        b3 = ax.bar(x+width, lows,   width, label='Lowest',        color=ACCENT2,   edgecolor=BG, linewidth=0.5)

        for bar in [*b1, *b2, *b3]:
            h = bar.get_height()
            ax.text(bar.get_x()+bar.get_width()/2, h+0.5, f'{h:.0f}',
                    ha='center', va='bottom', fontsize=7, color=TEXT)

        ax.set_xticks(x)
        ax.set_xticklabels(labels, fontsize=8, rotation=30 if n_subs>4 else 0,
                           ha='right' if n_subs>4 else 'center')
        ax.set_title('Subject-wise: Topper vs Average vs Lowest', fontsize=14, fontweight='bold', pad=15)
        ax.set_ylabel('Marks')
        ax.legend(fontsize=9, facecolor=CARD, edgecolor=GRID, labelcolor=TEXT)
        ax.grid(axis='y', alpha=0.3)
        ax.set_ylim(0, max(tops+[1])*1.2)
    else:
        ax.text(0.5, 0.5, 'No subject data available.',
                ha='center', va='center', fontsize=14, color=TEXT,
                transform=ax.transAxes, fontweight='bold')
        ax.axis('off')

    fig.tight_layout(pad=1.5)
    fig.savefig(graph_path('graph8.png', suffix), dpi=130, bbox_inches='tight')
    plt.close(fig)

    # ── Graph 9: Subject-wise Pass vs Fail ────────────────────────── NEW
    if subject_analysis:
        n     = len(subject_analysis)
        fig_w = max(9, n * 1.3 + 2)
        fig, ax = plt.subplots(figsize=(fig_w, 6))
        x       = np.arange(n)
        width   = 0.35
        labels  = [sa['subject'][:13]+'…' if len(sa['subject'])>14 else sa['subject']
                   for sa in subject_analysis]
        passes  = [sa['pass'] for sa in subject_analysis]
        fails   = [sa['fail'] for sa in subject_analysis]

        b1 = ax.bar(x - width/2, passes, width, label='Pass', color='#34d399', edgecolor=BG, linewidth=0.5)
        b2 = ax.bar(x + width/2, fails,  width, label='Fail', color='#f87171', edgecolor=BG, linewidth=0.5)

        for bar, val in zip(b1, passes):
            if val > 0:
                ax.text(bar.get_x()+bar.get_width()/2, bar.get_height()+0.3,
                        str(val), ha='center', va='bottom', fontsize=8, fontweight='bold', color='#34d399')
        for bar, val in zip(b2, fails):
            if val > 0:
                ax.text(bar.get_x()+bar.get_width()/2, bar.get_height()+0.3,
                        str(val), ha='center', va='bottom', fontsize=8, fontweight='bold', color='#f87171')

        # Pass % annotation on top
        for i, sa in enumerate(subject_analysis):
            ax.text(i, max(sa['pass'], sa['fail']) + max(passes+fails)*0.06,
                    f"{sa['pass_pct']}%", ha='center', va='bottom', fontsize=7,
                    color=TEXT, fontweight='bold',
                    bbox=dict(boxstyle='round,pad=0.2', facecolor=CARD, edgecolor=GRID, linewidth=0.5))

        ax.set_xticks(x)
        ax.set_xticklabels(labels, fontsize=8, rotation=30 if n>4 else 0,
                           ha='right' if n>4 else 'center')
        ax.set_title('Subject-wise Pass vs Fail', fontsize=14, fontweight='bold', pad=15)
        ax.set_ylabel('Number of Students')
        ax.legend(fontsize=9, facecolor=CARD, edgecolor=GRID, labelcolor=TEXT)
        ax.grid(axis='y', alpha=0.3)
        ax.set_ylim(0, max(passes+fails+[1]) * 1.25)
        fig.tight_layout(pad=1.5)
        fig.savefig(graph_path('graph9.png', suffix), dpi=130, bbox_inches='tight')
        plt.close(fig)

    # ── Graph 10: Subject-wise Grade Distribution (stacked) ─────── NEW
    if subject_analysis and any(sa['grade_dist'] for sa in subject_analysis):
        GRADE_COLORS = {
            'O': '#34d399',   # green
            'A': '#58a6ff',   # blue
            'B': '#a78bfa',   # purple
            'C': '#fbbf24',   # yellow
            'D': '#fb923c',   # orange
            'E': '#f97316',   # darker orange
            'P': '#94a3b8',   # gray-blue
            'F': '#f87171',   # red
        }
        grades_present = [g for g in GRADE_ORDER
                          if any(sa['grade_dist'].get(g, 0) > 0 for sa in subject_analysis)]

        n       = len(subject_analysis)
        fig_w   = max(10, n * 1.3 + 2)
        fig, ax = plt.subplots(figsize=(fig_w, 7))
        x       = np.arange(n)
        labels  = [sa['subject'][:13]+'…' if len(sa['subject'])>14 else sa['subject']
                   for sa in subject_analysis]

        bottoms = np.zeros(n)
        for grade in grades_present:
            vals = np.array([sa['grade_dist'].get(grade, 0) for sa in subject_analysis])
            bars = ax.bar(x, vals, bottom=bottoms, label=f'Grade {grade}',
                          color=GRADE_COLORS.get(grade, ACCENT), edgecolor=BG, linewidth=0.4, width=0.6)
            # Label inside segment if big enough
            for i, (bar, val) in enumerate(zip(bars, vals)):
                if val >= 2:
                    ax.text(bar.get_x()+bar.get_width()/2,
                            bottoms[i] + val/2,
                            str(val), ha='center', va='center',
                            fontsize=7, fontweight='bold', color='white')
            bottoms += vals

        ax.set_xticks(x)
        ax.set_xticklabels(labels, fontsize=8, rotation=30 if n>4 else 0,
                           ha='right' if n>4 else 'center')
        ax.set_title('Subject-wise Grade Distribution', fontsize=14, fontweight='bold', pad=15)
        ax.set_ylabel('Number of Students')
        ax.legend(fontsize=8, facecolor=CARD, edgecolor=GRID, labelcolor=TEXT,
                  loc='upper right', ncol=2)
        ax.grid(axis='y', alpha=0.3)
        ax.set_ylim(0, max(bottoms) * 1.15)
        fig.tight_layout(pad=1.5)
        fig.savefig(graph_path('graph10.png', suffix), dpi=130, bbox_inches='tight')
        plt.close(fig)
    else:
        # Save blank placeholder so HTML img tag never breaks
        fig, ax = plt.subplots(figsize=(8, 5))
        ax.text(0.5, 0.5, 'Grade distribution not available\n(requires grade-letter data in result sheet)',
                ha='center', va='center', fontsize=12, color=TEXT,
                transform=ax.transAxes, linespacing=1.8)
        ax.axis('off')
        fig.tight_layout()
        fig.savefig(graph_path('graph10.png', suffix), dpi=130, bbox_inches='tight')
        plt.close(fig)
