import csv
import re
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter


SUBJ_COLS = {
    'COI':  941,   # CI ( MGM56VEL102 )
    'DS':   965,   # DLD ( 20UCS306D ) - labeled DS in output
    'DEMP': 1005,  # PLD ( 20UCS304D ) - labeled DEMP in output
    'DMS':  1013,  # BMFA ( CSE21HSL204 ) - labeled DMS in output
    'BMFA': 1013,  # BMFA ( CSE21HSL204 )
}


ALT_SUBJ_COLS = {
    'DS':   [965, 949, 957],    # DLD, DS(CSE21PCL201), DS(20UCS305D)
    'DEMP': [1005, 1021, 1029], # PLD, DEMP(CSE21PCL202), H_AI(CSE21HNL202)
    'DMS':  [1013, 973, 981],   # BMFA, DMS(CSE21PCL203), DMS(20UCS303D)
}

CGPA_COL = 1178
GRADE_COL = 1179
STATUS_COL = 1180

OFFSETS = {'int': 0, 'ext': 1, 'tot': 2, 'grade': 3, 'cr_pt': 4, 'cr_er': 5, 'pt': 6, 'status': 7}

FACULTY = {
    'SY1': {'COI': 'Dr. Sanjay Joshi', 'DS': 'A.R.Tungar', 'DEMP': 'Dr.S.R.Joshi', 'DMS': 'Dr.S.Devangan', 'BMFA': 'Ms.Aglave'},
    'SY2': {'COI': 'Dr.Joshi(V)', 'DS': 'A.R.Tungar', 'DEMP': 'D.R.Naglot', 'DMS': 'Dr.S.Devangan', 'BMFA': 'Ms.Aglave'},
    'SY3': {'COI': 'Dr.Joshi(V)', 'DS': 'A.R.Tungar', 'DEMP': 'D.R.Naglot', 'DMS': 'Dr.S.Devangan', 'BMFA': 'Mr. Kakde'},
    'ALL': {'COI': 'Dr.Joshi(V)', 'DS': 'A.R.Tungar', 'DEMP': 'Dr.S.R.Joshi D.R.Naglot', 'DMS': 'Dr.S.Devangan', 'BMFA': 'Mr.H.Kakade   Ms.Aglave'},
}

SY1_COUNT = 65
SY2_COUNT = 62

def parse_students(file_path='Details.csv'):
    with open(file_path, 'r', encoding='utf-8') as f:
        rows = list(csv.reader(f))
    
    students = []
    for row in rows[3:]:
        sr = row[0].strip() if row else ''
        if not sr or not sr.isdigit():
            continue
        
        s = {
            'sr': int(sr),
            'roll': row[1].strip(),
            'name': row[2].strip(),
            'cgpa': row[CGPA_COL].strip() if CGPA_COL < len(row) else '',
            'grade': row[GRADE_COL].strip() if GRADE_COL < len(row) else '',
            'status': row[STATUS_COL].strip() if STATUS_COL < len(row) else '',
            'subjects': {}
        }
        
        for subj, cols_list in ALT_SUBJ_COLS.items():
            for col in cols_list:
                if col + 7 < len(row):
                    tot = row[col + OFFSETS['tot']].strip().replace('#','').strip()
                    if tot and tot != '-':
                        s['subjects'][subj] = {
                            'int': row[col + OFFSETS['int']].strip(),
                            'ext': row[col + OFFSETS['ext']].strip(),
                            'tot': tot,
                            'grade': row[col + OFFSETS['grade']].strip(),
                            'status': row[col + OFFSETS['status']].strip(),
                        }
                        break
        
        # COI and BMFA have single columns
        for subj in ['COI', 'BMFA']:
            col = SUBJ_COLS[subj]
            if col + 7 < len(row):
                tot = row[col + OFFSETS['tot']].strip().replace('#','').strip()
                if tot and tot != '-':
                    s['subjects'][subj] = {
                        'int': row[col + OFFSETS['int']].strip(),
                        'ext': row[col + OFFSETS['ext']].strip(),
                        'tot': tot,
                        'grade': row[col + OFFSETS['grade']].strip(),
                        'status': row[col + OFFSETS['status']].strip(),
                    }
        
        students.append(s)
    
    return students


def split_classes(students):
    return students[:SY1_COUNT], students[SY1_COUNT:SY1_COUNT+SY2_COUNT], students[SY1_COUNT+SY2_COUNT:]


# ===== ANALYSIS =====
def count_results(students):
    d = {'total': len(students), 'distinction': 0, 'first': 0, 'second': 0, 'passed': 0, 'atkt': 0, 'failed': 0}
    for s in students:
        st = s['status'].lower()
        try:
            cgpa = float(s['cgpa'])
        except:
            cgpa = 0
        if st == 'pass':
            d['passed'] += 1
            if cgpa > 8: d['distinction'] += 1
            elif cgpa >= 6.5: d['first'] += 1
            else: d['second'] += 1
        elif st == 'atkt': d['atkt'] += 1
        elif st == 'fail': d['failed'] += 1
    return d


def grade_distribution(students, subj):
    """Returns (passed, absent, failed, grade_counts_dict) based on external marks grading."""
    grades = {'O':0, 'A++':0, 'A+':0, 'A':0, 'B':0, 'B+':0, 'C':0, 'C+':0, 'D':0}
    passed = failed = absent = 0
    for s in students:
        if subj not in s['subjects']:
            continue
        d = s['subjects'][subj]
        g = d['grade']
        st = d['status'].lower()
        if st == 'pass':
            passed += 1
            if g in grades: grades[g] += 1
        elif st == 'fail' or g == 'F':
            failed += 1
    return passed, absent, failed, grades


def toppers(students, subj, n=3):
    """Return top n students by total marks for a subject."""
    entries = []
    for s in students:
        if subj not in s['subjects']:
            continue
        try:
            tot = int(float(s['subjects'][subj]['tot']))
        except:
            continue
        entries.append({'roll': s['roll'], 'name': s['name'], 'marks': tot, 'grade': s['subjects'][subj]['grade']})
    
    entries.sort(key=lambda x: -x['marks'])
    
    result = []
    rank = 1
    prev = None
    for i, e in enumerate(entries):
        if prev is not None and e['marks'] < prev:
            rank = i + 1
        if rank > n:
            if prev is not None and e['marks'] == prev:
                pass  # include ties at rank n
            else:
                break
        result.append({**e, 'rank': rank})
        prev = e['marks']
    return result


def class_toppers(students, n=3):
    entries = []
    for s in students:
        try:
            cgpa = float(s['cgpa'])
        except:
            continue
        entries.append({'roll': s['roll'], 'name': s['name'], 'cgpa': cgpa, 'grade': s['grade']})
    
    entries.sort(key=lambda x: -x['cgpa'])
    
    result = []
    rank = 1
    prev = None
    for i, e in enumerate(entries):
        if prev is not None and e['cgpa'] < prev:
            rank = i + 1
        if rank > n:
            if prev is not None and e['cgpa'] == prev:
                pass
            else:
                break
        result.append({**e, 'rank': rank})
        prev = e['cgpa']
    return result


# ===== EXCEL CREATION =====
BOLD = Font(bold=True)
HEADER_FONT = Font(bold=True, size=14)
SUB_FONT = Font(bold=True, size=12)
THIN = Border(left=Side('thin'), right=Side('thin'), top=Side('thin'), bottom=Side('thin'))

def set_cell(ws, row, col, val, font=None, border=None):
    c = ws.cell(row=row, column=col, value=val)
    if font: c.font = font
    if border: c.border = border
    return c


def write_result_sheet(ws, title, students, total, faculty_key):
    fac = FACULTY[faculty_key]
    r = count_results(students)
    
    # Header
    set_cell(ws, 1, 1, 'MGM University', HEADER_FONT)
    set_cell(ws, 2, 1, 'JAWAHARLAL NEHRU ENGINEERING COLLEGE, AURANGABAD', SUB_FONT)
    set_cell(ws, 3, 1, 'SUBJECTWISE RESULT ANALYSIS Academic year:2023-24 PART-1', BOLD)
    set_cell(ws, 4, 1, f'CLASS : {title}', BOLD)
    
    # Summary
    set_cell(ws, 5, 1, f'1) Total number of students in {title.split("(")[0].strip()} Class')
    set_cell(ws, 5, 5, total)
    set_cell(ws, 6, 1, '2) Total number of students appeared for examination')
    set_cell(ws, 6, 5, total)
    set_cell(ws, 7, 1, '3) Total number of students passed')
    set_cell(ws, 7, 5, r['passed'])
    set_cell(ws, 8, 1, '4) Total number of students failed >=1')
    set_cell(ws, 8, 5, r['failed'])
    set_cell(ws, 9, 1, '5) Percentage Result')
    set_cell(ws, 9, 5, round(r['passed']/total*100, 2) if total else 0)
    
    # Classification table
    headers = [('A','No of student appeared'), ('C','Distinction'), ('D','First Division'),
               ('E','Second Division'), ('F','Total Passed'), ('G','Passing %'),
               ('H','ATKT'), ('I','Failed'), ('J','Passing % With ATKT')]
    for col_letter, label in headers:
        ws[f'{col_letter}11'] = label
        ws[f'{col_letter}11'].font = BOLD
        ws[f'{col_letter}11'].border = THIN
    
    data = [('A', total), ('C', r['distinction']), ('D', r['first']),
            ('E', r['second']), ('F', r['passed']),
            ('G', round(r['passed']/total*100, 2) if total else 0),
            ('H', r['atkt']), ('I', r['failed']),
            ('J', round((r['passed']+r['atkt'])/total*100, 2) if total else 0)]
    for col_letter, val in data:
        ws[f'{col_letter}12'] = val
        ws[f'{col_letter}12'].border = THIN
    
    # Category section
    ws['A14'] = '% Result Category wise'
    ws['A14'].font = BOLD
    for i, lbl in enumerate(['Urban','Rural','Boys','Girls','Open','Reserved']):
        ws.cell(row=15, column=i+1, value=lbl)
    
    # Subject-wise table
    row = 18
    cols_h = [('A','SUB'),('B','Name of Faculty'),('C','Pass'),('D','Absent'),('E','Fail'),
              ('F','ETE(Out of 40)'),('P','RESULT'),('Q','remedial'),('R','% after rem'),('S','SIGN'),('T','Result CAYm1'),('U','Result CAYm2')]
    for c, lbl in cols_h:
        ws[f'{c}{row}'] = lbl
        ws[f'{c}{row}'].font = BOLD
        ws[f'{c}{row}'].border = THIN
    
    row += 1
    grade_labels = [('F','O'),('G','A++'),('H','A+'),('I','A'),('J','B'),('K','B+'),('L','C'),('M','C+'),('N','D')]
    for c, lbl in grade_labels:
        ws[f'{c}{row}'] = lbl
        ws[f'{c}{row}'].border = THIN
    ws[f'P{row}'] = '2023-24'
    ws[f'T{row}'] = '2022-23'
    ws[f'U{row}'] = '2021-22'
    
    row += 1
    for subj in ['COI','DS','DEMP','DMS','BMFA']:
        p, ab, f, gd = grade_distribution(students, subj)
        ws[f'A{row}'] = subj
        ws[f'B{row}'] = fac.get(subj, '')
        ws[f'C{row}'] = p
        ws[f'D{row}'] = ab
        ws[f'E{row}'] = f
        for col_l, g in [('F','O'),('G','A++'),('H','A+'),('I','A'),('J','B'),('K','B+'),('L','C'),('M','C+'),('N','D')]:
            ws[f'{col_l}{row}'] = gd.get(g, 0)
        ws[f'P{row}'] = 'NA'
        ws[f'T{row}'] = 'NA'
        ws[f'U{row}'] = 'NA'
        for c in range(1, 22):
            ws.cell(row=row, column=c).border = THIN
        row += 1
    
    # Subjectwise Toppers
    row += 1
    ws[f'A{row}'] = 'Subjectwise Toppers'
    ws[f'A{row}'].font = BOLD
    row += 2
    
    # --- COI & BMFA side by side ---
    ws[f'A{row}'] = 'Constitution Of India (MGM56VEL102)'
    ws[f'J{row}'] = 'Business Management & Financial Accounting (  CSE21HSL204)'
    ws[f'A{row}'].font = BOLD
    ws[f'J{row}'].font = BOLD
    row += 1
    
    for c, lbl in [('A','Rank'),('B','PRN '),('C','NAME OF STUDENT'),('G','Marks'),('H','Grade'),
                   ('J','Rank'),('K','PRN NO'),('M','NAME OF STUDENT'),('R','Marks'),('S','Grade')]:
        ws[f'{c}{row}'] = lbl
        ws[f'{c}{row}'].font = BOLD
    row += 1
    
    t_coi = toppers(students, 'COI')
    t_bmfa = toppers(students, 'BMFA')
    mx = max(len(t_coi), len(t_bmfa))
    for i in range(mx):
        if i < len(t_coi):
            ws[f'A{row}'] = t_coi[i]['rank']
            ws[f'B{row}'] = t_coi[i]['roll']
            ws[f'C{row}'] = t_coi[i]['name']
            ws[f'G{row}'] = t_coi[i]['marks']
            ws[f'H{row}'] = t_coi[i]['grade']
        if i < len(t_bmfa):
            ws[f'J{row}'] = t_bmfa[i]['rank']
            ws[f'K{row}'] = t_bmfa[i]['roll']
            ws[f'M{row}'] = t_bmfa[i]['name']
            ws[f'R{row}'] = t_bmfa[i]['marks']
            ws[f'S{row}'] = t_bmfa[i]['grade']
        row += 1
    row += 1
    
    # --- DS & DEMP side by side ---
    ws[f'A{row}'] = 'Data Structure ( CSE21PCL201'
    ws[f'J{row}'] = 'Digital Electronics and Microprocessor (  CSE21PCL202)'
    ws[f'A{row}'].font = BOLD
    ws[f'J{row}'].font = BOLD
    row += 1
    
    for c, lbl in [('A','Rank'),('B','PRN NO'),('C','NAME OF STUDENT'),('G','Marks'),('H','Grade'),
                   ('J','Rank'),('K','PRN NO'),('M','NAME OF STUDENT'),('R','Marks'),('S','Grade')]:
        ws[f'{c}{row}'] = lbl
        ws[f'{c}{row}'].font = BOLD
    row += 1
    
    t_ds = toppers(students, 'DS')
    t_demp = toppers(students, 'DEMP')
    mx = max(len(t_ds), len(t_demp))
    for i in range(mx):
        if i < len(t_ds):
            ws[f'A{row}'] = t_ds[i]['rank']
            ws[f'B{row}'] = t_ds[i]['roll']
            ws[f'C{row}'] = t_ds[i]['name']
            ws[f'G{row}'] = t_ds[i]['marks']
            ws[f'H{row}'] = t_ds[i]['grade']
        if i < len(t_demp):
            ws[f'J{row}'] = t_demp[i]['rank']
            ws[f'K{row}'] = t_demp[i]['roll']
            ws[f'M{row}'] = t_demp[i]['name']
            ws[f'R{row}'] = t_demp[i]['marks']
            ws[f'S{row}'] = t_demp[i]['grade']
        row += 1
    row += 1
    
    # --- DMS & CLASS TOPPERS side by side ---
    ws[f'A{row}'] = ' Disctete Mathematics (CSE21PCL203)'
    ws[f'A{row}'].font = BOLD
    row += 1
    
    for c, lbl in [('A','Rank'),('B','PRN NO'),('C','NAME OF STUDENT'),('G','Marks'),('H','Grade')]:
        ws[f'{c}{row}'] = lbl
        ws[f'{c}{row}'].font = BOLD
    ws[f'J{row}'] = 'CLASS TOPPERS'
    ws[f'J{row}'].font = BOLD
    row += 1
    
    ws[f'J{row}'] = 'Rank'
    ws[f'K{row}'] = 'PRN'
    ws[f'M{row}'] = 'Name of Student'
    ws[f'R{row}'] = 'CGPA'
    ws[f'S{row}'] = 'Grade'
    for c in ['J','K','M','R','S']:
        ws[f'{c}{row}'].font = BOLD
    
    t_dms = toppers(students, 'DMS')
    t_class = class_toppers(students)
    
    row += 1
    mx = max(len(t_dms), len(t_class))
    for i in range(mx):
        if i < len(t_dms):
            ws[f'A{row}'] = t_dms[i]['rank']
            ws[f'B{row}'] = t_dms[i]['roll']
            ws[f'C{row}'] = t_dms[i]['name']
            ws[f'G{row}'] = t_dms[i]['marks']
            ws[f'H{row}'] = t_dms[i]['grade']
        if i < len(t_class):
            ws[f'J{row}'] = t_class[i]['rank']
            ws[f'K{row}'] = t_class[i]['roll']
            ws[f'M{row}'] = t_class[i]['name']
            ws[f'R{row}'] = t_class[i]['cgpa']
            ws[f'S{row}'] = t_class[i]['grade']
        row += 1
    
    # Footer
    row += 4
    ws[f'C{row}'] = 'PREPARED BY:  S.S.KANKAL, A.R.TUNGAR, P.M.TAYADE'
    ws[f'M{row}'] = 'HOD,CSE'
    
    return row


def write_interpretation(ws, title, students, total, faculty_key):
    fac = FACULTY[faculty_key]
    ws['A1'] = "MAHATMA GANDHI MISSION'S"
    ws['A2'] = 'Jawaharlal Nehru Engineering College'
    ws['A4'] = f'CLASS: {title} RESULT ANALYSIS (2023-24) PART 2'
    ws['A5'] = 'Computer Science Department'
    
    headers = ['Sr.no','Subject','Faculty Name','Current %Result','Analysis & interpretation(Result Details)','Corrective Measures','Sign']
    for i, h in enumerate(headers):
        c = ws.cell(row=7, column=i+1, value=h)
        c.font = BOLD
        c.border = THIN
    
    for i, subj in enumerate(['COI','DS','DMS','DEMP','BMFA']):
        row = 8 + i
        p, ab, f, gd = grade_distribution(students, subj)
        ws.cell(row=row, column=1, value=i+1).border = THIN
        ws.cell(row=row, column=2, value=subj).border = THIN
        ws.cell(row=row, column=3, value=fac.get(subj, '')).border = THIN
        pct = round(p/total, 4) if total else 0
        ws.cell(row=row, column=4, value=pct).border = THIN
        for c in range(5, 8):
            ws.cell(row=row, column=c).border = THIN


def _build_workbook(students, sy1, sy2, sy3):
    """Build the Excel workbook and return it."""
    wb = openpyxl.Workbook()

    ws = wb.active
    ws.title = 'SY123'
    write_result_sheet(ws, 'SY 1,2,AND 3 (2024-25)', students, len(students), 'ALL')

    ws1 = wb.create_sheet('SY1')
    write_result_sheet(ws1, 'SY-01 (2024-25)', sy1, len(sy1), 'SY1')

    ws2 = wb.create_sheet('SY2')
    write_result_sheet(ws2, 'SY-02 (2024-25)', sy2, len(sy2), 'SY2')

    ws3 = wb.create_sheet('SY3')
    write_result_sheet(ws3, 'SY-03(2024-25)', sy3, len(sy3), 'SY3')

    ri1 = wb.create_sheet('SY 1 Result Interpretation')
    write_interpretation(ri1, 'SY1 (2024-25)', sy1, len(sy1), 'SY1')

    ri2 = wb.create_sheet('SY 2 Result Interpretation')
    write_interpretation(ri2, 'SY2 (2024-25)', sy2, len(sy2), 'SY2')

    ri3 = wb.create_sheet('SY 3 Result Interpretation')
    write_interpretation(ri3, 'SY3 (2024-25)', sy3, len(sy3), 'SY3')

    # Sheet1 - Summary data
    s1 = wb.create_sheet('Sheet1')
    sections = [('SY1', sy1, 3), ('SY2', sy2, 10), ('SY3', sy3, 16)]
    for label, group, start_row in sections:
        for j, subj in enumerate(['COI','DS','DEMP','DMS','BMFA']):
            r = start_row + j
            if j == 0:
                s1.cell(row=r, column=2, value=label)
            s1.cell(row=r, column=3, value=subj)
            p, ab, f, gd = grade_distribution(group, subj)
            s1.cell(row=r, column=5, value=p)
            s1.cell(row=r, column=6, value=ab)
            s1.cell(row=r, column=7, value=f)
            for ci, g in enumerate(['O','A++','A+','A','B','B+','C','C+','D']):
                s1.cell(row=r, column=8+ci, value=gd.get(g, 0))

    # Sheet2 - Section summary
    s2 = wb.create_sheet('Sheet2')
    s2.cell(row=3, column=3, value='No of student appeared')
    s2.cell(row=3, column=5, value='Distinction')
    s2.cell(row=3, column=6, value='First class')
    s2.cell(row=3, column=7, value='Second class')
    s2.cell(row=3, column=8, value='Total Passed')
    s2.cell(row=3, column=9, value='Passing %')
    s2.cell(row=3, column=10, value='ATKT')
    s2.cell(row=3, column=11, value='FAILED')
    s2.cell(row=3, column=12, value='Passing % With ATKT')

    for i, (label, group) in enumerate([(None, sy1), (None, sy2), (None, sy3)]):
        ri = count_results(group)
        r = 4 + i
        s2.cell(row=r, column=3, value=ri['total'])
        s2.cell(row=r, column=5, value=ri['distinction'])
        s2.cell(row=r, column=6, value=ri['first'])
        s2.cell(row=r, column=7, value=ri['second'])
        s2.cell(row=r, column=8, value=ri['passed'])
        s2.cell(row=r, column=9, value=round(ri['passed']/ri['total']*100, 2) if ri['total'] else 0)
        s2.cell(row=r, column=10, value=ri['atkt'])
        s2.cell(row=r, column=11, value=ri['failed'])
        s2.cell(row=r, column=12, value=round((ri['passed']+ri['atkt'])/ri['total']*100, 2) if ri['total'] else 0)

    # Sheet3 - Combined toppers
    s3 = wb.create_sheet('Sheet3')
    row = 3
    for subj, subj_full in [('COI', 'Constitution Of India (MGM56VEL102)'),
                             ('DS', 'Data Structure ( CSE21PCL201'),
                             ('DMS', ' Disctete Mathematics (CSE21PCL203)'),
                             ('BMFA', 'Business Management & Financial Accounting (  CSE21HSL204)'),
                             ('DEMP', 'Digital Electronics and Microprocessor (  CSE21PCL202)')]:
        s3.cell(row=row, column=3, value=subj_full).font = BOLD
        row += 1
        for c, lbl in [(3,'Rank'),(4,'PRN NO'),(5,'NAME OF STUDENT'),(9,'Marks'),(10,'Grade')]:
            s3.cell(row=row, column=c, value=lbl).font = BOLD
        row += 1
        for label, group in [('SY1', sy1), ('SY2', sy2), ('SY3', sy3)]:
            t = toppers(group, subj)
            for e in t:
                s3.cell(row=row, column=3, value=e['rank'])
                s3.cell(row=row, column=4, value=e['roll'])
                s3.cell(row=row, column=5, value=e['name'])
                s3.cell(row=row, column=9, value=e['marks'])
                s3.cell(row=row, column=10, value=e['grade'])
                row += 1
        row += 2

    return wb


def _build_section_summary(label, group):
    """Build summary dict for a section."""
    r = count_results(group)
    subjects_data = {}
    for subj in ['COI', 'DS', 'DEMP', 'DMS', 'BMFA']:
        p, ab, f, gd = grade_distribution(group, subj)
        subjects_data[subj] = {
            'passed': p, 'absent': ab, 'failed': f,
            'grades': gd,
            'toppers': [
                {'rank': t['rank'], 'name': t['name'], 'roll': t['roll'],
                 'marks': t['marks'], 'grade': t['grade']}
                for t in toppers(group, subj)
            ],
        }
    ct = class_toppers(group)
    return {
        'label': label,
        'total': r['total'],
        'passed': r['passed'],
        'failed': r['failed'],
        'atkt': r['atkt'],
        'distinction': r['distinction'],
        'first_class': r['first'],
        'second_class': r['second'],
        'pass_pct': round(r['passed'] / r['total'] * 100, 2) if r['total'] else 0,
        'pass_with_atkt_pct': round((r['passed'] + r['atkt']) / r['total'] * 100, 2) if r['total'] else 0,
        'subjects': subjects_data,
        'class_toppers': [
            {'rank': t['rank'], 'name': t['name'], 'roll': t['roll'],
             'cgpa': t['cgpa'], 'grade': t['grade']}
            for t in ct
        ],
    }


def process_csv(input_path, output_path):
    """
    Process a CSV file end-to-end.
    Returns a summary dict for the web UI.
    """
    students = parse_students(input_path)

    sy1, sy2, sy3 = split_classes(students)

    wb = _build_workbook(students, sy1, sy2, sy3)
    wb.save(output_path)

    summary = {
        'total_students': len(students),
        'output_file': output_path,
        'sections': {
            'SY1': _build_section_summary('SY-01', sy1),
            'SY2': _build_section_summary('SY-02', sy2),
            'SY3': _build_section_summary('SY-03', sy3),
            'Combined': _build_section_summary('SY 1,2,3 Combined', students),
        },
    }
    return summary


def main():
    print("Parsing students...")
    students = parse_students()
    print(f"Total students: {len(students)}")

    sy1, sy2, sy3 = split_classes(students)
    print(f"SY1: {len(sy1)}, SY2: {len(sy2)}, SY3: {len(sy3)}")

    for label, group in [('SY1', sy1), ('SY2', sy2), ('SY3', sy3)]:
        r = count_results(group)
        print(f"\n{label}: Passed={r['passed']}, ATKT={r['atkt']}, Failed={r['failed']}, "
              f"Distinction={r['distinction']}, First={r['first']}, Second={r['second']}")
        for subj in ['COI','DS','DEMP','DMS','BMFA']:
            p, ab, f, gd = grade_distribution(group, subj)
            print(f"  {subj}: Pass={p}, Fail={f}")

    wb = _build_workbook(students, sy1, sy2, sy3)
    output = 'RESULT_ANALYSIS_SY_ALL_ART_OUTPUT.xlsx'
    wb.save(output)
    print(f"\nOutput saved to: {output}")


if __name__ == '__main__':
    main()
