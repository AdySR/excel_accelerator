"""Rebuild the GAP Analysis helper columns from a raw "Repaired Already" report.

Usage:
  python gap_process.py <raw report .xls/.txt/.csv> <output folder>

Writes into the output folder:
  gap_data.tsv     raw columns + calculated columns (dates as Excel serial numbers)
  gap_coltypes.txt one Excel import type per column (1 = general/number, 2 = text)
  gap_check.txt    the summary numbers, for checking against Excel
Uses only the Python standard library. Never modifies the input file.
"""
import csv, collections, datetime, os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))  # works with python -I too
from gap_reason_rules import guess_reason

# Rep codes the original pivot filtered OUT (pivot field "Rep", unticked items).
EXCLUDED_REP = {'69', '70', '80', '81', '90', '91', '9B'}

# Confirmed by the user (2026-11-27): only these service types count. Newer reports also
# contain Installation, Demo, Refurbish, DIY Accessory... which are left out.
SCOPE_SERVICE_TYPES = {'Home Service', 'Walk in Service'}

# Rep code -> (Rep Definition, Job Closer status), copied from Apr22~May22 file.
REP_LOOKUP = {
    '60': ('REPLACEMENT', 'Completed'), '61': ('ELECTRICAL ADJUSTMENT', 'NPU'),
    '62': ('MECHANICAL ADJUSTMENT', 'Completed'), '63': ('CLEANING', 'NPU'),
    '64': ('REPLACEMENT', 'Completed'), '65': ('RESOLDERING / TOUCH UP SOLDER', 'NPU'),
    '66': ('REPAIRED ELECTRICAL / MECHANICAL PART', 'NPU'), '67': ('REMOVED COMPONENT(S)', 'NPU'),
    '68': ('ADDED COMPONENT(S)', 'Completed'), '69': ('EXPLANATION FOR CUSTOMER', 'NPU'),
    '6A': ('REFITTING, PUT BACK IN POSITION', 'NPU'), '6B': ('SPECIFICATION MEASUREMENT', 'NPU'),
    '6C': ('MAINTENANCE', 'Completed'), '6D': ('SOFTWARE CORRECTION', 'NPU'),
    '6E': ('SOFTWARE UPGRADE', 'NPU'), '6F': ('-', 'NPU'),
    '70': ('FUNCTIONAL / SPECFICATIONS CHECK', 'NPU'), '7W': ('COST ESTIMATION WITH PARTS', 'Completed'),
    '7X': ('COST ESTIMATION WITHOUT PARTS', 'Completed'), '80': ('COST ESTIMATION REFUSED', 'Cancelled'),
    '81': ('RETURNED WITHOUT REPAIR', 'Cancelled'), '82': ('#N/A', 'Completed'),
    '83': ('PREVENTIVE ACTION W/O PARTS REPLACED', 'Completed'), '90': ('PROVIDE CONNECTION SETUP', 'Completed'),
    '91': ('ASSIST PRODUCT SETTING UP', 'NPU'), '9A': ('SET PRODUCT EXCHANGE (PE)', 'Exchange'),
    '9B': ('REFURBISHING / RECONDITIONING', 'Exchange'), '9C': ('PRODUCT EXCHANGE, REPAIR TOO EXPENSIVE', 'Exchange'),
    '9D': ('PRODUCT EXCHANGE, TOO MANY VISITS/REPAIRS', 'Exchange'),
    '9E': ('PRODUCT EXCHANGE, PARTS NOT AVAILABLE', 'Exchange'),
    '9F': ('PRODUCT EXCHANGE, IMPOSSIBLE TO REPAIR', 'Exchange'),
    '9G': ('PRODUCT EXCHANGE, PARTS NOT AVAILABLE', 'Exchange'),
    '9H': ('PRODUCT EXCHANGE (ON REQUEST OF MANUFACTURER)', 'Exchange'),
    '9J': ('PRODUCT ACCESSORY EXCHANGE', 'Completed'), '9M': ('Refund', 'Exchange'),
    # New in Apr-26; counted (user confirmed). Definition not known, shown as an Excel lookup would.
    '22': ('#N/A', '#N/A'), '0T': ('#N/A', '#N/A'),
}

# Each delay = later date - earlier date, in days (0 if either date is blank or result < 0).
DELAYS = [
    ('Allocation Delay', 'Allocation Date', 'Booked In Date'),
    ('Begin Repair Delay', 'Begin Repair date', 'Allocation Date'),
    ('Estimate Creation Delay', 'First Estimate creation Date', 'Begin Repair date'),
    ('Estimate Processing Delay', 'Last Estimate Processing Date', 'First Estimate creation Date'),
    ('Part Request Delay', 'Part Request date', 'Last Estimate Processing Date'),
    ('Delay by ASC Store PIC', 'ASC PO Date', 'Part Request date'),
    ('RMA Approval Delay', None, None),  # always blank in the original
    ('Total Order Delay', 'ASC PO Date', 'Begin Repair date'),
    ('Newsis to SAP Delay', 'SAP Order Date', 'ASC PO Date'),
    ('Part Invoice Delay', 'Part Invoice Date', 'SAP Order Date'),
    ('Logistics Delay', 'GRN Date', 'Part Invoice Date'),
    ('Repair Delay', 'Repair Completed Date', 'GRN Date'),
]
# These two keep a negative result unless it rounds to -1 day or less (original quirk).
ROUNDED_ZERO = {'Part Invoice Delay', 'Logistics Delay'}

# GUESS: the delay reason is chosen by rules learned from the 2022 file's hand-assigned
# reasons (gap_reason_rules.py, ~86% right on an unseen month). These are the inputs.
HAS_DATE = ('ASC PO Date', 'SAP Order Date', 'Part Invoice Date', 'GRN Date', 'Part Request date',
            'First Estimate creation Date', 'Appointment Date')


def reason_features(get, d, delays, age, status):
    f = {name: float(v or 0) for v, (name, a, b) in zip(delays, DELAYS) if a}
    f['Age'] = float(age or 0)
    for s in ('Exchange', 'NPU', 'Completed'):
        f['is ' + s] = 1.0 if status == s else 0.0
    for n in HAS_DATE:
        f['has ' + n] = 0.0 if d.get(n) is None else 1.0
    f['has part'] = 0.0 if get('PARTNO').strip() in ('', '-') else 1.0
    ap, rs, bi = d.get('Appointment Date'), d.get('Reservation Create Date'), d.get('Booked In Date')
    f['Appointment wait'] = ap - rs if ap is not None and rs is not None else 0.0
    f['Booked after appointment'] = bi - ap if ap is not None and bi is not None else 0.0
    f['Home Service'] = 1.0 if get('Service Type') == 'Home Service' else 0.0
    f['Estimate approved'] = 1.0 if get('Latest Estimate Status') == 'Estimate Approved' else 0.0
    f['Out of warranty'] = 1.0 if get('Warranty Type') == 'OW' else 0.0
    return f

# Section -> group, from the 'Remarks' sheet of the original workbook.
GROUP = {
    'Part Supply Delay - Due to Courier': '01.Parts Delay', 'Part Supply Delay': '01.Parts Delay',
    'Part  Supply Delay & Repair Delay': '01.Parts Delay', 'Part Supply & Courier Delay': '01.Parts Delay',
    'Part  Supply Delay - Due to Courier & Repair Delay': '01.Parts Delay',
    'Part Allocated From MSL Stock- Closer Delay ': '02.Operational Delay',
    'Repair Compeletion Delay': '02.Operational Delay', 'Part Order Delay & Part Supply Delay': '02.Operational Delay',
    'Part Order Delay by Store PIC': '02.Operational Delay', 'Begin Repair Delay': '02.Operational Delay',
    'ASC Created Delay Estimate': '02.Operational Delay', 'Allocation Delay': '02.Operational Delay',
    'Product Exchange Delay': '03.Others', 'Delay due to customer - Estimate approval ': '03.Others',
    'Newsis Delay': '03.Others',
}

DATE_COLS = {'Purchased Date', 'Reservation Create Date', 'Appointment Date', 'Booked In Date', 'Allocation Date',
             'Begin Repair date', 'First Estimate creation Date', 'Last Estimate Processing Date', 'Part Request date',
             'ASC PO Date', 'Part Invoice Date', 'NPC Shipping Date', 'GRN Date', 'SAP Order Date',
             'Repair Completed Date', 'Collect Date', 'Customer Require Repair Completed Date ', 'Pro Forma Invoice Date',
             'Repair Transfer Beginning Date', 'Repair Transfer Ending Date', 'Job Closure Application Submit Date',
             'Job Closure Application Approve/Reject  Date'}
NUM_COLS = {'Sequence', 'QTY', 'Part Price', 'Repair Level', 'Total Amount Of Account Payable',
            'Account Payable By Customer', 'Sony Needs To Pay', 'ASC Account Payable', 'Visit TAT', 'Repair TAT',
            'Total TAT', 'Part Supply Lead time', 'Logistics delay', 'Total Part supply delay',
            'ConvertToJob in MAPP', 'completed in MAPP', 'deliver in MAPP'}
EPOCH = datetime.datetime(1899, 12, 30)

# Columns the calculations need. They are found by NAME, so their order in the report does not matter.
REQUIRED = ['Sequence', 'REP', 'Service Type', 'Total TAT', 'Booked In Date', 'Allocation Date', 'Begin Repair date',
            'First Estimate creation Date', 'Last Estimate Processing Date', 'Part Request date', 'ASC PO Date',
            'SAP Order Date', 'Part Invoice Date', 'GRN Date', 'Repair Completed Date', 'PART DESC', 'PARTNO',
            'Appointment Date', 'Reservation Create Date', 'Latest Estimate Status', 'Warranty Type',
            'Job ID', 'Region', 'ASC Name', 'Product category name']


def norm(name):
    """Header key that ignores case, stray spaces and BOM marks."""
    return ' '.join(name.replace('﻿', '').split()).lower()


NORM_DATES = {norm(n) for n in DATE_COLS}
NORM_NUMS = {norm(n) for n in NUM_COLS}


def read_report(path):
    raw = open(path, 'rb').read()
    if raw[:2] in (b'\xff\xfe', b'\xfe\xff'):
        text = raw.decode('utf-16')
        rows = list(csv.reader(text.splitlines(), delimiter='\t'))
    else:
        text = raw.decode('utf-8-sig')
        head = text[:20000]
        rows = list(csv.reader(text.splitlines(), delimiter='\t' if head.count('\t') > head.count(',') else ','))
    rows = [[c.replace('﻿', '') for c in r] for r in rows if any(c.strip() for c in r)]
    while rows and len(rows[0]) < 5:  # banner lines such as "Confidential"
        rows = rows[1:]
    return rows[0], rows[1:]


def check_columns(header):
    have = {norm(h) for h in header}
    missing = [n for n in REQUIRED if norm(n) not in have]
    if missing:
        import difflib
        lines = ['The report is missing column(s) the calculations need:']
        for n in missing:
            near = difflib.get_close_matches(norm(n), list(have), n=2, cutoff=0.6)
            lines.append('  - %s%s' % (n, ('   (similar: %s)' % ', '.join(near)) if near else ''))
        sys.exit('\n'.join(lines))


def to_serial(v):
    v = v.strip()
    if not v:
        return None
    try:
        return float(v)
    except ValueError:
        pass
    for fmt in ('%Y-%m-%d %H:%M:%S', '%Y-%m-%d', '%d-%m-%Y %H:%M:%S', '%d-%m-%Y'):
        try:
            return (datetime.datetime.strptime(v, fmt) - EPOCH).total_seconds() / 86400
        except ValueError:
            pass
    raise ValueError('unrecognised date: %r' % v)


def kpi_bucket(age):
    if age is None:
        return ''
    if age <= 4:
        return '1-4D'
    if age <= 7:
        return '5-7D'
    if age <= 13:
        return '8-13D'
    return '>13D'


CALC_HEAD = ['Month', 'Age', 'KPI2'] + [d[0] for d in DELAYS] + [
    'Part Discription', 'Rep', 'Rep Defination', 'Job Closer (Status)', 'Final Standard Reason-2',
    'Final Section for Delay--2', 'Longest Delay Step', 'In Summary Scope']


def process(header, rows):
    ix = {}
    for i, h in enumerate(header):
        ix.setdefault(norm(h), i)
    get = lambda r, n: r[ix[norm(n)]] if norm(n) in ix and ix[norm(n)] < len(r) else ''
    is_date = [norm(h) in NORM_DATES for h in header]
    out = []
    for r in rows:
        d = {n: to_serial(get(r, n)) for n in DATE_COLS if norm(n) in ix}
        rc = d.get('Repair Completed Date')
        month = (EPOCH + datetime.timedelta(days=rc)).strftime('%b-%y') if rc is not None else ''
        tat = get(r, 'Total TAT').strip()
        age = float(tat) if tat else (int(rc) - int(d['Booked In Date']) + 1 if rc and d.get('Booked In Date') else None)
        delays = []
        for name, a, b in DELAYS:
            if a is None:
                delays.append('')
                continue
            va, vb = d.get(a), d.get(b)
            if va is None or vb is None:
                delays.append(0)
            elif name in ROUNDED_ZERO:
                diff = va - vb
                delays.append(0 if diff <= -0.5 else diff)  # small negatives (same day) are kept
            else:
                delays.append(max(0.0, va - vb))
        rep = get(r, 'REP').strip()
        rep_def, status = REP_LOOKUP.get(rep, ('#N/A', '#N/A'))
        kpi = kpi_bucket(age)
        scope = 'Yes' if (get(r, 'Sequence').strip() == '1' and rep not in EXCLUDED_REP
                          and get(r, 'Service Type').strip() in SCOPE_SERVICE_TYPES) else 'No'
        named = [(v, n) for v, (n, a, b) in zip(delays, DELAYS) if a and n != 'Total Order Delay' and v]
        longest = max(named)[1] if named else '-'
        section = ''
        if scope == 'Yes' and kpi not in ('', '1-4D') and get(r, 'Repair Transfer').strip() != 'Yes':
            section = guess_reason(reason_features(lambda n: get(r, n), d, delays, age, status))
        desc = get(r, 'PART DESC')
        calc = [month, age, kpi] + delays + [desc if desc.strip() else '-', rep, rep_def, status,
                                             GROUP.get(section, ''), section, longest, scope]
        raw = [(c if not dt else ('' if to_serial(c) is None else to_serial(c))) for c, dt in zip(r, is_date)]
        raw += [''] * (len(header) - len(raw))
        out.append(calc + raw)
    return list(CALC_HEAD), out


def summary(head, data):
    i = {h: k for k, h in enumerate(head)}
    tot = collections.Counter(); late = collections.Counter(); reason = collections.Counter()
    for r in data:
        if r[i['In Summary Scope']] != 'Yes':
            continue
        m, k, s = r[i['Month']], r[i['KPI2']], r[i['Final Section for Delay--2']]
        tot[m] += 1
        if k != '1-4D':
            late[m] += 1
        if s:
            reason[(m, s, k)] += 1
    return tot, late, reason


def main():
    src, outdir = sys.argv[1], sys.argv[2]
    os.makedirs(outdir, exist_ok=True)
    header, rows = read_report(src)
    check_columns(header)
    calc_head, data = process(header, rows)
    head = calc_head + header
    with open(os.path.join(outdir, 'gap_data.tsv'), 'w', encoding='utf-8', newline='') as fh:
        w = csv.writer(fh, delimiter='\t', lineterminator='\n')
        w.writerow(head)
        w.writerows(data)
    # import type per column: 1 = number, 2 = text, 3 = date (imported as a number, shown as a date)
    calc_num = {'Age'} | {d[0] for d in DELAYS}
    types = ['1' if h in calc_num else '2' for h in calc_head]
    types += ['3' if norm(h) in NORM_DATES else '1' if norm(h) in NORM_NUMS else '2' for h in header]
    with open(os.path.join(outdir, 'gap_coltypes.txt'), 'w') as fh:
        fh.write('\n'.join(types))
    tot, late, reason = summary(head, data)
    reps = collections.Counter(r[head.index('Rep')] for r in data)
    with open(os.path.join(outdir, 'gap_check.txt'), 'w', encoding='utf-8') as fh:
        fh.write('rows=%d\n' % len(data))
        for m in sorted(tot):
            fh.write('%s jobs_in_scope=%d delayed(>4D)=%d TAT_achieve_true=%.2f%%\n'
                     % (m, tot[m], late[m], 100 - 100 * late[m] / tot[m]))
        fh.write('Rep codes not in lookup: %s\n' % {k: v for k, v in reps.items() if k not in REP_LOOKUP})
    print(open(os.path.join(outdir, 'gap_check.txt'), encoding='utf-8').read())
    if len(sys.argv) > 3:  # optional: folder for the workbook -> write a free file name for it
        months = sorted(tot, key=lambda m: datetime.datetime.strptime(m, '%b-%y'))
        span = months[0].replace('-', '') + ('~' + months[-1].replace('-', '') if len(months) > 1 else '')
        base = os.path.join(os.path.abspath(sys.argv[3]), 'GAP Analysis %s' % span)
        path, n = base + '.xlsx', 2
        while os.path.exists(path):
            path, n = '%s (%d).xlsx' % (base, n), n + 1
        with open(os.path.join(outdir, 'xlsx_path.txt'), 'w', encoding='utf-8') as fh:
            fh.write(path)


if __name__ == '__main__':
    main()
