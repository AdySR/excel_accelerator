"""Re-learn the delay-reason rules (gap_reason_rules.py) from a month whose real reasons are known.

Usage:
  python gap_learn_reasons.py <GAP Analysis sheet saved as CSV UTF-8> <depth, e.g. 12> <min jobs per rule, e.g. 10> <rules_body.txt>
The CSV must have the 26 helper columns first (as in the 2022 file) with the real reasons in
"Final Section for Delay--2". The script prints how accurate the rules are on an unseen month,
and writes the rule body; paste it under `def guess_reason(f):` in gap_reason_rules.py.
"""
import csv, sys, collections, math
sys.path.insert(0, __import__('os').path.dirname(__import__('os').path.abspath(__file__)))
import gap_process as gp
sys.stdout.reconfigure(encoding='utf-8')

rows = list(csv.reader(open(sys.argv[1], encoding='utf-8-sig', newline='')))
H = rows[0]; D = rows[1:]
raw_head = H[26:]
head, out = gp.process(raw_head, [r[26:] for r in D])
head = head + raw_head
hi = {}
for i, h in enumerate(head): hi.setdefault(h, i)
FINAL = H.index('Final Section for Delay--2')

def num(v):
    try: return float(v)
    except: return None

FEATS = {}
def features(o):
    g = lambda n: o[hi[n]]
    f = {}
    for name, a, b in gp.DELAYS:
        if a: f[name] = float(g(name) or 0)
    f['Age'] = float(g('Age'))
    st = g('Job Closer (Status)')
    for s in ('Exchange', 'NPU', 'Completed'): f['is ' + s] = 1.0 if st == s else 0.0
    for n in ('ASC PO Date', 'SAP Order Date', 'Part Invoice Date', 'GRN Date', 'Part Request date', 'First Estimate creation Date', 'Appointment Date'):
        f['has ' + n] = 0.0 if g(n) in ('', None) else 1.0
    f['has part'] = 0.0 if g('PARTNO').strip() in ('', '-') else 1.0
    ap, rs, bi = num(g('Appointment Date')), num(g('Reservation Create Date')), num(g('Booked In Date'))
    f['Appointment wait'] = (ap - rs) if ap is not None and rs is not None else 0.0
    f['Booked after appointment'] = (bi - ap) if ap is not None and bi is not None else 0.0
    f['Home Service'] = 1.0 if g('Service Type') == 'Home Service' else 0.0
    f['Estimate approved'] = 1.0 if g('Latest Estimate Status') == 'Estimate Approved' else 0.0
    f['Out of warranty'] = 1.0 if g('Warranty Type') == 'OW' else 0.0
    return f

X, Y, M = [], [], []
for o, r in zip(out, D):
    if o[hi['In Summary Scope']] == 'Yes' and o[hi['KPI2']] != '1-4D':
        X.append(features(o)); Y.append(r[FINAL]); M.append(o[hi['Month']])
names = list(X[0])
print(len(X), 'labelled late jobs;', len(names), 'features')

def gini(c):
    n = sum(c.values()); return 1 - sum((v / n) ** 2 for v in c.values()) if n else 0

def build(idx, depth, maxd, minleaf):
    c = collections.Counter(Y[i] for i in idx)
    node = {'pred': c.most_common(1)[0][0], 'n': len(idx), 'counts': c}
    if depth >= maxd or len(idx) < 2 * minleaf or len(c) == 1:
        return node
    best = (gini(c), None, None)
    for fn in names:
        vals = sorted(idx, key=lambda i: X[i][fn])
        left = collections.Counter(); right = collections.Counter(c)
        nl, nr = 0, len(vals)
        for k in range(len(vals) - 1):
            y = Y[vals[k]]; left[y] += 1; right[y] -= 1; nl += 1; nr -= 1
            v0, v1 = X[vals[k]][fn], X[vals[k + 1]][fn]
            if v0 == v1 or nl < minleaf or nr < minleaf: continue
            sc = (nl * gini(left) + nr * gini(right)) / len(vals)
            if sc < best[0] - 1e-9: best = (sc, fn, (v0 + v1) / 2)
    if best[1] is None: return node
    fn, th = best[1], best[2]
    li = [i for i in idx if X[i][fn] <= th]; ri = [i for i in idx if X[i][fn] > th]
    node.update(f=fn, t=th, l=build(li, depth + 1, maxd, minleaf), r=build(ri, depth + 1, maxd, minleaf))
    return node

def predict(node, x):
    while 'f' in node: node = node['l'] if x[node['f']] <= node['t'] else node['r']
    return node['pred']

def prune(node):  # merge children that predict the same thing
    if 'f' not in node: return node
    node['l'], node['r'] = prune(node['l']), prune(node['r'])
    if 'f' not in node['l'] and 'f' not in node['r'] and node['l']['pred'] == node['r']['pred'] == node['pred']:
        for k in ('f', 't', 'l', 'r'): node.pop(k)
    return node

def acc(tree, ids): return sum(predict(tree, X[i]) == Y[i] for i in ids) / len(ids)
apr = [i for i in range(len(X)) if M[i] == 'Apr-22']; may = [i for i in range(len(X)) if M[i] == 'May-22']
for maxd, ml in []:
    t1 = build(apr, 0, maxd, ml); t2 = build(may, 0, maxd, ml)
    print('depth %d: train Apr->test May %.1f%%, train May->test Apr %.1f%%' % (maxd, 100 * acc(t1, may), 100 * acc(t2, apr)))

maxd = int(sys.argv[2]); ml = int(sys.argv[3])
tree = prune(build(list(range(len(X))), 0, maxd, ml))
print('final depth', maxd, 'in-sample %.1f%%' % (100 * acc(tree, list(range(len(X))))))

def emit(node, ind, outl):
    p = '    ' * ind
    if 'f' not in node:
        outl.append('%sreturn %r  # %d jobs, %.0f%% right' % (p, node['pred'], node['n'], 100 * node['counts'][node['pred']] / node['n'])); return
    outl.append('%sif f[%r] <= %s:' % (p, node['f'], round(node['t'], 3)))
    emit(node['l'], ind + 1, outl)
    outl.append('%selse:' % p)
    emit(node['r'], ind + 1, outl)
lines = []; emit(tree, 1, lines)
open(sys.argv[4], 'w', encoding='utf-8').write('\n'.join(lines))
print(len(lines), 'lines of rules written')
# per-reason accuracy, in-sample
pr = collections.defaultdict(collections.Counter)
for i in range(len(X)): pr[Y[i]][predict(tree, X[i]) == Y[i]] += 1
for k, v in sorted(pr.items(), key=lambda kv: -sum(kv[1].values())): print('  %-52s %5d  %.0f%%' % (k or '(blank)', sum(v.values()), 100 * v[True] / sum(v.values())))


# Summary-level check: rules learned on Apr-22 only, applied to May-22
t1 = prune(build(apr, 0, maxd, ml))
act = collections.Counter(Y[i] for i in may); pred = collections.Counter(predict(t1, X[i]) for i in may)
print('\nMay-22 (unseen) totals per reason: actual vs predicted')
err = 0
for k in sorted(set(act) | set(pred), key=lambda k: -act[k]):
    err += abs(act[k] - pred[k]); print('  %-52s %5d %5d' % (k or '(blank)', act[k], pred[k]))
print('per-job right: %.1f%%; total jobs put in a wrong reason bucket (net): %.1f%%' % (100 * acc(t1, may), 50 * err / len(may)))
grp = lambda k: gp.GROUP.get(k, '')
ga = collections.Counter(grp(Y[i]) for i in may); gpred = collections.Counter(grp(predict(t1, X[i])) for i in may)
print('groups actual', dict(ga)); print('groups pred  ', dict(gpred))

