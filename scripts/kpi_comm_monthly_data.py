"""Commerce KPI metrics by month 2026 (same definitions as KPI_Comm slides 1-2) + E-com add-ons (M+ e-com, fintech).

Jan-Oct: total from master segments (as kpi_comm_master_upd), directions from PL AdTech (rev.pkl), non-RN AdTech from УО;
Nov-Dec: master forecast as in kpi_comm_slide (yr), per month.
Usage: python3 -I kpi_comm_monthly_data.py rev.pkl master.xlsx out.pkl
"""
import sys, os, pickle, openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import oct_data

REV, MASTER, OUT = sys.argv[1:4]
pl, uo = pickle.load(open(REV, 'rb'))
S, PL = oct_data.load(MASTER)
wbm = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
RK = {i: [(x or 0) / 1e6 for x in r] for i, r in enumerate(wbm['10 PL'].iter_rows(min_row=72, max_row=83, min_col=5, max_col=16, values_only=True), 72)}
SG = {i: [x or 0 for x in r[2:14]] for i, r in enumerate(wbm['12 Сегменты'].iter_rows(min_row=59, max_row=67, max_col=16, values_only=True), 59)}

MO_PL = ['Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь', 'Июль', 'Август', 'Сентябрь', 'Октябрь']
MO_UO = [m.lower() for m in MO_PL]
P = [r for r in pl[1:] if isinstance(r[12], (int, float))]
U = [r for r in uo[11:] if isinstance(r[5], (int, float))]
ADT = lambda rn: isinstance(rn, str) and rn.startswith(('AdTech_', 'E-Commerce_'))
RISK = [r for r in U if r[1] in ('Не РН AdTech, отражено в БиП', 'Корректировка прошлых месяцев') and not ADT(r[6])]
sup_pl = lambda r: 'S' if r[18] == 'Поставщик' else 'N'
sup_uo = lambda r: 'S' if r[3] == 'Поставщики' else 'N'
METRICS = {
    'total': (lambda r: r[17] != 'М+', lambda r: r[7] != 'М+'),
    'ecom': (lambda r: r[19] == 'Ecom', lambda r: r[7] == 'E-comm'),
    'instore': (lambda r: r[17] == 'Digital Instore', lambda r: r[7] == 'Digital Instore'),
    'dmp': (lambda r: r[17] == 'DMP', lambda r: r[7] == 'DMP'),
    'online': (lambda r: r[17] == 'Online+DMP', lambda r: r[7] == 'Online+DMP'),
}
def by_month_pl(f):
    a = [0.0] * 12
    for r in P:
        if f(r): a[MO_PL.index(r[15])] += r[12] / 1e6
    return a
def by_month_uo(f):
    a = [0.0] * 12
    for r in RISK:
        if f(r): a[MO_UO.index(r[2])] += r[5] / 1e6
    return a
B, R = {}, {}                                            # base (PL AdTech) and risk (non-RN AdTech), 12 months
for k, (fp, fu) in METRICS.items():
    for seg in 'SN':
        B[(k, seg)] = by_month_pl(lambda r: fp(r) and sup_pl(r) == seg)
        R[(k, seg)] = by_month_uo(lambda r: fu(r) and sup_uo(r) == seg)
# total rows: master segments (без М+), Jan-Oct and forecast
mp = PL[15]['fact']
B[('total', 'S')] = [sum(S[k]['fact'][m] for k in (13, 14, 17, 18)) - mp[m] for m in range(12)]
B[('total', 'N')] = [sum(S[k]['fact'][m] for k in (15, 16, 19, 20)) for m in range(12)]
for m in (10, 11):                                       # forecast months
    R[('total', 'S')][m] = sum(SG[k][m] for k in (60, 61, 64, 65)) - RK[82][m]
    R[('total', 'N')][m] = sum(SG[k][m] for k in (62, 63, 66, 67))
    es, en = sum(SG[k][m] for k in (60, 61)), sum(SG[k][m] for k in (62, 63))
    B[('ecom', 'N')][m] = S[15]['fact'][m] + S[16]['fact'][m]          # e-com non-suppliers: master segments
    B[('ecom', 'S')][m] = S[10]['fact'][m] - B[('ecom', 'N')][m]       # suppliers: APP forecast less non-suppliers (as slide 2)
    R[('ecom', 'S')][m] = RK[72][m] * es / (es + en); R[('ecom', 'N')][m] = RK[72][m] * en / (es + en)
    for k, pr, rr in (('instore', [10, 11], [77, 78]), ('dmp', [8], [75]), ('online', [9], [76])):
        tb, tr_ = sum(PL[i]['fact'][m] for i in pr), sum(RK[i][m] for i in rr)
        b10 = {sg: sum(B[(k, sg)][:10]) for sg in 'SN'}; r10 = {sg: sum(R[(k, sg)][:10]) for sg in 'SN'}
        for sg in 'SN':
            B[(k, sg)][m] = tb * b10[sg] / sum(b10.values()) if sum(b10.values()) else 0
            R[(k, sg)][m] = tr_ * r10[sg] / sum(r10.values()) if sum(r10.values()) else 0
for D in (B, R):
    for k in METRICS:
        D[(k, 'T')] = [D[(k, 'S')][m] + D[(k, 'N')][m] for m in range(12)]
assert all(abs(B[('total', 'T')][m] - (PL[16]['fact'][m] - mp[m])) < 0.05 for m in range(12))
# E-com add-ons (PL AdTech, Jan-Oct): M+ suppliers on e-com RN; fintech in revenue (1С ФинТех); fintech excluded (1С М+ Aug-Oct, Мпэй offset risk)
MP_EC = by_month_pl(lambda r: r[17] == 'М+' and r[19] == 'Ecom' and sup_pl(r) == 'S')
FT_OK = by_month_pl(lambda r: r[17] == 'ФинТех')
M1C = by_month_pl(lambda r: r[17] == 'М+' and r[0] == '1С')
FT_EX = [M1C[m] if m in (7, 8, 9) else 0.0 for m in range(12)]
# check: master gross = PL AdTech - excluded 1С М+ Aug-Oct
for m in range(10):
    assert abs(sum(r[12] for r in P if r[15] == MO_PL[m]) / 1e6 - FT_EX[m] - PL[16]['fact'][m]) < 0.05, m
# forecast Nov-Dec for add-ons: master method for М+ and Other = average of the last 3 months (Aug-Oct)
for a in (MP_EC, FT_OK, FT_EX):
    a[10] = a[11] = sum(a[7:10]) / 3
assert abs(PL[13]['fact'][10] - sum(PL[13]['fact'][7:10]) / 3) < 0.05      # Other forecast = run-rate 3 months
assert abs(PL[15]['fact'][10] - sum(PL[15]['fact'][7:10]) / 3) < 0.05      # М+ forecast = run-rate 3 months
SLIDE = {('total', 'T'): (7103, 8164, 10340, 11536), ('total', 'S'): (6193, 7249, 9133, 10325), ('total', 'N'): (911, 915, 1207, 1211),
         ('ecom', 'T'): (3882, 3944, 5937, 6016), ('ecom', 'S'): (3316, 3378, 5200, 5279), ('ecom', 'N'): (566, 566, 736, 736),
         ('instore', 'T'): (1383, 1973, 2073, 2663), ('instore', 'S'): (1307, 1893, 1959, 2545), ('instore', 'N'): (76, 80, 114, 118),
         ('dmp', 'T'): (40, 41, 52, 53), ('online', 'T'): (399, 789, 510, 1015)}
for key, v in SLIDE.items():
    got = (sum(B[key][:10]), sum(B[key][:10]) + sum(R[key][:10]), sum(B[key]), sum(B[key]) + sum(R[key]))
    assert tuple(round(x) for x in got) == v, (key, [round(x, 1) for x in got], v)
ADD = {'mp_ecom': MP_EC, 'ft_ok': FT_OK, 'ft_ex': FT_EX}
pickle.dump({'B': B, 'R': R, 'ADD': ADD}, open(OUT, 'wb'))
f = lambda a: ' '.join(f'{x:7.1f}' for x in a)
for key in [('total', 'T'), ('total', 'S'), ('total', 'N'), ('ecom', 'T'), ('ecom', 'S'), ('ecom', 'N'), ('instore', 'T'), ('instore', 'S'), ('instore', 'N'), ('dmp', 'T'), ('online', 'T')]:
    print(f'{key[0]:7} {key[1]} B {f(B[key])} | 10M {sum(B[key][:10]):7.1f} YR {sum(B[key]):7.1f}')
    print(f'{"":9} R {f(R[key])} | 10M {sum(R[key][:10]):7.1f} YR {sum(R[key]):7.1f}')
for k, a in ADD.items(): print(f'{k:8} {f(a)} | 10M {sum(a[:10]):7.1f} YR {sum(a):7.1f}')
