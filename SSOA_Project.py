"""
=============================================================
RAVAGO GERİ DÖNÜŞÜM TESİSİ — SSOA PROJESİ
Supplier Selection and Order Allocation
EMÜ 406 — Final Report Python Code

Adımlar:
1. Excel'den veri okuma
2. AHP kriter ağırlıkları
3. BWM kriter ağırlıkları
4. Pairwise comparison matrisleri ve kalite skorları
5. MO-MILP pay-off table (single objective çözümler)
6. AUGMECON ε-constraint ile Pareto frontier (AHP + BWM)
7. Sonuçları Excel'e yazma
=============================================================
"""

import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pulp
from scipy.optimize import linprog
import json
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt

# ══════════════════════════════════════════════════════════════
# 0. SABIT TANIMLAMALAR
# ══════════════════════════════════════════════════════════════
EXCEL_PATH = "Ravago_SSOA_Veri_Seti.xlsx"
OUTPUT_PATH = "Ravago_SSOA_Sonuclar.xlsx"

products   = ["LDPE", "PET", "PP", "PS", "PVC", "ABS", "HDPE"]
suppliers  = ["S1-Ekonomik", "S2-Premium", "S3-Hızlı", "S4-Dengeli", "S5-Yerel"]
criteria   = ["Material Purity", "Delivery Consistency", "Waste Level"]

I, J, T = 5, 7, 24   # supplier, ürün, ay sayısı
M_BIG   = 1e6
DELTA   = 1e-3        # AUGMECON küçük skalar

eligibility = [
    [1,1,1,1,1,0,1],  # S1
    [1,1,1,0,1,1,1],  # S2
    [1,1,0,1,0,1,1],  # S3
    [1,1,1,1,1,1,1],  # S4
    [1,1,1,0,1,1,0],  # S5
]

# ══════════════════════════════════════════════════════════════
# 1. VERİ OKUMA
# ══════════════════════════════════════════════════════════════
def read_data(path):
    wb = openpyxl.load_workbook(path, data_only=True)

    def read_matrix(ws, rs, cs, nr, nc):
        M = np.zeros((nr, nc))
        for i in range(nr):
            for j in range(nc):
                v = ws.cell(row=rs+i, column=cs+j).value
                M[i,j] = v if (v and v != "-") else 0
        return M

    price    = read_matrix(wb["1_Price_Matrix"],   3, 2, 5, 7)
    leadtime = read_matrix(wb["2_LeadTime_Matrix"], 3, 2, 5, 7)

    ws3 = wb["3_Capacity_Matrix"]
    capacity = np.zeros((5,7,24))
    row = 3
    for i in range(5):
        for j in range(7):
            for t in range(24):
                v = ws3.cell(row=row, column=t+3).value
                capacity[i,j,t] = v if v else 0
            row += 1

    ws4 = wb["4_Demand_Series"]
    demand = np.zeros((7,24))
    for j in range(7):
        for t in range(24):
            v = ws4.cell(row=j+3, column=t+2).value
            demand[j,t] = v if v else 0

    elig = np.zeros((5,7), dtype=int)
    ws5 = wb["5_Eligibility_Matrix"]
    for i in range(5):
        for j in range(7):
            v = ws5.cell(row=i+3, column=j+2).value
            elig[i,j] = int(v) if v else 0

    return price, leadtime, capacity, demand, elig

print("Veri okunuyor...")
price, leadtime, capacity, demand, elig = read_data(EXCEL_PATH)
print(f"  Fiyat matrisi: {price.shape}")
print(f"  Kapasite matrisi: {capacity.shape}")
print(f"  Talep matrisi: {demand.shape}")

# ══════════════════════════════════════════════════════════════
# 2. AHP KRİTER AĞIRLIKLARI
# ══════════════════════════════════════════════════════════════
print("\n--- AHP Kriter Ağırlıkları ---")

# Pairwise comparison matrisi (uzman değerlendirmesi)
# MP vs DC = 3, MP vs WL = 5, DC vs WL = 3
A_criteria = np.array([
    [1,   3,   5  ],
    [1/3, 1,   3  ],
    [1/5, 1/3, 1  ]
])

col_sums = A_criteria.sum(axis=0)
A_norm   = A_criteria / col_sums
w_ahp    = A_norm.mean(axis=1)

# Consistency check
Aw     = A_criteria @ w_ahp
lmax   = (Aw / w_ahp).mean()
CI     = (lmax - 3) / 2
CR_ahp = CI / 0.58

print(f"  Ağırlıklar: MP={w_ahp[0]:.4f}, DC={w_ahp[1]:.4f}, WL={w_ahp[2]:.4f}")
print(f"  λ_max={lmax:.4f}, CI={CI:.4f}, CR={CR_ahp:.4f} {'✓' if CR_ahp<0.1 else '✗'}")

# ══════════════════════════════════════════════════════════════
# 3. BWM KRİTER AĞIRLIKLARI
# ══════════════════════════════════════════════════════════════
print("\n--- BWM Kriter Ağırlıkları ---")

# Best = Material Purity, Worst = Waste Level
# BO vektörü: MP/MP=1, MP/DC=3, MP/WL=5
# OW vektörü: MP/WL=5, DC/WL=5, WL/WL=1
BO = [1, 3, 5]
OW = [5, 5, 1]

# min ξ* s.t. |wB - aBj*wj| <= ξ*, |wj - ajW*wW| <= ξ*, sum(w)=1
c_lp  = [0, 0, 0, 1]
A_ub  = []
b_ub  = []
for j in range(3):
    r=[0,0,0,-1]; r[0]+=1;  r[j]-=BO[j]; A_ub.append(r); b_ub.append(0)
    r=[0,0,0,-1]; r[0]-=1;  r[j]+=BO[j]; A_ub.append(r); b_ub.append(0)
    r=[0,0,0,-1]; r[j]+=1;  r[2]-=OW[j]; A_ub.append(r); b_ub.append(0)
    r=[0,0,0,-1]; r[j]-=1;  r[2]+=OW[j]; A_ub.append(r); b_ub.append(0)

res    = linprog(c_lp, A_ub=A_ub, b_ub=b_ub,
                 A_eq=[[1,1,1,0]], b_eq=[1],
                 bounds=[(0,None)]*4, method='highs')
w_bwm  = res.x[:3]
xi_star = res.x[3]
CR_bwm = xi_star / 3.0

print(f"  Ağırlıklar: MP={w_bwm[0]:.4f}, DC={w_bwm[1]:.4f}, WL={w_bwm[2]:.4f}")
print(f"  ξ*={xi_star:.4f}, CR={CR_bwm:.4f} {'✓' if CR_bwm<0.1 else '✗'}")

# ══════════════════════════════════════════════════════════════
# 4. PAIRWİSE COMPARİSON MATRİSLERİ VE KALİTE SKORLARI
# ══════════════════════════════════════════════════════════════
print("\n--- Pairwise Comparison Matrisleri ve Kalite Skorları ---")

# Uzman kıyaslamaları (Saaty 1-9 skalası)
# Sıralama: MP: S2>S4>S5≈S3>S1 | DC: S3>S2>S4>S5>S1 | WL: S2>S3>S4>S5>S1
base_MP = {
    (0,1):1/7,(0,2):1/3,(0,3):1/5,(0,4):1/3,
    (1,2):5,  (1,3):3,  (1,4):5,
    (2,3):1/2,(2,4):1,
    (3,4):2
}
base_DC = {
    (0,1):1/7,(0,2):1/9,(0,3):1/5,(0,4):1/3,
    (1,2):1/3,(1,3):3,  (1,4):5,
    (2,3):5,  (2,4):7,
    (3,4):3
}
base_WL = {
    (0,1):1/9,(0,2):1/7,(0,3):1/5,(0,4):1/3,
    (1,2):5,  (1,3):5,  (1,4):7,
    (2,3):2,  (2,4):3,
    (3,4):2
}

# Ürün bazlı varyasyonlar
pvars = {
    "LDPE": {"MP":{},         "DC":{(1,2):1/2}, "WL":{}},
    "PET":  {"MP":{(2,3):1/3},"DC":{},          "WL":{(2,3):3}},
    "PP":   {"MP":{},         "DC":{},           "WL":{}},
    "PS":   {"MP":{},         "DC":{(2,3):4},    "WL":{}},
    "PVC":  {"MP":{},         "DC":{},           "WL":{}},
    "ABS":  {"MP":{},         "DC":{(2,3):4},    "WL":{(1,2):4}},
    "HDPE": {"MP":{(1,3):4},  "DC":{},           "WL":{(1,2):4,(1,3):4}},
}

def make_matrix(comp, el):
    A = np.ones((5,5))
    for (i,j),v in comp.items():
        if el[i] and el[j]:
            A[i,j] = v; A[j,i] = round(1/v, 4)
    return A

def ahp_local_weights(A, el):
    idx = [i for i in range(5) if el[i]]
    A_sub = A[np.ix_(idx,idx)]
    cs = A_sub.sum(axis=0); An = A_sub/cs; w = An.mean(axis=1)
    Aw = A_sub @ w; lmax = (Aw/w).mean()
    k = len(idx); RI = {1:0,2:0,3:0.58,4:0.9,5:1.12}
    CI = (lmax-k)/(k-1) if k>1 else 0
    CR = CI/RI[k] if RI[k]>0 else 0
    w_full = np.zeros(5)
    for ii,oi in enumerate(idx): w_full[oi] = w[ii]
    return w_full, CR

def av(b, v):
    r = dict(b); r.update(v); return r

# Kalite skorlarını hesapla
quality_ahp = np.zeros((5,7))
quality_bwm = np.zeros((5,7))
all_crs = {}

for j, prod in enumerate(products):
    el  = [eligibility[i][j] for i in range(5)]
    var = pvars[prod]

    A_mp = make_matrix(av(base_MP, var["MP"]), el)
    A_dc = make_matrix(av(base_DC, var["DC"]), el)
    A_wl = make_matrix(av(base_WL, var["WL"]), el)

    w_mp, cr_mp = ahp_local_weights(A_mp, el)
    w_dc, cr_dc = ahp_local_weights(A_dc, el)
    w_wl, cr_wl = ahp_local_weights(A_wl, el)

    all_crs[prod] = {"MP": cr_mp, "DC": cr_dc, "WL": cr_wl}

    for i in range(5):
        if el[i]:
            quality_ahp[i,j] = round(w_ahp[0]*w_mp[i] + w_ahp[1]*w_dc[i] + w_ahp[2]*w_wl[i], 4)
            quality_bwm[i,j] = round(w_bwm[0]*w_mp[i] + w_bwm[1]*w_dc[i] + w_bwm[2]*w_wl[i], 4)

    print(f"  {prod}: CR_MP={cr_mp:.4f}, CR_DC={cr_dc:.4f}, CR_WL={cr_wl:.4f}")

print("\nAHP Kalite Skoru Matrisi:")
print("       " + "  ".join([f"{p:>8}" for p in products]))
for i in range(5):
    print(f"S{i+1}:  " + "  ".join([f"{quality_ahp[i,j]:8.4f}" for j in range(7)]))

# ══════════════════════════════════════════════════════════════
# 5. MO-MILP ÇÖZÜCÜ (AUGMECON)
# ══════════════════════════════════════════════════════════════
def solve_single(quality, obj):
    """Tek objective ile MILP çöz (pay-off table için)"""
    prob = pulp.LpProblem("SSOA_single", pulp.LpMinimize)
    x = pulp.LpVariable.dicts("x",
        [(i,j,t) for i in range(I) for j in range(J) for t in range(T)],
        lowBound=0)

    Z1 = pulp.lpSum(price[i,j]*x[i,j,t]
                    for i in range(I) for j in range(J) for t in range(T) if elig[i,j])
    Z2 = pulp.lpSum(leadtime[i,j]*x[i,j,t]
                    for i in range(I) for j in range(J) for t in range(T) if elig[i,j])
    Z3 = pulp.lpSum(quality[i,j]*x[i,j,t]
                    for i in range(I) for j in range(J) for t in range(T) if elig[i,j])

    if obj == 'cost':    prob += Z1
    elif obj == 'lt':    prob += Z2
    else:                prob += -Z3

    # Kısıtlar
    for j in range(J):
        for t in range(T):
            prob += pulp.lpSum(x[i,j,t] for i in range(I) if elig[i,j]) >= demand[j,t]
    for i in range(I):
        for j in range(J):
            for t in range(T):
                prob += x[i,j,t] <= capacity[i,j,t] * elig[i,j]
                prob += x[i,j,t] >= 0

    prob.solve(pulp.PULP_CBC_CMD(msg=0, timeLimit=120))
    if pulp.LpStatus[prob.status] != 'Optimal': return None
    return {
        "Z1": round(pulp.value(Z1), 2),
        "Z2": round(pulp.value(Z2), 2),
        "Z3": round(pulp.value(Z3), 4)
    }

def solve_augmecon(quality, eps2, eps3, r2, r3):
    """AUGMECON ε-constraint çözücü
    min Z1 - δ*(s2/r2 + s3/r3)
    s.t. Z2 + s2 = ε2
         Z3 - s3 = ε3
         s2, s3 >= 0
    """
    prob = pulp.LpProblem("AUGMECON", pulp.LpMinimize)
    x  = pulp.LpVariable.dicts("x",
        [(i,j,t) for i in range(I) for j in range(J) for t in range(T)],
        lowBound=0)
    s2 = pulp.LpVariable("s2", lowBound=0)
    s3 = pulp.LpVariable("s3", lowBound=0)

    Z1 = pulp.lpSum(price[i,j]*x[i,j,t]
                    for i in range(I) for j in range(J) for t in range(T) if elig[i,j])
    Z2 = pulp.lpSum(leadtime[i,j]*x[i,j,t]
                    for i in range(I) for j in range(J) for t in range(T) if elig[i,j])
    Z3 = pulp.lpSum(quality[i,j]*x[i,j,t]
                    for i in range(I) for j in range(J) for t in range(T) if elig[i,j])

    # AUGMECON objective
    prob += Z1 - DELTA * (s2/r2 + s3/r3)

    # Epsilon kısıtları (slack/surplus ile)
    prob += Z2 + s2 == eps2
    prob += Z3 - s3 == eps3

    # Talep kısıtı
    for j in range(J):
        for t in range(T):
            prob += pulp.lpSum(x[i,j,t] for i in range(I) if elig[i,j]) >= demand[j,t]

    # Kapasite + eligibility
    for i in range(I):
        for j in range(J):
            for t in range(T):
                prob += x[i,j,t] <= capacity[i,j,t] * elig[i,j]
                prob += x[i,j,t] >= 0

    prob.solve(pulp.PULP_CBC_CMD(msg=0, timeLimit=120))
    if pulp.LpStatus[prob.status] != 'Optimal': return None
    return {
        "Z1": round(pulp.value(Z1), 2),
        "Z2": round(pulp.value(Z2), 2),
        "Z3": round(pulp.value(Z3), 4)
    }

def is_dominated(s, others):
    for o in others:
        if (o['Z1']<=s['Z1'] and o['Z2']<=s['Z2'] and o['Z3']>=s['Z3'] and
           (o['Z1']<s['Z1'] or o['Z2']<s['Z2'] or o['Z3']>s['Z3'])):
            return True
    return False

def run_augmecon(quality, n_steps=8, label=""):
    print(f"\n  {label} — Pay-off table hesaplanıyor...")
    r_cost = solve_single(quality, 'cost')
    r_lt   = solve_single(quality, 'lt')
    r_qual = solve_single(quality, 'quality')

    print(f"    Min Cost:     Z1={r_cost['Z1']:,.0f}  Z2={r_cost['Z2']:,.0f}  Z3={r_cost['Z3']:,.2f}")
    print(f"    Min LeadTime: Z1={r_lt['Z1']:,.0f}  Z2={r_lt['Z2']:,.0f}  Z3={r_lt['Z3']:,.2f}")
    print(f"    Max Quality:  Z1={r_qual['Z1']:,.0f}  Z2={r_qual['Z2']:,.0f}  Z3={r_qual['Z3']:,.2f}")

    Z2_min = r_lt['Z2'];   Z2_max = r_cost['Z2']
    Z3_min = r_cost['Z3']; Z3_max = r_qual['Z3']
    r2 = Z2_max - Z2_min
    r3 = Z3_max - Z3_min

    eps2_vals = np.linspace(Z2_min*1.05, Z2_max*0.98, n_steps)
    eps3_vals = np.linspace(Z3_min*1.02, Z3_max*0.97, n_steps)

    print(f"\n  {label} — AUGMECON {n_steps}×{n_steps}={n_steps**2} iterasyon çalışıyor...")
    solutions = []
    done = 0
    for e2 in eps2_vals:
        for e3 in eps3_vals:
            r = solve_augmecon(quality, e2, e3, r2, r3)
            done += 1
            if r: solutions.append(r)
            if done % 16 == 0:
                print(f"    {done}/{n_steps**2} tamamlandı, {len(solutions)} feasible...")

    nd = [s for s in solutions if not is_dominated(s, solutions)]
    seen = set(); unique = []
    for s in nd:
        k = (round(s['Z1'],-2), round(s['Z2'],-1), round(s['Z3'],2))
        if k not in seen: seen.add(k); unique.append(s)
    unique = sorted(unique, key=lambda x: x['Z1'])

    print(f"  {label}: {len(unique)} unique non-dominated çözüm")
    return unique, r_cost, r_lt, r_qual

# ══════════════════════════════════════════════════════════════
# 6. PARETO FRONTIER ÜRETİMİ
# ══════════════════════════════════════════════════════════════
print("\n" + "="*60)
print("PARETO FRONTIER ÜRETİMİ (AUGMECON, 8×8=64 iterasyon)")
print("="*60)

ahp_pareto, ahp_cost, ahp_lt, ahp_qual = run_augmecon(quality_ahp, n_steps=8, label="AHP")
bwm_pareto, bwm_cost, bwm_lt, bwm_qual = run_augmecon(quality_bwm, n_steps=8, label="BWM")

# ══════════════════════════════════════════════════════════════
# 7. KARŞILAŞTIRMA TABLOSU
# ══════════════════════════════════════════════════════════════
print("\n" + "="*60)
print("AHP vs BWM KARŞILAŞTIRMA")
print("="*60)
metrics = [
    ("Number of Solutions", len(ahp_pareto),    len(bwm_pareto)),
    ("Min Z1 (Cost)",       ahp_cost['Z1'],     bwm_cost['Z1']),
    ("Max Z1 (Cost)",       ahp_qual['Z1'],     bwm_qual['Z1']),
    ("Min Z2 (Lead Time)",  ahp_lt['Z2'],       bwm_lt['Z2']),
    ("Max Z2 (Lead Time)",  ahp_cost['Z2'],     bwm_cost['Z2']),
    ("Max Z3 (Quality)",    ahp_qual['Z3'],     bwm_qual['Z3']),
    ("Min Z3 (Quality)",    ahp_cost['Z3'],     bwm_cost['Z3']),
]
print(f"\n{'Metric':<25} {'AHP':>15} {'BWM':>15} {'Diff%':>8}")
print("-"*68)
for lbl,a,b in metrics:
    diff_pct = (b-a)/a*100 if a!=0 else 0
    print(f"{lbl:<25} {a:>15,.2f} {b:>15,.2f} {diff_pct:>+8.2f}%")

# ══════════════════════════════════════════════════════════════
# 8. GRAFİKLER
# ══════════════════════════════════════════════════════════════
print("\nGrafikler üretiliyor...")

AHP_COLOR = '#1A5BA8'
BWM_COLOR = '#E6A817'
plt.rcParams['font.family'] = 'DejaVu Serif'

def make_plot(x_ahp, y_ahp, x_bwm, y_bwm, xlabel, ylabel, title, filename):
    fig, ax = plt.subplots(figsize=(10, 6))
    fig.patch.set_facecolor('white'); ax.set_facecolor('white')
    ahp_s = sorted(zip(x_ahp, y_ahp)); bwm_s = sorted(zip(x_bwm, y_bwm))
    ax.plot([p[0] for p in ahp_s],[p[1] for p in ahp_s],
            color=AHP_COLOR,linewidth=1.2,linestyle='--',zorder=1)
    ax.plot([p[0] for p in bwm_s],[p[1] for p in bwm_s],
            color=BWM_COLOR,linewidth=1.2,linestyle='--',zorder=1)
    ax.scatter(x_ahp,y_ahp,color=AHP_COLOR,s=75,zorder=3,
               edgecolors='white',linewidths=0.6,label='AHP')
    ax.scatter(x_bwm,y_bwm,color=BWM_COLOR,s=75,zorder=3,
               edgecolors='white',linewidths=0.6,marker='^',label='BWM')
    fp={'fontfamily':'DejaVu Serif'}
    ax.set_xlabel(xlabel,fontsize=12,**fp); ax.set_ylabel(ylabel,fontsize=12,**fp)
    ax.set_title(title,fontsize=13,fontweight='bold',pad=14,**fp)
    for lbl in ax.get_xticklabels()+ax.get_yticklabels():
        lbl.set_fontfamily('DejaVu Serif'); lbl.set_fontsize(10)
    ax.yaxis.set_major_formatter(plt.FuncFormatter(lambda x,_:f'{x:,.0f}'))
    ax.grid(True,alpha=0.2,linewidth=0.5)
    ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)
    ax.legend(fontsize=10,loc='upper left',framealpha=0.95,
              edgecolor='#CCCCCC',prop={'family':'DejaVu Serif','size':10})
    plt.tight_layout(pad=2.0)
    plt.savefig(filename,dpi=200,bbox_inches='tight',facecolor='white',format='png')
    plt.close()
    print(f"  {filename} kaydedildi.")

ahp_z1=[s['Z1']/1e6 for s in ahp_pareto]; ahp_z2=[s['Z2']/1e3 for s in ahp_pareto]
ahp_z3=[s['Z3'] for s in ahp_pareto]
bwm_z1=[s['Z1']/1e6 for s in bwm_pareto]; bwm_z2=[s['Z2']/1e3 for s in bwm_pareto]
bwm_z3=[s['Z3'] for s in bwm_pareto]

make_plot(ahp_z1,ahp_z3,bwm_z1,bwm_z3,
          "Z1 — Total Procurement Cost (₺M)","Z3 — Total Quality Score",
          "AHP vs BWM Pareto Frontier — Z1 vs Z3",
          "AHP_vs_BWM_Z1_Z3.png")

make_plot(ahp_z1,ahp_z2,bwm_z1,bwm_z2,
          "Z1 — Total Procurement Cost (₺M)","Z2 — Lead Time (×1000 bale·days)",
          "AHP vs BWM Pareto Frontier — Z1 vs Z2",
          "AHP_vs_BWM_Z1_Z2.png")

make_plot(ahp_z2,ahp_z3,bwm_z2,bwm_z3,
          "Z2 — Lead Time (×1000 bale·days)","Z3 — Total Quality Score",
          "AHP vs BWM Pareto Frontier — Z2 vs Z3",
          "AHP_vs_BWM_Z2_Z3.png")

# ══════════════════════════════════════════════════════════════
# 9. SONUÇLARI JSON'A KAYDET
# ══════════════════════════════════════════════════════════════
results = {
    "ahp_weights":    w_ahp.tolist(),
    "bwm_weights":    w_bwm.tolist(),
    "ahp_cr":         float(CR_ahp),
    "bwm_cr":         float(CR_bwm),
    "quality_ahp":    quality_ahp.tolist(),
    "quality_bwm":    quality_bwm.tolist(),
    "ahp_pareto":     ahp_pareto,
    "bwm_pareto":     bwm_pareto,
    "payoff": {
        "ahp_cost": ahp_cost, "ahp_lt": ahp_lt, "ahp_qual": ahp_qual,
        "bwm_cost": bwm_cost, "bwm_lt": bwm_lt, "bwm_qual": bwm_qual,
    }
}
with open("ssoa_results.json","w") as f:
    json.dump(results, f, indent=2)
print("\nTüm sonuçlar ssoa_results.json dosyasına kaydedildi.")
print("\n✓ Tüm hesaplamalar tamamlandı.")
print(f"  AHP: {len(ahp_pareto)} non-dominated çözüm")
print(f"  BWM: {len(bwm_pareto)} non-dominated çözüm")
