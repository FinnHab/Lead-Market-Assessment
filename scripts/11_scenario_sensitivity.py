"""
11 - Scenario sensitivity of regulatory reach (Table S2; Methods, Scale). Reuses model 01 unchanged.
Run from the scripts/ directory: python 11_scenario_sensitivity.py
Writes ../outputs/11_scenario_sensitivity.xlsx.
Node N = volume at node x N per tonne.
  N per tonne: domestic part scaled with N use per tonne (A: -22 %; B: area/production, N per ha constant);
               imported part unchanged; import share at each node unchanged.
  Volume:      A unchanged; B from projected use (feed use, livestock, food use of cereals, oilseed use).
Scenario A: Stepanyan et al. 2026 (J. Agric. Econ.), EU mineral N use -22 % (p. 7).
Scenario B: EU agricultural outlook 2025-2035 (DG AGRI, Dec. 2025); printed page numbers in comments.
"""
import importlib.util, os
HERE = os.path.dirname(os.path.abspath(__file__))
spec = importlib.util.spec_from_file_location('m01', os.path.join(HERE, '01_scale_results.py'))
m = importlib.util.module_from_spec(spec); spec.loader.exec_module(m)
H2 = m.H2_PER_N
dom = m.compute_domestic_n(m.load_ifa_eu27(), m.load_eurostat_eu27())
fl = m.compute_n_flow_allocation(dom, m.load_balance_sheets())
af = m.compute_animal_feed(dom, fl); pn = m.compute_processing_nodes(dom); rep = m.compute_regulatory_entry_points(pn, af)
CROPS = list(dom); W, BA, MA, OC, RA, SS, SB, PO, GR, SI, PC, VE = CROPS
IMP_VOL = {W: 12_114_068, MA: 20_043_616, BA: 1_830_785, OC: 400_000}
SPECIES = ['Dairy', 'Beef', 'Pigs', 'Broilers', 'Layers', 'Other']
ONE = {s: 1 for s in SPECIES}
Y = 10

def q_factor(c, d, p):
    """N per tonne used, relative to 2023: domestic N/t scaled by d/p, imported N/t and import share unchanged."""
    dn, imp = dom[c]['dom_n'], m.IMPORT_N.get(c, 0)
    return (dn * d / p + imp) / (dn + imp)

def run(S):
    p = S.get('p', {c: 1 for c in CROPS})
    if 'target_total' in S:
        base = sum(dom[c]['dom_n'] for c in CROPS)
        k = S['target_total'] * base / sum(dom[c]['dom_n'] * p[c] for c in CROPS)
        d = {c: p[c] * k for c in CROPS}
    else:
        k = 1; d = dict(S.get('d', {c: 1 for c in CROPS})); d[GR] = d[SI] = p[GR] = p[SI] = 1
    q = {c: q_factor(c, d[c], p[c]) for c in CROPS}
    f, r = S.get('f', ONE), S.get('r', {})
    R = lambda s, cat: r.get(s, {}).get(cat, 1)
    wavg = lambda cs: sum(fl[c]['n_feed'] * q[c] for c in cs) / sum(fl[c]['n_feed'] for c in cs)
    qc, qo = wavg([W, BA, MA, OC]), wavg([RA, SS])
    qmap = {'Wheat': q[W], 'Maize': q[MA], 'Barley': q[BA], 'Soya': q[SS], 'OtherOil': q[RA]}
    cat = {'Wheat': 'cer', 'Maize': 'cer', 'Barley': 'cer', 'Soya': 'oil', 'OtherOil': 'oil'}
    cs = af['icf_n_cropspec']; key = {'Broilers': 'Broilers', 'Layers': 'Laying hens', 'Pigs': 'Pigs'}
    # concentrate N by species and category (cer/oil), base and scenario (before calibration)
    conc0, conc1 = {}, {}
    for s, k2 in key.items():
        for ct in ('cer', 'oil'):
            icf0 = sum(cs[c][k2] for c in cs if cat[c] == ct)
            icf1 = sum(cs[c][k2] * qmap[c] for c in cs if cat[c] == ct) * R(s, ct) * f[s]
            sh = icf0 / sum(cs[c][k2] for c in cs)
            res0 = {'Broilers': af['residual_broiler'], 'Layers': af['residual_layer'], 'Pigs': af['residual_pigs']}[s] * sh
            conc0[(s, ct)] = icf0 + res0
            conc1[(s, ct)] = icf1 + res0 * (qc if ct == 'cer' else qo) * R(s, ct) * f[s]
    for s, fm, comp, res in [('Dairy', af['dairy_icf_fm'], af['gleam_dairy_comp'], af['residual_dairy']),
                             ('Beef', af['beef_icf_fm'], af['gleam_beef_comp'], af['residual_beef'])]:
        a, b = comp['Grains'], comp['Oilmeal']
        for ct, share, nt, qq in [('cer', a, af['NT_CEREAL_BASKET'], qc), ('oil', b, af['NT_OILMEAL_BASKET'], qo)]:
            icf0 = fm * share * nt; res0 = res * share / (a + b)
            conc0[(s, ct)] = icf0 + res0
            conc1[(s, ct)] = (icf0 + res0) * qq * R(s, ct) * f[s]
    oth0 = af['icf_n_other']
    conc0[('Other', 'cer')] = oth0 * .5; conc0[('Other', 'oil')] = oth0 * .5
    conc1[('Other', 'cer')] = oth0 * .5 * qc * R('Other', 'cer') * f['Other']
    conc1[('Other', 'oil')] = oth0 * .5 * qo * R('Other', 'oil') * f['Other']
    # optional calibration of total concentrate feed volume to DG AGRI feed use (cereals, oilmeals)
    if 'conc_target' in S:
        for ct, tgt in S['conc_target'].items():
            vol1 = sum(conc1[k3] / (qc if ct == 'cer' else qo) for k3 in conc1 if k3[1] == ct)  # volume index
            vol0 = sum(conc0[k3] for k3 in conc0 if k3[1] == ct)
            lam = tgt * vol0 / vol1
            for k3 in conc1:
                if k3[1] == ct: conc1[k3] *= lam
    # ICF share of concentrates (for node 10.9): ICF part scales like the species' concentrate
    icf_base = {'Pigs': af['icf_n_pig'], 'Broilers': af['icf_n_broiler'], 'Layers': af['icf_n_layer'],
                'Dairy': af['icf_n_dairy'], 'Beef': af['icf_n_beef'], 'Other': af['icf_n_other']}
    conc_s0 = {s: conc0[(s, 'cer')] + conc0[(s, 'oil')] for s in SPECIES}
    conc_s1 = {s: conc1[(s, 'cer')] + conc1[(s, 'oil')] for s in SPECIES}
    icf1 = {s: icf_base[s] * conc_s1[s] / conc_s0[s] for s in SPECIES}
    # roughage
    rf = S.get('rough_f', f)
    rough = {s: (af['rough_n']['Grass'][s] * q[GR] * R(s, 'grass') + af['rough_n']['Silage'][s] * q[SI] * R(s, 'sil')) * rf[s]
             for s in ('Dairy', 'Beef', 'Other')}
    SU, OU = 1 / 0.682 - 1, 1 / 0.290 - 1
    soy, oth = af['icf_n']['Soya'], af['icf_n']['OtherOil']
    def upl(sp, s):
        o0 = conc0[(s, 'oil')]; o1 = conc1[(s, 'oil')]
        return (soy[sp] * SU + oth[sp] * OU) * (o1 / o0)
    meat = sum(conc_s1[s] for s in ('Pigs', 'Broilers', 'Beef')) + rough['Beef'] + upl('Pigs', 'Pigs') + upl('Broilers', 'Broilers') + upl('Beef', 'Beef')
    dairy = conc_s1['Dairy'] + rough['Dairy'] + upl('Dairy', 'Dairy')
    eggs = conc_s1['Layers'] + upl('Laying hens', 'Layers')
    icf_tot = sum(icf1.values())
    feed = icf_tot + rep['oilseed_delta'] * icf_tot / af['icf_n_total']
    nt = lambda c: (dom[c]['dom_n'] + m.IMPORT_N.get(c, 0)) / (dom[c]['es_prod'] + IMP_VOL.get(c, 0))
    V = S.get('vol', {})
    mills = V.get('flour', 1) * 46e6 * (.8 * nt(W) * q[W] + .15 * nt(MA) * q[MA] + .05 * nt(OC) * q[OC]) + V.get('starch', 1) * 16.7e6 * (.55 * nt(MA) * q[MA] + .45 * nt(W) * q[W])
    oils = pn['rape_n'] * q[RA] * V.get('rape', 1) + pn['osun_n'] * q[SS] * V.get('osun', 1)
    sugar = pn['nace108_n'] * d[SB]; beer = pn['nace110_n'] * q[BA] * V.get('malt', 1)  # beet processed = EU beet production
    return {'Meat': meat, 'Dairy': dairy, 'Feed': feed, 'Oils': oils, 'Mills': mills, 'Eggs': eggs, 'Sugar': sugar, 'Beer': beer}, k, conc_s1, conc_s0, rough

# ---------------- scenarios
SSF = (9.0 * 1.002 ** Y + 2.9 * 1.007 ** Y) / 11.9  # sunflower +0.2 %/yr, soya +0.7 %/yr (p. 25); 2023-25 levels 9.0 / 2.9 Mt
SBA = 1.42 / 1.45              # sugar beet area 2025/26 -> 2035 (p. 29)
SBP = (1 - .011) ** Y          # sugar beet production -1.1 %/yr (p. 29)
SC = {
 'A': dict(target_total=.78),                                   # N use -22 %, structure unchanged
 'B': dict(
    # d = domestic N use factor (N per ha constant -> area factor; production factor where no area is reported)
    d={W: 23.0 / 23.3, BA: 1, MA: 1, OC: 1.003 ** Y, RA: 1, SS: SSF, SB: SBA, PO: 1, PC: 1 - .072, VE: 1 - .072},  # pp. 23-25, 29
    p={W: 1.003, BA: 1, MA: 1, OC: 1.003 ** Y, RA: 1, SS: SSF, SB: SBP, PO: 1, PC: 1, VE: 1},                       # pp. 24-25, 29
    f={'Dairy': 1.001 ** Y, 'Beef': 1 - .092, 'Pigs': (1 - .0075) ** Y, 'Broilers': 1.007 ** Y,
       'Layers': 1.005 ** Y, 'Other': 1},                                                                          # pp. 33, 39, 41-43
    conc_target={'cer': 1 - .036, 'oil': 1 - .012},                                                                # feed use, p. 27
    rough_f={'Dairy': (1 - .011) ** Y, 'Beef': 1 - .092, 'Other': 1},                                             # dairy cows p. 33, beef p. 39
    vol={'flour': 1.002,                                                                                           # food use of cereals, p. 24
         'rape': 1 - .045, 'osun': (13.6 * 1.006 + 8.9 * 1.027) / 22.5}),                                          # oilseed use, p. 25
}
if __name__ == '__main__':
    b, *_ = run({})
    mn, mx = min(b.values()), max(b.values())
    print('Base', {n: round(v * H2 / 1000) for n, v in b.items()})
    for name, S in SC.items():
        nodes, k, c1, c0, rough = run(S)
        mn, mx = min(nodes.values()), max(nodes.values())
        sc = {n: (v - mn) / (mx - mn) for n, v in nodes.items()}
        order = sorted(list(nodes)[:5], key=lambda n: -nodes[n])
        trio = sum(nodes[n] for n in ('Meat', 'Dairy', 'Mills'))
        conc_chg = sum(c1.values()) / sum(c0.values()) - 1
        print(f"\n{name} (k={k:.3f}; compound-feed N {conc_chg:+.1%})")
        print('  ' + ' | '.join(f"{n} {nodes[n]*H2/1000:.0f} ({nodes[n]/b[n]-1:+.1%}) s={sc[n]:.3f}" for n in list(nodes)[:5]))
        print(f"  Order: {' > '.join(order)};  Meat + dairy + grain milling {trio*H2/1000:,.0f} kt H2 ({trio/sum(b[n] for n in ('Meat','Dairy','Mills'))-1:+.1%})")
    # ---------------- write Table S2 values
    import openpyxl
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Table_S2'
    ws.append(['Node', '2023 (kt H2)', 'Scenario A (kt H2)', 'Change A', 'Scenario B (kt H2)', 'Change B'])
    res = {name: run(S)[0] for name, S in SC.items()}
    for n in b:
        ws.append([n, round(b[n] * H2 / 1000), round(res['A'][n] * H2 / 1000), round(res['A'][n] / b[n] - 1, 4),
                   round(res['B'][n] * H2 / 1000), round(res['B'][n] / b[n] - 1, 4)])
    t0 = sum(b[n] for n in ('Meat', 'Dairy', 'Mills'))
    tA = sum(res['A'][n] for n in ('Meat', 'Dairy', 'Mills')); tB = sum(res['B'][n] for n in ('Meat', 'Dairy', 'Mills'))
    ws.append(['Meat + dairy + grain milling', round(t0 * H2 / 1000), round(tA * H2 / 1000), round(tA / t0 - 1, 4),
               round(tB * H2 / 1000), round(tB / t0 - 1, 4)])
    out = os.path.join(HERE, '..', 'outputs', '11_scenario_sensitivity.xlsx')
    wb.save(out); print('saved', out)
