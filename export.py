"""Export the framework data from the thesis Excel files to data.json for the web page.

Usage (from the Thesis repo):
    python export.py <Solutions.xlsx> <output folder of NetworkedGame4LayerSolutions> [<Cost model.xlsx>]
    With the cost model, the page also gets the revenue assumptions (Section 5.2) and the relay costs of the co-op game.

Expected sheets (added to the Excel files when the scoring starts):
  Solutions.xlsx
    - "Scores":     Solution | Layer (N/T/H/B) | Type (e.g. N-a) | D1 .. D9 (0-3, empty = not documented) | Not documented | Criteria scored | Why (one line)
    - "Properties": Solution | Layer | topology | lanPlay | hosting | platforms | scale | exit | serverAuthority |
                    netcode | backend | euData | languages | pricing | firstRelease | publishedGames | ownStack |
                    cost <default | project type id> <1k | 10k | 100k> ...
                    Lists are separated by ";" (for example "PC; Mobile"); yes/no as yes/no.
                    ownStack: layers where the product works only with its own part (for example "T; H").
                    cost columns: estimated monthly cost per MAU (USD) of this layer at that scale (Chapter 5; costs of a package split by layer).
    - "AHP input":  the author's pairwise comparisons per project type;
                    weights are computed here with the same geometric-mean method as sheet "AHP weights";
                    the default type = mean of the four project-type weights (author, 2026-11-30)
  The layer/type names, dimensions and filters are fixed in TEMPLATE below and change only with the method.
    - "Compatibility": relay options per netcode and backend-host pairs (ok / own code / no).
Only the columns above are published; vendor notes and evidence codes stay in the private repo.
"""
import json, sys, datetime, os
from openpyxl import load_workbook

TEMPLATE = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'data.json')
LISTS = {'topology', 'hosting', 'platforms', 'exit', 'netcode', 'backend', 'languages', 'ownStack'}
BOOLS = {'lanPlay', 'serverAuthority', 'euData'}
# Revenue per MAU and month, [typical game, successful game] (Section 3.5, decisions 2026-12-03, option B): PC types = Steam games per type
# (Gamalytic lifetime revenue / SteamCharts player-months, median playtime profile of the type for both cases); typical = median game,
# successful = upper-quartile game (data/Steam revenue check.xlsx, sheet Per type). Mobile: ARPDAU incl. ads x DAU/MAU x 30:
# typical = median $0.043 x 5.86%, successful = upper quartile $0.1844 x 7.98% (GameAnalytics, Oct 2026).
REV_PC = {'indie-coop': [0.45, 0.57], 'comp-shooter': [0.29, 0.39], 'mmo-world': [1.04, 1.79]}
REV_MOBILE = [round(0.043 * 0.0586 * 30, 4), round(0.1844 * 0.0798 * 30, 4)]
PROFILE_IDS = {'Indie co-op': 'indie-coop', 'Competitive shooter': 'comp-shooter', 'Mobile free-to-play': 'mobile-f2p',
               'MMO-scale persistent world': 'mmo-world', 'Default (mean of the four)': 'default'}


def rows(ws):
    it = ws.iter_rows(values_only=True)
    head = [str(h).strip() if h is not None else '' for h in next(it)]
    for r in it:
        if r and r[0] not in (None, ''):
            yield dict(zip(head, r))


def as_list(v):
    # 'none' = checked and nothing offered (an empty list), unlike an empty cell (not documented)
    if isinstance(v, str) and v.strip().lower() == 'none': return []
    return [x.strip() for x in str(v).split(';') if x.strip()] if v not in (None, '') else None


def as_bool(v):
    if v in (None, ''): return None
    return str(v).strip().lower() in ('yes', 'true', '1', 'y')


TYPEIDS = {'Indie co-op': ('indie-coop', 'Indie co-op game'), 'Competitive shooter': ('comp-shooter', 'Competitive shooter'),
           'Mobile free-to-play': ('mobile-f2p', 'Mobile free-to-play game'), 'MMO-scale persistent world': ('mmo-world', 'Persistent online world (MMO scale)')}


def ahp_types(wb):
    import math
    ws = wb['AHP input']; rows_ = list(ws.iter_rows(values_only=True))
    hi = next(i for i, r in enumerate(rows_) if r and r[0] == '#'); head = rows_[hi]
    pairs = [r for r in rows_[hi + 1:] if isinstance(r[0], int)]
    names = list(dict.fromkeys([r[1] for r in pairs] + [r[2] for r in pairs]))
    out, allw = [], []
    for t, (tid, tname) in TYPEIDS.items():
        c = head.index(f'{t}: more important')
        M = [[1.0] * 9 for _ in range(9)]
        for r in pairs:
            i, j = names.index(r[1]), names.index(r[2])
            ch, k = r[c], float(r[c + 1])
            v = k if ch == 'A' else (1 / k if ch == 'B' else 1.0)
            M[i][j], M[j][i] = v, 1 / v
        g = [math.prod(row) ** (1 / 9) for row in M]; w = [x / sum(g) for x in g]
        allw.append(w); out.append({'id': tid, 'name': tname, 'weights': {str(d + 1): round(w[d], 4) for d in range(9)}})
    dflt = [sum(w[d] for w in allw) / len(allw) for d in range(9)]
    return [{'id': 'default', 'name': 'Default (average of the four project types)', 'weights': {str(d + 1): round(dflt[d], 4) for d in range(9)}}] + out


def cost_model(path):
    """Revenue per MAU inputs (DAU/MAU per project type) and relay costs per MAU (co-op, and per project type) from Cost model.xlsx."""
    wb = load_workbook(path, data_only=True)
    ws = wb['Profiles']; head = [c.value for c in ws[1]]
    dau = next(r for r in ws.iter_rows(values_only=True) if r[0] == 'DAU / MAU')
    per = {t: (REV_MOBILE if t == 'mobile-f2p' else REV_PC[t]) for t in PROFILE_IDS.values() if t != 'default'}
    per['default'] = [round(sum(v[k] for v in per.values()) / len(per), 4) for k in (0, 1)]
    revenue = {'perMau': per, 'source': 'PC types: Steam games per type (Gamalytic, SteamCharts); mobile: GameAnalytics, in-app purchases + ads'}
    relay = {}
    for r in list(wb['Relay costs (co-op)'].iter_rows(values_only=True))[1:]:
        if r[0]: relay[r[0]] = {'1k': (r[1] or 0) / 1000, '10k': (r[2] or 0) / 10000, '100k': (r[3] or 0) / 100000}
    # relay costs per project type (a team can choose a player-hosted game for any type); default = mean of the four types
    COSTTYPE = {'co-op': 'indie-coop', 'shooter': 'comp-shooter', 'mobile': 'mobile-f2p', 'mmo': 'mmo-world'}
    by = {}
    if 'Relay costs (by type)' in wb.sheetnames:
        for r in list(wb['Relay costs (by type)'].iter_rows(values_only=True))[1:]:
            if r[0] and r[1] in COSTTYPE:
                by.setdefault(COSTTYPE[r[1]], {})[r[0]] = {'1k': (r[2] or 0) / 1000, '10k': (r[3] or 0) / 10000, '100k': (r[4] or 0) / 100000}
        if by:
            names = list(next(iter(by.values())).keys())
            by['default'] = {n: {k: sum(by[t][n][k] for t in by if t != 'default') / 4 for k in ('1k', '10k', '100k')} for n in names}
    return revenue, relay, by


def main(sol_path, out_dir, cost_path=None):
    base = json.load(open(TEMPLATE, encoding='utf-8'))
    wb = load_workbook(sol_path, data_only=True)
    props = {(r['Solution'], r['Layer']): r for r in rows(wb['Properties']) if r.get('Layer') in ('N', 'T', 'H', 'B')}
    # R3 traceability: every criterion behind a score with value, score, basis (test / document / judgment), source and check date
    lut = {'basis': [], 'source': [], 'checked': []}
    def ix(kind, v):
        v = str(v or ''); L = lut[kind]
        if v not in L: L.append(v)
        return L.index(v)
    trace = {}
    if 'Trace' in wb.sheetnames:
        for t in rows(wb['Trace']):
            if t.get('Layer') not in ('N', 'H', 'B') or not t.get('Criterion'): continue
            sc = t.get('Score 0-3')
            trace.setdefault((t['Solution'], t['Layer']), []).append(
                [int(str(t['Dimension'])[1:]), t['Criterion'], str(t.get('Value') or ''), None if sc in (None, '', 'not documented') else float(sc),
                 ix('basis', t.get('Basis')), ix('source', t.get('Source')), ix('checked', t.get('Checked')), str(t.get('Note') or '')])
    sols = []
    for i, r in enumerate([x for x in rows(wb['Scores']) if x.get('Layer') in ('N', 'T', 'H', 'B')], 1):
        key = (r['Solution'], r['Layer'])
        p = props.get(key, {})
        pr = {}
        for k, v in p.items():
            if k in ('Solution', 'Layer') or v in (None, ''): continue
            if k in LISTS: pr[k] = as_list(v)
            elif k in BOOLS: pr[k] = as_bool(v)
            elif k.startswith('cost '):
                _, t, sc = k.split(' '); pr.setdefault('costPerMau', {}).setdefault(t, {})[sc] = float(v)
            elif k == 'scale' or k == 'publishedGames': pr[k] = int(v)
            else: pr[k] = v
        # F13: first release at least 1.5 years before export and at least 2 published games
        fr, pg = p.get('firstRelease'), p.get('publishedGames')
        if fr and pg is not None:
            fr = fr if isinstance(fr, datetime.datetime) else datetime.datetime.fromisoformat(str(fr))
            pr['mature'] = (datetime.datetime.now() - fr).days >= 548 and int(pg) >= 2
        scores = {str(d): float(r[f'D{d}']) for d in range(1, 10) if r.get(f'D{d}') not in (None, '')}
        sols.append({'id': f's{i}', 'name': r['Solution'], 'layer': r['Layer'], 'type': r['Type'],
                     'scores': scores, 'notDocumented': int(r.get('Not documented') or 0), 'criteriaScored': int(r.get('Criteria scored') or 0),
                     'props': pr, 'why': r.get('Why') or '', 'trace': trace.get(key, [])})
    types = ahp_types(load_workbook(sol_path))
    # compatibility pairs (Section 4.5): relay options of a netcode and backend-host pairs
    comp = []
    for r in rows(load_workbook(sol_path, data_only=True)['Compatibility']):
        note = str(r.get('Notes') or '')
        kind = 'relay' if note.startswith('transport or relay option') else None if note.startswith('reference') else 'host'
        if not kind: continue
        st = {'official': 'ok', 'works (kind not stated)': 'ok', 'community or own code': 'own code', 'not possible': 'no', 'not documented': 'not documented'}.get(str(r.get('Status') or ''), 'not checked')
        comp.append({'a': r['Solution A'], 'b': r['Solution B'], 'kind': kind, 'status': st})
    base['compat'] = comp
    base['traceKeys'] = lut
    # transport and relay options per networking solution (Table 4.4)
    tro = []
    for r in rows(load_workbook(sol_path, data_only=True)['Transport options']):
        if not r.get('Networking solution') or not r.get('Option'): continue
        tro.append({'n': r['Networking solution'], 'opt': r['Option'], 'kind': r.get('Kind'), 'rtt': r.get('Added RTT (ms)'), 'support': r.get('Support'), 'note': r.get('Note') or '', 'via': r.get('Runs on transport') or ''})
    base['transports'] = tro
    base['solutions'], base['projectTypes'] = sols, types
    if cost_path:
        base['revenue'], base['relayCost'], base['relayCostByType'] = cost_model(cost_path)
    base['meta'].update({'generated': datetime.date.today().isoformat(), 'sample': False, 'note': ''})
    out = os.path.join(out_dir, 'data.json')
    json.dump(base, open(out, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print(f'{len(sols)} solution rows, {len(types)} project types -> {out}')


if __name__ == '__main__':
    if len(sys.argv) not in (3, 4): sys.exit(__doc__)
    main(*sys.argv[1:])
