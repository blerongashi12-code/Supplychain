import sys
sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter as L

SRC, OUT = sys.argv[1], sys.argv[2]
import os
import json
import re
SRC_LIST = [p_ for p_ in SRC.split(';') if p_]   # mehrere Exporte (alt;neu) – bei gleicher Runde gewinnt der spätere
FIN_PATH = sys.argv[3] if len(sys.argv) > 3 else os.path.join(os.path.dirname(os.path.abspath(SRC_LIST[-1])), 'FinanceReport.xlsx')
PREV_FC = sys.argv[4] if len(sys.argv) > 4 else None   # vom Team gespeicherte Excel der letzten Runde → Forecast wird archiviert
_fws = openpyxl.load_workbook(FIN_PATH, data_only=True).worksheets[0]
_fh = [c.value for c in _fws[1]]
FIN_ROUND = _fh[-1]                 # letzte Runde im Report (Ist)
PLAN_ROUND = FIN_ROUND + 1          # Runde, die geplant wird
PREV = FIN_ROUND - 1                # Vorrunde (Vergleich)
_frows = [r_ for r_ in _fws.iter_rows(min_row=2, values_only=True) if r_[0]]
FIN_ALL = {rd: {str(r_[0]).strip(): r_[j] for r_ in _frows} for j, rd in enumerate(_fh) if j > 0}
FINR = FIN_ALL[FIN_ROUND]
ROI_HIST = {rd: FIN_ALL[rd]['ROI'] for rd in FIN_ALL}
_srcs = [openpyxl.load_workbook(p_, data_only=True) for p_ in SRC_LIST]
EMPN = f'Empfehlung R{PLAN_ROUND}'
DSN = f'Daten R{PREV}-R{FIN_ROUND}'


def rows(name):
    out = {}
    for wb_ in _srcs:
        if name not in wb_.sheetnames:
            continue
        r_ = list(wb_[name].iter_rows(values_only=True))
        h = [str(x).strip() for x in r_[0]]
        for x in r_[1:]:
            d = dict(zip(h, x))
            if d.get('Round') is None:
                continue
            out[tuple(v for v in d.values() if isinstance(v, str)) + (d['Round'],)] = d
    return list(out.values())


def RL(t):
    """Spaltenköpfe der Vorlage: R0/R1/R2 → Vorrunde / letzte Runde / Planrunde."""
    return (t.replace('R2', '§P').replace('R1', '§F').replace('R0', '§V')
            .replace('§P', f'R{PLAN_ROUND}').replace('§F', f'R{FIN_ROUND}').replace('§V', f'R{PREV}'))


def de(x, d=1, suf=''):
    """Zahl deutsch formatiert (für Texte)."""
    t = f'{x:,.{d}f}'.replace(',', '§').replace('.', ',').replace('§', '.')
    return t + suf


def pc(x, d=1):
    return de(100 * x, d, ' %')


from statistics import NormalDist as _ND


def exp_overflow(mu, sig, cap):
    """Erwartete Overflow-Paletten E[max(0, X − Plätze)] für X ~ Normal(Ø, σ)."""
    z = (cap - mu) / sig
    return sig * (_ND().pdf(z) - z * (1 - _ND().cdf(z)))


def sig_ratio(w):
    """σ/Ø so, dass der Ist-Overflow der Runde herauskommt (Lager-Zeile aus Export Warehouse)."""
    mu, cap, ovf = w['Usage'], w['Capacity'], w['Usage'] * w['Overflow (%)']
    if not ovf:
        return None
    lo, hi = 1.0, 3000.0
    for _ in range(200):
        m = (lo + hi) / 2
        lo, hi = (lo, m) if exp_overflow(mu, m, cap) > ovf else (m, hi)
    return m / mu


comp = {(x['Component'], x['Round']): x for x in rows('Component')}
prod = [x for x in rows('Product') if x['Round'] == FIN_ROUND]
SUPC = {x['Component']: x['Supplier'] for x in rows('Supplier - Component') if x['Round'] == FIN_ROUND}
WH = {(x['Warehouse'], x['Round']): x for x in rows('Warehouse, Salesarea')}
BL = {x['Round']: x for x in rows('Bottling line')}
RMW, FGW = WH[('Raw materials warehouse', FIN_ROUND)], WH[('Finished goods warehouse', FIN_ROUND)]
SIG = {wh: [(rd, sig_ratio(WH[(wh, rd)])) for rd in (PREV, FIN_ROUND) if (wh, rd) in WH and sig_ratio(WH[(wh, rd)])]
       for wh in ('Raw materials warehouse', 'Finished goods warehouse')}
TMETH = f'Fix = Supplier-Info × 1,10; var = (Ist R{FIN_ROUND} je Lieferung − Fix) ÷ TU je Lieferung'

# Forecast-Archiv: je Runde der Forecast, mit dem das Team gespielt hat (aus der gespeicherten Excel), für „Forecast vs Ist“
import datetime as _dt
ARCH_PATH = os.path.join(os.path.dirname(os.path.abspath(OUT)), 'forecast_archive.json')
ARCH = json.load(open(ARCH_PATH, encoding='utf-8')) if os.path.exists(ARCH_PATH) else {}


def _archive(path):
    w = openpyxl.load_workbook(path, data_only=True)
    q = w['P&L Forecast']
    rd = int(re.search(r'Runde (\d+)', str(q['A1'].value)).group(1))
    if not isinstance(q['E34'].value, (int, float)):
        print('⚠ Forecast-Excel ohne berechnete Werte – in Excel öffnen, speichern, erneut laufen lassen:', path)
        return
    pl = {str(q[f'A{r_}'].value).strip(): q[f'E{r_}'].value for r_ in range(5, 34)
          if q[f'A{r_}'].value and isinstance(q[f'E{r_}'].value, (int, float))}
    sc = w['SCM Rechnung']
    drv = {}
    for r_ in range(5, 10):
        v = {L(j): sc.cell(row=r_, column=j).value for j in range(1, 28)}
        drv[str(v['A'])] = dict(sup=v['B'], tu=v['C'], lot_wk=v['H'], lot_tu=v['I'], deliv=v['K'], ss_wk=v['N'], avg_tu=v['P'],
                                peak_tu=v['Q'], agreed=v['T'], eff=v['U'], rej=v['X'], transport=v['AA'] if isinstance(v['AA'], (int, float)) else None)
    lv = w['Lieferantenvergleich']
    for top in (4, 44, 84, 124, 164):
        cn = lv.cell(row=top, column=1).value
        if cn not in drv or drv[cn]['transport'] is not None:
            continue
        lab = {}
        for r_ in range(top + 1, top + 40):
            lab.setdefault(lv.cell(row=r_, column=1).value, r_)
        for j in range(2, 9):
            if lv.cell(row=lab['Lieferant'], column=j).value == drv[cn]['sup']:
                drv[cn]['transport'] = lv.cell(row=lab['Transport je Runde'], column=j).value
    ops = {}
    for r_ in range(5, 40):
        a_ = str(w['Operations'].cell(row=r_, column=1).value or '')
        for key_, start_ in (('rm', 'Palettenplätze Rohwarenlager'), ('fg', 'Palettenplätze Fertigwarenlager'), ('proj', 'Projektkosten')):
            if a_.startswith(start_):
                ops[key_] = w['Operations'].cell(row=r_, column=7).value
    ci = {}
    for r_ in range(5, 60):
        if w['Purchasing'].cell(row=r_, column=1).value == 'Contract index':
            ci[w['Purchasing'].cell(row=r_, column=2).value] = w['Purchasing'].cell(row=r_, column=7).value
    ARCH[str(rd)] = dict(quelle=os.path.basename(path), stand=_dt.datetime.fromtimestamp(os.path.getmtime(path)).strftime('%d.%m.%Y %H:%M'),
                         roi=q['E34'].value, pl=pl, drv=drv, ops=ops, ci=ci, rm_avg=sc['P10'].value, rm_peak=sc['Q10'].value)
    json.dump(ARCH, open(ARCH_PATH, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print(f'Forecast Runde {rd} archiviert aus {os.path.basename(path)} (ROI {q["E34"].value:.4f})')


if PREV_FC:
    _archive(PREV_FC)

COMPS = [  # key, label, supplier, unit, TU size, filter for dependent products, method
    ('Pack 1 liter', 'Pack 1 liter', SUPC['Pack 1 liter'], 'Stk', 17280, lambda p: '1 liter' in p, TMETH),
    ('PET', 'PET', SUPC['PET'], 'Stk', 1080, lambda p: 'PET' in p, TMETH),
    ('Orange', 'Orange', SUPC['Orange'], 'l', 1000, lambda p: True, TMETH),
    ('Mango', 'Mango', SUPC['Mango'], 'l', 1000, lambda p: 'Mango' in p, TMETH),
    ('Vitamin C', 'Vitamin C', SUPC['Vitamin C'], 'l', 1000, lambda p: 'C-power' in p, TMETH),
]
# Verträge der letzten Runde = Ist (Endstand Negotiate R2, Wissensbasis 4-FINAL). Nach jeder Runde hier nachziehen.
CUR = {
    5: dict(name='Brit Pack', country='United Kingdom', mode='Truck', ci=1.0208, q='High', lt=5, cert=1, cap=0.20, pt=8, tu='Pallet', agreed=0.95,
            win=4 / 24, wtxt='4 hours', start='When ordering', trans=18, ship=100, ftl=400),
    6: dict(name='Philyp Jones Plastics', country='The Netherlands', mode='Truck', ci=1.0298, q='High', lt=5, cert=1, cap=0.05, pt=8, tu='Pallet', agreed=0.96,
            win=1, wtxt='1 day', start='When ordering', trans=20, ship=100, ftl=500),
    7: dict(name='Miami Oranges', country='United States', mode='Boat', ci=1.0191, q='High', lt=30, cert=1, cap=0.38, pt=8, tu='IBC', agreed=0.99,
            win=4 / 24, wtxt='4 hours', start='When ordering', trans=40, ship=125, ftl=1000),
    8: dict(name='Dalima Mango', country='Nigeria', mode='Truck', ci=1.0301, q='High', lt=15, cert=1, cap=0.04, pt=8, tu='IBC', agreed=0.95,
            win=1, wtxt='1 day', start='When ordering', trans=50, ship=125, ftl=1250),
    9: dict(name='SYI', country='The Netherlands', mode='Truck', ci=1.0558, q='High', lt=4, cert=0, cap=0.29, pt=8, tu='IBC', agreed=0.98,
            win=4 / 24, wtxt='4 hours', start='When ordering', trans=20, ship=100, ftl=500),
}
CI_PREV_PACK = 0.994
DALIMA_CI, DALIMA_CI_EST = 1.0301, False   # Vertrag R3 (Middle · 95 % · 1 day · 8 Wo): R4-Calculate High = 1,0301 minus Quality-Aufschlag 0,0080 (R3-Messung)
for _s, _c in CUR.items():
    assert SUPC[COMPS[_s - 5][0]] == _c['name'], ('Lieferant im Export ≠ CUR', _s, _c['name'])


def ist_tuple(s_):
    c_ = CUR[s_]
    return (c_['name'], c_['ci'], c_['q'], c_['lt'], 'Ja' if c_['cert'] else 'Nein', c_['country'], c_['mode'], f"{c_['cap']:.0%}",
            c_['pt'], c_['tu'], c_['agreed'], c_['wtxt'])


def lv_cur(s_):
    return {k: v for k, v in CUR[s_].items() if k != 'wtxt'}

REC_LOT_TU = [30, 360, 75, 15, 4]          # Vorschlag Lot in Trade Units (RM-Plätze bleiben fix → nur Kapitalkosten)
REC_SS_WK = [1.5, 1.5, 2.0, 2.0, 2.0]      # Vorschlag Safety Stock (Wochen) an SCM

ARIAL = 'Arial'
F = lambda **k: Font(name=ARIAL, size=10, **k)
BLUE = F(color='0000FF')
GREEN = F(color='008000')
BOLD = F(bold=True)
TITLE = Font(name=ARIAL, size=14, bold=True)
YELLOW = PatternFill('solid', fgColor='FFFF00')
HEAD = PatternFill('solid', fgColor='D9E1F2')
thin = Side(style='thin', color='BFBFBF')
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical='top')

EUR = '#,##0 €;(#,##0 €);-'
EUR2 = '#,##0.00 €;(#,##0.00 €);-'
EUR4 = '0.0000 €;(0.0000 €);-'
NUM = '#,##0;(#,##0);-'
NUM1 = '#,##0.0;(#,##0.0);-'
NUM2 = '#,##0.00;(#,##0.00);-'
PCT = '0.0%;(0.0%);-'
PCT2 = '0.00%;(0.00%);-'

wb = openpyxl.Workbook()
FIRST, LAST = 5, 9  # data rows on all component sheets
LV_LABELS = ['Lieferant', 'Country', 'Transport mode', 'Contract index', 'Quality (High/Middle/Poor)', 'Lead time (Tage)',
             'Certification (1 = ja, 0 = nein)', 'Free capacity', 'Payment term (Wochen)', 'Start payment term', 'Trade unit',
             'Agreed delivery reliability', 'Delivery window (Tage)', 'Var. Transport je TU (€)', 'Kosten je Sendung (€)',
             'Transport je FTL/Tank (€)', 'Preis je Einheit (€)',
             'Erwartete Rejection', 'Effektive Liefertreue', 'Bedarf je Runde', 'Einkauf je Runde', 'Transport je Runde',
             'Puffer-Bedarf (Wochen)', 'Puffer-Kosten je Runde', 'Rejection-Kosten je Runde', 'Zahlungsziel-Vorteil je Runde',
             'Verfügbarkeitsrisiko (ungedeckte Wochen)', 'Risikokosten je Runde', 'Zusatzkosten Trade Unit je Runde', 'TCO je Runde', 'Δ TCO vs. aktuell',
             'Tolerierbare Mehr-Breakdowns (h/Wo) bis Break-even', 'K.o.-Kriterium', 'Verhandelte Deals netto je Runde (Negotiate)', 'TCO für Ranking (K.o. ausgeschl., − Deals, + Wechselhürde)',
             'Bewertung']
LV_TOP = {5: 4, 6: 44, 9: 84, 8: 124, 7: 164}  # Daten-Zeile der Komponente -> Kopfzeile des Blocks


SENS_LAMBDAS = [0, 5, 10, 15, 20, 25, 50, 75, 100, 150, 200, 300]
SENS_CAPS = [500, 600, 700, 800, 900, 1000, 1100, '=Parameter!B36']
SENS_SR0 = 6
SENS_SRL = SENS_SR0 + len(SENS_LAMBDAS) - 1
SENS_BR0 = SENS_SRL + 5
SENS_PLAN = SENS_BR0 + len(SENS_CAPS) - 1  # Zeile „geplante Kapazität“
SS_ = "'Sensitivität Lager'!"


def lvr(s, lab):
    return LV_TOP[s] + 1 + LV_LABELS.index(lab)


def lv_best(s):
    return LV_TOP[s] + 1 + len(LV_LABELS)


def header(ws, row, labels, widths=None):
    for i, t in enumerate(labels, 1):
        c = ws.cell(row=row, column=i, value=t)
        c.font = BOLD
        c.fill = HEAD
        c.alignment = Alignment(wrap_text=True, vertical='center')
        c.border = BOX
    ws.row_dimensions[row].height = 54
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[L(i)].width = w


def put(ws, ref, val, fmt=None, font=None, fill=None, comment=None):
    c = ws[ref]
    c.value = val
    c.font = font or F()
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if comment:
        c.comment = Comment(comment, 'Claude')
    c.border = BOX
    return c


# ---------------------------------------------------------------- Start + Bereichs-Tabs (einheitlich: Empfehlung → Eingabe → im Modell)
ws = wb.active
ws.title = 'Start'
DEPT = {'Finance': '2F75B5', 'Purchasing': '00B050', 'Supply Chain': '7030A0', 'Operations': 'C65911', 'Sales': 'BF8F00', 'Modell': '7F7F7F'}
EFF, EMPF, STAT, FROW = {}, {}, {}, {}   # Schlüssel -> Zelle „Im Modell“ (G) / „Empfehlung“ (E) / Status (H) / (Blatt, Zeile)
POFF = 44                                # Modellannahmen: Parameter-Zeile r -> Zeile r + POFF auf „Audit & Annahmen“
EMPCOL = {5: 'C', 6: 'F', 7: 'I', 8: 'L', 9: 'O'}   # Empfehlung-Spalte je Komponente in der Spielmatrix
COMPN = {5: 'Pack 1 liter', 6: 'PET', 7: 'Orange', 8: 'Mango', 9: 'Vitamin C'}
DHEAD = ['Parameter', 'Objekt', 'Einheit', f'Ist R{FIN_ROUND} / im Spiel', 'EMPFEHLUNG', 'Eingabe (überschreibt)', 'Im Modell = Spielwert', 'Status', 'Begründung / Rechnung']


def dept_tab(name, title, rows):
    """Einheitliches Bereichsblatt. rows: (key, Parameter, Objekt, Einheit, Ist, Empfehlung, Begründung, Format) oder None = Leerzeile."""
    sh = wb.create_sheet(name)
    sh['A1'] = title
    sh['A1'].font = TITLE
    sh['A2'] = ('Gleiche Logik in jedem Bereich: Spalte E (grün, fett) = EMPFEHLUNG. Wer abweicht, trägt den Wert in Spalte F (gelb) ein – '
                'das ganze Modell rechnet dann mit Spalte G (blau) = Wert fürs Spiel. F leer = Empfehlung gilt. Die Rechnung dazu steht im hellen Tab daneben.')
    sh['A2'].font = F(italic=True)
    sh['A2'].alignment = WRAP
    sh.merge_cells('A2:I2')
    sh.row_dimensions[2].height = 30
    fill = PatternFill('solid', fgColor=DEPT[name])
    for j, (t, w) in enumerate(zip(DHEAD, [34, 18, 9, 13, 14, 15, 14, 18, 95]), 1):
        c = sh.cell(row=4, column=j, value=t)
        c.font = Font(name=ARIAL, size=10, bold=True, color='FFFFFF')
        c.fill = fill
        c.border = BOX
        c.alignment = Alignment(wrap_text=True, vertical='center')
        sh.column_dimensions[L(j)].width = w
    sh.row_dimensions[4].height = 30
    r = 5
    for row in rows:
        if row is None:
            r += 1
            continue
        key, par, obj, unit, ist, emp, why, fmt = row
        put(sh, f'A{r}', par, None, BOLD)
        put(sh, f'B{r}', obj)
        put(sh, f'C{r}', unit, None, F(color='595959'))
        put(sh, f'D{r}', ist, fmt, BLUE if not (isinstance(ist, str) and ist.startswith('=')) else GREEN)
        e_font = GREEN if isinstance(emp, str) and emp.startswith("='") else (F() if isinstance(emp, str) and emp.startswith('=') else BLUE)
        put(sh, f'E{r}', emp, fmt, Font(name=ARIAL, size=11, bold=True, color=e_font.color), PatternFill('solid', fgColor='C6EFCE'))
        put(sh, f'F{r}', None, fmt, BLUE, YELLOW)
        put(sh, f'G{r}', f'=IF(F{r}="",IF(E{r}="","",E{r}),F{r})', fmt, Font(name=ARIAL, size=11, bold=True), PatternFill('solid', fgColor='DDEBF7'))
        put(sh, f'H{r}', f'=IF(F{r}="",IF(E{r}="","⚠ offen – im Spiel prüfen","✓ Empfehlung"),"⚠ überschrieben")', None, BOLD)
        put(sh, f'I{r}', why, None, F(color='404040'))
        sh[f'I{r}'].alignment = WRAP
        q = "'" + name + "'!" if ' ' in name else name + '!'
        EFF[key], EMPF[key], STAT[key], FROW[key] = f'{q}$G${r}', f'{q}$E${r}', f'{q}$H${r}', (name, r)
        r += 1
    sh.freeze_panes = 'B5'
    return sh, r


SENS = "'Sensitivität Lager'!"
OPT_T, OPT_H = 46, 47          # Lot-Optionen in der SCM Rechnung
OPT_B0 = 48                    # erster Komponentenblock (9 Zeilen je Komponente)
OPT_PICK0 = OPT_B0 + 8         # Zeile der gewählten Option im ersten Block
FG0 = 49                       # Fertigwarenlager-Rechnung in der Ops Rechnung
SS0 = 95                       # Safety-stock-Formel in der SCM Rechnung (Zeilen SS0+5 … SS0+9)
FGP0 = SS0 + 13                # Fertigware: Produktionsintervall + FG-Safety-stock (SCM Rechnung)
FGP_TOT = FGP0 + 12            # Summenzeile
FG_ORDER = ['Fressie Orange 1 liter', 'Fressie Orange/C-power 1 liter', 'Fressie Orange/Mango 1 liter', 'Fressie Orange PET', 'Fressie Orange/C-power PET', 'Fressie Orange/Mango PET']
FG_INT_TEAM = {}   # leer = Modell-Empfehlung
FG_IST = {'Fressie Orange 1 liter': (8, 2.0), 'Fressie Orange/C-power 1 liter': (10, 2.0), 'Fressie Orange/Mango 1 liter': (11, 1.5),   # gespielt R4 (Läufe im Export bestätigen die Intervalle)
          'Fressie Orange PET': (6, 1.5), 'Fressie Orange/C-power PET': (8, 2.25), 'Fressie Orange/Mango PET': (10, 1.75)}
FG_SS_EMP = 2.0                # FG-Safety-stock-Empfehlung R4 (R2-Niveau, siehe Begründung)
FG_SS_EMP_D = {pn: v_[1] for pn, v_ in FG_IST.items()}   # R5: Safety stock wie R4 (Service 95,1–97,0 %, siehe Forecast vs Ist)
SFC0 = 32                      # Sales Rechnung: Forecast & Promotion (Eingaben Sales)
SFC_P = SFC0 + 4               # erste Produktzeile (6 Produkte, Reihenfolge FG_ORDER)
SFC_PT = SFC_P + 6             # Summe Produkte
SFC_C = SFC_PT + 3             # erste Kundenzeile (3 Kunden)
SFC_CT = SFC_C + 3             # Summe Kunden
SFC_K = SFC_CT + 3             # Bedarfsfaktor je Komponente (5 Zeilen, Komponente 5…9)
SFC_L = SFC_K + 7              # Kapazität / Produktionskosten
COMP_USE = {5: lambda n: '1 liter' in n, 6: lambda n: 'PET' in n, 7: lambda n: True, 8: lambda n: 'Mango' in n, 9: lambda n: 'C-power' in n}
FG_PICK = FG0 + 23             # Zeile mit den kostenoptimalen FG-Plätzen
RM0 = FG_PICK + 3              # Rohwarenlager-Optimierung (Teil F) in der Ops Rechnung
RM_CAPS = list(range(600, 1001, 50))
RM_PICK = RM0 + 4 + len(RM_CAPS)  # Zeile mit der RM-Empfehlung (Overflow-Grenze)
RM_OPT = RM_PICK + 1              # Zeile mit dem reinen RM-Kostenoptimum
RES0 = RM_OPT + 3                 # Ops Rechnung Teil G: Resource selection (Eingaben Operations)
RES_N = 4                         # Anzahl Optionszeilen
_AD = ARCH.get(str(FIN_ROUND), {}).get('drv', {})
_CK = {5: 'Pack 1 liter', 6: 'PET', 7: 'Orange', 8: 'Mango', 9: 'Vitamin C'}
_CT = {5: 17280, 6: 1080, 7: 1000, 8: 1000, 9: 1000}
UEB = {}   # Lot-Überhang in Wochen: im Spiel bestellte Menge (Order size) − eingetragenes Lot
for _s, _k in _CK.items():
    _x = comp[(_k, FIN_ROUND)]
    UEB[_s] = max(0.0, round(_x['Order size'] / _x['Demand per week (piece or liter)'] - _AD[_k]['lot_wk'], 2)) if _k in _AD else 0.0
_ueb_avg = sum(UEB[_s] * comp[(_CK[_s], FIN_ROUND)]['Demand per week (piece or liter)'] / _CT[_s] / 2 for _s in _CK)   # Ø-Paletten durch den Überhang
MENGE = {_s: round(comp[(_CK[_s], FIN_ROUND)]['Amount purchased previous round (piece or liters)'] / (26 * comp[(_CK[_s], FIN_ROUND)]['Demand per week (piece or liter)']), 4) for _s in _CK}   # gekaufte Menge ÷ Bedarf (Rejects)
RM_DEV = (RMW['Usage'] / (ARCH[str(FIN_ROUND)]['rm_avg'] + _ueb_avg)) if str(FIN_ROUND) in ARCH and ARCH[str(FIN_ROUND)].get('rm_avg') else 1.05   # Ist-Ø ÷ Plan-Ø (Modell) der letzten Runde
LTQ = "'Lot & Trade Unit'!"
BEQ = "'Break-even'!"
# --- Purchasing (Empfehlung = Spielmatrix „Empfehlung R2“)
PUR_KEYS = [('sup', 'Supplier', 6, None, '="Bestwahl nach TCO inkl. verhandelter Deals (Lieferantenvergleich). Abweichen: Lieferantenname exakt eintragen – dann CI ebenfalls eintragen."'),
            ('ci', 'Contract index', 7, '0.0000', '="Paket-CI aus Negotiate. Werden Lieferant oder Konditionen überschrieben, hier den CI aus „Calculate“ eintragen."'),
            ('q', 'Quality', 8, None, '="Leitplanke: nie senken (Rejects, Breakdowns an der Abfüllung)."'),
            ('rel', 'Agreed delivery reliability', 16, PCT, '="Nie senken (R2: NO8DO 92 → 86 % → geliefert 84 → 72,6 %). Erhöhung wirkt nur zu ~50 % und kostet CI."'),
            ('win', 'Delivery window', 17, None, '="Leitplanke ≤ 1 day (Wareneingang planbar)."'),
            ('pt', 'Payment term (weeks)', 14, NUM, None),
            ('tu', 'Trade unit', 15, None, '="Wirkt über Lieferantenvergleich/Negotiate (Transport, CI). Lots rechnen in Paletten bzw. IBC."')]
prow = []
for s_ in range(FIRST, LAST + 1):
    ec = EMPCOL[s_]
    ic = chr(ord(ec) - 1)
    for key, par, er, fmt, why in PUR_KEYS:
        if key == 'pt':
            why = f'=PT_WHY_{s_}'   # Platzhalter, wird nach dem Trade-off gefüllt
        prow.append(((key, s_), par, COMPN[s_], {'pt': 'Wo', 'rel': '%', 'ci': 'Index'}.get(key, ''), f"='{EMPN}'!{ic}{er}", f"='{EMPN}'!{ec}{er}", why, fmt))
    prow.append(None)

# Weitere Spiel-Variablen laut Präsentation („The 6 Rounds“): Level 1–3 und Extension d (KPI, ab Runde 3)
KPI_WHY = '="Extension d (Runde 3): KPI im Spiel aus der Liste wählen; Ziel passend zum ROI-Treiber des Bereichs."'
_K = [c_[0] for c_ in COMPS]
_C = {k: comp[(k, FIN_ROUND)] for k in _K}
PUR_EXTRA = [None, ('kpi_pur', 'KPI (Extension d)', 'Purchasing', '', None, 'Component availability',
                    '="R' + str(FIN_ROUND) + ': ' + ', '.join(f"{ {'Pack 1 liter': 'Pack'}.get(k, k)} {pc(_C[k]['Component availability (%)'])}" for k in _K)
                    + ' (R1 Vitamin C mit Seitan 94,1 %). Schwächste Liefertreue: PET (Philyp) ' + pc(_C['PET']['Delivery reliability (%)']) + ' bei 96 % Zusage."', None)]
_GMR = {k: sum(x['Gross margin per week'] for x in prod if f_(x['Product'])) for k, f_ in
        (('Orange', lambda n: True), ('Mango', lambda n: 'Mango' in n), ('Vitamin C', lambda n: 'C-power' in n))}
_SQ0 = "'SCM Rechnung'!"
for _i, _k in ((2, 'Orange'), (3, 'Mango'), (4, 'Vitamin C')):
    _r = SS0 + 5 + _i
    _ben = f'{_SQ0}K{_r}*{_SQ0}N{_r}+(1-{_SQ0}L{_r})*{_GMR[_k]:.0f}*26'
    PUR_EXTRA.append((('dual', _i), 'Dual sourcing (Extension a)', _k, 'ja/nein', 'nein', 'nein',
        f'="Kostet 40.000 €/Jahr = 20.000 €/Runde (Simulationsvariablen 1.1.14). Nutzen höchstens: ganzer Safety stock "&TEXT({_SQ0}K{_r}*{_SQ0}N{_r},"#,##0")&" € + Restrisiko (1 − Servicegrad "&TEXT({_SQ0}L{_r},"0.0%")&") × volle Marge der Produkte "&TEXT((1-{_SQ0}L{_r})*{_GMR[_k]:.0f}*26,"#,##0")&" € = "&TEXT({_ben},"#,##0")&" €/Runde "&IF({_ben}<20000,"< 20.000 € → nein.","≥ 20.000 € → prüfen.")', None))
_SQS = "'SCM Rechnung'!"
_LVQ = "'Lieferantenvergleich'!"
_bp = lambda lab: f'{_LVQ}C{lvr(5, lab)}'   # Brit Pack = erster Kandidat (Spalte C) im Pack-Block
_bpx = f'({_bp("Contract index")}+(Parameter!$B$21*4/Parameter!$B$4*({_bp("Einkauf je Runde")}+{_bp("Transport je Runde")})-{_bp("Δ TCO vs. aktuell")})/{_bp("Einkauf je Runde")})'
PUR_EXTRA.append((('switch5', 5), 'Pack-Lieferant: Brit Pack oder zurück zu Mono?', 'Pack 1 liter', '', 'Brit Pack', 'Brit Pack',
    f'="R{FIN_ROUND}: Rejection {pc(_C["Pack 1 liter"]["Rejection (%)"])} (Mono R{PREV} {pc(comp[("Pack 1 liter", PREV)]["Rejection (%)"])}), geliefert {pc(_C["Pack 1 liter"]["Delivery reliability (%)"])} (Mono {pc(comp[("Pack 1 liter", PREV)]["Delivery reliability (%)"])}), Einkauf {de(_C["Pack 1 liter"]["Purchase value previous round"] / 1000)} k (Mono {de(comp[("Pack 1 liter", PREV)]["Purchase value previous round"] / 1000)} k). Mono wäre laut Modell nur bis CI "&TEXT({_SQ0}L{SS0 + 11},"0.0000")&" gleich gut (Vertrag R{PREV}: 1,0008; Rechnung SCM Rechnung Zeile {SS0 + 11}). Rejection-Wert für Mono ist der gemessene R{PREV}-Wert nicht, sondern der Modellwert (nicht zertifiziert) – Unterschied der Rejects an der Linie ist nicht in € bewertet."', None))
_fgw = [x['Stock (weeks)'] for x in prod]
SCM_EXTRA = [None,
    ('frozen', 'Frozen period (Level 3)', 'Produktion', 'Wo', 3, 3,
     f'="R3 (2 Wo) → R4 (3 Wo): Planerfüllung {pc(BL[PREV]["Production plan adherence (%)"])} → {pc(BL[FIN_ROUND]["Production plan adherence (%)"])}, Overtime {de(BL[PREV]["Overtime per week (hours)"])} → {de(BL[FIN_ROUND]["Overtime per week (hours)"])} h/Wo, Bonus 1,8 → 21,1 k € (gleichzeitig andere FG-SS/Intervalle/Lieferanten – Effekt nicht allein der Frozen period zuzuordnen). Halten."', NUM1),
    ('ss_fg', 'Safety stock Fertigware (Level 1)', 'Reihenfolge wie im Spiel', 'Wo', '2,0 / 2,0 / 1,5 / 1,5 / 2,25 / 1,75',
     '=' + '&" / "&'.join(f'TEXT({_SQS}H{FGP0 + 6 + k},"0.00")' for k in range(6)),
     f'="R{FIN_ROUND} Service (order lines): ' + ', '.join(f"{x['Product'].replace('Fressie ', '')} {pc(x['Service level (order lines)'])}" for x in prod) + '. Werte wie R4 halten: alle Produkte über 95 %. Orange PET fiel auf 96,1 % (Intervall 10 → 6 Tage bei SS 1,5, FG-Bestand 2,6 → 2,2 Wo), dafür Obsoletes 218 → 37 €/Wo – netto etwa ausgeglichen. Haltbarkeit: SS + Intervall ≤ max. interne Lagerdauer − 1 Wo."', NUM1),
    ('prodint', 'Production interval (Level 2 / Production interval tool)', 'Reihenfolge wie im Spiel', 'Tage', '8 / 10 / 11 / 6 / 8 / 10',
     '=' + '&" / "&'.join(f'TEXT({_SQS}J{FGP0 + 6 + k},"0")' for k in range(6)),
     f'="Kostenoptimal je Produkt (Rüsten + Anlaufverlust gegen Bestand, an das Production interval tool kalibriert), begrenzt durch die Haltbarkeit. Tool-Kosten/Jahr "&TEXT({_SQS}M{FGP_TOT},"#,##0")&" → "&TEXT({_SQS}N{FGP_TOT},"#,##0")&" €, Rüstzeit "&TEXT({_SQS}E{FGP_TOT + 1},"0.0")&" → "&TEXT({_SQS}K{FGP_TOT + 1},"0.0")&" h/Wo. Im Tool mit Calculate gegenprüfen."', None),
    ('kpi_scm', 'KPI (Extension d)', 'Supply Chain', '', None, 'Service level (order lines)',
     f'="R{FIN_ROUND}: ' + ', '.join(f"{c_} {pc(cust_x['Service level (order lines)'])}" for c_, cust_x in
                                     ((x['Customer'], x) for x in rows('Customer') if x['Round'] == FIN_ROUND)) + '."', None)]
_bl, _bl0 = BL[FIN_ROUND], BL[PREV]
_hb = FINR['Operating profit - Indirect cost - Handling costs - Inbound flexible manpower']
_hb0 = FIN_ALL[PREV]['Operating profit - Indirect cost - Handling costs - Inbound flexible manpower']
_rw0 = WH[('Raw materials warehouse', PREV)]
_blf = BL[FIN_ROUND]
OPS_EXTRA = [None,
    ('resources', 'Resource selection: Mixer / Abfüllanlagen (Extension a)', 'Produktion', '', 'Swiss Fill 2 + Fruitmix', f"=IF(COUNTIF('Ops Rechnung'!K{RES0 + 3}:K{RES0 + 2 + RES_N},\"x\")=0,\"keine Änderung\",COUNTIF('Ops Rechnung'!K{RES0 + 3}:K{RES0 + 2 + RES_N},\"x\")&\" Anlage(n) gewählt (Ops Rechnung G)\")",
     f'="R{FIN_ROUND}: Swiss Fill 2 läuft {de(_blf["Run time per week (hours)"])} h/Wo, Rüsten {de(_blf["Changeover time per week (hours)"])} h, Störung {de(_blf["Breakdown time per week (hours)"])} h, ungenutzt {de(_blf["Unused capacity per week (hours)"])} h, Overtime {de(_blf["Overtime per week (hours)"])} h/Wo. '
     f'Neue Anlage nur, wenn Fixkosten + Investment-Zins (ROI-Nenner!) < gesparte Overtime/Rüstzeit. Daten der Anlagen (i-Button im Spiel: Fixkosten, l/h, Rüstzeit, Investment) nötig."', None),
    ('shifts', 'Schichten Abfüllung (Level 1)', 'Swiss Fill 2', 'Anzahl', 2, f"=IF(('Sales Rechnung'!B{SFC_L + 4}+'Sales Rechnung'!B{SFC_L + 7})*Parameter!$B$18*26>100000,3,2)",
     f'="R{FIN_ROUND}: Last = Lauf {de(_bl["Run time per week (hours)"])} + Rüsten {de(_bl["Changeover time per week (hours)"])} + Störung {de(_bl["Breakdown time per week (hours)"])} h/Wo bei 80 h (2 Schichten), Overtime {de(_bl["Overtime per week (hours)"])} h/Wo = {de(FINR["Gross margin - Cost of goods sold - Production costs - Flexible manpower"] / 1000)} k €. '
     f'3. Schicht = 5 MA × 20 k = 100 k €/Runde – lohnt erst ab ≈ 14 h Overtime/Wo; das Modell prüft das automatisch mit den Promotion-Mengen (Sales Rechnung E). Overtime senken: Frozen period 3, Produktionsintervalle."', NUM),
    ('fte_in', 'FTE Wareneingang (Level 1)', 'Inbound', 'FTE', round(FINR['Operating profit - Indirect cost - Handling costs - Inbound permanent employees'] / 20000),
     f"={round(FINR['Operating profit - Indirect cost - Handling costs - Inbound permanent employees'] / 20000)}+MAX(0,ROUNDUP(('Sales Rechnung'!B{SFC_L + 15}-{RMW['Hours per week']:.2f}-18.3)/40,0))",
     f"=\"R{FIN_ROUND}: Last {de(RMW['Hours per week'])} h/Wo bei {round(FINR['Operating profit - Indirect cost - Handling costs - Inbound permanent employees'] / 20000)} FTE ({round(FINR['Operating profit - Indirect cost - Handling costs - Inbound permanent employees'] / 20000) * 40} h), Flex {de(_hb, 0)} € ≈ {de(_hb / 42 / 26)} h/Wo (Spitzen). "
     f"1 FTE mehr kostet 20.000 €/Runde > Flex → nein; 1 FTE weniger ≈ 40 h/Wo × 42 € × 26 ≈ 44 k € → nein. Flex senken über die Intake time (verteilt große PET-Lieferungen). Mit Promotion-Mengen: +1 FTE, sobald die Mehrlast > 18 h/Wo ist (Sales Rechnung E).\"", NUM),
    ('fte_out', 'FTE Warenausgang (Level 1)', 'Outbound', 'FTE', round(FINR['Operating profit - Indirect cost - Handling costs - Outbound permanent employees'] / 20000),
     f"={round(FINR['Operating profit - Indirect cost - Handling costs - Outbound permanent employees'] / 20000)}+MAX(0,ROUNDUP(('Sales Rechnung'!B{SFC_L + 17}-{FGW['Hours per week']:.2f}-18.3)/40,0))",
     f"=\"R{FIN_ROUND}: Last {de(FGW['Hours per week'])} h/Wo bei {round(FINR['Operating profit - Indirect cost - Handling costs - Outbound permanent employees'] / 20000)} FTE ({round(FINR['Operating profit - Indirect cost - Handling costs - Outbound permanent employees'] / 20000) * 40} h), Flex {de(FINR['Operating profit - Indirect cost - Handling costs - Outbound flexible manpower'], 0)} € (Spitzen der Kundenaufträge). "
     f"1 FTE mehr kostet 20.000 €/Runde > Flex → halten. Spätere Order deadline (Sales) erhöht die Spitzen. Mit Promotion-Mengen: +1 FTE, sobald die Mehrlast > 18 h/Wo ist (Sales Rechnung E).\"", NUM),
    ('smed', 'SMED (Level 2)', 'Abfüllung', 'ja/nein', f'ja (R1, R{FIN_ROUND})', 'ja',
     f'="Kostet 10.000 € je Runde (R1 und R{FIN_ROUND} im FinanceReport). Rüstzeit R{FIN_ROUND} {de(_bl["Changeover time per week (hours)"])} h/Wo (R0 12,1 h): 1,6 h/Wo weniger × 26 × 273 € ≈ 11,4 k € > 10 k € → knapp lohnend, behalten."', None),
    ('speed', 'Increase speed (Level 2)', 'Abfüllung', 'ja/nein', f'nein (R{FIN_ROUND})', f"=IF('Sales Rechnung'!B{SFC_L + 21}>15000,\"ja\",\"nein\")",
     f"=\"+10 % Liter/h für 15.000 €/Runde. Lohnt, wenn die gesparte Overtime (Last über 80 h, höchstens 9 % der Laufzeit) × 273 € × 26 > 15 k: mit Forecast \"&TEXT('Sales Rechnung'!B{SFC_L + 21},\"#,##0\")&\" € (Sales Rechnung E). Ohne Promotion nein (R3: Overtime kommt aus Spitzen).\"", None),
    ('intake', 'Intake time (Level 3)', 'Wareneingang (nur Verpackung)', 'Tage', 3, 3,
     f"=\"R{FIN_ROUND} mit 3 Tagen: Flex Wareneingang {de(_hb0 / 1000)} → {de(_hb / 1000)} k €, Last {de(_rw0['Hours per week'])} → {de(RMW['Hours per week'])} h/Wo. Eine PET-Lieferung (Ist {de(_C['PET']['Order size'] / 1080, 0)} Paletten) = ca. {de(_C['PET']['Order size'] / 1080 * 0.1 + 1, 0)} h Annahme; von den 80 h/Wo der 2 FTE sind schon ≈ 49 h durch Bereitstellung, Aufräumen (20 h) und andere Lieferungen gebunden. Längere Intake time senkt Flex (grob 5 k € je 2 Tage), bindet aber Verpackung länger im Lager – ungefähr kostenneutral, im P&L nicht gerechnet.\"", NUM),
    ('pm', 'Preventive maintenance (Level 3)', 'Abfüllung', '', None, 'A little',
     f'="Klein: 1 h/Wo Linienzeit, −30 % Störungen (≈ {de(0.3 * _bl["Breakdown time per week (hours)"])} h/Wo); die Stunde kommt aus der freien Kapazität ({de(_bl["Unused capacity per week (hours)"])} h/Wo) und stabilisiert den Plan. '
     f'Groß: 3 h/Wo für −50 % (≈ {de(0.5 * _bl["Breakdown time per week (hours)"])} h) – kostet mehr Linienzeit als es spart."', None),
    ('train', 'Solve breakdowns training (Level 3)', 'Abfüllung', 'ja/nein', f'ja (R{FIN_ROUND}, 4.000 €)', 'ja',
     f'="Breakdowns 9,3 → {de(_bl["Breakdown time per week (hours)"])} h/Wo seit R{FIN_ROUND} (zusammen mit Philyp High). 4.000 € je Runde – behalten."', None),
    ('insp', 'Raw materials inspection (Level 3)', 'je Lieferant', '', f'ja (R{FIN_ROUND})', 'Brit Pack ja / Philyp ja / Dalima ja / Miami nein / SYI nein',
     f"=\"Kosten R{FIN_ROUND}: Inspection {de(FINR['Operating profit - Indirect cost - Handling costs - Raw materials inspection'], 0)} € + 2 h je Order line im Wareneingang (Simulationsvariablen 2.1.1). Fängt Rejects vor der Linie ab: Verpackung (Störungen an der Abfüllung) und Dalima (R{FIN_ROUND} {pc(_C['Mango']['Rejection (%)'])} mit High) – ja; Miami/SYI kaum Rejects – nein. Rejection erwartet: Pack \"&TEXT('SCM Rechnung'!X5,\"0.0%\")&\", PET \"&TEXT('SCM Rechnung'!X6,\"0.0%\")&\". Lohnt nur, wenn die abgefangenen Rejects mehr Breakdowns/Ausschuss sparen – Ops entscheidet (P&L Handling: Δ manuell).\"", None),
    ('kpi_ops', 'KPI (Extension d)', 'Operations', '', None, 'Production plan adherence', f'="R{FIN_ROUND}: {pc(_bl["Production plan adherence (%)"], 0)} (R{PREV} {pc(_bl0["Production plan adherence (%)"], 0)})."', None)]
_cu = {x['Customer']: x for x in rows('Customer') if x['Round'] == FIN_ROUND}
_rev_w = sum(x['Demand per week (value)'] for x in prod)
_gm_w = sum(x['Gross margin per week'] for x in prod)
_lowgm = sorted(prod, key=lambda x: x['Gross margin per week'])[:2]
SAL_EXTRA = [None,
    ('promo', 'Promotional pressure (Extension a)', 'je Kunde', '', None, f"=IF(COUNT('Sales Rechnung'!D{SFC_C}:D{SFC_C + 2})=0,\"keine (CI unverändert)\",\"CI-Änderung eingetragen → Sales Rechnung E\")",
     f'="Senkt den Contract index (TFC zahlt mit), bringt Volumen. Break-even: Mehrvolumen ≥ CI-Nachlass ÷ Margenquote. R{FIN_ROUND}: Marge {pc(_gm_w / _rev_w)} vom Umsatz → 1 % CI-Nachlass braucht ≥ {pc(0.01 / (_gm_w / _rev_w))} Mehrvolumen, '
     f'plus Overtime (273 €/h), FG-Plätze und Safety stock für die Spitzen. Promotion-Mengen müssen vorher produziert sein (Forecast an SCM/Ops/Purchasing). Im Spiel Calculate → CI und Volumen eintragen."', None),
    ('fc', 'Forecast je Produkt (Extension a)', 'Summe Stk/Wo', 'Stk/Wo', round(sum(x['Demand per week (units)'] for x in prod)), f"='Sales Rechnung'!E{SFC_PT}",
     f'="Basis: Weekly demand R{FIN_ROUND} (gesamt {de(sum(x["Demand per week (units)"] for x in prod))} Stk/Wo). Spielregel: höchstens ±10 % zur aktuellen Nachfrage. Forecast steuert Einkauf, Safety stocks und Kapazität aller Bereiche – Promotion-Effekt einrechnen."', None),
    ('catman', 'Category management (Extension a)', 'Sortiment', '', None, None,
     f'="Niedrigste Marge R{FIN_ROUND}: ' + ', '.join(f"{x['Product']} {de(x['Gross margin per week'])} €/Wo" for x in _lowgm)
     + '. Auslisten spart Rüstzeit, Vitamin-C-Lieferant und Bestand, kostet aber die Marge. Nur mit Kosten je Produkt entscheiden."', None),
    ('sl', 'Service level vereinbart (Level 1)', 'je Kunde', '%', None, None,
     f'="R{FIN_ROUND} erreicht (pieces): ' + ', '.join(f"{c_.replace(chr(39), '')} {pc(x['Service level (pieces)'])}" for c_, x in _cu.items()) + '. Höhere Zusage = höherer Contract index, aber Strafen bei Verfehlung."', PCT),
    ('deadline', 'Order deadline (Level 1)', 'je Kunde', '', None, None, '="Im Spiel prüfen."', None),
    ('shortage', 'Shortage rule (Level 1)', 'je Kunde', '', None, None, '="Im Spiel prüfen (Backorders: kein verlorener Umsatz laut Präsentation)."', None),
    ('cpt', 'Kunden-Zahlungsziel: Änderung (Level 3)', 'alle Kunden', 'Wo (− = kürzer)', None, 0,
     "=\"Wirkt im P&L: Forderungen ändern sich um Umsatz je Woche × Wochen = \"&TEXT('P&L Forecast'!E7/Parameter!$B$4,\"#,##0\")&\" € je Woche → Investment und 7,5 % Zins. R" + str(FIN_ROUND)
     + ": Payment terms fiel auf " + de(FINR['Investment - Investment - Payment terms'] / 1000) + " k € – mehr als die Lieferanten-Zahlungsziele erklären (Forecast vs Ist). Wurde das Kunden-Zahlungsziel schon verkürzt? Dann ist das im Ist enthalten (0 lassen).\"", NUM1),
    ('kpi_sales', 'KPI (Extension d)', 'Sales', '', None, 'Attained contract index',
     f'="R{FIN_ROUND}: ' + ', '.join(f"{c_.replace(chr(39), '')} {de(x['Attained contract index'], 2)}" for c_, x in _cu.items()) + '."', None)]
PUR_SH, PUR_END = dept_tab('Purchasing', f'Purchasing – Empfehlung und Eingaben Runde {PLAN_ROUND}', prow[:-1] + PUR_EXTRA)
# --- Supply Chain
# Ist der letzten Runde aus dem Export abgeleitet (zeigt, was im Spiel wirklich lief): Lot = Order size ÷ Wochenbedarf, SS ≈ Bestand (Wo) − Lot/2
LOT_IST = [round(_C[k]['Order size'] / _C[k]['Demand per week (piece or liter)'], 1) for k in _K]
SS_IST = [round(max(0, _C[k]['Stock (weeks)'] - _C[k]['Order size'] / _C[k]['Demand per week (piece or liter)'] / 2), 1) for k in _K]
if all(k in _AD for k in _K):   # im Spiel eingetragen (archivierte Team-Excel; durch Bestand/Order size im Export bestätigt)
    LOT_IST = [_AD[k]['lot_wk'] for k in _K]
    SS_IST = [_AD[k]['ss_wk'] for k in _K]
LOT_R3 = [4.0, 2.0, 2.1, 4.4, 10.9]   # Team R3: so im Spiel eingetragen (fest)
SS_EMP = [f"='SCM Rechnung'!$J${SS0 + 5 + i}" for i in range(5)]   # = Vorlesungsformel, auf 0,1 Wo aufgerundet
_rl = [_C[k]['Delivery reliability (%)'] for k in _K]
_av = {k: (comp[(k, PREV)]['Component availability (%)'], _C[k]['Component availability (%)']) for k in _K}
_avt = lambda k: f'Verfügbarkeit R{PREV}/R{FIN_ROUND} {pc(_av[k][0])} / {pc(_av[k][1])}'
SS_WHY = [f'Brit Pack: 5 Tage Lead time, liefert {pc(_rl[0])}; {_avt("Pack 1 liter")}.',
          f'Philyp: nur 5 Tage Lead time, liefert {pc(_rl[1])}; {_avt("PET")}. 0,5 Wo PET = 89 Paletten im RM-Lager.',
          f'Miami: 30 Tage per Schiff, liefert {pc(_rl[2])}; {_avt("Orange")}. Lange Lead time → größter Nachfrage-Anteil.',
          f'Dalima: 15 Tage Lead time, lieferte {pc(_rl[3])} (Zusage 95 %), Rejection {pc(_C["Mango"]["Rejection (%)"])} mit Quality High; {_avt("Mango")}.',
          f'SYI: 4 Tage Lead time, lieferte {pc(_rl[4])} ({_avt("Vitamin C")}). Der hohe Bestand R{FIN_ROUND} ({de(_C["Vitamin C"]["Stock (weeks)"])} Wo) kam vom Lot (28 Wo) → Lot höchstens 12 Wo (Parameter B42).']
_SQ = "'SCM Rechnung'!"
SS_WHY = [w_ + f' Formel (Vorlesung): SS = sf × √(σD² × L + D² × sL²) = "&TEXT({_SQ}H{SS0 + 5 + i},"0.00")&" × "&TEXT({_SQ}G{SS0 + 5 + i},"0.00")&" = "&TEXT({_SQ}I{SS0 + 5 + i},"0.00")&" Wo → aufgerundet "&TEXT({_SQ}J{SS0 + 5 + i},"0.0")&" Wo (Servicegrad "&TEXT(Parameter!B44,"0%")&"; SCM Rechnung, Safety stock).' for i, w_ in enumerate(SS_WHY)]
SS_WHY = [f'Ist = im Spiel eingetragen; Bestand − Lot/2 aus dem Export ergibt {de(max(0, _C[k]["Stock (weeks)"] - _C[k]["Order size"] / _C[k]["Demand per week (piece or liter)"] / 2))} Wo. ' + w_ for k, w_ in zip(_K, SS_WHY)]
srow = []
for i, s_ in enumerate(range(FIRST, LAST + 1)):
    srow.append((('ss', s_), 'Safety stock (weeks)', COMPN[s_], 'Wo', SS_IST[i], SS_EMP[i],
                 f'="{SS_WHY[i]} 1 Woche SS kostet "&TEXT({BEQ}D{s_},"#,##0")&" €/Runde (Kapital + Platz)."', NUM1))
srow.append(None)
for i, s_ in enumerate(range(FIRST, LAST + 1)):
    sug = f"IF({SENS}{L(9 + i)}{SENS_PLAN}=\"\",{SENS}{L(2 + i)}{SENS_SRL},{SENS}{L(9 + i)}{SENS_PLAN})"
    srow.append((('lot', s_), 'Lot size (weeks)', COMPN[s_], 'Wo', LOT_IST[i], f"='SCM Rechnung'!$B${OPT_PICK0 + 9 * i}",
                 f'="Im Modell: "&TEXT({LTQ}V{s_},"#,##0")&IF({LTQ}C{s_}=1000," IBC"," Paletten")&" je Lieferung = "&TEXT({LTQ}Y{s_},"0.0")&" LKW, "&TEXT({LTQ}Z{s_},"0.0")&" Lieferungen/Runde. Empfehlung = günstigste zulässige Option (Transport mit echter LKW-Abrechnung + Verwaltung + Kapital, passt in die Lot-Planungskapazität) – Beweis: SCM Rechnung, Lot-Optionen."', NUM1))
srow.append(None)
for s_ in (7, 8, 9):
    srow.append((('shelf', s_), 'Haltbarkeit Komponente', COMPN[s_], 'Wo', None, 52,
                 '="Annahme – im Spiel prüfen. Check: Lot + Safety stock ≤ Haltbarkeit; Tank K.o., wenn ein Tank länger reicht."', NUM))
SCM_SH, SCM_END = dept_tab('Supply Chain', f'Supply Chain – Empfehlung und Eingaben Runde {PLAN_ROUND} (Spiel: Stock management components)', srow + SCM_EXTRA)
# --- Operations
OPS_SH, OPS_END = dept_tab('Operations', f'Operations – Empfehlung und Eingaben Runde {PLAN_ROUND}', [
    ('rm', 'Palettenplätze Rohwarenlager (RM)', 'Lager', 'Plätze', RMW['Capacity'], f"='Ops Rechnung'!$B${RM_PICK}",
     f"=\"Robust über zwei Fälle (Ops Rechnung F): Plan (SCM trägt Lots/SS wie im Modell ein, Ø \"&TEXT('Ops Rechnung'!G13,\"0\")&\") und Ist-Verhalten wie R{FIN_ROUND} (Ø × {de(RM_DEV, 2)}: R{FIN_ROUND} lagen {de(RMW['Usage'])} statt geplant {de(RMW['Usage'] / RM_DEV)} Paletten im Lager). "
     f"Gewählt wird die kleinste Platzzahl, deren erwarteter Overflow unter der Grenze liegt (Annahmen B87). Passt sich automatisch an Forecast/Promotion (Sales Rechnung E) an.\"", NUM),
    ('fg', 'Palettenplätze Fertigwarenlager (FG)', 'Lager', 'Plätze', FGW['Capacity'], f"='Ops Rechnung'!$B${FG_PICK}",
     f"=\"Kostenoptimal = Platzkosten (100 €/Platz) gegen Overflow-Kosten (\"&TEXT('Ops Rechnung'!B{FG0 + 7},\"#,##0\")&\" € je Overflow-Palette). R{FIN_ROUND}: Ø \"&TEXT('Ops Rechnung'!B{FG0 + 3},\"#,##0\")&\" von \"&TEXT('Ops Rechnung'!B{FG0 + 2},\"#,##0\")&\" Plätzen belegt, Spitze ca. \"&TEXT('Ops Rechnung'!B{FG0 + 9},\"#,##0\")&\". Rechnung: Ops Rechnung, Teil E.\"", NUM),
    ('proj', 'Projektkosten je Runde', 'Projekte', '€', FINR['Operating profit - Indirect cost - Project costs'], f"={FINR['Operating profit - Indirect cost - Project costs']:.0f}+IF(Operations!$G$14=\"ja\",15000,0)",
     f'="R{FIN_ROUND}: SMED 10.000 + Solve breakdowns training 4.000 €. Projekte kosten jede Runde, solange sie aktiv sind (SMED R1 und R{FIN_ROUND} je 10 k; Increase speed 15 k nur R1). Empfehlung: beide behalten (siehe Zeilen SMED/Training unten)."', EUR),
] + OPS_EXTRA)
# --- Sales
cust = {x['Customer']: x for x in rows('Customer') if x['Round'] == FIN_ROUND}
CUST = ['Food & Groceries', 'LAND Market', "Dominick's"]
SAL_SH, SAL_END = dept_tab('Sales', f'Sales – Empfehlung und Eingaben Runde {PLAN_ROUND}', [
    (('shelfc', j), 'Vereinbarte Rest-Haltbarkeit', cn, '% v. 20 Wo', None, 0.75,
     f'="Max. interne Lagerdauer "&TEXT(20*(1-G{5 + j}),"0.0")&" Wo vs. Ist R{FIN_ROUND} "&TEXT({cust[cn]["Days in warehouse"] / 7},"0.0")&" Wo → "&IF({cust[cn]["Days in warehouse"] / 7}<=20*(1-G{5 + j}),"✓ passt","⚠ Obsolet-Risiko")&". Wert bitte aus dem Spiel eintragen (75 % = Beispiel der Präsentation)."', PCT)
    for j, cn in enumerate(CUST)] + SAL_EXTRA)
for j in range(3):
    SAL_SH[f'E{5 + j}'].fill = YELLOW
SAL_CHK = [f"IF({cust[cn]['Days in warehouse'] / 7}<=20*(1-Sales!$G${5 + j}),1,0)" for j, cn in enumerate(CUST)]
# --- Finance
ROI_PLAN = {2: 0.075, 3: 0.075, 4: 0.11, 5: 0.11, 6: 0.11}
FIN_WHY = {2: "=\"Forecast \"&TEXT('P&L Forecast'!E34,\"0.0%\")&\" (\"&TEXT('P&L Forecast'!E35,\"0\")&\" Punkte). 7,5 % = nächste Notenstufe (50 Punkte).\"",
           3: f'="R{FIN_ROUND} Ist {pc(ROI_HIST[FIN_ROUND], 2)} (50 Punkte). Stufe 50 halten (≥ 7,5 %); Nachfrage ist bis Runde 3 konstant – es wirken Kosten, Bestand und Zahlungsziele."',
           4: '="11 % = 60 Punkte. Ab Runde 4 lässt sich die Nachfrage über Promotional pressure steuern (Präsentation)."',
           5: '="11 % halten (Runde 5 zählt doppelt laut Spiel, im Kurs gleich gewichtet)."',
           6: '="11 % halten – keine Änderungen mehr in Runde 6."'}
FIN_SH, FIN_END = dept_tab('Finance', 'Finance – ROI-Ziele je Runde, Notenstufen und ROI-Verlauf', [
    (('roiz', rd), f'ROI-Ziel Runde {rd}', 'Team', '%', None, ROI_PLAN[rd], FIN_WHY[rd], PCT) for rd in range(PLAN_ROUND, 7)])
EFF['roiz'] = EFF[('roiz', PLAN_ROUND)]
FB = FIN_END + 1
FIN_SH[f'A{FB}'] = 'Spielregel: Notenstufen ROI (Präsentation Prof. Scheideler) – Spalte D = ROI ab, Spalte E = Punkte; unter 0 % = 10 Punkte'
FIN_SH[f'A{FB}'].font = BOLD
for k, (lo, pts_) in enumerate([(0, 30), (0.05, 40), (0.075, 50), (0.11, 60)]):
    FIN_SH.cell(row=FB + 1 + k, column=1, value=f'Notenstufe {k + 2}').font = F()
    put(FIN_SH, f'D{FB + 1 + k}', lo, PCT, BLUE)
    put(FIN_SH, f'E{FB + 1 + k}', pts_, NUM, BLUE)
BANDS = tuple(f'Finance!$D${FB + 1 + k}' for k in range(4))
PTS = tuple(f'Finance!$E${FB + 1 + k}' for k in range(4))
HB = FB + 7   # ROI-Verlauf
FIN_SH[f'A{HB}'] = 'ROI-Verlauf je Runde: Ist (FinanceReport) vs. Plan (Ziel) – Grundlage der Grafik auf dem Startblatt'
FIN_SH[f'A{HB}'].font = BOLD
for j, t in enumerate(['Runde', 'Ist (FinanceReport)', 'Forecast (Modell)', 'Plan (Ziel)', 'Punkte (Ist bzw. Forecast)'], 1):
    c = FIN_SH.cell(row=HB + 1, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
    c.alignment = Alignment(wrap_text=True)
ROUNDS = list(range(0, 7))
for k, rd in enumerate(ROUNDS):
    r = HB + 2 + k
    put(FIN_SH, f'A{r}', rd, '"R"0', BOLD)   # Zahl mit Format „R0“ → Kategorien der Grafik
    if rd in ROI_HIST and rd <= FIN_ROUND:
        put(FIN_SH, f'B{r}', ROI_HIST[rd], PCT, BLUE)
    else:
        put(FIN_SH, f'B{r}', None, PCT)
    if str(rd) in ARCH:
        put(FIN_SH, f'C{r}', ARCH[str(rd)]['roi'], PCT, BLUE, None, f"Archivierter Forecast ({ARCH[str(rd)]['quelle']}, Stand {ARCH[str(rd)]['stand']}) – Vergleich im Tab Forecast vs Ist.")
    elif rd == PLAN_ROUND:
        put(FIN_SH, f'C{r}', "='P&L Forecast'!E34", PCT, BOLD)
    else:
        put(FIN_SH, f'C{r}', None, PCT)
    put(FIN_SH, f'D{r}', f'={EFF[("roiz", rd)]}' if ('roiz', rd) in EFF else None, PCT, GREEN)
    x = f'IF(B{r}="",C{r},B{r})'
    put(FIN_SH, f'E{r}', f'=IF(AND(B{r}="",C{r}=""),"",IF({x}<{BANDS[0]},10,IF({x}<{BANDS[1]},{PTS[0]},IF({x}<{BANDS[2]},{PTS[1]},IF({x}<{BANDS[3]},{PTS[2]},{PTS[3]})))))', NUM, BOLD)
HR0, HR1 = HB + 2, HB + 2 + len(ROUNDS) - 1
FIN_SH[f'A{HR1 + 1}'] = 'Nach jeder Runde: build_purchasing.py mit dem neuen FinanceReport laufen lassen – die Ist-Spalte füllt sich automatisch.'
FIN_SH[f'A{HR1 + 1}'].font = F(italic=True, color='595959')
FIN_ROI1 = f'Finance!$B${HB + 2 + FIN_ROUND}'

# ---------------------------------------------------------------- Parameter
P = wb.create_sheet('Parameter')
P['A1'] = 'Modellannahmen (Purchasing-Modell) – Kostenparameter mit Quelle und Typ'
P['A1'].font = TITLE
P['A2'] = 'Gemessen = aus Export/FinanceReport; Abgeleitet = berechnet; Annahme (rot) = Schätzung, nach jeder Runde prüfen; Teamentscheidung/Teamwissen = vom Team gesetzt.'
P['A2'].font = F(italic=True)
params = [
    (4, 'Wochen je Runde', 26, NUM, 'Einkaufsmenge R1 / Wochenbedarf R1 ≈ 26 für alle Komponenten.'),
    (5, 'Kapitalzins auf Bestand je Runde', 0.075, PCT, 'Fallstudie: Interest components 11.181 € / RM-Bestand 149.075 € = 7,5 %; Interest 25.479 € / Investment Payment terms 339.725 € = 7,5 %. R2 bestätigt: Interest 4.247 € / Payment terms 56.621 € = 7,5 %.'),
    (6, 'Kosten je Palettenplatz RM je Runde', 100, EUR, 'Fallstudie: Pallet locations RM 90.000 € für 900 Plätze; FG 150.000 € für 1.500 Plätze.'),
    (7, 'Admin-Kosten je Bestellung', 60, EUR, 'Fallstudie: Inbound Order lines 271 € + Orders 1.353 € bei 27,1 Bestellungen = 10 € + 50 € je Bestellung.'),
    (8, 'Paletten/IBC je LKW', 30, NUM, 'Fallstudie: ein voller LKW hat 30 Palettenplätze; IBC = 1 Palettenplatz.'),
    (9, 'Liter je Tankwagen', 30000, NUM, 'Fallstudie: Tankwagen 30.000 l, IBC 1.000 l, Fass 250 l.'),
    (10, 'Platzfaktor Lot (0,5 = Ø-Bestand, 1 = Spitze)', 0.75, NUM2, 'Annahme: Lagerplätze müssen zwischen Ø- und Spitzenbestand vorgehalten werden, da sich Spitzen der Komponenten nur teilweise überlagern.'),
    (11, '(nicht mehr verwendet) Fixkosten je Lieferung – frühere Annahme', 240, EUR, 'Seit R3 ersetzt: Fix = Supplier-Info × Kalibrierfaktor (B34), an R2 für alle 5 Lieferanten bestätigt.'),
    (12, '(nicht mehr verwendet) Var. Transport je IBC Vitamin C – frühere Annahme', 33, EUR, 'Seit R3 ersetzt: var. Transport aus dem Ist der letzten Runde (Lot & Trade Unit, Spalte L).'),
    (13, 'ROI aktuell (letzte Runde, je Runde)', '=' + FIN_ROI1, PCT, 'Aus Blatt Finance (FinanceReport).'),
    (14, 'Tage je Runde', 182, NUM, '26 Wochen × 7 Tage.'),
    (15, 'Sicherheitspuffer Lagerkapazität', 0.10, PCT, 'Annahme: Reserve für Lieferverzug/Rejects über dem rechnerischen Spitzenbedarf.'),
    (16, 'Vereinbarte Liefertreue Pack (Vertrag)', CUR[5]['agreed'], PCT, f'Vertrag R{FIN_ROUND} Brit Pack (zertifiziert).'),
    (22, 'Vereinbarte Liefertreue PET (Vertrag)', CUR[6]['agreed'], PCT, f'Vertrag R{FIN_ROUND} Philyp Jones Plastics (zertifiziert).'),
]
for r, lab, val, fmt, com in params:
    P.cell(row=r, column=1, value=lab).font = F()
    put(P, f'B{r}', val, fmt, BLUE, None, com)
    P.cell(row=r, column=3, value=com).font = F(italic=True, color='595959')
for _r, _lab, _val, _fmt, _com in [
    (18, 'Overtime-Kosten je Linienstunde Abfüllung', 273, EUR, f'FinanceReport: Flexible manpower Produktion ÷ (Overtime h × 26): R0 273, R1 273, R{FIN_ROUND} {de(FIN_ALL[FIN_ROUND]['Gross margin - Cost of goods sold - Production costs - Flexible manpower'] / (BL[FIN_ROUND]['Overtime per week (hours)'] * 26), 0)} €/h – bestätigt.'),
    (19, f'Breakdown-Zeit Abfüllanlage R{FIN_ROUND} (h/Woche)', BL[FIN_ROUND]['Breakdown time per week (hours)'], NUM2, f'Export Bottling line, Swiss Fill 2, Runde {FIN_ROUND} (R1: 9,30 h – Rückgang nach Solve-breakdowns-Training und Philyp Quality High).'),
    (20, f'Overtime Abfüllanlage R{FIN_ROUND} (h/Woche)', BL[FIN_ROUND]['Overtime per week (hours)'], NUM2, f"Export Bottling line, Runde {FIN_ROUND}. Ungenutzte Kapazität {de(BL[FIN_ROUND]['Unused capacity per week (hours)'], 2)} h/Wo."),
]:
    P.cell(row=_r, column=1, value=_lab).font = F()
    put(P, f'B{_r}', _val, _fmt, BLUE, None, _com)
    P.cell(row=_r, column=3, value=_com).font = F(italic=True, color='595959')
for _r, _lab, _val, _fmt, _com in [
    (23, 'Rejection-Faktor Quality High', 1.0, NUM2, 'Annahme: Referenz.'),
    (24, 'Rejection-Faktor Quality Middle', 1.5, NUM2, 'Annahme: Middle ≈ 1,5× Rejection von High.'),
    (25, 'Rejection-Faktor Quality Poor', 2.5, NUM2, 'Annahme: Poor ≈ 2,5× Rejection von High (Poor ist ohnehin K.o.).'),
    (26, 'Rejection-Faktor zertifiziert', 0.6, NUM2, 'Annahme: anderes Team senkte PET-Rejection nach Wechsel zu zertifiziertem Lieferanten von 5,6 % auf ~3,1 % (≈ 0,55×).'),
    (27, 'Risikofaktor (Umsatz-/Strafverlust je ungedeckter Woche)', 0.25, PCT, 'Annahme. Obergrenze ~65 %: C-power-Service lag mit Seitan ~6 Punkte unter den anderen Produkten.'),
    (29, 'Zusatzabschlag Liefertreue bei Free capacity < 10 %', 0.08, PCT, 'Abgeleitet R1/R2 (NO8DO, 4 % Free capacity): R1 92 → 84 % (8 Pkt), R2 86 → 72,6 % (13,4 Pkt), abzüglich allgemeiner Lücke 2,2 Pkt → Ø ≈ 8 Pkt. Trio R1 (3 %): 96 → 92,1 %. Wird im Lieferantenvergleich zusätzlich abgezogen.'),
    (37, 'Wirkungsgrad: Δ gelieferte Liefertreue je Pkt höherer Zusage', 0.5, NUM2, 'Abgeleitet R2 (ersetzt Teamwissen „wirkt nur bis Ist + 2 Pkt“): Miami 98 → 99 % ergab geliefert 97,7 → 98,0 % (≈ 0,3); Senkungen wirken voll (NO8DO 92 → 86 %: geliefert 84 → 72,6 %). Annahme 0,5 für Erhöhungen.'),
    (38, 'Erlaubte Senkung der Liefertreue-Zusage (Pkt)', 0, PCT, 'Leitplanke aus R2: Zusage nie senken – NO8DO −6 Pkt kostete −11 Pkt gelieferte Liefertreue (Mango-Verfügbarkeit 99,3 → 98,2 %).'),
    (36, 'Lot-Planungskapazität RM (Plätze) – Basis der Lot-Empfehlung', 900, NUM, 'Teamentscheidung R3: Die Lots stehen fest (SCM hat sie so eingetragen; hergeleitet mit 900 Plätzen). Die RM-Plätze selbst rechnet Ops Rechnung Teil F kostenoptimal gegen den erwarteten Overflow. Gemeinsame Optimierung (kleinere Lots + weniger Plätze): hier die Platzzahl senken – Vorschau in Sensitivität Lager.'),
    (39, 'Overflow-Kosten RM je Palette und Runde', round(FINR['Operating profit - Indirect cost - Stock costs - Overflow raw materials warehouse'] / (RMW['Usage'] * RMW['Overflow (%)'])), EUR, f"Abgeleitet: R1 4.331 € ÷ (Ø 741 × 1,5 %) ≈ 390 €; R{FIN_ROUND} {de(FINR['Operating profit - Indirect cost - Stock costs - Overflow raw materials warehouse'], 0)} € ÷ (Ø {de(RMW['Usage'], 0)} × {pc(RMW['Overflow (%)'], 2)}) = {de(FINR['Operating profit - Indirect cost - Stock costs - Overflow raw materials warehouse'] / (RMW['Usage'] * RMW['Overflow (%)']), 0)} € – bestätigt (≈ 4× regulärer Platz)."),
    (44, 'Ziel-Servicegrad Komponenten (CSL) für Safety stock', 0.99, PCT, 'Teamentscheidung: 99 % je Bestellzyklus (Vorlesung: sf = NORM.S.INV(CSL) = 2,33). Fehlende Komponente stoppt die Abfüllung; mit 99 % CSL liegt die Fill rate deutlich darüber.'),
    (45, 'Mittlere Verspätung verspäteter Lieferungen (× Lead time)', 0.68, NUM2, 'Abgeleitet: Fit an R1/R2 (Pack, PET, Orange, Mango: Liefertreue, SS, Lead time, Component availability). Daraus sL = Faktor × L × √(1 − Liefertreue²) (Verspätung exponentialverteilt).'),
    (49, 'ROI ohne Promotion (Vergleich für den CI-Break-even)', 0.0985, PCT, 'R4-Ist als Vergleichswert. Eine Promotion lohnt nur, wenn der ROI damit über diesem Wert liegt. Nach größeren Modelländerungen neu bestimmen (alle Mengenänderungen leer → ROI im P&L ablesen).'),
    (48, 'Safety-stock-Zuschlag bei aktiver Promotion', 0.10, PCT, 'Promotion-Leitfaden: Komponenten- und Fertigwaren-SS bei Promotion um 10–15 % erhöhen (Nachfragespitzen). Greift automatisch, sobald in der Sales Rechnung E Promotion oder eine Mengenänderung eingetragen ist.'),
    (46, 'Umrechnung Prognosefehler MAPE → σ/Ø', 1.25, NUM2, 'Statistik: bei Normalverteilung ist σ ≈ 1,25 × mittlere absolute Abweichung. MAPE je Produkt aus Export Product.'),
    (43, 'Max. erwarteter RM-Overflow (€/Runde) – Risikogrenze', 4000, EUR, 'Teamvorgabe „Overflow vermeiden“, hier einstellbar: 4.000 € → 800 Plätze (≈ 2 k/Runde teurer als das Kostenoptimum). Kleiner = sicherer und teurer. Empfohlen wird die kleinste RM-Platzzahl, deren erwarteter Overflow unter dieser Grenze bleibt (Ops Rechnung, Teil F). Sehr hoch setzen (z. B. 1000000) = reines Kostenoptimum.'),
    (42, 'Max. Reichweite eines Lots (Wochen)', 12, NUM, 'Teamentscheidung nach Spiel-Hinweis R2 „Vitamin C has a high level of stock“ (20 Wo Bestand, Lot 5 IBC = 28 Wo). Haltbarkeit Vitamin C unbekannt → Lots höchstens 12 Wo. Kostet ≈ 0,2 k €/Runde (mehr Lieferungen).'),
    (40, 'Korrektur Ø RM-Bestand (Ist ÷ Modell)', 1.05, NUM2, 'Abgeleitet: Modell (SS + Lot/2) mit den im Spiel gelaufenen Werten ergibt R1 690 vs. Ist 741 Paletten (1,07), R2 747 vs. Ist 769 (1,03) → 1,05.'),
    (41, 'Streuung RM-Bestand σ/Ø (Normalverteilung)', round(sum(v for _, v in SIG['Raw materials warehouse']) / len(SIG['Raw materials warehouse']), 3), NUM2,
     'Abgeleitet: σ so gewählt, dass der Ist-Overflow herauskommt – ' + ', '.join(f'R{rd} {de(v, 2)}' for rd, v in SIG['Raw materials warehouse']) + ' → Mittelwert.'),
    (35, 'RM-Palettenplätze werden an Bestand angepasst (1 = ja, 0 = nein)', 0, NUM, 'Teamentscheidung seit R2: Operations behält die Palettenplätze (900, evtl. minimal mehr). Dann sind Platzkosten fix → Lot/SS/Tank werden nur mit Kapitalkosten bewertet. Auf 1 setzen, falls Ops doch abbaut.'),
    (34, 'Kalibrierfaktor Transport (Ist ÷ Formel)', 1.105, '0.000', 'R3/R4 exakt 1,105 bei allen Lieferanten (PET R4 1,100 wegen Teil-LKW). Früher: Ist ÷ Formel mit Supplier-Info-Sätzen („volle LKW + Restpaletten“): R1 Orange/Mango/Vitamin C/PET 1,10, Pack 1,09. R2 bestätigt mit den neuen Lieferanten: Pack 1,10, PET (Philyp) 1,10, Orange 1,11, Mango 1,11, Vitamin C (SYI) 1,10.'),
    (33, 'Wechselhürde je Runde (Lieferantenwechsel)', 0, EUR, 'Teamentscheidung (in der Excel auf 0 gesetzt): kein pauschaler Aufschlag – das Ranking rechnet stattdessen die verhandelten Deals ein. Höher setzen = konservativer (weniger Wechsel).'),
    (32, 'K.o.-Grenze Free capacity (inkl. TFC)', 0.03, PCT, 'Mango-Markt: alle Anbieter haben nur 2–4 % (inkl. TFC). K.o. erst unter 3 %; zwischen 3 und 10 % greift der Liefertreue-Abschlag (B29).'),
    (28, 'Vermiedene Breakdown-h/Woche je Qualitätsstufe Verpackung', 1.0, NUM2, 'Annahme für den Negotiate-Rechner: eine Stufe höher (Middle → High) vermeidet ~1 h/Wo Breakdowns an der Abfüllanlage (R1: 9,3 h/Wo gesamt).'),
]:
    P.cell(row=_r, column=1, value=_lab).font = F()
    put(P, f'B{_r}', _val, _fmt, BLUE, YELLOW, _com)
    P.cell(row=_r, column=3, value=_com).font = F(italic=True, color='595959')
P['A30'] = 'Tank Yard: variable Kosten je Ø belegtem Tank und Runde'
P['A30'].font = F()
put(P, 'B30', '=(26196.4071-25281.5331)/(6.1388-5.8538)', EUR)
P['C30'] = 'FinanceReport Outsourcing tank yard R−2 26.196 € / R−1 25.282 €; Ø Tanks lt. TFC_-2_1.xlsx 6,14 / 5,85 → 2-Punkt-Schätzung.'
P['C30'].font = F(italic=True, color='595959')
P['A31'] = 'Tank Yard: Fixkosten je Runde (nur wenn genutzt)'
P['A31'].font = F()
put(P, 'B31', '=25281.5331-5.8538*B30', EUR)
P['C31'] = 'Achsenabschnitt der 2-Punkt-Schätzung; R1 ohne Tanks = 0 €.'
P['C31'].font = F(italic=True, color='595959')
P['A21'] = 'ROI-wirksamer Kapitalkostensatz je Runde (Zins + ROI)'
P['A21'].font = F()
put(P, 'B21', '=B5+B13', PCT)
P['C21'] = 'Gebundenes Kapital kostet 7,5 % Zins (Gewinn) UND senkt den ROI über das Investment: ΔROI ≈ (ΔGewinn − ROI × ΔInvestment) ÷ Investment. Für Bestand und Zahlungsziele verwendet.'
P['C21'].font = F(italic=True, color='595959')
P['A17'] = 'Liefertreue-Lücke (vereinbart − geliefert), gilt für alle Kandidaten'
P['A17'].font = F()
put(P, 'B17', f"=AVERAGE(B16-'{DSN}'!Q5,B22-'{DSN}'!Q6)", PCT)
P['C17'] = f"Mittel aus zwei Messungen R{FIN_ROUND}: Pack (Brit Pack) {pc(CUR[5]['agreed'], 0)} vereinbart → {pc(comp[('Pack 1 liter', FIN_ROUND)]['Delivery reliability (%)'])} geliefert; PET (Philyp, zertifiziert) {pc(CUR[6]['agreed'], 0)} → {pc(comp[('PET', FIN_ROUND)]['Delivery reliability (%)'])}. Seit R3 auch für zertifizierte Kandidaten abgezogen (Philyp zeigt die Lücke trotz Zertifikat)."
P['C17'].font = F(italic=True, color='595959')
P['D3'] = 'Typ'
P['D3'].font = BOLD
for _r, _t in {4: 'Gemessen', 5: 'Gemessen', 6: 'Gemessen', 7: 'Gemessen', 8: 'Spielregel', 9: 'Spielregel', 10: 'Annahme', 11: 'Abgeleitet', 12: 'Annahme', 13: 'Gemessen', 14: 'Gemessen', 15: 'Annahme', 16: 'Gemessen', 17: 'Abgeleitet', 18: 'Gemessen', 19: 'Gemessen', 20: 'Gemessen', 21: 'Abgeleitet', 22: 'Gemessen', 23: 'Annahme', 24: 'Annahme', 25: 'Annahme', 26: 'Annahme', 27: 'Annahme', 28: 'Annahme', 29: 'Abgeleitet', 30: 'Abgeleitet', 31: 'Abgeleitet', 32: 'Annahme', 33: 'Teamentscheidung', 34: 'Abgeleitet', 35: 'Teamentscheidung', 36: 'Operations', 37: 'Abgeleitet', 38: 'Teamentscheidung', 39: 'Abgeleitet', 40: 'Abgeleitet', 41: 'Abgeleitet', 42: 'Teamentscheidung', 43: 'Teamentscheidung', 44: 'Teamentscheidung', 45: 'Abgeleitet', 46: 'Annahme', 48: 'Annahme', 49: 'Abgeleitet'}.items():
    P.cell(row=_r, column=4, value=_t).font = F(color='C00000') if _t == 'Annahme' else F()
P.column_dimensions['D'].width = 18
P.column_dimensions['A'].width = 48
P.column_dimensions['B'].width = 14
P.column_dimensions['C'].width = 120

# ---------------------------------------------------------------- Daten
D = wb.create_sheet(DSN)
D['A1'] = f'Rohdaten Komponenten R{PREV}/R{FIN_ROUND} (Quelle: {", ".join(os.path.basename(p_) for p_ in SRC_LIST)}, Blätter Component & Product)'
D['A1'].font = TITLE
dh = ['Komponente', 'Lieferant', 'Einheit', 'Einheiten je Palette/IBC', 'Bedarf/Woche R1', 'Preis R1',
      'Order size R0', 'Bestellungen R0', 'Transport R0', 'Order size R1', 'Bestellungen R1', 'Transport R1',
      'Bestand Wochen R1', 'Einkaufswert R1', 'Einkaufsmenge R1', 'Liefertreue R0', 'Liefertreue R1',
      'Rejection R1', 'Komp.-Verfügbarkeit R1', 'Preis R0', 'Umsatz abh. Produkte/Woche R1', 'Methode Transport-Schätzung',
      'Materialpreis R1 (Preis − Transport je Einheit)', 'Transport je Einheit R1']
dh = [RL(t) for t in dh]
header(D, 4, dh, [14, 24, 8, 12, 12, 9, 12, 11, 12, 12, 11, 12, 11, 13, 13, 10, 10, 10, 11, 9, 14, 30, 14, 12])
for i, (key, lab, sup, unit, tu, filt, meth) in enumerate(COMPS):
    r = FIRST + i
    c0, c1 = comp[(key, PREV)], comp[(key, FIN_ROUND)]
    exposure = sum(p['Demand per week (value)'] for p in prod if filt(p['Product']))
    vals = [lab, sup, unit, tu, c1['Demand per week (piece or liter)'], c1['Purchase value previous round'] / c1['Amount purchased previous round (piece or liters)'],
            c0['Order size'], c0['Order lines previous round'], c0['Transport costs previous round'],
            c1['Order size'], c1['Order lines previous round'], c1['Transport costs previous round'],
            c1['Stock (weeks)'], c1['Purchase value previous round'], c1['Amount purchased previous round (piece or liters)'],
            c0['Delivery reliability (%)'], c1['Delivery reliability (%)'], c1['Rejection (%)'],
            c1['Component availability (%)'], c0['Purchase value previous round'] / c0['Amount purchased previous round (piece or liters)'], exposure, meth]
    fmts = [None, None, None, NUM, NUM, EUR4, NUM, NUM2, EUR, NUM, NUM2, EUR, NUM2, EUR, NUM, PCT, PCT, PCT2, PCT, EUR4, EUR, None]
    for j, (v, f) in enumerate(zip(vals, fmts), 1):
        put(D, f'{L(j)}{r}', v, f, BLUE if j > 3 else F())
    put(D, f'X{r}', f'=L{r}/O{r}', EUR4)
    put(D, f'W{r}', f'=F{r}-X{r}', EUR4, BOLD)
D['D5'].comment = Comment('Fallstudie: 17.280 Packs (gefaltet) je Palette, 1.080 PET-Flaschen je Palette, IBC = 1.000 l.', 'Claude')
D['F5'].comment = Comment('Preis = Purchase value ÷ Amount purchased (exakt; die Spalte Purchase price im Export ist auf 4 Stellen gerundet).', 'Claude')
D['U5'].comment = Comment(f'Summe Demand per week (value) R{FIN_ROUND} aller Produkte, die diese Komponente enthalten (Product-Blatt). Maß für das Umsatzrisiko bei Komponentenmangel.', 'Claude')
D['W4'].comment = Comment('Der Einkaufspreis im Export enthält den Transport: Pack hat in R0 und R1 denselben Materialpreis (0,02982 €), die Preisdifferenz ist genau der Transport je Stück. CI-Änderungen wirken daher nur auf den Materialpreis.', 'Claude')
D['A12'] = 'Transport ist im Einkaufspreis enthalten (Purchase value im FinanceReport = Menge × Preis, keine eigene Transportzeile). Modell: Einkauf = Materialpreis × CI-Faktor; Transport separat; P&L-Einkauf = beides.'
D['A12'].font = F(italic=True)
D['A11'] = 'Hinweis: Runde 0 nutzte für Orange Tankwagen (Tank Yard 1,195 Tanks/Woche ≈ 35.360 l / 30.000 l), Runde 1 IBC (Tank Yard leer, Preis +2,6 %).'
D['A11'].font = F(italic=True)

DS = f"'{DSN}'!"

# ---------------------------------------------------------------- Lot & Trade Unit
T = wb.create_sheet('Lot & Trade Unit')
T['A1'] = 'Lot Size & Trade Unit je Komponente (Bestellmenge = Wochenbedarf × Lot-Wochen, gerundet auf Trade Units)'
T['A1'].font = TITLE
T['A2'] = 'Kosten je Runde = Bestellungen × (Fixkosten Lieferung + Admin) + Lot × (Kapitalkosten/2 + Platzkosten × Platzfaktor); Kapitalkosten = Zins + ROI. EOQ-Spanne: Platzkosten auf Ø- bzw. Spitzenbestand.'
T['A2'].font = F(italic=True)
th = ['Komponente', 'Bedarf/Woche', 'Einheiten je TU', 'Bedarf/Woche in TU', 'Order size R1', 'Lot R1 (Wochen)',
      'Lot R1 (TU)', 'Lot R1 (LKW)', 'Transport je Lieferung R0', 'Transport je Lieferung R1', 'Methode',
      'Var. Transport je TU', 'Fixkosten je Lieferung', 'Bestellkosten S (fix + Admin)', 'Bedarf je Runde',
      'Kapitalkosten je Einheit/Runde (Zins + ROI)', 'Platzkosten je Einheit/Runde', 'EOQ (Platz auf Ø)', 'EOQ (Platz auf Spitze)',
      'EOQ min (Wochen)', 'EOQ max (Wochen)', 'Lot R2 (TU) = SCM-Eingabe', 'Lot R2 (Menge)', 'Lot R2 (Wochen)',
      'LKW je Lieferung', 'Bestellungen/Runde neu', 'Bestellungen/Runde R1', 'Kosten/Runde Lot R1', 'Kosten/Runde Vorschlag',
      'Ersparnis/Runde', 'Trade-Unit-Empfehlung', 'Lot mit Platzgrenze (TU) – Bewertungsbasis Lieferantenvergleich', 'Lot mit Platzgrenze (Menge)', 'Bestellungen/Runde bei Lot mit Platzgrenze', 'Lot-Überhang R1 [Wo] = Order size Ist − eingetragenes Lot', 'Gekaufte Menge ÷ Bedarf R1 (Rejects)']
th = [RL(t) for t in th]
header(T, 4, th, [14, 11, 10, 10, 11, 9, 9, 8, 11, 11, 24, 10, 10, 11, 12, 11, 11, 11, 11, 9, 9, 10, 11, 10, 9, 10, 10, 11, 11, 11, 44, 14, 12, 12, 14, 12])
for i in range(5):
    r = FIRST + i
    key = COMPS[i][0]
    liquid = COMPS[i][3] == 'l'
    f = {
        'A': (f'={DS}A{r}', None, GREEN), 'B': (f"={DS}E{r}*'Sales Rechnung'!$B${SFC_K + r - 5}", NUM, GREEN), 'C': (f'={DS}D{r}', NUM, GREEN),
        'D': (f'=B{r}/C{r}', NUM1, None), 'E': (f'={DS}J{r}', NUM, GREEN), 'F': (f'=E{r}/B{r}', NUM2, None),
        'G': (f'=E{r}/C{r}', NUM1, None), 'H': (f'=G{r}/Parameter!$B$8', NUM2, None),
        'I': (f'={DS}I{r}/{DS}H{r}', EUR, GREEN), 'J': (f'={DS}L{r}/{DS}K{r}', EUR, GREEN), 'K': (f'={DS}V{r}', None, GREEN),
    }
    # Transport je Lieferung = Fix + var × TU. Fix = Kalibrierfaktor × Kosten je Sendung (Supplier-Info des aktuellen Lieferanten),
    # var = Rest des Ist-Transports je Lieferung der letzten Runde ÷ TU je Lieferung (gilt auch nach Lieferantenwechsel)
    f['M'] = (f"=Parameter!$B$34*'Lieferantenvergleich'!$B${lvr(r, 'Kosten je Sendung (€)')}", EUR, GREEN)
    f['L'] = (f'=(J{r}-M{r})/G{r}', EUR2, None)
    f.update({
        'N': (f'=M{r}+Parameter!$B$7', EUR, None), 'O': (f'=B{r}*Parameter!$B$4', NUM, None),
        'P': (f'={DS}F{r}*Parameter!$B$21', EUR4, None), 'Q': (f'=Parameter!$B$6*Parameter!$B$35/C{r}', EUR4, None),
        'R': (f'=SQRT(2*O{r}*N{r}/(P{r}+Q{r}))', NUM, None), 'S': (f'=SQRT(2*O{r}*N{r}/(P{r}+2*Q{r}))', NUM, None),
        'T': (f'=S{r}/B{r}', NUM2, None), 'U': (f'=R{r}/B{r}', NUM2, None),
        'V': (f'=MAX(1,ROUNDUP({EFF[("lot", r)]}*D{r},0))', NUM, GREEN),
        'W': (f'=V{r}*C{r}', NUM, None), 'X': (f'=W{r}/B{r}', NUM2, None), 'Y': (f'=V{r}/Parameter!$B$8', NUM2, None),
        'AI': (UEB[r], NUM2, BLUE), 'AJ': (MENGE[r], '0.0000', BLUE), 'Z': (f'=O{r}*AJ{r}/(W{r}+AI{r}*B{r})', NUM1, None), 'AA': (f'=O{r}/E{r}', NUM1, None),
        'AB': (f'=AA{r}*N{r}+E{r}*(P{r}/2+Q{r}*Parameter!$B$10)', EUR, None),
        'AC': (f'=Z{r}*N{r}+(W{r}+AI{r}*B{r})*(P{r}/2+Q{r}*Parameter!$B$10)', EUR, None),
        'AD': (f'=AB{r}-AC{r}', EUR, None),
        'AF': (f'=IF({SS_}{L(9 + i)}{SENS_PLAN}="",{SS_}{L(2 + i)}{SENS_SRL},{SS_}{L(9 + i)}{SENS_PLAN})', NUM, GREEN),
        'AG': (f'=AF{r}*C{r}', NUM, None), 'AH': (f'=O{r}/AG{r}', NUM1, None),
    })
    if liquid:
        f['AE'] = (f'=IF(W{r}>=Parameter!$B$9,"IBC; Tankwagen prüfen (Lot = "&TEXT(W{r}/Parameter!$B$9,"0.0")&" Tanks) – siehe Break-even","IBC 1.000 l: "&TEXT(V{r},"0")&" IBC je Lieferung ("&TEXT(Y{r},"0.0")&" LKW)")', None, None)
    else:
        f['AE'] = (f'=IF(Y{r}>=1,"Palette; Lot in vollen LKW: "&TEXT(V{r},"0")&" Pal. = "&TEXT(Y{r},"0.0")&" LKW","Palette (Teilladung): "&TEXT(V{r},"0")&" Pal. = "&TEXT(Y{r},"0.00")&" LKW")', None, None)
    for col, (val, fmt, font) in f.items():
        put(T, f'{col}{r}', val, fmt, font)
    T[f'AE{r}'].alignment = WRAP
T['M5'].comment = Comment(f'Fix je Lieferung = 1,10 × Kosten je Sendung (Supplier-Info); var. = (Ist-Transport je Lieferung R{FIN_ROUND} − Fix) ÷ TU je Lieferung. R2 geprüft: Supplier-Info × 1,10 trifft alle 5 Lieferanten auf ±1 %.', 'Claude')
T['V5'].comment = Comment('Lot = Lot size (weeks) aus Blatt Supply Chain (Im Modell) × Wochenbedarf, aufgerundet auf ganze Trade Units.', 'Claude')
r = LAST + 1
T[f'A{r}'] = 'Summe'
T[f'A{r}'].font = BOLD
for col in ['AB', 'AC', 'AD']:
    put(T, f'{col}{r}', f'=SUM({col}{FIRST}:{col}{LAST})', EUR, BOLD)

LT = "'Lot & Trade Unit'!"

# ---------------------------------------------------------------- Break-even
B = wb.create_sheet('Break-even')
B['A1'] = 'Break-even je Vertragsparameter: Wie viel Preisaufschlag darf eine bessere Option kosten?'
B['A1'].font = TITLE
B['A2'] = 'Regel: Option im Spiel wählen, wenn deren Preisaufschlag (Contract Index) kleiner ist als der hier berechnete maximale Aufschlag.'
B['A2'].font = F(italic=True)
bh = ['Komponente', 'Safety Stock heute (Wochen)', 'Safety Stock heute (TU)', 'Kosten 1 Woche SS je Runde',
      'Einkaufswert/Runde (Material)', 'Break-even Aufschlag je eingesparter SS-Woche', 'Liefertreue R1',
      'SS R2 (Wochen, SCM-Eingabe)', 'SS-Änderung (Wochen)', 'Kostenwirkung SS/Runde',
      'Max. Aufschlag Liefertreue/Fenster (aus SS-Abbau)', 'Umsatz abh. Produkte/Runde',
      'Hebel Umsatz ÷ Einkaufswert', '1 % Preisaufschlag kostet', 'Rejection R1',
      'Rejektionskosten-Proxy/Runde', 'Break-even Aufschlag Qualität (ohne Breakdown-Effekt)']
bh = [RL(t) for t in bh]
header(B, 4, bh, [14, 12, 11, 12, 13, 14, 10, 13, 11, 13, 14, 14, 11, 12, 10, 13, 16])
for i in range(5):
    r = FIRST + i
    f = {
        'A': (f'={DS}A{r}', None, GREEN),
        'B': (f'={DS}M{r}-{LT}F{r}/2', NUM2, None),
        'C': (f'=B{r}*{LT}D{r}', NUM1, None),
        'D': (f'={LT}B{r}*({LT}P{r}+{LT}Q{r})', EUR, None),
        'E': (f'={DS}W{r}*{LT}O{r}', EUR, None),
        'F': (f'=D{r}/E{r}', PCT2, None),
        'G': (f'={DS}Q{r}', PCT, GREEN),
        'H': (f'={EFF[("ss", r)]}', NUM2, GREEN),
        'I': (f'=H{r}-B{r}', NUM2, None),
        'J': (f'=I{r}*D{r}', EUR, None),
        'K': (f'=MAX(0,-J{r})/E{r}', PCT2, None),
        'L': (f'={DS}U{r}*Parameter!$B$4', EUR, None),
        'M': (f'=L{r}/E{r}', '0"x"', None),
        'N': (f'=E{r}*0.01', EUR, None),
        'O': (f'={DS}R{r}', PCT2, GREEN),
        'P': (f'=O{r}*({DS}L{r}+{DS}K{r}*Parameter!$B$7)', EUR, None),
        'Q': (f'=P{r}/E{r}', PCT2, None),
    }
    for col, (val, fmt, font) in f.items():
        put(B, f'{col}{r}', val, fmt, font)
B['B5'].comment = Comment('Safety Stock ≈ Ø-Bestand in Wochen − halbe Lot-Größe in Wochen (Näherung aus R1-Daten).', 'Claude')
B['D5'].comment = Comment('Eine Woche Bedarf × (Zins + Palettenplatz) je Einheit und Runde. Wirkt nur, wenn Operations die RM-Palettenplätze entsprechend reduziert.', 'Claude')
B['P5'].comment = Comment('Näherung: abgelehnte Lieferungen müssen erneut geliefert werden (Transport + Admin). Breakdowns an der Abfüllanlage durch schlechte Verpackung sind NICHT enthalten – echter Nutzen bei Pack/PET daher höher.', 'Claude')
r = LAST + 1
B[f'A{r}'] = 'Summe'
B[f'A{r}'].font = BOLD
for col in ['D', 'E', 'J', 'L', 'P']:
    put(B, f'{col}{r}', f'=SUM({col}{FIRST}:{col}{LAST})', EUR, BOLD)

# Payment term block
B['A13'] = 'Zahlungsziel Lieferant: +ΔWochen senkt Investment um EK × ΔW/26 und spart 7,5 % Zins darauf; kostet CI-Aufschlag x auf den Einkauf'
B['A13'].font = BOLD
pt = [
    (14, 'Δ Zahlungsziel (Wochen)', 4, NUM, BLUE, YELLOW),
    (15, 'ROI aktuell je Runde', '=Parameter!B13', PCT, GREEN, None),
    (16, 'Grenz-Aufschlag/-Nachlass = (Zins + ROI) × ΔWochen ÷ 26', '=Parameter!B21*B14/Parameter!B4', PCT2, None, None),
    (17, 'Bewertung längeres Zahlungsziel', '=IF(B16<=0,"Nicht verlängern","Verlängern, wenn CI-Aufschlag < "&TEXT(B16,"0.00%")&" je "&TEXT(B14,"0")&" Wochen")', None, None, None),
    (18, 'Bewertung kürzeres Zahlungsziel', '=IF(B16<=0,"Jeden Nachlass annehmen","Verkürzen, wenn CI-Nachlass > "&TEXT(B16,"0.00%")&" je "&TEXT(B14,"0")&" Wochen")', None, None, None),
]
for r, lab, val, fmt, font, fill in pt:
    B.cell(row=r, column=1, value=lab).font = F()
    put(B, f'B{r}', val, fmt, font, fill)
B['B16'].comment = Comment('Herleitung: Investment-Position Payment terms = Forderungen − Verbindlichkeiten (Fallstudie 339.725 €, verzinst mit 7,5 %). (P − x·EK + i·EK·ΔW/26) ÷ (I − EK·ΔW/26) > P ÷ I  ⇔  x < (i + ROI) · ΔW/26. EK = Einkaufswert je Runde, i = 7,5 %.', 'Claude')

# Orange tank vs IBC
B['A21'] = 'Orange: Tankwagen vs. IBC (R0 lief über Tankwagen, R1 über IBC)'
B['A21'].font = BOLD
ob = [
    (22, f'Materialpreis IBC (R{FIN_ROUND})', f'={DS}W7', EUR4, GREEN, None),
    (23, 'Materialpreis Tankwagen (Annahme: −0,0040 CI wie Test R2: 1,0130 → 1,0090)', f'={DS}W7*({CUR[7]["ci"]}-0.004)/{CUR[7]["ci"]}', EUR4, GREEN, None),
    (24, 'Bedarf je Runde (l)', f'={LT}O7', NUM, GREEN, None),
    (25, 'Preisvorteil Tank je Runde', '=(B22-B23)*B24', EUR, None, None),
    (26, f'Transport €/l IBC (R{FIN_ROUND})', f'={DS}L7/{DS}O7', EUR4, GREEN, None),
    (27, 'Transport €/l Tank (R0, Tankwagen)', comp[('Orange', 0)]['Transport costs previous round'] / (comp[('Orange', 0)]['Order size'] * comp[('Orange', 0)]['Order lines previous round']), EUR4, BLUE, None),
    (28, 'Transportvorteil Tank je Runde', '=(B26-B27)*B24', EUR, None, None),
    (29, 'Ø Orange-Paletten im RM bei Vorschlag (SS + Lot/2)', f'=H7*{LT}D7+{LT}AF7/2', NUM, None, None),
    (30, 'Platzvorteil Tank (nur wenn Ops RM-Plätze abbaut, Parameter B35)', '=B29*Parameter!B6*Parameter!B35', EUR, None, None),
    (31, 'Kosten Tank Yard je Runde (fix + je Ø-Tank: SS + Lot/2)', f'=Parameter!B31+Parameter!B30*(H7*{LT}B7+{LT}AG7/2)/Parameter!B9', EUR, None, None),
    (32, 'Nettovorteil Tankwagen je Runde', '=B25+B28+B30-B31', EUR, None, None),
]
for r, lab, val, fmt, font, fill in ob:
    B.cell(row=r, column=1, value=lab).font = F()
    put(B, f'B{r}', val, fmt, font, fill)
B.cell(row=33, column=1, value='Bewertung').font = F()
put(B, 'B33', None)
B['B33'].value = f'=IF(B32>0,"Tankwagen wählen ("&TEXT({LT}AG7/Parameter!B9,"0.0")&" Tanks je Lieferung) – nur wenn Ops ~"&TEXT(B29,"0")&" RM-Palettenplätze abbaut; sonst "&TEXT(B32-B30,"#,##0")&" €/Runde","IBC beibehalten")'
B['B31'].comment = Comment('Nutzungsabhängig (Parameter B30/B31): R0 kostete 25.282 € bei Ø 5,85 Tanks; mit Lot 2 Tanks + 2 Wo SS ≈ 3,2 Tanks.', 'Claude')
B.column_dimensions['A'].width = 52


B['A36'] = 'Qualität wird im Blatt Negotiate bewertet (Hebel Quality, Leitplanke: nie senken).'
B['A36'].font = F(italic=True)

# ---------------------------------------------------------------- Lieferantenvergleich
BE = "'Break-even'!"
V = wb.create_sheet('Lieferantenvergleich')
V['A1'] = 'Lieferantenvergleich – alle Kandidaten aus dem supplier market (TCO je Runde inkl. Risiko)'
V['A1'].font = TITLE
V['A2'] = ('Werte aus den Screenshots (blau). Gelb = Annahmen (Transport je TU der Kandidaten, Faktoren auf Blatt Parameter). '
           'Bestwahl = niedrigste TCO je Runde abzüglich verhandelter Deals, ohne K.o.-Kriterium (Quality Poor oder Free capacity < 3 %).')
V['A2'].font = F(italic=True)
V.column_dimensions['A'].width = 44
for col in 'BCDEFGH':
    V.column_dimensions[col].width = 21
V.column_dimensions['I'].width = 70

LV_NOTES = {
    'Contract index': 'Materialpreis = Materialpreis der letzten Runde × CI Kandidat ÷ CI aktuell (Transport ist separat, Zeile Transport je Runde). Kandidaten-CI = Angebot (meist 4 Wo Zahlungsziel).',
    'Delivery window (Tage)': '4 hours = 0,17; 1 day = 1; 2 days = 2; 1 week = 7.',
    'Free capacity': 'Nicht einstellbar: Kapazität des Lieferanten (Spiel-Info). Wirkt nur über die Lieferantenwahl – unter 10 % zieht das Modell Liefertreue ab (Parameter B29), unter 3 % K.o.',
    'Verhandelte Deals netto je Runde (Negotiate)': 'Netto der abgeschlossenen Paket-Deals (Nutzen − CI-Kosten, Blatt Negotiate). Ohne Verhandlung = 0 (konservativ: nur gemessene Konditionen zählen).',
    'Var. Transport je TU (€)': 'Supplier-Info (blau). Im Rechenkern (Lot & Trade Unit L) zusätzlich aus dem Ist der letzten Runde nachgerechnet.',
    'Erwartete Rejection': 'Rejection R1 ÷ (Qualitätsfaktor × Zertifikatsfaktor) aktuell × Faktoren Kandidat (Parameter B23–B26).',
    'Effektive Liefertreue': 'Aktuell = geliefert in der letzten Runde. Kandidat = vereinbart − Lücke (Parameter B17, seit R2 auch bei zertifizierten) − Abschlag Free capacity < 10 % (Parameter B29).',
    'Transport je Runde': 'Bedarf/TU × var. Transport + Bestellungen × Fixkosten (Lot-Vorschlag).',
    'Puffer-Bedarf (Wochen)': 'Heuristik: 1 + Lead time (Wo) × (1 − eff. Liefertreue) + ½ × Lieferfenster (Wo).',
    'Puffer-Kosten je Runde': 'Puffer-Wochen × Kosten 1 SS-Woche (Break-even D).',
    'Rejection-Kosten je Runde': 'Rejection × Transport (Nachlieferung). Breakdowns separat: Zeile „Tolerierbare Mehr-Breakdowns“.',
    'Zahlungsziel-Vorteil je Runde': '−(Zins + ROI) × Einkauf × effektives Zahlungsziel ÷ 26. „When ordering“: Ziel läuft ab Bestellung → effektiv minus Lead time. Leer = ab Lieferung.',
    'Start payment term': 'Aus der Supplier-Info: „At delivery“ oder „When ordering“. Gelb = fehlt (gerechnet wie „At delivery“).',
    'Verfügbarkeitsrisiko (ungedeckte Wochen)': 'Lead time (Wo) × (1 − eff. Liefertreue).',
    'Risikokosten je Runde': 'Ungedeckte Wochen × abhängiger Wochenumsatz × Risikofaktor (Parameter B27).',
    'TCO je Runde': 'Einkauf + Transport + Puffer + Rejection + Zahlungsziel + Risiko + Trade-Unit-Zusatzkosten.',
    'Kosten je Sendung (€)': 'Supplier-Info. Transport = Kalibrierfaktor × Bestellungen × (Sendung + Einheiten × Satz), bewertet beim Lot mit Platzgrenze (für alle Lieferanten gleich; der Transport beim gewählten Lot steht in der SCM Rechnung). Palette: volle LKW zum FTL-Satz + Restpaletten zum Palettensatz (max. 1 FTL) – bestätigt durch R1-Ist (PET 1,10, Pack 1,09). IBC/Drum (250 l): immer Satz je Einheit. Tank: Bedarf ÷ 30.000 l × (Sendung + Tankwagen-Satz).',
    'Transport je FTL/Tank (€)': 'Aus der Supplier-Info im Spiel (Preis je voller LKW bzw. Tankwagen).',
    'Zusatzkosten Trade Unit je Runde': 'Nur Tank: Lot steigt auf 30.000 l (mehr Kapital) + Tank-Yard-Kosten − eingesparte RM-Plätze.',
    'Tolerierbare Mehr-Breakdowns (h/Wo) bis Break-even': 'Nur Verpackung: so viele zusätzliche Breakdown-Stunden/Woche (273 €/h) darf der Kandidat verursachen, bevor sein TCO-Vorteil weg ist.',
}


def qf(x):
    return f'IF({x}="High",Parameter!$B$23,IF({x}="Middle",Parameter!$B$24,Parameter!$B$25))'


def cf(x):
    return f'IF({x}=1,Parameter!$B$26,1)'


def lv_block(s, title, cur, cands, packaging, override=None, override_note=None):
    top = LV_TOP[s]
    hdr = [title, 'Aktuell'] + [f'Kandidat {k + 1}' for k in range(6)] + ['Erläuterung']
    for j, t in enumerate(hdr, 1):
        c = V.cell(row=top, column=j, value=t)
        c.font = BOLD
        c.fill = HEAD
        c.border = BOX
    R = {lab: lvr(s, lab) for lab in LV_LABELS}
    for lab, r in R.items():
        a = V.cell(row=r, column=1, value=lab)
        a.font = F()
        a.border = BOX
        n = V.cell(row=r, column=9, value=LV_NOTES.get(lab, ''))
        n.font = F(italic=True, color='595959')
        n.alignment = WRAP
    raw = [('Lieferant', 'name', None), ('Country', 'country', None), ('Transport mode', 'mode', None),
           ('Contract index', 'ci', '0.0000'), ('Quality (High/Middle/Poor)', 'q', None), ('Lead time (Tage)', 'lt', NUM),
           ('Certification (1 = ja, 0 = nein)', 'cert', NUM), ('Free capacity', 'cap', PCT), ('Payment term (Wochen)', 'pt', NUM),
           ('Start payment term', 'start', None),
           ('Trade unit', 'tu', None), ('Agreed delivery reliability', 'agreed', PCT), ('Delivery window (Tage)', 'win', NUM2)]
    cols = ['B'] + ['CDEFGH'[k] for k in range(len(cands))]
    for col, sup in zip(cols, [cur] + cands):
        for lab, key, fmt in raw:
            put(V, f'{col}{R[lab]}', sup.get(key), fmt, BLUE, YELLOW if (sup.get(key) is None or key in sup.get('assumed', ())) else None)
        if 'ship' in sup:
            put(V, f'{col}{R["Var. Transport je TU (€)"]}', sup['trans'], EUR2, BLUE)
            put(V, f'{col}{R["Kosten je Sendung (€)"]}', sup['ship'], EUR, BLUE)
            put(V, f'{col}{R["Transport je FTL/Tank (€)"]}', sup['ftl'], EUR, BLUE)
        elif col == 'B':
            put(V, f'B{R["Var. Transport je TU (€)"]}', f'={LT}L{s}', EUR2, GREEN)
        else:
            put(V, f'{col}{R["Var. Transport je TU (€)"]}', sup['trans'], EUR2, BLUE, YELLOW)
        if 'ship' not in sup:
            put(V, f'{col}{R["Kosten je Sendung (€)"]}', None, EUR, BLUE, YELLOW)
            put(V, f'{col}{R["Transport je FTL/Tank (€)"]}', None, EUR, BLUE, YELLOW)
    for col in 'BCDEFGH':
        nm = f'{col}{R["Lieferant"]}'
        g = (lambda e: f'={e}') if col == 'B' else (lambda e, nm=nm: f'=IF({nm}="","",{e})')
        c = lambda lab: f'{col}{R[lab]}'
        b = lambda lab: f'$B${R[lab]}'
        if col == 'B':
            put(V, c('Preis je Einheit (€)'), f'={DS}W{s}', EUR4, GREEN)
            put(V, c('Erwartete Rejection'), f'={DS}R{s}', PCT2, GREEN)
            put(V, c('Effektive Liefertreue'), f'={DS}Q{s}', PCT, GREEN)
        else:
            put(V, c('Preis je Einheit (€)'), g(f'{b("Preis je Einheit (€)")}*{c("Contract index")}/{b("Contract index")}'), EUR4)
            put(V, c('Erwartete Rejection'), g(f'{b("Erwartete Rejection")}/({qf(b("Quality (High/Middle/Poor)"))}*{cf(b("Certification (1 = ja, 0 = nein)"))})*{qf(c("Quality (High/Middle/Poor)"))}*{cf(c("Certification (1 = ja, 0 = nein)"))}'), PCT2)
            put(V, c('Effektive Liefertreue'), g(f'{c("Agreed delivery reliability")}-Parameter!$B$17-IF({c("Free capacity")}<0.1,Parameter!$B$29,0)'), PCT)
        put(V, c('Bedarf je Runde'), g(f'{LT}O{s}'), NUM)
        put(V, c('Einkauf je Runde'), g(f'{c("Preis je Einheit (€)")}*{c("Bedarf je Runde")}'), EUR)
        put(V, c('Transport je Runde'), g(f'IF({c("Kosten je Sendung (€)")}="",{c("Bedarf je Runde")}/{LT}C{s}*{c("Var. Transport je TU (€)")}+{LT}AH{s}*{LT}M{s},'
                                         f'Parameter!$B$34*IF({c("Trade unit")}="Tank",{LT}O{s}/Parameter!$B$9*({c("Kosten je Sendung (€)")}+{c("Transport je FTL/Tank (€)")}),'
                                         f'{LT}AH{s}*({c("Kosten je Sendung (€)")}+IF({c("Trade unit")}="Pallet",INT({LT}AF{s}/Parameter!$B$8)*{c("Transport je FTL/Tank (€)")}+MIN(MOD({LT}AF{s},Parameter!$B$8)*{c("Var. Transport je TU (€)")},{c("Transport je FTL/Tank (€)")}),'
                                         f'IF({c("Trade unit")}="Drum",{LT}AG{s}/250,{LT}AF{s})*{c("Var. Transport je TU (€)")}))))'), EUR)
        put(V, c('Zusatzkosten Trade Unit je Runde'), g(f'IF({c("Trade unit")}="Tank",MAX(0,(Parameter!$B$9-{LT}AG{s})/2*{LT}P{s}+Parameter!$B$31+Parameter!$B$30*({BE}H{s}*{LT}B{s}+Parameter!$B$9/2)/Parameter!$B$9-({BE}H{s}*{LT}D{s}+{LT}AF{s}/2)*Parameter!$B$6),0)'), EUR)
        put(V, c('Puffer-Bedarf (Wochen)'), g(f'1+{c("Lead time (Tage)")}/7*(1-{c("Effektive Liefertreue")})+0.5*{c("Delivery window (Tage)")}/7'), NUM2)
        put(V, c('Puffer-Kosten je Runde'), g(f'{c("Puffer-Bedarf (Wochen)")}*{BE}D{s}'), EUR)
        put(V, c('Rejection-Kosten je Runde'), g(f'{c("Erwartete Rejection")}*{c("Transport je Runde")}'), EUR)
        put(V, c('Zahlungsziel-Vorteil je Runde'), g(f'-Parameter!$B$21*({c("Einkauf je Runde")}+{c("Transport je Runde")})*MAX(0,{c("Payment term (Wochen)")}-IF({c("Start payment term")}="When ordering",{c("Lead time (Tage)")}/7,0))/Parameter!$B$4'), EUR)
        put(V, c('Verfügbarkeitsrisiko (ungedeckte Wochen)'), g(f'{c("Lead time (Tage)")}/7*(1-{c("Effektive Liefertreue")})'), NUM2)
        put(V, c('Risikokosten je Runde'), g(f'{c("Verfügbarkeitsrisiko (ungedeckte Wochen)")}*{BE}L{s}/Parameter!$B$4*Parameter!$B$27'), EUR)
        put(V, c('TCO je Runde'), g('+'.join(c(x) for x in ['Einkauf je Runde', 'Transport je Runde', 'Puffer-Kosten je Runde',
                                                             'Rejection-Kosten je Runde', 'Zahlungsziel-Vorteil je Runde', 'Risikokosten je Runde', 'Zusatzkosten Trade Unit je Runde'])), EUR, BOLD)
        put(V, c('Δ TCO vs. aktuell'), g(f'{c("TCO je Runde")}-{b("TCO je Runde")}'), EUR)
        if packaging:
            put(V, c('Tolerierbare Mehr-Breakdowns (h/Wo) bis Break-even'),
                g(f'MAX(0,-{c("Δ TCO vs. aktuell")})/(Parameter!$B$18*Parameter!$B$4)'), NUM2)
        else:
            put(V, c('Tolerierbare Mehr-Breakdowns (h/Wo) bis Break-even'), g('"– (keine Linienwirkung)"'))
        put(V, c('K.o.-Kriterium'), g(f'IF({c("Quality (High/Middle/Poor)")}="Poor","K.o.: Quality Poor",IF({c("Free capacity")}<Parameter!$B$32,"K.o.: Free capacity < "&TEXT(Parameter!$B$32,"0%"),IF(AND({c("Trade unit")}="Tank",Parameter!$B$9/{LT}B{s}>52),"K.o.: Tank > 52 Wo Haltbarkeit","")))'), None)
        put(V, c('TCO für Ranking (K.o. ausgeschl., − Deals, + Wechselhürde)'), g(f'IF({c("K.o.-Kriterium")}<>"",1E+12,{c("TCO je Runde")}-{c("Verhandelte Deals netto je Runde (Negotiate)")}{"" if col == "B" else "+Parameter!$B$33"})'), EUR)
        best = f'$B${lv_best(s)}'
        qnote = (f'&IF(AND({c("Quality (High/Middle/Poor)")}<>"High",{c("K.o.-Kriterium")}=""),'
                 f'" | Quality "&{c("Quality (High/Middle/Poor)")}&": kippt ab "&TEXT({c("Tolerierbare Mehr-Breakdowns (h/Wo) bis Break-even")},"0.0")&" h/Wo Mehr-Breakdowns → High verhandeln","")') if packaging else ''
        put(V, c('Bewertung'),
            g(f'IF({nm}={best},"★ Bestwahl",IF({c("K.o.-Kriterium")}<>"",{c("K.o.-Kriterium")},'
              f'IF({c("Δ TCO vs. aktuell")}<=0,"Günstiger als aktuell","Teurer als aktuell (+"&TEXT({c("Δ TCO vs. aktuell")},"#,##0")&" €)")))' + qnote),
            None, BOLD)
        V[c('Bewertung')].alignment = WRAP
    V.row_dimensions[R['Bewertung']].height = 60
    rk = R['TCO für Ranking (K.o. ausgeschl., − Deals, + Wechselhürde)']
    rn = R['Lieferant']
    rd = R['Δ TCO vs. aktuell']
    bb = lv_best(s)
    V.cell(row=bb, column=1, value='Bestwahl (min. TCO ohne K.o. bzw. manuelle Wahl)').font = BOLD
    put(V, f'B{bb}', f'=IF(C{bb}<>"",C{bb},INDEX(B{rn}:H{rn},MATCH(MIN(B{rk}:H{rk}),B{rk}:H{rk},0)))', None, BOLD, PatternFill('solid', fgColor='C6EFCE'))
    put(V, f'C{bb}', override, None, BLUE, YELLOW, (override_note + ' ') if override_note else '' + 'Optional: Lieferantenname exakt wie in Zeile „Lieferant“ eintragen, um die Modellwahl zu überschreiben (Teamentscheidung). Leer = Modellwahl.')
    V[f'D{bb}'] = '← optional: manuelle Wahl'
    V[f'D{bb}'].font = F(italic=True)
    V.cell(row=bb + 1, column=1, value='Δ TCO Bestwahl vs. aktuell je Runde').font = BOLD
    put(V, f'B{bb + 1}', f'=INDEX(B{rd}:H{rd},MATCH(B{bb},B{rn}:H{rn},0))', EUR, BOLD, PatternFill('solid', fgColor='C6EFCE'))
    for col in 'CDEFGH':
        V[f'{col}{R["Var. Transport je TU (€)"]}'].comment = None


H4 = 4 / 24
lv_block(5, 'Pack 1 liter',
         lv_cur(5),
         [dict(name='Mono Packaging Materials', country='France', mode='Truck', ci=1.0008, q='High', lt=15, cert=0, cap=0.18, pt=8, tu='Pallet', agreed=0.95, win=H4, start='At delivery', trans=20, ship=100, ftl=500),
          dict(name='Smurfat Kippa Cartons', country='Germany', mode='Truck', ci=1.02, q='Poor', lt=10, cert=1, cap=0.21, pt=4, tu='Pallet', agreed=0.98, win=H4, start='When ordering', trans=19, ship=100, ftl=450),
          dict(name='Wimberley-Park Packaging', country='United Kingdom', mode='Truck', ci=0.9904, q='High', lt=15, cert=0, cap=0.08, pt=4, tu='Pallet', agreed=0.92, win=2, start='When ordering', trans=18, ship=100, ftl=400),
          dict(name='Swenska Cartons', country='Sweden', mode='Truck', ci=0.988, q='High', lt=10, cert=0, cap=0.04, pt=4, tu='Pallet', agreed=0.90, win=7, start='At delivery', trans=19, ship=100, ftl=450)],
         True, override='Brit Pack',
         override_note='Teamentscheidung: Brit Pack bleibt. Die TCO rechnet Mono über den CI etwas günstiger, aber ohne die Rejects an der Linie und die kleinere Einkaufsmenge. Ist R3 → R4: Einkauf 106,4 → 106,0 k, Rejection 3,7 → 2,9 %, Pack-Verfügbarkeit 99,5 → 100 %.')
lv_block(6, 'PET',
         lv_cur(6),
         [dict(name='Plantin PET', country='France', mode='Truck', ci=0.988, q='Middle', lt=15, cert=1, cap=0.06, pt=4, tu='Pallet', agreed=0.96, win=7,
               start='At delivery', trans=25, ship=125, ftl=625),
          dict(name='Trio PET PLC', country='Spain', mode='Truck', ci=0.972, q='High', lt=10, cert=0, cap=0.03, pt=4, tu='Pallet', agreed=0.96, win=H4,
               start='At delivery', trans=30, ship=150, ftl=750)],
         True)
lv_block(9, 'Vitamin C',
         lv_cur(9),
         [dict(name='AIL Vitamins', country='France', mode='Truck', ci=1.023, q='Middle', lt=20, cert=1, cap=0.45, pt=4, tu='Drum', agreed=0.96, win=1, start='At delivery', trans=24, ship=100, ftl=600),
          dict(name='YoBoMa', country='India', mode='Boat', ci=0.984, q='Poor', lt=40, cert=1, cap=0.25, pt=4, tu='Drum', agreed=0.95, win=H4, start='At delivery', trans=50, ship=100, ftl=1250),
          dict(name='Seitan Vitamins', country='China', mode='Boat', ci=0.9458, q='High', lt=60, cert=0, cap=0.50, pt=8, tu='Drum', agreed=0.84, win=H4,
               start='When ordering', trans=50, ship=100, ftl=1250)],
         False)
lv_block(8, 'Mango',
         lv_cur(8),
         [dict(name='Mossi Mango', country='Burkina Faso', mode='Boat', ci=0.943, q='High', lt=40, cert=0, cap=0.03, pt=4, tu='Tank', agreed=0.90, win=7,
               trans=50, ship=125, ftl=1250, start='At delivery'),
          dict(name='Tampa Fruits', country='United States', mode='Boat', ci=0.9587, q='Middle', lt=25, cert=0, cap=0.02, pt=2, tu='IBC', agreed=0.93, win=7,
               trans=40, ship=125, ftl=1000, start='When ordering'),
          dict(name='NO8DO Mango', country='Spain', mode='Truck', ci=1.0151, q='High', lt=10, cert=1, cap=0.04, pt=8, tu='IBC', agreed=0.86, win=4 / 24,
               trans=30, ship=100, ftl=750, start='When ordering')],
         False, override='Dalima Mango',
         override_note='Teamentscheidung: Dalima bleibt (R4 93,5 % geliefert bei 95 % Zusage, Rejection 1,1 % mit High; NO8DO R2 72,6 %).')
_dci = f'E{lvr(8, "Contract index")}'
V[_dci].comment = Comment('NO8DO: Vertrag R2 (High · 86 % · 4 hours · 8 Wo, CI 1,0151). Rückkehr ausgeschlossen – geliefert 93,8 → 84,0 → 72,6 %.', 'Claude')
lv_block(7, 'Orange',
         lv_cur(7),
         [dict(name='Aranzon Export', country='Brazil', mode='Boat', ci=round(0.97 * 1.013, 4), q='High', lt=60, cert=0, cap=0.14, pt=4, tu='IBC', agreed=0.98, win=H4,
               start='When ordering', trans=50, ship=125, ftl=1250, assumed=('ci', 'q', 'pt', 'tu', 'agreed', 'win')),
          dict(name='Cabana International', country='Brazil', mode='Boat', ci=round(0.95 * 1.013, 4), q='High', lt=50, cert=0, cap=0.11, pt=4, tu='IBC', agreed=0.98, win=H4,
               start='At delivery', trans=50, ship=125, ftl=1250, assumed=('ci', 'q', 'pt', 'tu', 'agreed', 'win')),
          dict(name="Arancia d'Espana", country='Spain', mode='Truck', ci=round(1.06 * 1.013, 4), q='High', lt=10, cert=1, cap=0.22, pt=4, tu='IBC', agreed=0.98, win=H4,
               start='At delivery', trans=30, ship=125, ftl=750, assumed=('ci', 'q', 'pt', 'tu', 'agreed', 'win')),
          dict(name='Esferico y Naranjado', country='Spain', mode='Truck', ci=round(1.04 * 1.013, 4), q='High', lt=15, cert=0, cap=0.17, pt=4, tu='IBC', agreed=0.98, win=H4,
               start='When ordering', trans=30, ship=125, ftl=750, assumed=('ci', 'q', 'pt', 'tu', 'agreed', 'win')),
          dict(name='Jugo Puro', country='Costa Rica', mode='Boat', ci=0.957, q='Poor', lt=40, cert=0, cap=0.09, pt=4, tu='IBC', agreed=0.93, win=H4,
               start='At delivery', trans=40, ship=125, ftl=1000),
          dict(name='Medina Portogal', country='Spain', mode='Truck', ci=1.03, q='Middle', lt=15, cert=1, cap=0.20, pt=4, tu='Tank', agreed=0.96, win=H4,
               start='When ordering', trans=30, ship=125, ftl=750)],
         False, override='Miami Oranges',
         override_note='Teamentscheidung: Miami bleibt (zertifiziert, R2 98 % geliefert, Orange steckt in allen 6 SKUs). Cabana/Aranzon nur mit angenommenen Konditionen; Jugo Puro K.o. (Poor).')
V.cell(row=LV_TOP[8] + 2, column=9).value = (
    'Mango – Dalima: R3 (Middle) Rejection 6,3 %, R4 (High) 1,1 %; geliefert 92,9 → 93,5 % (Zusage 95 %); Mango-Verfügbarkeit 98,6 → 99,1 %.')
V.cell(row=LV_TOP[8] + 2, column=9).alignment = WRAP
V.cell(row=LV_TOP[8] + 2, column=9).font = F(bold=True, color='C00000')
V.cell(row=LV_TOP[7] + 2, column=9).value = ('Orange: Medina und Jugo Puro mit echten Negotiate-Werten. Übrige Kandidaten: CI = Basic contract index × 1,013 (Aufschlag von Miami für High / 98 % / 4 hours / IBC); '
                                             'Quality, Liefertreue, Fenster, Zahlungsziel, Trade Unit angenommen wie Miami (gelb) → mit Werten aus dem Negotiate-Fenster ersetzen.')
V.cell(row=max(LV_TOP.values()) + 1 + len(LV_LABELS) + 3, column=1,
       value='Auswahlregel: K.o. = Quality Poor oder Free capacity < 3 %; danach niedrigste TCO je Runde (Einkauf + Transport + Puffer + Rejection + Zahlungsziel + Risiko) abzüglich der im Negotiate verhandelten Deals. '
             'Bei Verpackung mit Quality < High zusätzlich Breakdown-Toleranz prüfen und im Negotiate High anfragen.').font = BOLD
LV = "'Lieferantenvergleich'!"


# ---------------------------------------------------------------- Negotiate-Rechner (alle Hebel, beide Richtungen)
N = wb.create_sheet('Negotiate')
N['A1'] = 'Negotiate-Rechner: CI optimieren ohne Qualität oder andere Fachbereiche zu gefährden'
N['A1'].font = TITLE
N['A2'] = ('Je Hebel: Option im Spiel einstellen → „Calculate“ → neuen Contract index in Spalte F → Spalte H entscheidet. Danach alle „Deal ✓“ zusammen einstellen, '
           'Calculate, Paket-CI in die Paket-Zeile. Max. Δ CI = Nutzen ÷ Einkauf × Basis-CI (Abwertungen: CI muss mindestens um |E| sinken).')
N['A2'].font = F(italic=True)
N['A3'] = ('Leitplanken: Qualität wird nie gesenkt (Operations: Rejects/Breakdowns) · Liefertreue-Zusage nie senken, Erhöhung wirkt nur ~50 % (R2: NO8DO) · '
           'Lieferfenster ≤ 1 day · Tank nur mit Haltbarkeit/Platzabbau. Deals, die eine Leitplanke verletzen, werden nicht empfohlen, egal wie billig.')
N['A3'].font = F(italic=True, color='C00000')
N['A4'] = ('Attribution: Ein Paket-CI sagt nicht, welcher Hebel wie viel kostet. Für Zahlungsziel und Lieferfenster deshalb Einzeltests machen '
           '(nur diesen Hebel ändern → Calculate). Lean-Hebel: Fenster lockern (4 hours → 1 day) und prüfen, ob der CI sinkt.')
N['A4'].font = F(italic=True)
nh = ['Lieferant / Hebel', 'Ist', 'Test-Option', 'Nutzen je Runde (€)', 'Max. Δ CI (Break-even)', 'CI nach „Calculate“',
      'Δ CI', 'Entscheidung', 'Betrifft', 'Begründung', 'Im Paket (x)']
for j, (t, w) in enumerate(zip(nh, [30, 11, 22, 14, 14, 14, 10, 20, 26, 80, 10]), 1):
    c = N.cell(row=5, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
    c.alignment = Alignment(wrap_text=True, vertical='center')
    N.column_dimensions[L(j)].width = w
N.row_dimensions[5].height = 36

NEG_ROWS = {}   # (Lieferant, Matrix-Zeile) -> [(Zeile, Wert)]
NEG_PKG = {}    # Lieferant -> Paket-Zeile
NEG_SUM = []    # (Lieferant, Kopfzeile, Paketzeile)
NEG_COMP = {}   # Lieferant -> Komponente (Daten-Zeile)
NEG_LEVROW = {}  # (Lieferant, Hebel, Option) -> Zeile
NEG_RANGE = {}   # Lieferant -> (erste, letzte Hebelzeile)
QF = {'High': 'Parameter!$B$23', 'Middle': 'Parameter!$B$24', 'Poor': 'Parameter!$B$25'}
KAL = 'Parameter!$B$34'
G_Q = 'Leitplanke ✗: Qualität nicht senken'
G_R = 'Leitplanke ✗: Liefertreue < 95 %'
G_W = 'Leitplanke ✗: Fenster > 1 day'
G_T = 'K.o. ✗: Tank > 52 Wo Haltbarkeit'
IMPL = {'q': 'Operations (Rejects, Breakdowns)', 'r': 'SCM (Sicherheitsbestand), Sales (Service)', 'w': 'SCM (Sicherheitsbestand), Operations (Wareneingang)',
        'pt': 'Finance (Investment, Zins)', 'tu': 'Operations (Lager/Handling), SCM (Lotgröße)', 'mode': 'SCM (Lead time), Sales (Service)'}


def lvv(s_, lab, nameref):
    r_, rn_ = lvr(s_, lab), lvr(s_, 'Lieferant')
    return f'INDEX({LV}B{r_}:H{r_},MATCH({nameref},{LV}B{rn_}:H{rn_},0))'


def neg_block(row, s_, name, packaging, levers, pkg_ci=None):
    nm = f'$A${row}'
    NEG_COMP[name] = s_
    ref = dict(ek=lvv(s_, 'Einkauf je Runde', nm), ci=lvv(s_, 'Contract index', nm), lt=lvv(s_, 'Lead time (Tage)', nm),
               tr=lvv(s_, 'Transport je Runde', nm), rej=lvv(s_, 'Erwartete Rejection', nm), eff=lvv(s_, 'Effektive Liefertreue', nm),
               var=lvv(s_, 'Var. Transport je TU (€)', nm), ftl=lvv(s_, 'Transport je FTL/Tank (€)', nm),
               ssw=f'{BE}D{s_}', umw=f'{BE}L{s_}/Parameter!$B$4', z=f'{LT}AH{s_}', v=f'{LT}AF{s_}', w=f'{LT}AG{s_}')
    c = N.cell(row=row, column=1, value=name)
    c.font = Font(name=ARIAL, size=11, bold=True)
    c.fill = PatternFill('solid', fgColor='E2EFDA')
    put(N, f'B{row}', f'="Basis-CI "&TEXT({ref["ci"]},"0.0000")', None, GREEN)
    put(N, f'C{row}', f'="Einkauf "&TEXT({ref["ek"]},"#,##0")&" €/Runde"', None, GREEN)
    put(N, f'E{row}', f'={ref["ci"]}', '0.0000', GREEN)
    base = f'$E${row}'
    r = row + 1
    first = r
    for lv in levers:
        k = lv['kind']
        if k == 'q':
            _rn = lv.get('rej_new', f'{ref["rej"]}*{QF[lv["new"]]}/{QF[lv["cur"]]}')
            # Rejects wirken wie ausgefallene Lieferungen: Transport der Nachlieferung + eine Lead time ungedeckt (wie Liefertreue-Hebel, aber voll)
            nutzen = f'({ref["rej"]}-{_rn})*({ref["tr"]}+{ref["lt"]}/7*({ref["ssw"]}+{ref["umw"]}*Parameter!$B$27))'
            if packaging:
                nutzen += f'+{lv["steps"]}*Parameter!$B$28*Parameter!$B$18*Parameter!$B$4'
        elif k == 'r':
            cur_r, new_r = float(lv['ist'].split()[0]) / 100, float(lv['opt'].split()[0]) / 100
            # R2-Lehre: Δ geliefert ≈ Wirkungsgrad (B37) × Δ Zusage; Senken ist gesperrt (B38)
            nutzen = f'{ref["lt"]}/7*MAX(0,{new_r}-{cur_r})*Parameter!$B$37*({ref["ssw"]}+{ref["umw"]}*Parameter!$B$27)'
        elif k == 'w':
            nutzen = f'-0.5*{lv["dd"]}/7*{ref["ssw"]}'
        elif k == 'pt':
            nutzen = f'Parameter!$B$21*{lv["dw"]}/Parameter!$B$4*({ref["ek"]}+{ref["tr"]})'
        else:
            nutzen = lv['f'].format(**ref)
        put(N, f'A{r}', lv['lab'], None, F())
        put(N, f'B{r}', lv['ist'], None, BLUE)
        put(N, f'C{r}', lv['opt'], None, BOLD)
        put(N, f'D{r}', '=' + nutzen, EUR)
        put(N, f'E{r}', f'=D{r}/{ref["ek"]}*{base}', '0.0000;-0.0000;0.0000')
        if lv.get('ci_after') is not None:
            put(N, f'F{r}', lv['ci_after'], '0.0000', BLUE, None, lv.get('ci_note', 'Aus dem Spiel (Calculate).'))
        else:
            put(N, f'F{r}', None, '0.0000', BLUE, YELLOW)
        put(N, f'G{r}', f'=IF(F{r}="","",F{r}-{base})', '0.0000;-0.0000;0.0000')
        g = lv.get('guard', '')
        dec = f'IF(F{r}="","→ Calculate",IF(G{r}<=E{r},"Deal ✓","Ablehnen ✗"))'
        if not g and k == 'r' and new_r < cur_r:
            dec = f'IF({new_r}<{cur_r}-Parameter!$B$38,"Leitplanke ✗: Zusage nicht senken",{dec})'
        put(N, f'H{r}', f'="{g}"' if g else f'={dec}', None, BOLD)
        put(N, f'I{r}', IMPL[k], None, F(color='595959'))
        put(N, f'J{r}', lv['why'] if lv['why'].startswith('=') else '=' + lv['why'], None, F())
        for col in 'IJ':
            N[f'{col}{r}'].alignment = WRAP
        N.row_dimensions[r].height = 40
        put(N, f'K{r}', 'x' if lv.get('pkg') else None, None, BLUE, YELLOW)
        N[f'K{r}'].alignment = Alignment(horizontal='center')
        NEG_LEVROW[(name, lv['lab'], lv['opt'])] = r
        if lv.get('m'):
            NEG_ROWS.setdefault((name, lv['m']), []).append((r, lv['val']))
        r += 1
    last = r - 1
    NEG_RANGE[name] = (first, last)
    put(N, f'A{r}', 'Paket aller „Deal ✓“ (gemeinsam Calculate)', None, BOLD)
    kx = f'COUNTIF(K{first}:K{last},"x")'
    put(N, f'B{r}', f'=IF({kx}>0,{kx}&" Hebel (x)",COUNTIF(H{first}:H{last},"Deal ✓")&" Deals")', None, F())
    put(N, f'D{r}', f'=IF({kx}>0,SUMIF(K{first}:K{last},"x",D{first}:D{last}),SUMIF(H{first}:H{last},"Deal ✓",D{first}:D{last}))', EUR, BOLD)
    put(N, f'E{r}', f'=IF({kx}>0,SUMIF(K{first}:K{last},"x",E{first}:E{last}),SUMIF(H{first}:H{last},"Deal ✓",E{first}:E{last}))', '0.0000;-0.0000;0.0000', BOLD)
    put(N, f'F{r}', pkg_ci, '0.0000', BLUE, None if pkg_ci is not None else YELLOW,
        'CI aus dem Spiel, nachdem alle mit x markierten Hebel gleichzeitig eingestellt und „Calculate“ gedrückt wurde.' + (' (Wert vom Team gerechnet.)' if pkg_ci is not None else ''))
    put(N, f'G{r}', f'=IF(F{r}="","",F{r}-{base})', '0.0000;-0.0000;0.0000')
    put(N, f'H{r}', f'=IF(AND({kx}=0,COUNTIF(H{first}:H{last},"Deal ✓")=0),"keine Deals",IF(F{r}="","→ Paket rechnen",IF(G{r}<=E{r},"Paket-Deal ✓","Paket zu teuer ✗")))', None, BOLD)
    put(N, f'J{r}', '="Paket = alle mit x markierten Hebel (sonst alle Deal ✓). Grenze = Summe ihrer Max-Δ-CI. Kombinationen wirken nicht immer additiv → gemeinsam rechnen lassen."', None, F(italic=True))
    for col in 'ABCDEFGHIJK':
        N[f'{col}{r}'].fill = PatternFill('solid', fgColor='F2F2F2')
    NEG_PKG[name] = r
    NEG_SUM.append((name, row, r, ref['ek']))
    return r + 2


H4D = '4 hours'
REL_WHY = '"Erhöhung wirkt zu ~50 % (Parameter B37; R2: Miami +1 Pkt → +0,3 Pkt geliefert). Lohnt nur, wenn der CI weniger als |E| steigt."'
REL_DN = '"Gesperrt (Parameter B38): R2 senkte NO8DO 92 → 86 % – geliefert fiel 84 → 72,6 %."'
PT_UP = '"(7,5 % Zins + ROI) × ΔWochen ÷ 26 des Einkaufs: längeres Ziel senkt Investment und Zinskosten."'
PT_DN = '"Kürzer nur, wenn der CI mindestens um |E| sinkt. R2-Messungen: 4 → 8 Wo kostete nur 0,13–0,19 % CI je Woche – zurück auf 4 Wo lohnt fast nie."'
TU_FTL = '"Lot = volle LKW. Falls der FTL-Satz nur mit Trade unit Truck gilt, ist er so viel wert (Lieferantenvergleich unterstellt ihn bereits)."'
DRUM = '"Drum = 250 l: 4× so viele Transporteinheiten und mehr Handling im Wareneingang. Nur wenn CI ausreichend sinkt."'
LEAN_W = '"Lean-Test: größeres Fenster nur, wenn der CI mindestens um |E| sinkt (Wareneingang muss flexibler planen)."'
FT = KAL + '*{z}*({v}*{var}-ROUNDUP({v}/Parameter!$B$8,0)*{ftl})'
DR = '-' + KAL + '*{z}*({w}/250-{v})*{var}'
r0 = 7
r0 = neg_block(r0, 6, 'Philyp Jones Plastics', True, [
    dict(kind='q', lab='Quality', ist='High', opt='Middle', cur='High', new='Middle', steps=-1, guard=G_Q, m='Quality', val='"Middle"',
         why='"R2 mit High: PET-Rejection 5,5 % (Trio R1) → 2,8 %, Breakdowns 9,3 → 3,1 h/Wo. Nicht zurückgehen."'),
    dict(kind='r', lab='Agreed delivery reliability', ist='96 %', opt='98 %', m='Agreed delivery reliability (%)', val='0.98', why='=' + REL_WHY),
    dict(kind='r', lab='Agreed delivery reliability', ist='96 %', opt='95 %', m='Agreed delivery reliability (%)', val='0.95', why='=' + REL_DN),
    dict(kind='w', lab='Delivery window', ist='1 day', opt='4 hours', dd=-(1 - 1 / 6), m='Delivery window', val='"4 hours"',
         why='"Engeres Fenster spart Puffer. R2-Messung: High · 98 % · 4 hours · 8 Wo = 1,0318."'),
    dict(kind='pt', lab='Payment term (weeks)', ist='8', opt='4', dw=-4, m='Payment term (weeks)', val='4', why='=' + PT_DN),
    dict(kind='tu', lab='Trade unit', ist='Pallet', opt='Full truck (falls angeboten)', m='Trade unit', val='"Full truck"', f=FT, why='=' + TU_FTL),
])
r0 = neg_block(r0, 5, 'Brit Pack', True, [
    dict(kind='q', lab='Quality', ist='High', opt='Middle', cur='High', new='Middle', steps=-1, guard=G_Q, m='Quality', val='"Middle"',
         why='"Billiger, aber Rejection ×1,5 und mehr Breakdowns – trifft Operations."'),
    dict(kind='r', lab='Agreed delivery reliability', ist='95 %', opt='97 %', m='Agreed delivery reliability (%)', val='0.97', why='=' + REL_WHY),
    dict(kind='r', lab='Agreed delivery reliability', ist='95 %', opt='94 %', m='Agreed delivery reliability (%)', val='0.94', why='=' + REL_DN),
    dict(kind='w', lab='Delivery window', ist='4 hours', opt='1 day', dd=1 - 1 / 6, m='Delivery window', val='"1 day"', why='=' + LEAN_W),
    dict(kind='pt', lab='Payment term (weeks)', ist='8', opt='4', dw=-4, m='Payment term (weeks)', val='4', why='=' + PT_DN),
    dict(kind='tu', lab='Trade unit', ist='Pallet', opt='Full truck (falls angeboten)', m='Trade unit', val='"Full truck"', f=FT, why='=' + TU_FTL),
])
r0 = neg_block(r0, 9, 'SYI', False, [
    dict(kind='q', lab='Quality', ist='High', opt='Middle', cur='High', new='Middle', steps=-1, guard=G_Q, m='Quality', val='"Middle"',
         why='"Mehr Rejects → C-power-Verfügbarkeit."'),
    dict(kind='r', lab='Agreed delivery reliability', ist='98 %', opt='96 %', m='Agreed delivery reliability (%)', val='0.96', why='=' + REL_DN),
    dict(kind='w', lab='Delivery window', ist='4 hours', opt='1 day', dd=1 - 1 / 6, m='Delivery window', val='"1 day"', why='=' + LEAN_W),
    dict(kind='pt', lab='Payment term (weeks)', ist='8', opt='4', dw=-4, m='Payment term (weeks)', val='4', why='=' + PT_DN),
    dict(kind='tu', lab='Trade unit', ist='IBC', opt='Drum', m='Trade unit', val='"Drum"', f=DR, why='=' + DRUM),
    dict(kind='tu', lab='Trade unit', ist='IBC', opt='Tank', guard=G_T, m='Trade unit', val='"Tank"', f='-1E+6', why='"30.000 l = ~167 Wochen Bedarf."'),
])
r0 = neg_block(r0, 7, 'Miami Oranges', False, [
    dict(kind='q', lab='Quality', ist='High', opt='Middle', cur='High', new='Middle', steps=-1, guard=G_Q, m='Quality', val='"Middle"',
         why='"Orange steckt in allen 6 SKUs."'),
    dict(kind='r', lab='Agreed delivery reliability', ist='99 %', opt='98 %', m='Agreed delivery reliability (%)', val='0.98', why='=' + REL_DN),
    dict(kind='w', lab='Delivery window', ist='4 hours', opt='1 day', dd=1 - 1 / 6, m='Delivery window', val='"1 day"', why='=' + LEAN_W),
    dict(kind='pt', lab='Payment term (weeks)', ist='8', opt='4', dw=-4, m='Payment term (weeks)', val='4', why='=' + PT_DN),
    dict(kind='tu', lab='Trade unit', ist='IBC', opt='Tank', m='Trade unit', val='"Tank"',
         f=BE + 'B28+' + BE + 'B30-' + BE + 'B31',
         why='="Ohne Preis (steckt im CI; R2-Test bei 98 %/4 Wo: −0,0040): Transport +"&TEXT(' + BE + 'B28,"#,##0")&", RM-Platz +"&TEXT(' + BE + 'B30,"#,##0")&" (nur mit Platzabbau), Tank Yard −"&TEXT(' + BE + 'B31,"#,##0")&" €."'),
    dict(kind='tu', lab='Trade unit', ist='IBC', opt='Drum', m='Trade unit', val='"Drum"', f=DR, why='=' + DRUM),
])
r0 = neg_block(r0, 8, 'Dalima Mango', False, [
    dict(kind='q', lab='Quality', ist='High', opt='Middle', cur='High', new='Middle', steps=-1, guard=G_Q, m='Quality', val='"Middle"',
         why='"R3 mit Middle: Rejection 6,3 %; R4 mit High: 1,1 %. Nicht senken."'),
    dict(kind='r', lab='Agreed delivery reliability', ist='95 %', opt='97 %', m='Agreed delivery reliability (%)', val='0.97', why='=' + REL_WHY),
    dict(kind='r', lab='Agreed delivery reliability', ist='95 %', opt='93 %', m='Agreed delivery reliability (%)', val='0.93', why='=' + REL_DN),
    dict(kind='w', lab='Delivery window', ist='1 day', opt='4 hours', dd=-(1 - 1 / 6), m='Delivery window', val='"4 hours"', why='"Engeres Fenster spart Puffer (15 Tage Lead time)."'),
    dict(kind='pt', lab='Payment term (weeks)', ist='8', opt='4', dw=-4, m='Payment term (weeks)', val='4', why='=' + PT_DN),
    dict(kind='mode', lab='Transport mode', ist='Truck', opt='Boat', m='Transport mode', val='"Boat"',
         f=KAL + '*{z}*({v}*(50-20)+(125-100))-(30-15)/7*(1-{eff})*({ssw}+{umw}*Parameter!$B$27)',
         why='"Supplier-Info: Boat 100 € + 20 €/IBC statt 125 € + 50 €/IBC, aber 30 statt 15 Tage Lead time. Transport spart ≈ 2,7 k, doppelt so lange ungedeckt kostet etwa gleich viel – und braucht mehr Safety stock. → Truck."'),
])

# Zusammenfassung CI-Optimierung
N.cell(row=r0, column=1, value='Zusammenfassung CI-Optimierung je Lieferant').font = BOLD
sh = ['Lieferant', 'Basis-CI', 'Ziel-CI (Paket bzw. Basis)', 'Δ CI', 'Einkauf Δ €/Runde', 'Nutzen der Deals €/Runde', 'Netto €/Runde', 'Status']
for j, t in enumerate(sh, 1):
    c = N.cell(row=r0 + 1, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
    c.alignment = Alignment(wrap_text=True)
rr = r0 + 2
for name, hrow, prow, ek in NEG_SUM:
    put(N, f'A{rr}', f'=A{hrow}', None, GREEN)
    put(N, f'B{rr}', f'=E{hrow}', '0.0000', GREEN)
    put(N, f'C{rr}', f'=IF(H{prow}="Paket-Deal ✓",F{prow},E{hrow})', '0.0000', BOLD)
    put(N, f'D{rr}', f'=C{rr}-B{rr}', '0.0000;-0.0000;0.0000')
    put(N, f'E{rr}', f'=D{rr}/B{rr}*{ek.replace("$A$" + str(hrow), "$A$" + str(hrow))}', EUR)
    put(N, f'F{rr}', f'=IF(H{prow}="Paket-Deal ✓",D{prow},0)', EUR)
    put(N, f'G{rr}', f'=F{rr}-E{rr}', EUR, BOLD)
    put(N, f'H{rr}', f'=H{prow}', None, GREEN)
    rr += 1
NEG_TOTAL_ROW = rr
for s_ in LV_TOP:
    rn_, rd_ = lvr(s_, 'Lieferant'), lvr(s_, 'Verhandelte Deals netto je Runde (Negotiate)')
    for col in 'BCDEFGH':
        e = f'SUMIF(Negotiate!$A${r0 + 2}:$A${rr - 1},{col}{rn_},Negotiate!$G${r0 + 2}:$G${rr - 1})'
        put(V, f'{col}{rd_}', f'={e}' if col == 'B' else f'=IF({col}{rn_}="","",{e})', EUR)
put(N, f'A{rr}', 'Summe', None, BOLD)
for col in 'EFG':
    put(N, f'{col}{rr}', f'=SUM({col}{r0 + 2}:{col}{rr - 1})', EUR, BOLD)

LOG = [
    ('Philyp Jones Plastics', 'Middle · 98 % · 1 day · 4 Wo (Angebot)', 1.024, []),
    ('Philyp Jones Plastics', 'High · 98 % · 4 hours · 8 Wo', 1.0318, [('Quality', 'High'), ('Delivery window', '4 hours'), ('Payment term (weeks)', '8')]),
    ('Philyp Jones Plastics', 'High · 96 % · 1 day · 4 Wo', 1.023, [('Quality', 'High'), ('Agreed delivery reliability', '96 %')]),
    ('Mono Packaging Materials', '95 % · 4 Wo (Basis)', 0.994, []),
    ('Mono Packaging Materials', '95 % · 8 Wo', 1.0008, [('Payment term (weeks)', '8')]),
    ('Mono Packaging Materials', '98 % · 8 Wo', 1.0068, [('Agreed delivery reliability', '98 %'), ('Payment term (weeks)', '8')]),
    ('Mono Packaging Materials', '94 % · 4 Wo', 0.993, [('Agreed delivery reliability', '94 %')]),
    ('SYI', '98 % · 6 Wo (Angebot)', 1.0518, []),
    ('SYI', '99 % · 8 Wo', 1.0568, [('Agreed delivery reliability', '99 %'), ('Payment term (weeks)', '8')]),
    ('Miami Oranges', '98 % · 4 Wo · IBC (Basis)', 1.013, []),
    ('Miami Oranges', '99 % · 8 Wo · IBC', 1.0191, [('Agreed delivery reliability', '99 %'), ('Payment term (weeks)', '8')]),
    ('Miami Oranges', '98 % · 4 Wo · Tank', 1.009, [('Trade unit', 'Tank')]),
    ('NO8DO Mango', '92 % · 4 Wo (Basis)', 1.05, []),
    ('NO8DO Mango', '98 % · 8 Wo', 1.0641, [('Agreed delivery reliability', '98 %'), ('Payment term (weeks)', '8')]),
    ('NO8DO Mango', '92 % · 8 Wo', 1.0551, [('Payment term (weeks)', '8')]),
    ('NO8DO Mango', '86 % · 4 Wo', 1.01, [('Agreed delivery reliability', '86 %')]),
    ('NO8DO Mango', '86 % · 8 Wo (final)', 1.0151, [('Agreed delivery reliability', '86 %'), ('Payment term (weeks)', '8')]),
    ('Philyp Jones Plastics', 'High · 96 % · 1 day · 8 Wo (final)', 1.0298, [('Quality', 'High'), ('Agreed delivery reliability', '96 %'), ('Payment term (weeks)', '8')]),
    ('SYI', '98 % · 8 Wo (final)', 1.0558, [('Payment term (weeks)', '8')]),
    ('Brit Pack', 'High · 95 % · 4 hours · 8 Wo · Pallet (Vertrag R4)', 1.0208, []),
    ('Dalima Mango', 'High · 95 % · 1 day · 8 Wo (R4 Calculate)', 1.0301, [('Quality', 'High'), ('Agreed delivery reliability', '95 %'), ('Delivery window', '1 day'), ('Payment term (weeks)', '8')]),
    ('Dalima Mango', 'Middle · 95 % · 1 day · 8 Wo (Vertrag R3, aus R4-Calculate abgeleitet)', 1.0221, [('Quality', 'Middle'), ('Agreed delivery reliability', '95 %'), ('Delivery window', '1 day'), ('Payment term (weeks)', '8')]),
]
T0 = rr + 3
LOGROW = {(sup, txt): T0 + 2 + k for k, (sup, txt, ci, lv) in enumerate(LOG)}
CURCI = {c_['name']: c_['ci'] for c_ in CUR.values()}
N.cell(row=T0, column=1, value=f'Testprotokoll Runde {FIN_ROUND}: gemessene „Calculate“-Werte (historisch) – Grundlage der aktuellen Verträge und des Zahlungsziel-Trade-offs').font = BOLD
for j, t in enumerate(['Lieferant', 'Einstellungen', 'CI gemessen', 'Δ CI ggü. erster Messung', 'Status'], 1):
    c = N.cell(row=T0 + 1, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
    c.alignment = Alignment(wrap_text=True)
_first = {}
for k, (sup, txt, ci, levers) in enumerate(LOG):
    r = T0 + 2 + k
    _first.setdefault(sup, r)
    put(N, f'A{r}', sup, None, F())
    put(N, f'B{r}', txt, None, F())
    put(N, f'C{r}', ci, '0.0000', BLUE)
    put(N, f'D{r}', f'=C{r}-C{_first[sup]}', '0.0000;-0.0000;0.0000')
    put(N, f'E{r}', f'★ Vertrag R{FIN_ROUND}' if abs(ci - CURCI.get(sup, -1)) < 1e-9 else '', None, BOLD)
N.cell(row=T0 + 2 + len(LOG) + 1, column=1,
       value=f'Runde {PLAN_ROUND}: Basis-CI oben = Vertrag R{FIN_ROUND}. Neue Tests im Spiel rechnen („Calculate“) und den CI in Spalte F des jeweiligen Hebels eintragen.').font = F(italic=True)
N.freeze_panes = 'B6'


# ---------------------------------------------------------------- Empfehlung (Format wie Eingabe-Matrix im Spiel)
E = wb.create_sheet(EMPN, 1)
E['A1'] = f'Purchasing-Eingaben Runde {PLAN_ROUND} – im Format der „agreements“-Matrix'
E['A1'].font = TITLE
E['A2'] = f'Je Komponente: Ist (Vertrag R{FIN_ROUND}) | Empfehlung R{PLAN_ROUND} | rechnerische Begründung. Lieferant = Bestwahl aus Lieferantenvergleich; Konditionen übernehmen automatisch alle „Deal ✓“ und den Paket-CI aus Blatt Negotiate.'
E['A2'].font = F(italic=True)
E.column_dimensions['A'].width = 30
E['A3'] = 'Grau = Eigenschaft des Lieferanten (Lead time, Certification, Country, Free capacity): nicht einstellbar, wirkt nur über die Lieferantenwahl. Weiß = im Spiel einstellbar bzw. verhandelbar.'
E['A3'].font = F(italic=True, color='595959')
FIXED_ROWS = ('Lead time (days)', 'Certification', 'Country', 'Free capacity')
GREY = PatternFill('solid', fgColor='E7E6E6')
ROWS = ['Supplier', 'Contract index', 'Quality', 'Lead time (days)', 'Certification', 'Country', 'Transport mode',
        'Free capacity', 'Payment term (weeks)', 'Trade unit', 'Agreed delivery reliability (%)', 'Delivery window']
RR = {lab: 6 + k for k, lab in enumerate(ROWS)}
R_LOT, R_SS, R_EFF = 19, 20, 21
E.cell(row=5, column=1, value='Parameter (wie im Spiel)').font = BOLD
E.cell(row=5, column=1).fill = HEAD
for lab, r in RR.items():
    c = E.cell(row=r, column=1, value=lab)
    c.font = BOLD
    c.border = BOX
E.cell(row=18, column=1, value='Supply Chain (Blatt Supply Chain, Im Modell)').font = BOLD
for r, lab in [(R_LOT, 'Lot size (weeks)'), (R_SS, 'Safety stock (weeks)'), (R_EFF, 'Lieferung')]:
    c = E.cell(row=r, column=1, value=lab)
    c.font = BOLD
    c.border = BOX

pt = f'"+"&TEXT({BE}B14,"0")&" Wo lohnt, wenn CI-Aufschlag < "&TEXT({BE}B16,"0.00%")&" = (Zins 7,5 % + ROI "&TEXT(Parameter!B13,"0%")&") × "&TEXT({BE}B14,"0")&"/26. Umgekehrt: "&TEXT({BE}B14,"0")&" Wo kürzer nur gegen > "&TEXT({BE}B16,"0.00%")&" Nachlass."'
Q = '?'
NEG_KEYS = ['Quality', 'Payment term (weeks)', 'Trade unit', 'Agreed delivery reliability (%)', 'Delivery window', 'Transport mode']


def negotiate_wrap(s, d, keys=None):
    best = f'{LV}B{lv_best(s)}'
    for key in (keys or NEG_KEYS + ['Contract index']):
        ist, emp, why = d[key]
        expr = emp[1:]
        for name, s2 in NEG_COMP.items():
            if s2 != s:
                continue
            pkg = NEG_PKG[name]
            if key == 'Contract index':
                f1, l1 = NEG_RANGE[name]
                hrow = [h for n_, h, p_, e_ in NEG_SUM if n_ == name][0]
                expr = (f'IF({best}<>"{name}",{expr},IF(Negotiate!H{pkg}="Paket-Deal ✓",Negotiate!F{pkg},'
                        f'IF(COUNTIF(Negotiate!H{f1}:H{l1},"Deal ✓")>0,Negotiate!E{hrow}+SUMIF(Negotiate!H{f1}:H{l1},"Deal ✓",Negotiate!G{f1}:G{l1}),{expr})))')
                continue
            for row, val in NEG_ROWS.get((name, key), []):
                expr = (f'IF(AND({best}="{name}",OR(AND(Negotiate!H{row}="Deal ✓",Negotiate!H{pkg}<>"Paket-Deal ✓",Negotiate!H{pkg}<>"Paket zu teuer ✗"),'
                        f'AND(Negotiate!K{row}="x",Negotiate!H{pkg}="Paket-Deal ✓"))),{val},{expr})')
        d[key] = (ist, '=' + expr, why)
    return d


def chosen(s, ist, tu_why):
    rn = lvr(s, 'Lieferant')
    P = lambda lab: f'INDEX({LV}B{lvr(s, lab)}:H{lvr(s, lab)},MATCH({LV}B{lv_best(s)},{LV}B{rn}:H{rn},0))'
    C = lambda lab: f'{LV}B{lvr(s, lab)}'
    q, tol = 'Quality (High/Middle/Poor)', 'Tolerierbare Mehr-Breakdowns (h/Wo) bis Break-even'
    if s in (5, 6):
        qwhy = (f'=IF({P(q)}="High","High – passt (Rejection-Erwartung "&TEXT({P("Erwartete Rejection")},"0.0%")&").",'
                f'"Gewählt "&{P(q)}&": im Negotiate High anfragen – lohnt, wenn CI-Aufschlag < "&TEXT(Parameter!B18*Parameter!B4/{BE}E{s},"0.00%")&'
                f'" je vermiedener Breakdown-h/Wo. Toleranz bis Break-even: "&TEXT({P(tol)},"0.0")&" h/Wo Mehr-Breakdowns.")')
    else:
        qwhy = f'=IF({P(q)}="High","High – passt.","Gewählt "&{P(q)}&": High verhandeln (1 % CI = "&TEXT({BE}N{s},"#,##0")&" €/Runde).")'
    wd = P('Delivery window (Tage)')
    d = {
        'Supplier': (ist[0], f'={LV}B{lv_best(s)}',
                     f'="Bestwahl nach TCO je Runde abzgl. verhandelter Deals (Einkauf, Transport, Puffer, Rejection, Zahlungsziel, Risiko). Angebots-TCO Δ "&TEXT({LV}B{lv_best(s) + 1},"#,##0")&" €/Runde ggü. aktuell. K.o.: Quality Poor oder Free capacity < 3 %. Details: Lieferantenvergleich."'),
        'Contract index': (ist[1], '=' + P('Contract index'),
                           f'="CI "&TEXT({P("Contract index")},"0.0000")&" (aktuell "&TEXT({C("Contract index")},"0.0000")&") → Preis "&TEXT({P("Preis je Einheit (€)")},"0.0000")&" €/Einheit; 1 % CI = "&TEXT({BE}N{s},"#,##0")&" €/Runde."'),
        'Quality': (ist[2], '=' + P(q), qwhy),
        'Lead time (days)': (ist[3], '=' + P('Lead time (Tage)'),
                             f'="Lead time "&TEXT({P("Lead time (Tage)")},"0")&" Tage (aktuell "&TEXT({C("Lead time (Tage)")},"0")&") → ungedeckte Wochen "&TEXT({P("Verfügbarkeitsrisiko (ungedeckte Wochen)")},"0.00")&" statt "&TEXT({C("Verfügbarkeitsrisiko (ungedeckte Wochen)")},"0.00")&"; Puffer "&TEXT({P("Puffer-Bedarf (Wochen)")},"0.0")&" statt "&TEXT({C("Puffer-Bedarf (Wochen)")},"0.0")&" Wo."'),
        'Certification': (ist[4], f'=IF({P("Certification (1 = ja, 0 = nein)")}=1,"Ja","Nein")',
                          f'=IF({P("Certification (1 = ja, 0 = nein)")}=1,"Zertifiziert → keine Zertifikats-Lücke (effektiv "&TEXT({P("Effektive Liefertreue")},"0.0%")&").","Nicht zertifiziert → Modell zieht "&TEXT(Parameter!B17,"0.0%")&"-Punkte ab (effektiv "&TEXT({P("Effektive Liefertreue")},"0.0%")&").")'),
        'Country': (ist[5], '=' + P('Country'),
                    f'="Transport-Annahme "&TEXT({P("Var. Transport je TU (€)")},"0.0")&" €/TU (aktuell "&TEXT({C("Var. Transport je TU (€)")},"0.0")&") → Transport "&TEXT({P("Transport je Runde")},"#,##0")&" statt "&TEXT({C("Transport je Runde")},"#,##0")&" €/Runde."'),
        'Transport mode': (ist[6], '=' + P('Transport mode'), '="Vom Lieferanten vorgegeben; Kostenwirkung siehe Zeile Country."'),
        'Free capacity': (ist[7], '=' + P('Free capacity'),
                          f'=IF({P("Free capacity")}<0.1,"Nur "&TEXT({P("Free capacity")},"0%")&" frei → Modell zieht "&TEXT(Parameter!B29*100,"0")&" Pkt Liefertreue ab; Spitzen mit Sales/SCM glätten (Promotions).",TEXT({P("Free capacity")},"0%")&" frei → genug Reserve für Spitzen.")'),
        'Payment term (weeks)': (ist[8], '=' + P('Payment term (Wochen)'),
                                 '="Gewählt "&TEXT(' + P('Payment term (Wochen)') + ',"0")&" Wo, Vorteil "&TEXT(-' + P('Zahlungsziel-Vorteil je Runde') + ',"#,##0")&" €/Runde. "&' + pt),
        'Trade unit': (ist[9], '=' + P('Trade unit'), tu_why),
        'Agreed delivery reliability (%)': (ist[10], '=' + P('Agreed delivery reliability'),
                                            f'="Gewählt "&TEXT({P("Agreed delivery reliability")},"0%")&". 1 SS-Woche = "&TEXT({BE}D{s},"#,##0")&" € → Upgrade lohnt bis "&TEXT({BE}F{s},"0.0%")&" CI je eingesparter Woche."'),
        'Delivery window': (ist[11], f'=IF({wd}<1,TEXT({wd}*24,"0")&" hours",IF({wd}<7,TEXT({wd},"0")&" day(s)","1 week"))',
                            f'=IF({wd}>1,"Fenster zu groß: im Negotiate auf 4 hours/1 day verkürzen – lohnt, wenn CI-Aufschlag < "&TEXT(0.5*({wd}-0.17)/7*{BE}D{s}/{BE}E{s},"0.0%")&".","Fenster ok.")'),
    }
    return negotiate_wrap(s, d)


PACK_IST = ist_tuple(5)
PET_IST = ist_tuple(6)
VC_IST = ist_tuple(9)
PACK_TU = f'="Wochenbedarf "&TEXT({LT}D5,"0.0")&" Pal. × Lot "&TEXT({LT}X5,"0.0")&" Wo = "&TEXT({LT}V5,"0")&" Pal. ("&TEXT({LT}Y5,"0.00")&" LKW) → Palette ist die passende Einheit."'
PET_TU = f'="Wochenbedarf "&TEXT({LT}D6,"0")&" Pal. × Lot "&TEXT({LT}X6,"0.0")&" Wo = "&TEXT({LT}V6,"0")&" Pal. = "&TEXT({LT}Y6,"0.0")&" volle LKW. Lot aus Sensitivität Lager."'
ORANGE_IST = ist_tuple(7)
ORANGE_TU = f'="Wochenbedarf "&TEXT({LT}D7,"0.0")&" IBC × Lot "&TEXT({LT}X7,"0.0")&" Wo = "&TEXT({LT}V7,"0")&" IBC. Tank statt IBC (Break-even): netto "&TEXT({BE}B32,"#,##0")&" €/Runde → "&{BE}B33'
ORANGE_ROWS = chosen(7, ORANGE_IST, ORANGE_TU)
ORANGE_ROWS['Trade unit'] = (CUR[7]['tu'], f'=IF({BE}B32>0,"Tank","IBC")', ORANGE_TU)
ORANGE_ROWS = negotiate_wrap(7, ORANGE_ROWS, ['Trade unit'])
MANGO_IST = ist_tuple(8)
MANGO_TU = f'="Wochenbedarf "&TEXT({LT}D8,"0.0")&" IBC × Lot "&TEXT({LT}X8,"0.0")&" Wo = "&TEXT({LT}V8,"0")&" IBC ("&TEXT({LT}Y8,"0.0")&" LKW). Tank (30.000 l ≈ 10 Wo) und Drum lohnen nicht – siehe Negotiate."'
VC_TU = f'="Wochenbedarf "&TEXT({LT}B9,"0")&" l × Lot "&TEXT({LT}X9,"0.0")&" Wo = "&TEXT({LT}W9,"#,##0")&" l (= "&TEXT({LT}W9/250,"0")&" Drums bzw. "&TEXT({LT}V9,"0")&" IBC). Haltbarkeit 52 Wo."'

M = {  # Komponente -> {Zeile: (Ist, Empfehlung, Begründung)}
    'Pack 1 liter': chosen(5, PACK_IST, PACK_TU),
    'PET': chosen(6, PET_IST, PET_TU),
    'Orange': ORANGE_ROWS,
    'Mango': chosen(8, MANGO_IST, MANGO_TU),
    'Vitamin C': chosen(9, VC_IST, VC_TU),
}
for i, (key, lab, *_rest) in enumerate(COMPS):
    c0 = 2 + 3 * i
    s = FIRST + i
    E.merge_cells(start_row=4, start_column=c0, end_row=4, end_column=c0 + 2)
    h = E.cell(row=4, column=c0, value=lab)
    h.font = Font(name=ARIAL, size=11, bold=True)
    h.fill = HEAD
    h.alignment = Alignment(horizontal='center')
    for k, t in enumerate([f'Ist (R{FIN_ROUND})', f'Empfehlung R{PLAN_ROUND}', 'Begründung']):
        c = E.cell(row=5, column=c0 + k, value=t)
        c.font = BOLD
        c.fill = HEAD
        c.border = BOX
    for w, k in [(16, 0), (24, 1), (52, 2)]:
        E.column_dimensions[L(c0 + k)].width = w
    for row_lab, r in RR.items():
        ist, emp, why = M[key][row_lab]
        if row_lab in FIXED_ROWS:
            why = '="Nicht einstellbar (Lieferanten-Eigenschaft). "&' + why[1:]
        ci = E.cell(row=r, column=c0, value=ist)
        ci.font = BLUE
        ci.border = BOX
        ci.alignment = WRAP
        if row_lab == 'Contract index' and isinstance(ist, float):
            ci.number_format = '0.0000'
        if row_lab == 'Agreed delivery reliability (%)' and isinstance(ist, float):
            ci.number_format = PCT
        if ist == Q:
            ci.fill = YELLOW
        ce = E.cell(row=r, column=c0 + 1, value=emp)
        if isinstance(emp, str) and emp.startswith('='):
            if row_lab == 'Contract index':
                ce.number_format = '0.0000'
            elif row_lab in ('Free capacity', 'Agreed delivery reliability (%)'):
                ce.number_format = PCT
        ce.font = Font(name=ARIAL, size=10, bold=True)
        ce.fill = PatternFill('solid', fgColor='C6EFCE')
        ce.border = BOX
        ce.alignment = WRAP
        cb = E.cell(row=r, column=c0 + 2, value=why)
        cb.font = F()
        cb.border = BOX
        cb.alignment = WRAP
        if row_lab in FIXED_ROWS:
            ce.font = F(color='595959')
            for x in (ci, ce, cb):
                x.fill = GREY
    # Supply Chain: Eingabe (Blatt Eingaben) vs. Vorschlag Purchasing
    E.cell(row=R_LOT, column=c0, value=f'={LT}F{s}').number_format = NUM1
    E.cell(row=R_LOT, column=c0 + 1, value=f'={EFF[("lot", s)]}').number_format = NUM1
    E.cell(row=R_LOT, column=c0 + 2, value=f'=TEXT({LT}V{s},"#,##0")&" TU je Lieferung. Empfehlung "&TEXT({EMPF[("lot", s)]},"0.0")&" Wo (günstigste Lot-Strategie, Lot-Planung "&TEXT(Parameter!$B$36,"0")&" Plätze; RM-Plätze im Spiel "&TEXT({EFF["rm"]},"0")&"). "&{STAT[("lot", s)]}')
    E.cell(row=R_SS, column=c0, value=f'={BE}B{s}').number_format = NUM2
    E.cell(row=R_SS, column=c0 + 1, value=f'={EFF[("ss", s)]}').number_format = NUM1
    E.cell(row=R_SS, column=c0 + 2, value=f'="Empfehlung "&TEXT({EMPF[("ss", s)]},"0.0")&" Wo, "&{STAT[("ss", s)]}&". 1 Woche SS kostet "&TEXT({BE}D{s},"#,##0")&" €/Runde (Kapital + Platz)."')
    E.cell(row=R_EFF, column=c0, value=f'={LT}AA{s}').number_format = NUM1
    E.cell(row=R_EFF, column=c0 + 1, value=f'={LT}Z{s}').number_format = NUM1
    E.cell(row=R_EFF, column=c0 + 2, value=f'="Lieferungen je Runde (Ist R{FIN_ROUND} links). "&TEXT({LT}Y{s},"0.0")&" LKW je Lieferung."')
    for r in (R_LOT, R_SS, R_EFF):
        for k in range(3):
            c = E.cell(row=r, column=c0 + k)
            c.border = BOX
            c.alignment = WRAP
            c.font = GREEN if k == 0 else (BOLD if k == 1 else F())
for r in list(RR.values()) + [R_LOT, R_SS, R_EFF]:
    E.row_dimensions[r].height = 62
E.row_dimensions[RR['Supplier']].height = 92
E.freeze_panes = 'B6'


# ---------------------------------------------------------------- Sensitivität Lager
S_ = wb.create_sheet('Sensitivität Lager')
S_['A1'] = 'Sensitivität RM-Palettenplätze: Welche Lots/Eingaben passen zu welcher Kapazität – und welche Kapazität ist kostenoptimal?'
S_['A1'].font = TITLE
S_['A2'] = ('Logik: Jede Strategie bewertet einen Palettenplatz mit einem Schattenpreis λ (€/Platz/Runde). λ = 0 → nur Kapitalkosten (große Lots), '
            'λ = 100 → voller Platzpreis (lean, kleine Lots). Für jede Kapazität wird die billigste Strategie gewählt, die ohne Überlauf hineinpasst.')
S_['A2'].font = F(italic=True)
S_.column_dimensions['A'].width = 34
for col in 'BCDEFGHIJKLMN':
    S_.column_dimensions[col].width = 13
S_.column_dimensions['O'].width = 60

COMPN = ['Pack', 'PET', 'Orange', 'Mango', 'Vitamin C']
# ---- A) Strategien
S_['A4'] = 'A) Lot-Strategien (λ = Schattenpreis je Palettenplatz)'
S_['A4'].font = BOLD
ha = ['λ (€/Platz/Runde)'] + [f'Lot {n} (TU)' for n in COMPN] + ['Ø-Paletten', 'Spitze (Summe)', 'Benötigte Kapazität', 'Bestell- + Kapitalkosten/Runde']
for j, t in enumerate(ha, 1):
    c = S_.cell(row=5, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
    c.alignment = Alignment(wrap_text=True, vertical='center')
S_.row_dimensions[5].height = 42
LAMBDAS = SENS_LAMBDAS
SR0 = SENS_SR0
for i, lam in enumerate(LAMBDAS):
    r = SR0 + i
    put(S_, f'A{r}', lam, EUR, BLUE, YELLOW)
    for j in range(5):
        lr = FIRST + j  # Zeile auf Lot-/Break-even-Blatt
        col = L(2 + j)
        eoq = f'SQRT(2*{LT}O{lr}*{LT}N{lr}/({LT}P{lr}+2*Parameter!$B$10*$A{r}/{LT}C{lr}))/{LT}C{lr}'
        if j in (0, 1):      # Paletten: volle LKW
            f = f'=MAX(Parameter!$B$8,ROUND({eoq}/Parameter!$B$8,0)*Parameter!$B$8)'
        elif j == 4:         # Vitamin C: max. Reichweite (Parameter B42)
            f = f'=MAX(1,MIN(ROUND({eoq},0),ROUNDDOWN(Parameter!$B$42*{LT}D{lr},0)))'
        else:
            f = f'=MAX(1,ROUND({eoq},0))'
        put(S_, f'{col}{r}', f, NUM)
    ss = '+'.join(f'{EFF[("ss", FIRST + j)]}*{LT}D{FIRST + j}' for j in range(5))  # Lot-Empfehlung passt zum Safety stock im Modell
    put(S_, f'G{r}', f'={ss}+SUM(B{r}:F{r})/2', NUM)
    put(S_, f'H{r}', f'={ss}+SUM(B{r}:F{r})', NUM)
    put(S_, f'I{r}', f'=ROUNDUP((G{r}+(H{r}-G{r})*Parameter!$B$10)*(1+Parameter!$B$15)/10,0)*10', NUM, BOLD)
    cost = '+'.join(f'{LT}O{FIRST + j}/({L(2 + j)}{r}*{LT}C{FIRST + j})*{LT}N{FIRST + j}+{L(2 + j)}{r}*{LT}C{FIRST + j}/2*{LT}P{FIRST + j}' for j in range(5))
    put(S_, f'J{r}', f'={cost}', EUR)
SRL = SR0 + len(LAMBDAS) - 1
S_['A4'].comment = Comment('Bestellkosten = Bedarf/Lot × (Fixkosten je Lieferung + Admin) lt. Blatt Lot & Trade Unit; Kapital = Lot/2 × Preis × (Zins + ROI). Sicherheitsbestände (Break-even H) sind in allen Strategien gleich.', 'Claude')

# ---- B) Kapazitätsszenarien
B0 = SRL + 3
S_[f'A{B0}'] = 'B) Kapazitätsszenarien (gelb: Kapazitäten frei wählbar)'
S_[f'A{B0}'].font = BOLD
hb = ['RM-Kapazität (Plätze)', 'Δ ggü. 900', 'Platzkosten/Runde', 'Gewählte Strategie λ', 'Bestell- + Kapitalkosten', 'Gesamtkosten/Runde inkl. erwartetem Overflow',
      'Δ ggü. 900 Plätzen', 'Ø-Auslastung', 'Lot Pack (Pal.)', 'Lot PET (Pal.)', 'Lot Orange (IBC)', 'Lot Mango (IBC)', 'Lot Vit C (IBC)', 'Empfehlung']
for j, t in enumerate(hb, 1):
    c = S_.cell(row=B0 + 1, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
    c.alignment = Alignment(wrap_text=True, vertical='center')
S_.row_dimensions[B0 + 1].height = 42
CAPS = SENS_CAPS
BR0 = B0 + 2
BRL = BR0 + len(CAPS) - 1
# Hilfsraster: Kosten je Strategie (Zeilen) × Kapazität (Spalten); 1E12 wenn nicht passend
G0 = BRL + 4
S_[f'A{G0 - 1}'] = 'Hilfsraster: Kosten je Strategie × Kapazität (1E+12 = passt nicht)'
S_[f'A{G0 - 1}'].font = F(italic=True, color='595959')
for k, cap in enumerate(CAPS):
    gc = L(2 + k)
    put(S_, f'{gc}{G0}', f'=A{BR0 + k}', NUM, GREEN)
    for i in range(len(LAMBDAS)):
        put(S_, f'{gc}{G0 + 1 + i}', f'=IF($I${SR0 + i}<={gc}${G0},$J${SR0 + i},1E+12)', EUR)
for i in range(len(LAMBDAS)):
    put(S_, f'A{G0 + 1 + i}', f'=A{SR0 + i}', EUR, GREEN)
G1, GL = G0 + 1, G0 + len(LAMBDAS)
row900 = BR0 + CAPS.index(900)
assert BR0 == SENS_BR0 and BRL == SENS_PLAN, (BR0, BRL)
for k, cap in enumerate(CAPS):
    r = BR0 + k
    gc = L(2 + k)
    rng = f'${gc}${G1}:${gc}${GL}'
    pick = f'MATCH(MIN({rng}),{rng},0)'
    if isinstance(cap, str):
        put(S_, f'A{r}', cap, NUM, GREEN, PatternFill('solid', fgColor='C6EFCE'))
        S_[f'O{r}'] = '← Lot-Planungskapazität (Parameter B36) – daraus kommen die Lot-Vorschläge'
        S_[f'O{r}'].font = BOLD
    else:
        put(S_, f'A{r}', cap, NUM, BLUE, YELLOW)
    put(S_, f'B{r}', f'=A{r}-900', '+#,##0;-#,##0;0')
    put(S_, f'C{r}', f'=A{r}*Parameter!$B$6', EUR)
    put(S_, f'D{r}', f'=IF(MIN({rng})>=1E+12,"passt nicht",INDEX($A${SR0}:$A${SRL},{pick}))', EUR)
    put(S_, f'E{r}', f'=IF(MIN({rng})>=1E+12,"",MIN({rng}))', EUR)
    _mu = f'(INDEX($G${SR0}:$G${SRL},{pick})*Parameter!$B$40)'
    _z = f'((A{r}-{_mu})/({_mu}*Parameter!$B$41))'
    put(S_, f'F{r}', f'=IF(E{r}="","",C{r}+E{r}+{_mu}*Parameter!$B$41*(EXP(0-{_z}^2/2)/SQRT(2*PI())-{_z}*(1-NORMSDIST({_z})))*Parameter!$B$39)', EUR, BOLD)
    put(S_, f'G{r}', f'=IF(OR(F{r}="",$F${row900}=""),"",F{r}-$F${row900})', EUR)
    put(S_, f'H{r}', f'=IF(E{r}="","",INDEX($G${SR0}:$G${SRL},{pick})/A{r})', PCT)
    for j in range(5):
        put(S_, f'{L(9 + j)}{r}', f'=IF(E{r}="","",INDEX(${L(2 + j)}${SR0}:${L(2 + j)}${SRL},{pick}))', NUM)
    put(S_, f'N{r}', f'=IF(E{r}="","Zu klein: Überlauf – Lots/SS reichen nicht, mehr Plätze nötig",IF(F{r}=MIN($F${BR0}:$F${BRL}),"★ günstigste – nur mit kleineren Lots",IF(H{r}<0.6,"Plätze bezahlt, aber kaum genutzt","passt")))', None, BOLD)
    S_[f'N{r}'].alignment = WRAP
S_.column_dimensions['N'].width = 36
for r in range(BR0, BRL + 1):
    S_.row_dimensions[r].height = 30
S_[f'A{BRL + 1}'] = 'Günstigste Kapazität mit Lot-Anpassung:'
S_[f'A{BRL + 1}'].font = BOLD
put(S_, f'B{BRL + 1}', f'=INDEX($A${BR0}:$A${BRL},MATCH(MIN($F${BR0}:$F${BRL}),$F${BR0}:$F${BRL},0))', NUM, BOLD, PatternFill('solid', fgColor='C6EFCE'))

# ---- C) Regel nach Ist-Auslastung der letzten Runde
C0 = GL + 3
S_[f'A{C0}'] = 'C) Eingabe-Regel nach Ist-Auslastung (nach jeder Runde aus dem Report eintragen)'
S_[f'A{C0}'].font = BOLD
rows_c = [
    (C0 + 1, 'RM-Kapazität letzte Runde (Plätze)', RMW['Capacity'], NUM, f'Export Warehouse, Raw materials, Capacity R{FIN_ROUND}.'),
    (C0 + 2, 'Ø-Belegung letzte Runde (Usage)', RMW['Usage'], NUM, f'Export Warehouse, Raw materials, Usage R{FIN_ROUND}.'),
    (C0 + 3, 'Overflow letzte Runde (%)', RMW['Overflow (%)'], PCT, f'Export Warehouse, Raw materials, Overflow R{FIN_ROUND}.'),
]
for r, lab, val, fmt, com in rows_c:
    S_.cell(row=r, column=1, value=lab).font = F()
    put(S_, f'B{r}', val, fmt, BLUE, YELLOW, com)
S_.cell(row=C0 + 4, column=1, value='Ist-Auslastung').font = F()
put(S_, f'B{C0 + 4}', f'=B{C0 + 2}/B{C0 + 1}', PCT)
S_.cell(row=C0 + 5, column=1, value='Benötigte Kapazität mit aktuellen Vorschlägen').font = F()
put(S_, f'B{C0 + 5}', '=\'SCM Rechnung\'!N11', NUM, GREEN)
S_.cell(row=C0 + 6, column=1, value='Empfehlung').font = BOLD
put(S_, f'B{C0 + 6}',
    f'=IF(B{C0 + 3}>0.02,"Überlauf > 2 %: +"&TEXT(MAX(0,B{C0 + 5}-B{C0 + 1}),"0")&" Plätze oder Lots/SS senken (Strategie mit höherem λ)",'
    f'IF(B{C0 + 4}>0.9,"Auslastung > 90 %: Kapazität halten, keine größeren Lots",'
    f'IF(B{C0 + 4}<0.7,"Auslastung < 70 %: bis zu "&TEXT(MAX(0,B{C0 + 1}-B{C0 + 5}),"0")&" Plätze abbaubar (spart "&TEXT(MAX(0,B{C0 + 1}-B{C0 + 5})*Parameter!B6,"#,##0")&" €/Runde) – mit Ops abstimmen",'
    f'"Auslastung 70–90 %: Kapazität passt")))', None, BOLD)
S_[f'B{C0 + 6}'].alignment = WRAP
S_.merge_cells(start_row=C0 + 6, start_column=2, end_row=C0 + 6, end_column=8)
S_.row_dimensions[C0 + 6].height = 32

# ---- D) Tank-Sensitivität Orange
D0 = C0 + 9
S_[f'A{D0}'] = 'D) Orange-Tank: lohnt erst ab so vielen abgebauten Palettenplätzen'
S_[f'A{D0}'].font = BOLD
S_.cell(row=D0 + 1, column=1, value='Tank-Vorteil ohne Platz (Preis + Transport − Tank Yard)').font = F()
put(S_, f'B{D0 + 1}', f'={BE}B25+{BE}B28-{BE}B31', EUR)
S_.cell(row=D0 + 2, column=1, value='Break-even: abzubauende RM-Plätze').font = F()
put(S_, f'B{D0 + 2}', f'=MAX(0,-B{D0 + 1})/Parameter!B6', NUM, BOLD)
S_.cell(row=D0 + 3, column=1, value='Frei werdende Orange-Plätze (Ø)').font = F()
put(S_, f'B{D0 + 3}', f'={BE}B29', NUM, GREEN)
S_.cell(row=D0 + 4, column=1, value='Bewertung').font = BOLD
put(S_, f'B{D0 + 4}', f'=IF(B{D0 + 3}>=B{D0 + 2},"Tank lohnt, wenn Ops mindestens "&TEXT(B{D0 + 2},"0")&" der "&TEXT(B{D0 + 3},"0")&" frei werdenden Plätze abbaut","Tank lohnt nicht")', None, BOLD)
S_.merge_cells(start_row=D0 + 4, start_column=2, end_row=D0 + 4, end_column=8)
S_.row_dimensions.group(G0 - 1, GL, hidden=True)
S_.freeze_panes = 'B6'

# ---------------------------------------------------------------- P&L Forecast (Finance) inkl. Zahlungsziele
Q_ = wb.create_sheet('P&L Forecast')
QL = "'P&L Forecast'!"
Q_['A1'] = f'P&L Forecast Runde {PLAN_ROUND} – projiziert aus den aktuellen Eingaben aller Bereiche'
Q_['A1'].font = TITLE
Q_['A2'] = (f'R{FIN_ROUND} Ist = FinanceReport. Δ Modell = rechnet aus den „Im Modell“-Werten der Bereichs-Tabs (Formel). Δ manuell = der Bereich trägt seine erwartete Änderung ein (gelb). '
            'Nicht modellierte Zeilen bleiben auf Ist, bis jemand eine Änderung einträgt.')
Q_['A2'].font = F(italic=True)
for j, (t, w) in enumerate(zip([f'Position', f'R{FIN_ROUND} Ist (FinanceReport)', 'Δ Modell', 'Δ manuell (Bereich)', f'R{PLAN_ROUND} Forecast',
                                'Verantwortlich', 'Herleitung Δ Modell'], [44, 16, 14, 14, 16, 16, 90]), 1):
    c = Q_.cell(row=4, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
    c.alignment = Alignment(wrap_text=True, vertical='center')
    Q_.column_dimensions[L(j)].width = w
Q_.row_dimensions[4].height = 32


def pbest(s_, lab):
    rn_ = lvr(s_, 'Lieferant')
    return f'INDEX({LV}B{lvr(s_, lab)}:H{lvr(s_, lab)},MATCH({EFF[("sup", s_)]},{LV}B{rn_}:H{rn_},0))'


# Zahlungsziel-Tabelle (unten, Zeilen ZT0+1 … ZT0+5)
ZT0 = 44
ZS = ZT0 + 6   # Summenzeile
OP = 'Operating profit - Indirect cost - '
SC = OP + 'Stock costs - '
DSTK = f'B{ZS + 3}'   # Δ RM-Bestandswert
PL = [  # (Zeile, Label, Report-Key oder Formel, Δ Modell, manuell?, Verantwortlich, Herleitung, fett)
    (5, 'Umsatz (Contracted sales revenue)', 'Realized revenue - Contracted sales revenue', f"='Sales Rechnung'!I{SFC_PT}+'Sales Rechnung'!F{SFC_CT}", True, 'Sales',
     f"=\"Forecast/Promotion (Volumen) \"&TEXT('Sales Rechnung'!I{SFC_PT},\"#,##0\")&\" € + Contract index \"&TEXT('Sales Rechnung'!F{SFC_CT},\"#,##0\")&\" € (Sales Rechnung E).\"", False),
    (6, 'Bonus / Penalties', 'Realized revenue - Bonus or penalties', None, True, 'Sales', '', False),
    (7, 'Realized revenue', '=B5+B6', None, False, '', '', True),
    (8, 'Einkauf (Purchase value inkl. Transport)', 'Gross margin - Cost of goods sold - Purchase value', f'=J{ZS}-C{ZS}', True, 'Purchasing',
     '="Lieferanten + CI (Material) + Transport aus Lots: "&TEXT(C' + str(ZS) + ',"#,##0")&" → "&TEXT(J' + str(ZS) + ',"#,##0")&" € (Modell, Nachfrage der letzten Runde)."', False),
    (9, 'Produktionskosten', 'Gross margin - Cost of goods sold - Production costs', f"='Sales Rechnung'!B{SFC_L + 9}+'Ops Rechnung'!N{RES0 + 3 + RES_N}", True, 'Operations',
     f"=\"Overtime/Mixer aus Forecast und Intervallen \"&TEXT('Sales Rechnung'!B{SFC_L + 9},\"#,##0\")&\" € + gewählte Anlagen \"&TEXT('Ops Rechnung'!N{RES0 + 3 + RES_N},\"#,##0\")&\" €.\"", False),
    (10, 'Gross margin', '=B7-B8-B9', None, False, '', '', True),
    (11, 'Overhead (Energie, Wasser, Sonstiges)', OP + 'Overhead costs', f"=({FINR['Operating profit - Indirect cost - Overhead costs - Energy']:.2f}+{FINR['Operating profit - Indirect cost - Overhead costs - Water']:.2f})*('Sales Rechnung'!B{SFC_L}-1)", True, 'Operations',
     '="Energie + Wasser wachsen mit der Abfüllmenge (Volumenfaktor, Sales Rechnung E); Sonstiges fix."', False),
    (12, 'Zinsen Komponentenbestand', SC + 'Interest components', f'=Parameter!$B$5*{DSTK}', True, 'Supply Chain',
     f'="7,5 % × Δ RM-Bestandswert "&TEXT({DSTK},"#,##0")&" € (SS und Lots aus Blatt Supply Chain)."', False),
    (13, 'Zinsen Fertigwarenbestand', SC + 'Interest products', f"=Parameter!$B$5*'SCM Rechnung'!P{FGP_TOT}", True, 'Supply Chain',
     f"=\"7,5 % × Δ FG-Bestandswert \"&TEXT('SCM Rechnung'!P{FGP_TOT},\"#,##0\")&\" € (FG-Safety-stock und Produktionsintervalle).\"", False),
    (14, 'Palettenplätze RM', SC + 'Pallet locations raw materials warehouse', f'={EFF["rm"]}*Parameter!$B$6-B14', False, 'Operations',
     '="Plätze × 100 € (Blatt Operations)."', False),
    (15, 'Overflow RM', SC + 'Overflow raw materials warehouse', "='Ops Rechnung'!G17-B15", True, 'Operations',
     '="Normalverteilung, an den Ist-Overflow R1/R2 kalibriert: Ø "&TEXT(\'Ops Rechnung\'!G13,"0")&", σ "&TEXT(\'Ops Rechnung\'!G14,"0")&" Paletten → "&TEXT(\'Ops Rechnung\'!G16,"0.0")&" Overflow-Paletten × 390 €. Gilt nur, wenn SCM die Lots/SS so einstellt (sonst wie R2 ≈ 14 k)."', False),
    (16, 'Tank Yard', SC + 'Outsourcing tank yard', f'=IF({EFF[("tu", 7)]}="Tank",Parameter!$B$31+Parameter!$B$30*{LTQ}W7/2/Parameter!$B$9,0)-B16', False, 'Purchasing',
     '="Nur bei Orange im Tank."', False),
    (17, 'Palettenplätze FG', SC + 'Pallet locations finished goods warehouse', f'={EFF["fg"]}*Parameter!$B$6-B17', False, 'Operations', '="Plätze × 100 € (Blatt Operations)."', False),
    (18, 'Overflow FG', SC + 'Overflow finished goods warehouse', f"='Ops Rechnung'!L{FG0 + 22}-B18", True, 'Operations',
     f"=\"Erwarteter Overflow bei \"&TEXT({EFF['fg']},\"#,##0\")&\" FG-Plätzen, Mittel aus Gleich- und Normalverteilung (Ops Rechnung, Teil E).\"", False),
    (19, 'Verschrottung / Obsoletes', SC + 'Risk', None, True, 'Sales', '="Hängt an Rest-Haltbarkeit (Blatt Sales) und FG-Bestand."', False),
    (20, 'Handling (Wareneingang/-ausgang)', OP + 'Handling costs', f"='Sales Rechnung'!B{SFC_L + 18}", True, 'Operations',
     '="Mehr- bzw. Minderlast aus Forecast/Promotion: FTE (Tab Operations) und Flex 42 €/h (Sales Rechnung E)."', False),
    (21, 'Administration', OP + 'Administration costs', f"=(SUM('Lot & Trade Unit'!Z5:Z9)-SUM({DS}K5:K9))*Parameter!$B$7", True, 'Purchasing',
     f"=\"Bestellungen \"&TEXT(SUM({DS}K5:K9),\"0\")&\" → \"&TEXT(SUM('Lot & Trade Unit'!Z5:Z9),\"0\")&\" je Runde × 60 €.\"", False),
    (22, 'Distribution', OP + 'Distribution costs', None, True, 'Sales', '', False),
    (23, 'Projektkosten', OP + 'Project costs', f'={EFF["proj"]}-B23', False, 'Operations', '="Projektkosten je Runde (Blatt Operations). Projekte kosten, solange sie aktiv sind (R2: SMED 10 k + Training 4 k)."', False),
    (24, 'Zinsen (Zahlungsziele)', OP + 'Interest', f'=-Parameter!$B$5*P{ZS}+Parameter!$B$5*E7/Parameter!$B$4*{EFF["cpt"]}', True, 'Finance',
     f'="7,5 % auf Δ Lieferantenkredit "&TEXT(P{ZS},"#,##0")&" € (Purchasing) und auf Δ Forderungen aus dem Kunden-Zahlungsziel (Sales)."', False),
    (25, 'Indirekte Kosten', '=SUM(B11:B24)', None, False, '', '', True),
    (26, 'Operating profit', '=B10-B25', None, False, '', '', True),
    (28, 'Investment: Fixed', 'Investment - Investment - Fixed', None, True, 'Finance', '', False),
    (29, 'Investment: Stock', 'Investment - Investment - Stock', f"={DSTK}+'SCM Rechnung'!P{FGP_TOT}", True, 'Supply Chain', '="Δ RM-Bestandswert + Δ FG-Bestandswert (SCM Rechnung)."', False),
    (30, 'Investment: Machines', 'Investment - Investment - Machines', f"='Ops Rechnung'!O{RES0 + 3 + RES_N}", True, 'Operations', '="Gewählte Anlagen (Ops Rechnung G)."', False),
    (31, 'Investment: Payment terms', 'Investment - Investment - Payment terms', f'=-P{ZS}+E7/Parameter!$B$4*{EFF["cpt"]}', True, 'Finance',
     f'="Mehr Lieferantenkredit (Purchasing) senkt die Position; Kunden-Zahlungsziel (Sales) ändert die Forderungen um Umsatz/Woche × "&TEXT({EFF["cpt"]},"0.0")&" Wo."', False),
    (32, 'Investment', '=SUM(B28:B31)', None, False, '', '', True),
]
for r, lab, key, dm, man, owner, why, bold in PL:
    Q_.cell(row=r, column=1, value=lab).font = BOLD if bold else F()
    if key.startswith('='):
        put(Q_, f'B{r}', key, EUR, BOLD)
        put(Q_, f'E{r}', key.replace('B', 'E'), EUR, BOLD, PatternFill('solid', fgColor='DDEBF7'))
    else:
        put(Q_, f'B{r}', FINR[key], EUR, BLUE)
        put(Q_, f'C{r}', dm if dm else 0, EUR, None if dm else F(color='A6A6A6'))
        put(Q_, f'D{r}', 0 if man else None, EUR, BLUE, YELLOW if man else None)
        put(Q_, f'E{r}', f'=B{r}+C{r}+D{r}', EUR, BOLD)
    if owner:
        c = put(Q_, f'F{r}', owner, None, Font(name=ARIAL, size=10, bold=True, color='FFFFFF'), PatternFill('solid', fgColor=DEPT[owner]))
    if why:
        put(Q_, f'G{r}', why, None, F(color='595959'))
        Q_[f'G{r}'].alignment = WRAP
Q_['A27'] = None
put(Q_, 'A34', 'ROI', None, BOLD)
put(Q_, 'B34', '=B26/B32', PCT2, BOLD)
put(Q_, 'E34', '=E26/E32', PCT2, Font(name=ARIAL, size=12, bold=True), PatternFill('solid', fgColor='C6EFCE'))
pts = lambda x: f'IF({x}<{BANDS[0]},10,IF({x}<{BANDS[1]},{PTS[0]},IF({x}<{BANDS[2]},{PTS[1]},IF({x}<{BANDS[3]},{PTS[2]},{PTS[3]}))))'
put(Q_, 'A35', 'Notenstufe (Punkte)', None, BOLD)
put(Q_, 'B35', '=' + pts('B34'), NUM, BOLD)
put(Q_, 'E35', '=' + pts('E34'), NUM, BOLD)
put(Q_, 'A36', 'Abstand zum Teamziel / zur nächsten Stufe', None, BOLD)
nxt = f'IF(E34<{BANDS[0]},{BANDS[0]},IF(E34<{BANDS[1]},{BANDS[1]},IF(E34<{BANDS[2]},{BANDS[2]},IF(E34<{BANDS[3]},{BANDS[3]},""))))'
put(Q_, 'C36', f'={nxt}', PCT, F(color='595959'), None, 'Nächste Notenstufe über dem Forecast (leer = höchste Stufe).')
ZIEL = EFF['roiz']
put(Q_, 'E36', f'=IF(E34>={ZIEL},"✓ Ziel "&TEXT({ZIEL},"0.0%")&" erreicht","Ziel "&TEXT({ZIEL},"0.0%")&": es fehlen "&TEXT(({ZIEL}-E34)*E32,"#,##0")&" € Operating profit")'
              f'&IF(C36="","; höchste Stufe erreicht.","; nächste Stufe "&TEXT(C36,"0.0%")&" ab "&TEXT(C36*E32-E26,"#,##0")&" € mehr Gewinn.")', None, BOLD)
Q_.merge_cells('E36:G36')
Q_['A37'] = '≥ 11 % (60 Punkte) ist erst ab Runde 4 realistisch (Promotions/Extensions) – bis dahin zählen Kosten, Bestand und Zahlungsziele.'
Q_['A37'].font = F(italic=True, color='595959')
put(Q_, 'A38', f'Kontrolle R{FIN_ROUND}-Spalte', None, F(italic=True))
put(Q_, 'B38', f'=IF(AND(ABS(B26-{FINR["Operating profit"]})<1,ABS(B32-{FINR["Investment"]})<1),"✓ = FinanceReport","⚠ prüfen")', None, BOLD)

# --- Zahlungsziele & Liquidität (Purchasing → Finance)
Q_[f'A{ZT0 - 2}'] = 'Zahlungsziele & Liquidität je Lieferant (Rechnung = Material + Transport)'
Q_[f'A{ZT0 - 2}'].font = BOLD
lh = ['Komponente', 'Lieferant R1', 'Einkauf R1 €/Runde (Material + Transport Ist)', 'Zahlungsziel R1 (Wo)', 'Start R1', 'Lead time R1 (Tage)', 'Eff. Wochen R1',
      'Verbindlichkeiten R1', 'Lieferant R2', 'Einkauf R2 €/Runde (Material inkl. Deal-CI + Transport aus Lots)', 'Zahlungsziel R2 (Wo)', 'Start R2', 'Lead time R2 (Tage)',
      'Eff. Wochen R2', 'Verbindlichkeiten R2', 'Δ Verbindlichkeiten', 'Liquiditäts-Check']
lh = [RL(t) for t in lh]
for j, t in enumerate(lh, 1):
    c = Q_.cell(row=ZT0, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
    c.alignment = Alignment(wrap_text=True, vertical='center')
Q_.row_dimensions[ZT0].height = 54
for col in 'HIJKLMNOPQ':
    Q_.column_dimensions[col].width = 13
Q_.column_dimensions['Q'].width = 30
for i in range(5):
    s_ = FIRST + i
    r = ZT0 + 1 + i
    ec = EMPCOL[s_]
    cur = lambda lab: f'{LV}B{lvr(s_, lab)}'
    put(Q_, f'A{r}', f'={DS}A{s_}', None, GREEN)
    put(Q_, f'B{r}', '=' + cur('Lieferant'), None, GREEN)
    put(Q_, f'C{r}', f"={cur('Einkauf je Runde')}/'Sales Rechnung'!$B${SFC_K + s_ - FIRST}+{DS}L{s_}", EUR)  # Material (bei Ist-Nachfrage) + Transport Ist
    put(Q_, f'D{r}', '=' + cur('Payment term (Wochen)'), NUM, GREEN)
    put(Q_, f'E{r}', '=' + cur('Start payment term'), None, GREEN)
    put(Q_, f'F{r}', '=' + cur('Lead time (Tage)'), NUM, GREEN)
    put(Q_, f'G{r}', f'=D{r}-IF(E{r}="When ordering",F{r}/7,0)', NUM2)
    put(Q_, f'H{r}', f'=C{r}/Parameter!$B$4*G{r}', EUR)
    put(Q_, f'I{r}', f"={EFF[('sup', s_)]}", None, GREEN)
    put(Q_, f'J{r}', f"={pbest(s_, 'Einkauf je Runde')}*{EFF[('ci', s_)]}/{pbest(s_, 'Contract index')}+'SCM Rechnung'!AA{s_}", EUR)
    put(Q_, f'K{r}', f"={EFF[('pt', s_)]}", NUM, GREEN)
    put(Q_, f'L{r}', '=' + pbest(s_, 'Start payment term'), None, GREEN)
    put(Q_, f'M{r}', '=' + pbest(s_, 'Lead time (Tage)'), NUM, GREEN)
    put(Q_, f'N{r}', f'=K{r}-IF(L{r}="When ordering",M{r}/7,0)', NUM2)
    put(Q_, f'O{r}', f'=J{r}/Parameter!$B$4*N{r}', EUR)
    put(Q_, f'P{r}', f'=O{r}-H{r}', EUR, BOLD)
    put(Q_, f'Q{r}', f'=IF(N{r}<0,"⚠ Vorauszahlung (Lead time > Zahlungsziel)",IF(N{r}<G{r},"⚠ zahlt früher als bisher","✓ Liquidität gleich/besser"))', None, BOLD)
put(Q_, f'A{ZS}', 'Summe', None, BOLD)
for col in 'CHJOP':
    put(Q_, f'{col}{ZS}', f'=SUM({col}{ZT0 + 1}:{col}{ZT0 + 5})', EUR, BOLD)
Q_[f'A{ZS + 2}'] = 'Liquiditätsregel'
Q_[f'A{ZS + 2}'].font = BOLD
put(Q_, f'B{ZS + 2}', f'=IF(SUMPRODUCT(--(LEFT(Q{ZT0 + 1}:Q{ZT0 + 5},1)="⚠"))>0,"⚠ Mindestens ein Lieferant verschlechtert die Liquidität – Zahlungsziel nachverhandeln oder Start „At delivery“ prüfen",'
                       f'"✓ Zahlungsziele schützen die Liquidität: "&TEXT(P{ZS},"#,##0")&" € mehr Lieferantenkredit, keine Vorauszahlung.")', None, BOLD)
Q_.merge_cells(f'B{ZS + 2}:Q{ZS + 2}')
Q_[f'A{ZS + 3}'] = RL('Δ RM-Bestandswert (SS + Lot/2, R2 vs. R1)')
put(Q_, f'B{ZS + 3}', '=' + '+'.join(
    f"(({BE}H{FIRST + i}-{BE}B{FIRST + i})*{LT}B{FIRST + i}+({LT}W{FIRST + i}+{LT}AI{FIRST + i}*{LT}B{FIRST + i}-{LT}E{FIRST + i})/2)*{DS}F{FIRST + i}" for i in range(5)), EUR, BOLD)
Q_.freeze_panes = 'B5'

# ---------------------------------------------------------------- SCM Rechnung (logische Kette mit Einheiten)
IM = wb.create_sheet('SCM Rechnung')
IM['A1'] = 'Supply Chain – Rechnung: Wochenbedarf → Trade Unit → Lot → Lieferungen → Sicherheitsbestand → Lagerplätze'
IM['A1'].font = TITLE
IM['A2'] = ('Lesart von links nach rechts. Kopf = „Spalte: Größe [Einheit] = Formel“. Stk = Stück (Pack, PET), l = Liter (Säfte, Vitamin). '
            'TU = Trade Unit (Palette bzw. IBC). Inhalte je TU stehen in der Umrechnungstabelle darunter (Zeile 13). Grün = kommt aus einem anderen Tab.')
IM['A2'].font = F(italic=True)
IM['A2'].alignment = WRAP
IM.merge_cells('A2:Y2')
IM.row_dimensions[2].height = 30
EM = f"'{EMPN}'!"
UNIT = {5: 'Stk', 6: 'Stk', 7: 'l', 8: 'l', 9: 'l'}
TUN = {5: 'Pal.', 6: 'Pal.', 7: 'IBC', 8: 'IBC', 9: 'IBC'}
PAL = {5: '$B$18', 6: '$B$19'}
ih = ['A: Komponente', 'B: Lieferant (Tab Purchasing)', 'C: Trade unit (Tab Purchasing)', 'D: Einheit des Bedarfs',
      'E: Inhalt je TU [Stk bzw. l] (Umrechnungstabelle)', 'F: Wochenbedarf [Stk bzw. l / Wo] (Export R1)', 'G: Wochenbedarf [TU / Wo] = F ÷ E',
      'H: Lot size [Wo] (Tab Supply Chain)', 'I: Lot [TU je Lieferung] = ⌈H × G⌉', 'J: Lot [Stk bzw. l] = I × E',
      'K: Lieferungen je Runde = 26 × F × (Menge ÷ Bedarf) ÷ (J + Lot-Überhang × F)', 'L: Lieferungen je Woche = K ÷ 26', 'M: LKW je Lieferung = I ÷ 30 (Tank: J ÷ 30.000)',
      'N: Safety stock [Wo] (Tab Supply Chain)', 'O: Safety stock [TU] = N × G', 'P: Ø-Bestand [TU = Palettenplätze] = O + (I + Lot-Überhang) ÷ 2',
      'Q: Spitze [Palettenplätze] = O + I + Lot-Überhang', 'R: Lead time [Tage] (Lieferant)', 'S: Meldebestand [TU] = (R ÷ 7 + N) × G',
      'T: Liefertreue vereinbart', 'U: Liefertreue effektiv = min(T, erwartet)', 'V: Quality', 'W: Lieferfenster', 'X: Rejection erwartet', 'Y: Check gegen Rechenkern',
      'Z: Transport je Lieferung [€] = Sendung + volle LKW × FTL-Satz + Rest × Palettensatz (IBC: I × Satz)', 'AA: Transport [€/Runde] = 1,1 × K × Z (→ P&L Einkauf)']
ih = [RL(t) for t in ih]
for j, t in enumerate(ih, 1):
    c = IM.cell(row=4, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
    c.alignment = Alignment(wrap_text=True, vertical='center')
    IM.column_dimensions[L(j)].width = 12.5
IM.column_dimensions['A'].width = 18
IM.column_dimensions['B'].width = 22
IM.column_dimensions['Y'].width = 26
IM.row_dimensions[4].height = 92
for i in range(5):
    s_, r = FIRST + i, 5 + i
    u, tn = UNIT[s_], TUN[s_]
    fu, ft = f'#,##0 "{u}"', f'#,##0.0 "{tn}"'
    pal = PAL.get(s_)
    cont = f'IF(C{r}="Pallet",{pal if pal else chr(34) + "?" + chr(34)},IF(C{r}="IBC",$B$15,IF(C{r}="Drum",$B$14,IF(C{r}="Tank",$B$16,"?"))))'
    cells = [
        ('A', f'={DS}A{s_}', None, BOLD), ('B', f'={EFF[("sup", s_)]}', None, GREEN), ('C', f'={EFF[("tu", s_)]}', None, GREEN),
        ('D', u, None, F()), ('E', f'={cont}', fu, None), ('F', f"={DS}E{s_}*'Sales Rechnung'!$B${SFC_K + s_ - 5}", fu, GREEN), ('G', f'=F{r}/E{r}', ft, None),
        ('H', f'={EFF[("lot", s_)]}', '0.0 "Wo"', GREEN), ('I', f'=MAX(1,ROUNDUP(H{r}*G{r},0))', f'#,##0 "{tn}"', BOLD), ('J', f'=I{r}*E{r}', fu, None),
        ('K', f'=Parameter!$B$4*F{r}*{LT}AJ{s_}/(J{r}+{LT}AI{s_}*F{r})', '0.0', None), ('L', f'=K{r}/Parameter!$B$4', '0.00', None),
        ('M', f'=IF(C{r}="Tank",J{r}/$B$16,I{r}/$B$17)', '0.0 "LKW"', None),
        ('N', f'={EFF[("ss", s_)]}', '0.0 "Wo"', GREEN), ('O', f'=N{r}*G{r}', ft, None), ('P', f'=O{r}+(I{r}+{LT}AI{s_}*G{r})/2', '#,##0 "Pl."', None),
        ('Q', f'=O{r}+I{r}+{LT}AI{s_}*G{r}', '#,##0 "Pl."', None), ('R', '=' + pbest(s_, 'Lead time (Tage)'), '0 "Tage"', GREEN), ('S', f'=(R{r}/7+N{r})*G{r}', ft, None),
        ('T', f'={EFF[("rel", s_)]}', PCT, GREEN), ('U', f'=MIN({EFF[("rel", s_)]},{pbest(s_, "Effektive Liefertreue")})', PCT, GREEN),
        ('V', f'={EFF[("q", s_)]}', None, GREEN), ('W', f'={EFF[("win", s_)]}', None, GREEN),
        ('X', f'={pbest(s_, "Erwartete Rejection")}/{qf(pbest(s_, "Quality (High/Middle/Poor)"))}*{qf(f"V{r}")}', PCT2, None),
        ('Y', f'=IF(I{r}={LT}V{s_},"✓ = Rechenkern","⚠ Rechenkern rechnet mit "&TEXT({LT}C{s_},"#,##0")&" je TU")', None, BOLD),
        ('Z', f'=C{OPT_B0 + 9 * i}+IF(C{r}="Pallet",INT((I{r}+{LT}AI{s_}*G{r})/$B$17)*E{OPT_B0 + 9 * i}+MIN(MOD((I{r}+{LT}AI{s_}*G{r}),$B$17)*D{OPT_B0 + 9 * i},E{OPT_B0 + 9 * i}),IF(C{r}="Tank",I{r}*E{OPT_B0 + 9 * i},(I{r}+{LT}AI{s_}*G{r})*D{OPT_B0 + 9 * i}))', EUR, None),
        ('AA', f'=Parameter!$B$34*K{r}*Z{r}', EUR, BOLD),
    ]
    for col, v, fmt, font in cells:
        put(IM, f'{col}{r}', v, fmt, font)
put(IM, 'A10', 'Summe', None, BOLD)
for col, fmt in [('G', '#,##0.0 "TU"'), ('L', '0.00'), ('P', '#,##0 "Pl."'), ('Q', '#,##0 "Pl."'), ('AA', EUR)]:
    put(IM, f'{col}10', f'=SUM({col}5:{col}9)', fmt, BOLD)
IM['A11'] = 'RM-Bedarf [Palettenplätze] = ⌈(Ø P10 + (Spitze Q10 − Ø) × 0,75) × 1,1⌉ auf 10'
IM['A11'].font = BOLD
put(IM, 'P11', '=ROUNDUP((P10+(Q10-P10)*Parameter!B10)*(1+Parameter!B15)/10,0)*10', '#,##0 "Pl."', BOLD)
put(IM, 'Q11', f'=IF(Q10<=Parameter!$B$36,"✓ passt in Lot-Planung "&TEXT(Parameter!$B$36,"0"),"⚠ Spitze > "&TEXT(Parameter!$B$36,"0")&" Plätze")', None, BOLD)
IM['S4'].comment = Comment('Meldebestand = Bestand, bei dem nachbestellt werden muss: Bedarf während der Lead time + Sicherheitsbestand (in Trade Units).', 'Claude')

# Umrechnungstabelle (Spiel)
IM['A13'] = 'Umrechnungstabelle (Spiel: Supplier-Info / Fallstudie)'
IM['A13'].font = Font(name=ARIAL, size=12, bold=True)
for j, t in enumerate(['Größe', 'Wert', 'Einheit', 'Quelle / Hinweis'], 1):
    c = IM.cell(row=13 + 0, column=j + 4, value=None)
for j, t in enumerate(['Größe', 'Wert', 'Einheit', 'Quelle / Hinweis'], 1):
    pass
conv = [(14, 'Content drum (liter)', 250, 'l je Drum', BLUE, 'Spiel: Supplier-Info'),
        (15, 'Content IBC (liter)', 1000, 'l je IBC', BLUE, 'Spiel: Supplier-Info'),
        (16, 'Content tank truck (liter)', '=Parameter!B9', 'l je Tankwagen', GREEN, 'Spiel: Supplier-Info (Modellannahme B9)'),
        (17, 'Pallets per FTL', '=Parameter!B8', 'Paletten bzw. IBC je LKW', GREEN, 'Spiel: Supplier-Info; 1 IBC belegt 1 Palettenplatz'),
        (18, 'Packs (1 liter) je Palette', f'={DS}D5', 'Stk je Palette', GREEN, 'Fallstudie (gefaltete Packs)'),
        (19, 'PET-Flaschen je Palette', f'={DS}D6', 'Stk je Palette', GREEN, 'Fallstudie'),
        (20, 'Tankwagen im RM-Lager', 0, 'Palettenplätze', BLUE, 'Tank geht ins Tank Yard (eigene Kosten), nicht ins RM-Lager')]
for r, lab, v, unit, font, src_txt in conv:
    put(IM, f'A{r}', lab, None, BOLD)
    put(IM, f'B{r}', v, '#,##0', font)
    put(IM, f'C{r}', unit, None, F(color='595959'))
    put(IM, f'D{r}', src_txt, None, F(italic=True, color='595959'))
    IM.merge_cells(f'D{r}:G{r}')

# Kosten der Lot-/SS-Entscheidung
K0 = 23
IM[f'A{K0}'] = 'Kosten der Lot- und Safety-stock-Entscheidung je Runde'
IM[f'A{K0}'].font = Font(name=ARIAL, size=12, bold=True)
kh = ['Komponente', 'Lieferungen R1 [Anzahl]', 'Lieferungen R2 [Anzahl] = K', 'Kosten je Lieferung [€] = Transport fix + 60 € Admin',
      'Bestell- + Kapitalkosten R1-Lots [€/Runde]', 'Bestell- + Kapitalkosten R2-Lots [€/Runde]', 'Ersparnis [€/Runde] = E − F',
      '1 Woche Safety stock kostet [€/Runde]', 'Safety stock R1 → R2 [Wo]']
kh = [RL(t) for t in kh]
for j, t in enumerate(kh, 1):
    c = IM.cell(row=K0 + 1, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
    c.alignment = Alignment(wrap_text=True, vertical='center')
IM.row_dimensions[K0 + 1].height = 54
for i in range(5):
    s_, r = FIRST + i, K0 + 2 + i
    put(IM, f'A{r}', f'={DS}A{s_}', None, BOLD)
    put(IM, f'B{r}', f'={LT}AA{s_}', '0.0', GREEN)
    put(IM, f'C{r}', f'=K{s_}', '0.0')
    put(IM, f'D{r}', f'={LT}N{s_}', EUR, GREEN)
    put(IM, f'E{r}', f'={LT}AB{s_}', EUR, GREEN)
    put(IM, f'F{r}', f'={LT}AC{s_}', EUR, GREEN)
    put(IM, f'G{r}', f'=E{r}-F{r}', EUR, BOLD)
    put(IM, f'H{r}', f'={BE}D{s_}', EUR, GREEN)
    put(IM, f'I{r}', f'=TEXT({BE}B{s_},"0.0")&" → "&TEXT(N{s_},"0.0")')
put(IM, f'A{K0 + 7}', 'Summe', None, BOLD)
for col in 'EFG':
    put(IM, f'{col}{K0 + 7}', f'=SUM({col}{K0 + 2}:{col}{K0 + 6})', EUR, BOLD)

# Herleitung der Lot-Empfehlung mit sichtbarer EOQ-Rechnung
D0_ = 33
IM[f'A{D0_}'] = 'Herleitung der Lot-Empfehlung: ① kostenoptimales Lot (EOQ) → ② Platzgrenze Operations → ③ Rundung auf volle LKW/IBC'
IM[f'A{D0_}'].font = Font(name=ARIAL, size=12, bold=True)
dh = ['Komponente', 'Wochenbedarf [TU/Wo] = G', 'Trade unit · Rundung', 'Bedarf je Runde [Stk bzw. l] = F × 26',
      'Kosten je Lieferung [€] = Transport fix + 60 € Admin', 'Kapitalkosten je Stk bzw. l und Runde [€] = Preis × (7,5 % Zins + ROI)',
      '① EOQ [TU] = √(2 × D × E ÷ F) ÷ Inhalt je TU', '① EOQ [Wo] = G ÷ B', '② Lot mit Platzgrenze [TU] (Strategie λ, Zeile 42)',
      '③ EMPFEHLUNG [Wo] = günstigste zulässige Option (Lot-Optionen ab Zeile 46)', 'Lot im Modell [Wo] (Tab Supply Chain)', 'Lot im Modell [TU] = ⌈K × B⌉', 'LKW je Lieferung = L ÷ 30',
      'Lieferungen je Runde = D ÷ (L × Inhalt)', 'Bestellkosten [€/Runde] = N × E', 'Kapitalkosten [€/Runde] = L × Inhalt ÷ 2 × F',
      'Ø-Plätze = SS + L ÷ 2', 'Spitze-Plätze = SS + L']
for j, t in enumerate(dh, 1):
    c = IM.cell(row=D0_ + 1, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
    c.alignment = Alignment(wrap_text=True, vertical='center')
IM.row_dimensions[D0_ + 1].height = 92
for i in range(5):
    s_, r = FIRST + i, D0_ + 2 + i
    tn = TUN[s_]
    sug = f'IF({SS_}{L(9 + i)}{SENS_PLAN}="",{SS_}{L(2 + i)}{SENS_SRL},{SS_}{L(9 + i)}{SENS_PLAN})'
    put(IM, f'A{r}', f'={DS}A{s_}', None, BOLD)
    put(IM, f'B{r}', f'=G{s_}', f'#,##0.0 "{tn}"')
    put(IM, f'C{r}', f'=IF(C{s_}="IBC","IBC: ganze IBC",IF(C{s_}="Pallet","Palette: volle LKW à "&TEXT($B$17,"0"),C{s_}))')
    put(IM, f'D{r}', f'=F{s_}*Parameter!$B$4', f'#,##0 "{UNIT[s_]}"')
    put(IM, f'E{r}', f'={LT}N{s_}', EUR, GREEN)
    put(IM, f'F{r}', f'={LT}P{s_}+{LT}Q{s_}', EUR4, GREEN)
    put(IM, f'G{r}', f'=SQRT(2*D{r}*E{r}/F{r})/E{s_}', f'#,##0 "{tn}"')
    put(IM, f'H{r}', f'=G{r}/B{r}', '0.0 "Wo"')
    put(IM, f'I{r}', f'={sug}', f'#,##0 "{tn}"', GREEN)
    put(IM, f'J{r}', '=' + EMPF[('lot', s_)], '0.0 "Wo"', Font(name=ARIAL, size=11, bold=True), PatternFill('solid', fgColor='C6EFCE'))
    put(IM, f'K{r}', '=' + EFF[('lot', s_)], '0.0 "Wo"', Font(name=ARIAL, size=11, bold=True), PatternFill('solid', fgColor='DDEBF7'))
    put(IM, f'L{r}', f'=I{s_}', f'#,##0 "{tn}"')
    put(IM, f'M{r}', f'=M{s_}', '0.0 "LKW"')
    put(IM, f'N{r}', f'=K{s_}', '0.0')
    put(IM, f'O{r}', f'=N{r}*E{r}', EUR)
    put(IM, f'P{r}', f'=(L{r}+{LT}AI{s_}*B{r})*E{s_}/2*F{r}', EUR)
    put(IM, f'Q{r}', f'=P{s_}', '#,##0 "Pl."')
    put(IM, f'R{r}', f'=Q{s_}', '#,##0 "Pl."')
put(IM, f'A{D0_ + 7}', 'Summe', None, BOLD)
for col, fmt in [('O', EUR), ('P', EUR), ('Q', '#,##0 "Pl."'), ('R', '#,##0 "Pl."')]:
    put(IM, f'{col}{D0_ + 7}', f'=SUM({col}{D0_ + 2}:{col}{D0_ + 6})', fmt, BOLD)
lam_row = f'MATCH({SS_}D{SENS_PLAN},{SS_}$A${SENS_SR0}:$A${SENS_SRL},0)'
r1, r2, r3 = D0_ + 9, D0_ + 10, D0_ + 11
put(IM, f'A{r1}', '② Platzgrenze', None, BOLD)
put(IM, f'B{r1}', f'="Mit den EOQ-Lots bräuchte das Lager "&TEXT({SS_}I{SENS_SR0},"0")&" Plätze, die Lot-Planung rechnet mit "&TEXT(Parameter!$B$36,"0")&" (Parameter B36). Darum bekommt jeder Platz einen Schattenpreis λ (€ je Platz und Runde); '
                  f'gewählt wird der kleinste λ, bei dem alle Lots + Safety stocks hineinpassen: λ = "&TEXT({SS_}D{SENS_PLAN},"0")&" € → Bedarf "&TEXT(INDEX({SS_}$I${SENS_SR0}:$I${SENS_SRL},{lam_row}),"0")&" Plätze. Details: Ops Rechnung, Teil C."')
put(IM, f'A{r2}', '③ Rundung', None, BOLD)
put(IM, f'B{r2}', f'="Um das Lot mit Platzgrenze werden ±0,3 Wochen durchgerechnet (Lot-Optionen unten): Transport mit echter LKW-Abrechnung, Verwaltung, Kapital, Platzgrenze, max. Reichweite (Parameter B42). Die günstigste zulässige Option ist die Empfehlung. Pack: EOQ "&TEXT(G{D0_ + 2},"0")&" Pal. → 1 voller LKW = "&TEXT(I{D0_ + 2},"0")&" Pal. = "&TEXT(J{D0_ + 2},"0.0")&" Wo. Vitamin C: EOQ "&TEXT(H{D0_ + 6},"0")&" Wo, begrenzt auf die max. Reichweite → "&TEXT(I{D0_ + 6},"0")&" IBC."')
put(IM, f'A{r3}', 'Check Plätze', None, BOLD)
put(IM, f'B{r3}', f'="Ø "&TEXT(P10,"0")&" / Spitze "&TEXT(Q10,"0")&" Plätze → Bedarf (Ø + (Spitze − Ø) × 0,75) × 1,1 = "&TEXT(P11,"0")&" (Lot-Planung "&TEXT(Parameter!$B$36,"0")&"). RM-Plätze im Spiel: "&TEXT({EFF["rm"]},"0")&" – kostenoptimal gegen erwarteten Overflow (Ops Rechnung, Teil F)."')
for rr_ in (r1, r2, r3):
    IM.merge_cells(f'B{rr_}:R{rr_}')
    IM[f'B{rr_}'].alignment = WRAP
    IM.row_dimensions[rr_].height = 32

# Lot-Optionen: Kostenbeweis je Komponente (±0,3 Wochen um das Lot mit Platzgrenze)
IM[f'A{OPT_T}'] = 'Lot-Optionen: Warum genau diese Lot size kostenoptimal ist (je Komponente ±0,3 Wochen durchgerechnet, echte LKW-Abrechnung)'
IM[f'A{OPT_T}'].font = Font(name=ARIAL, size=12, bold=True)
oh = ['Komponente / Option', 'Option Lot [Wo]', 'Lot [TU] = ⌈B × Wochenbedarf⌉', 'Lot tatsächlich [Wo] = C ÷ Wochenbedarf', 'Lieferungen je Runde = Bedarf ÷ Lot',
      'LKW je Lieferung = C ÷ 30', 'Transport je Lieferung [€] = Sendung + volle LKW × FTL-Satz + Rest × Palettensatz (IBC: TU × Satz)',
      'Transport [€/Runde] = 1,1 × E × G', 'Verwaltung [€/Runde] = 60 € × E', 'Kapitalkosten [€/Runde] = C × Inhalt ÷ 2 × Kapitalkosten je Einheit',
      'SUMME [€/Runde] = H + I + J', 'Spitze-Plätze dieser Komponente = SS + C', 'RM-Bedarf gesamt [Plätze] (andere Komponenten wie Strategie λ)',
      'Zulässig? (Bedarf ≤ Lot-Planungskapazität Parameter B36, Lot ≤ max. Reichweite)', 'Vergleich zur günstigsten Option']
for j, t in enumerate(oh, 1):
    c = IM.cell(row=OPT_H, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
    c.alignment = Alignment(wrap_text=True, vertical='center')
IM.row_dimensions[OPT_H].height = 92
LAMR = f'MATCH({SS_}D{SENS_PLAN},{SS_}$A${SENS_SR0}:$A${SENS_SRL},0)'
for i in range(5):
    s_, m = FIRST + i, 5 + i
    b0 = OPT_B0 + 9 * i
    tn = TUN[s_]
    dr = D0_ + 2 + i                       # Zeile in der Herleitung (Spalte I = Lot mit Platzgrenze)
    put(IM, f'A{b0}', f'={DS}A{s_}', None, Font(name=ARIAL, size=11, bold=True), PatternFill('solid', fgColor='CDB8E6'))
    hdr = [('B', '="Sätze "&B' + str(m), None), ('C', '=' + pbest(s_, 'Kosten je Sendung (€)'), EUR), ('D', '=' + pbest(s_, 'Var. Transport je TU (€)'), EUR),
           ('E', '=' + pbest(s_, 'Transport je FTL/Tank (€)'), EUR), ('F', f'={LT}P{s_}+{LT}Q{s_}', EUR4), ('G', f'=I{dr}', f'#,##0 "{tn}"'),
           ('H', f'=MIN(ROUNDDOWN(G{b0}/G{m},1),Parameter!$B$42)', '0.0 "Wo"'), ('I', f'=INDEX({SS_}$G${SENS_SR0}:$G${SENS_SRL},{LAMR})', '#,##0'),
           ('J', f'=INDEX({SS_}$H${SENS_SR0}:$H${SENS_SRL},{LAMR})', '#,##0')]
    for col, v, fmt in hdr:
        put(IM, f'{col}{b0}', v, fmt, F(color='595959'), PatternFill('solid', fgColor='CDB8E6'))
    IM[f'K{b0}'] = '← Sendung / Satz je TU / FTL-Satz / Kapitalkosten je Einheit / Lot mit Platzgrenze / Mitte der Optionen / Ø- und Spitzenplätze gesamt bei Strategie λ'
    IM[f'K{b0}'].font = F(italic=True, color='595959')
    rows_ = list(range(b0 + 1, b0 + 8))
    for k, r in enumerate(rows_):
        put(IM, f'A{r}', f'Option {k + 1}', None, F(color='595959'))
        put(IM, f'B{r}', f'=MAX(0.1,H{b0}+{(k - 3) / 10})', '0.0 "Wo"', BOLD)
        put(IM, f'C{r}', f'=MAX(1,ROUNDUP(B{r}*G{m},0))', f'#,##0 "{tn}"')
        put(IM, f'D{r}', f'=C{r}/G{m}', '0.0 "Wo"')
        put(IM, f'E{r}', f'=F{m}*Parameter!$B$4*{LT}AJ{s_}/((C{r}+{LT}AI{s_}*G{m})*E{m})', '0.0')
        put(IM, f'F{r}', f'=C{r}/$B$17', '0.00 "LKW"')
        put(IM, f'G{r}', f'=C{b0}+IF(C{m}="Pallet",INT((C{r}+{LT}AI{s_}*G{m})/$B$17)*E{b0}+MIN(MOD((C{r}+{LT}AI{s_}*G{m}),$B$17)*D{b0},E{b0}),IF(C{m}="Tank",C{r}*E{b0},(C{r}+{LT}AI{s_}*G{m})*D{b0}))', EUR)
        put(IM, f'H{r}', f'=Parameter!$B$34*E{r}*G{r}', EUR)
        put(IM, f'I{r}', f'=Parameter!$B$7*E{r}', EUR)
        put(IM, f'J{r}', f'=(C{r}+{LT}AI{s_}*G{m})*E{m}/2*F{b0}', EUR)
        put(IM, f'K{r}', f'=H{r}+I{r}+J{r}', EUR, BOLD)
        put(IM, f'L{r}', f'=O{m}+(C{r}+{LT}AI{s_}*G{m})', '#,##0 "Pl."')
        avg = f'(I{b0}-O{m}-G{b0}/2+O{m}+(C{r}+{LT}AI{s_}*G{m})/2)'
        pk = f'(J{b0}-O{m}-G{b0}+L{r})'
        put(IM, f'M{r}', f'=ROUNDUP(({avg}+({pk}-{avg})*Parameter!B10)*(1+Parameter!B15)/10,0)*10', '#,##0 "Pl."')
        put(IM, f'N{r}', f'=IF(M{r}>Parameter!$B$36,"✗ Plätze",IF(D{r}>Parameter!$B$42,"✗ > max. Reichweite","✓"))', None, BOLD)
    first, last = rows_[0], rows_[-1]
    # Hilfsspalte Z (ausgeblendet): Auswahlwert
    for r in rows_:
        put(IM, f'Z{r}', f'=IF(N{r}="✓",K{r},1E+12)', EUR, F(color='A6A6A6'))
        put(IM, f'O{r}', f'=IF(Z{r}=MIN($Z${first}:$Z${last}),"★ günstigste zulässige",IF(N{r}="✓","+"&FIXED(K{r}-MIN($Z${first}:$Z${last}),0)&" €",N{r}))', None, BOLD)
    pr = b0 + 8
    put(IM, f'A{pr}', '→ EMPFEHLUNG', None, Font(name=ARIAL, size=11, bold=True), PatternFill('solid', fgColor='C6EFCE'))
    put(IM, f'B{pr}', f'=INDEX($B${first}:$B${last},MATCH(MIN($Z${first}:$Z${last}),$Z${first}:$Z${last},0))', '0.0 "Wo"',
        Font(name=ARIAL, size=11, bold=True), PatternFill('solid', fgColor='C6EFCE'))
    put(IM, f'C{pr}', f'=INDEX($C${first}:$C${last},MATCH(B{pr},$B${first}:$B${last},0))', f'#,##0 "{tn}"', BOLD)
    put(IM, f'K{pr}', f'=MIN($Z${first}:$Z${last})', EUR, BOLD)
    put(IM, f'O{pr}', f'="Lot im Modell "&TEXT({EFF[("lot", s_)]},"0.0")&" Wo: "&IF(ABS({EFF[("lot", s_)]}-B{pr})<0.001,"= Empfehlung","überschrieben")', None, F(italic=True))

# ---- Safety stock nach Vorlesung: SS = sf × √(σD² × L + D² × sL²) – hier in Wochenbedarf: SS[Wo] = sf × √(CV² × L[Wo] + sL[Wo]²)
_R3SUP = {5: 'Brit Pack', 6: 'Philyp Jones Plastics', 7: 'Miami Oranges', 8: 'Dalima Mango', 9: 'SYI'}
_use = {5: lambda n: '1 liter' in n, 6: lambda n: 'PET' in n, 7: lambda n: True, 8: lambda n: 'Mango' in n, 9: lambda n: 'C-power' in n}
IM[f'A{SS0}'] = 'Safety stock je Komponente – Formel aus der Vorlesung: SS = sf × σL = sf × √(σD² × L + D² × sL²), sf = NORM.S.INV(CSL)'
IM[f'A{SS0}'].font = Font(name=ARIAL, size=12, bold=True)
IM[f'A{SS0 + 1}'] = ('In Wochenbedarf geteilt durch D: SS [Wo] = sf × √(CV² × L + sL²). L = Lead time des Lieferanten (Wo). CV = σD ÷ D der Wochennachfrage: '
                     'Prognosefehler (MAPE) der Produkte × 1,25, über die Produkte mit dieser Komponente nach Wurzelgesetz aggregiert. '
                     'sL = Streuung der Lead time aus der Liefertreue: verspätete Lieferungen (Anteil 1 − Liefertreue) kommen im Schnitt Faktor × L zu spät → sL = Faktor × L × √(1 − Liefertreue²). '
                     'Bessere Liefertreue oder kürzere Lead time → kleineres sL → weniger Safety stock.')
IM[f'A{SS0 + 1}'].font = F(italic=True, color='595959')
IM[f'A{SS0 + 2}'] = 'Ziel-Servicegrad CSL (Annahmen B88) → Safety factor sf = NORM.S.INV(CSL)'
put(IM, f'H{SS0 + 2}', '=NORMSINV(Parameter!$B$44)', NUM2, BOLD)
_hl = ['Komponente', 'Lead time (Tage; Pack/PET + Intake time)', 'L (Wo)', f'Liefertreue (geliefert R{FIN_ROUND})', f'CV Wochennachfrage σD ÷ D (MAPE R{FIN_ROUND} × 1,25, Wurzelgesetz)',
       'sL (Wo) = Faktor × L × √(1 − Liefertreue²)', 'σL (Wo) = √(CV² × L + sL²)', 'sf = NORM.S.INV(CSL)', 'SS rechnerisch (Wo) = sf × σL', 'EMPFEHLUNG (auf 0,1 Wo aufgerundet; + Zuschlag bei Promotion, Annahmen B92)',
       'SS im Modell (Wo)', 'Servicegrad bei SS im Modell = NORM.S.DIST(SS ÷ σL)', 'Nachfrage-Anteil an σL²', 'Kosten je SS-Woche €/Runde', 'Check']
for j, t in enumerate(_hl, 1):
    c = IM.cell(row=SS0 + 4, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
    c.alignment = Alignment(wrap_text=True, vertical='center')
IM.row_dimensions[SS0 + 4].height = 72
for i, s_ in enumerate(range(FIRST, LAST + 1)):
    sr = SS0 + 5 + i
    _pp = [x for x in prod if _use[s_](x['Product'])]
    _cv = '+'.join(f"({x['Demand per week (units)']:.0f}*{x['Forecast error (MAPE)']:.4f})^2" for x in _pp)
    _sw = sum(x['Demand per week (units)'] for x in _pp)
    put(IM, f'A{sr}', COMPN[i], None, BOLD)
    _rn = lvr(s_, 'Lieferant')
    _sf = EFF[('sup', s_)].replace('$G$', '$F$')
    _nm = f'IF({_sf}="","{_R3SUP[s_]}",{_sf})'   # geplanter R3-Lieferant (ohne Rückkopplung über die TCO-Bestwahl)
    _px = lambda lab: f'INDEX({LV}B{lvr(s_, lab)}:H{lvr(s_, lab)},MATCH({_nm},{LV}B{_rn}:H{_rn},0))'
    put(IM, f'B{sr}', '=' + _px('Lead time (Tage)') + (f'+IF(ISNUMBER({EFF["intake"]}),{EFF["intake"]},0)' if s_ in (5, 6) else ''), NUM, GREEN,
        None, 'Verpackung: Lead time + Intake time (Tab Operations).' if s_ in (5, 6) else None)
    put(IM, f'C{sr}', f'=B{sr}/7', NUM2)
    put(IM, f'D{sr}', '=' + _px('Effektive Liefertreue'), PCT, GREEN)
    put(IM, f'E{sr}', f'=Parameter!$B$46*SQRT({_cv})/{_sw:.0f}', NUM2, None, None,
        f'Produkte: ' + ', '.join(x['Product'] for x in _pp) + f'. Je Produkt Wochennachfrage × MAPE (Export Product R{FIN_ROUND}), Wurzelgesetz.')
    put(IM, f'F{sr}', f'=Parameter!$B$45*C{sr}*SQRT(1-D{sr}^2)', NUM2)
    put(IM, f'G{sr}', f'=SQRT(E{sr}^2*C{sr}+F{sr}^2)', NUM2)
    put(IM, f'H{sr}', f'=$H${SS0 + 2}', NUM2)
    put(IM, f'I{sr}', f'=H{sr}*G{sr}', NUM2, BOLD)
    put(IM, f'J{sr}', f"=ROUNDUP(I{sr}*(1+Parameter!$B$48*'Sales Rechnung'!$D${SFC_CT}),1)", NUM1, Font(name=ARIAL, size=11, bold=True), PatternFill('solid', fgColor='C6EFCE'))
    put(IM, f'K{sr}', '=' + EFF[('ss', s_)], NUM1, GREEN)
    put(IM, f'L{sr}', f'=NORMSDIST(K{sr}/G{sr})', PCT2)
    put(IM, f'M{sr}', f'=E{sr}^2*C{sr}/G{sr}^2', PCT)
    put(IM, f'N{sr}', f'={BEQ}D{s_}', EUR, GREEN)
    put(IM, f'O{sr}', f'=IF(ABS(K{sr}-J{sr})<0.01,"✓ = Formel","⚠ abweichend von der Formel ("&TEXT(J{sr},"0.0")&" Wo)")', None, BOLD)

# ---- Alternative Pack-Lieferant Brit Pack (gleiche Vorlesungsformel) und Wechselgrenze
_ra = SS0 + 11
_LVQ2 = "'Lieferantenvergleich'!"
put(IM, f'A{_ra}', 'Alternative: Pack mit Mono', None, BOLD)
put(IM, f'B{_ra}', f'={_LVQ2}C{lvr(5, "Lead time (Tage)")}+IF(ISNUMBER({EFF["intake"]}),{EFF["intake"]},0)', NUM, GREEN)
put(IM, f'C{_ra}', f'=B{_ra}/7', NUM2)
put(IM, f'D{_ra}', f'={_LVQ2}C{lvr(5, "Effektive Liefertreue")}', PCT, GREEN)
put(IM, f'E{_ra}', f'=E{SS0 + 5}', NUM2)
put(IM, f'F{_ra}', f'=Parameter!$B$45*C{_ra}*SQRT(1-D{_ra}^2)', NUM2)
put(IM, f'G{_ra}', f'=SQRT(E{_ra}^2*C{_ra}+F{_ra}^2)', NUM2)
put(IM, f'H{_ra}', f'=$H${SS0 + 2}', NUM2)
put(IM, f'I{_ra}', f'=H{_ra}*G{_ra}', NUM2, BOLD)
put(IM, f'J{_ra}', f"=ROUNDUP(I{_ra}*(1+Parameter!$B$48*'Sales Rechnung'!$D${SFC_CT}),1)", NUM1)
put(IM, f'K{_ra}', f'=(J{SS0 + 5}-J{_ra})*N{SS0 + 5}', EUR, BOLD, None, 'Safety-stock-Effekt je Runde mit Mono (längere Lead time, negativ = teurer) = Δ Wochen × Kosten je SS-Woche.')
_bpx2 = f'({_LVQ2}C{lvr(5, "Contract index")}+({_LVQ2}B{lvr(5, "TCO je Runde")}-{_LVQ2}C{lvr(5, "TCO je Runde")}+K{_ra})/{_LVQ2}C{lvr(5, "Einkauf je Runde")}*{_LVQ2}C{lvr(5, "Contract index")})'
put(IM, f'L{_ra}', '=' + _bpx2, '0.0000', Font(name=ARIAL, size=11, bold=True), PatternFill('solid', fgColor='C6EFCE'),
    'Höchster CI für Mono (95 % · 4 hours · 8 Wo), bei dem die TCO inkl. Safety-stock-Unterschied nicht über Brit Pack liegt.')
put(IM, f'M{_ra}', '← höchster CI, bei dem Mono nicht teurer wäre als Brit Pack', None, F(italic=True))

# ---- Fertigware: Produktionsintervall (Production interval tool) und FG-Safety-stock
_pr = {x['Product']: x for x in prod}
IM[f'A{FGP0}'] = 'Fertigware je Produkt: Produktionsintervall (kostenoptimal, an das Production interval tool kalibriert) und Safety stock'
IM[f'A{FGP0}'].font = Font(name=ARIAL, size=12, bold=True)
IM[f'A{FGP0 + 1}'] = ('Tool-Logik: Kosten/Jahr = Läufe × (Rüst- + Anlaufkosten je Lauf S) + Zyklusbestand × Bestandskosten h. Läufe/Jahr = 260 Arbeitstage ÷ Intervall, Zyklusbestand = Nachfrage/Wo × Intervall ÷ 5 ÷ 2. '
                      'S und h aus dem Tool-Screenshot R3 (Ist-Intervalle). Kostenoptimum je Produkt: Intervall = 5 × √(2 × S × 52 ÷ (h × Nachfrage/Wo)) Tage, höchstens so lang, dass SS + Intervall ≤ max. interne Lagerdauer − Reserve.')
IM[f'A{FGP0 + 1}'].font = F(italic=True, color='595959')
_tl = [('A', 'Production interval tool R3 (Swiss Fill 2): Stock / Start-up loss / Changeover €/Jahr, Rüstzeit h/Wo (5,4 + 3,1)'), ]
IM[f'A{FGP0 + 2}'] = 'Production interval tool R4 (Swiss Fill 2, Ist-Intervalle): Stock costs | Start up loss | Changeover costs (€/Jahr) | Rüstzeit h/Wo'
for col, v, fmt in (('B', 48707, EUR), ('C', 20393, EUR), ('D', 46446, EUR), ('E', 9.2, NUM1)):
    put(IM, f'{col}{FGP0 + 2}', v, fmt, BLUE, YELLOW, 'Screenshot Production interval tool mit den R4-Intervallen 8/10/11/6/8/10. Nach Änderung im Tool hier die neuen Werte zur Kontrolle vergleichen.')
_cal = [('A', 'S je Lauf (€)', 'B', f'=(C{FGP0 + 2}+D{FGP0 + 2})/E{FGP_TOT}', EUR),
        ('C', 'h (€/Stk/Jahr)', 'D', f'=B{FGP0 + 2}/F{FGP_TOT}', '0.0000'),
        ('E', 'Rüst-h je Lauf', 'F', f'=E{FGP0 + 2}/(E{FGP_TOT}/52)', NUM2),
        ('G', 'Liter je Palette FG', 'H', round(sum(x['Demand per week (units)'] * (1.0 if '1 liter' in x['Product'] else 0.3) for x in prod) / FGW['Pallets/Tanks per week'], 1), NUM),
        ('I', 'Reserve Haltbarkeit (Wo)', 'J', 1.0, NUM1),
        ('K', 'Max. interne Lagerdauer (Wo, Sales)', 'L', "=MIN('Sales Rechnung'!D6:D8)", NUM1)]
for lc, lab, vc, v, fmt in _cal:
    IM[f'{lc}{FGP0 + 3}'] = lab
    IM[f'{lc}{FGP0 + 3}'].font = BOLD
    put(IM, f'{vc}{FGP0 + 3}', v, fmt, BLUE if not str(v).startswith('=') else None, YELLOW if not str(v).startswith('=') else None)
_c2 = FGP0 + 4
_FR, _LR = FGP0 + 6, FGP0 + 11
IM[f'A{_c2}'] = 'Kosten je Lauf: Anlaufverlust gemessen (Export Product), Changeover einheitlich je Lauf (Tool) – siehe Kalibrierung R5'
IM[f'A{_c2}'].font = BOLD
for lc, lab, vc, v, fmt in (('F', 'Lagerkosten je € Zyklusbestand/Jahr', 'G', f'=$B${FGP0 + 2}/SUMPRODUCT($F${_FR}:$F${_LR},$P${_FR}:$P${_LR})', '0.000'),
                            ('H', 'Changeover je Lauf (€, Tool)', 'I', f'=$D${FGP0 + 2}/$E${FGP_TOT}', EUR),
                            ('J', f'Rüst-h je Lauf (Ist R{FIN_ROUND})', 'K', f'={BL[FIN_ROUND]["Changeover time per week (hours)"]:.4f}*52/$E${FGP_TOT}', NUM2),
                            ('L', f'Anlaufverlust Ist R{FIN_ROUND} (€/Jahr)', 'M', f'=2*{BL[FIN_ROUND]["Start up productivity loss (value)"]:.2f}', EUR)):
    IM[f'{lc}{_c2}'] = lab
    IM[f'{lc}{_c2}'].font = BOLD
    put(IM, f'{vc}{_c2}', v, fmt, BOLD)
_hf = ['Produkt', f'Nachfrage Stk/Wo (R{FIN_ROUND})', f'Intervall Ist R{FIN_ROUND} (Tage)', f'FG-SS Ist R{FIN_ROUND} (Wo)', 'Läufe/Jahr Ist', 'Zyklusbestand Ist (Stk)',
       'Kostenoptimales Intervall (Tage)', 'FG-SS EMPFEHLUNG (Wo)', 'Max. Intervall wegen Haltbarkeit (Tage)', 'Intervall EMPFEHLUNG (Tage)', 'Läufe/Jahr neu', 'Zyklusbestand neu (Stk)',
       'Tool-Kosten/Jahr Ist', 'Tool-Kosten/Jahr neu', 'Δ FG-Bestand (Stk) = SS neu × Forecast − SS Ist × Nachfrage + Δ Zyklusbestand', f'Stückwert € (R{FIN_ROUND})', f'Service R{FIN_ROUND} (order lines)',
       f'Forecast R{PLAN_ROUND} Stk/Wo (Sales Rechnung)', 'FG-SS Basis ohne Promotion (Eingabe)', 'Liter je Stk',
       'Intervall EINGABE (Spiel, Tage) – leer = Empfehlung', f'Anlaufverlust je Lauf (€, Export R{FIN_ROUND})', f'Läufe je Runde Ist R{FIN_ROUND} (Export)', 'Rüst- + Anlaufkosten je Lauf (€, kalibriert)', 'Rüst-h je Lauf (kalibriert)',
       '(frei)', 'Intervall-VORSCHLAG kalibriert (im Tool testen)', 'Tool-Kosten/Jahr Vorschlag']
for j, t in enumerate(_hf, 1):
    c = IM.cell(row=FGP0 + 5, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
    c.alignment = Alignment(wrap_text=True, vertical='center')
IM.row_dimensions[FGP0 + 5].height = 72
for k, pn in enumerate(FG_ORDER):
    r = FGP0 + 6 + k
    x = _pr[pn]
    put(IM, f'A{r}', pn, None, BOLD)
    put(IM, f'B{r}', round(x['Demand per week (units)'], 0), NUM, BLUE)
    put(IM, f'C{r}', FG_IST[pn][0], NUM, BLUE, None, 'Spiel R3 (Stock management finished goods).')
    put(IM, f'D{r}', FG_IST[pn][1], NUM1, BLUE)
    put(IM, f'E{r}', f'=260/C{r}', NUM1)
    put(IM, f'F{r}', f'=B{r}*C{r}/10', NUM)
    put(IM, f'R{r}', f"='Sales Rechnung'!E{SFC_P + k}", NUM, GREEN)
    put(IM, f'T{r}', f"='Sales Rechnung'!L{SFC_P + k}", NUM1, GREEN)
    put(IM, f'U{r}', FG_INT_TEAM.get(pn), NUM, BLUE, YELLOW, 'Eingabe: Intervall, das ins Spiel geht (Tage). Leer = Modell-Empfehlung (Spalte J).')
    put(IM, f'V{r}', round(x['Start up productivity loss (value)'] / x['Production batches previous round'], 2), NUM1, BLUE, None, 'Start up productivity loss ÷ Production batches (R2–R4 je Produkt stabil).')
    put(IM, f'W{r}', round(x['Production batches previous round'], 1), NUM1, BLUE)
    put(IM, f'X{r}', f'=V{r}+$I${FGP0 + 4}', EUR)
    put(IM, f'Y{r}', f'=$K${FGP0 + 4}', NUM2)
    put(IM, f'G{r}', f'=SQRT(2600*X{r}/($G${FGP0 + 4}*P{r}*R{r}))', NUM1)
    put(IM, f'AA{r}', f'=MAX(1,MIN(25,ROUND(G{r},0),ROUNDDOWN(I{r},0)))', NUM, BOLD)
    put(IM, f'AB{r}', f'=260/AA{r}*X{r}+R{r}*AA{r}/10*P{r}*$G${FGP0 + 4}', EUR)
    put(IM, f'S{r}', FG_SS_EMP_D[pn], NUM2, BLUE, YELLOW, 'Basis ohne Promotion: R2-Niveau 2,0 Wo (Service 95,9–98,4 %); C-power PET 2,25 (schwächster Service). R3 mit 1,5 Wo bei 3 Produkten → Service −0,6 bis −1,6 Pkt.')
    put(IM, f'H{r}', f"=ROUND(S{r}*(1+Parameter!$B$48*'Sales Rechnung'!$D${SFC_CT})/0.05,0)*0.05", NUM2, BOLD)
    put(IM, f'I{r}', f'=MAX(1,($L${FGP0 + 3}-$J${FGP0 + 3}-H{r})*5)', NUM1)
    put(IM, f'J{r}', f'=IF(U{r}<>"",U{r},MAX(1,MIN(25,ROUND(G{r},0),ROUNDDOWN(I{r},0))))', NUM, Font(name=ARIAL, size=11, bold=True), PatternFill('solid', fgColor='C6EFCE'))
    put(IM, f'K{r}', f'=260/J{r}', NUM1)
    put(IM, f'L{r}', f'=R{r}*J{r}/10', NUM)
    put(IM, f'M{r}', f'=E{r}*X{r}+F{r}*P{r}*$G${FGP0 + 4}', EUR)
    put(IM, f'N{r}', f'=K{r}*X{r}+L{r}*P{r}*$G${FGP0 + 4}', EUR)
    put(IM, f'O{r}', f'=H{r}*R{r}-D{r}*B{r}+L{r}-F{r}', NUM)
    put(IM, f'P{r}', round(x['Stock value'] / max(1, x['Stock (weeks)'] * x['Demand per week (units)']), 4), '0.0000', BLUE, None, 'Stock value ÷ (Stock weeks × Nachfrage/Wo), Export Product.')
    put(IM, f'Q{r}', x['Service level (order lines)'], PCT, BLUE)
_t = FGP_TOT
put(IM, f'A{_t}', 'Summe', None, BOLD)
for col in ['E', 'F', 'K', 'L', 'M', 'N', 'O', 'W', 'AB']:
    put(IM, f'{col}{_t}', f'=SUM({col}{FGP0 + 6}:{col}{FGP0 + 11})', NUM if col not in ('M', 'N', 'AB') else EUR, BOLD)
put(IM, f'B{_t}', 'Δ FG-Paletten:', None, BOLD)
put(IM, f'C{_t}', f'=SUMPRODUCT(O{FGP0 + 6}:O{FGP0 + 11},T{FGP0 + 6}:T{FGP0 + 11})/H{FGP0 + 3}', NUM, Font(name=ARIAL, size=11, bold=True), PatternFill('solid', fgColor='C6EFCE'))
put(IM, f'P{_t}', f'=SUMPRODUCT(O{FGP0 + 6}:O{FGP0 + 11},P{FGP0 + 6}:P{FGP0 + 11})', EUR, BOLD, None, 'Δ FG-Bestandswert → Investment Stock und Zinsen Fertigwarenbestand (P&L).')
IM[f'A{_t + 1}'] = 'Rüstzeit h/Wo (Ist → neu)'
put(IM, f'E{_t + 1}', f'=SUMPRODUCT(E{FGP0 + 6}:E{FGP0 + 11},Y{FGP0 + 6}:Y{FGP0 + 11})/52', NUM1)
put(IM, f'K{_t + 1}', f'=SUMPRODUCT(K{FGP0 + 6}:K{FGP0 + 11},Y{FGP0 + 6}:Y{FGP0 + 11})/52', NUM1)
put(IM, f'N{_t + 1}', f'="Anlaufverlust Modell "&TEXT(SUMPRODUCT(E{FGP0 + 6}:E{FGP0 + 11},V{FGP0 + 6}:V{FGP0 + 11}),"#,##0")&" vs. Ist "&TEXT(M{FGP0 + 4},"#,##0")&" € (Tool: "&TEXT(C{FGP0 + 2},"#,##0")&")"', None, F(italic=True))
put(IM, f'AB{_t + 1}', f'=IF(AB{_t}<N{_t}-500,"Vorschlag (Spalte AA) spart "&TEXT(N{_t}-AB{_t},"#,##0")&" €/Jahr ggü. Eingabe – im Tool testen","Eingabe-Intervalle ≈ optimal")', None, BOLD)
put(IM, f'M{_t + 1}', f'="Modell − Tool "&TEXT(M{_t}-SUM(B{FGP0 + 2}:D{FGP0 + 2}),"#,##0")&" €/Jahr"', None, F(italic=True))
IM.column_dimensions['Z'].hidden = True
IM.freeze_panes = 'B5'

# ---------------------------------------------------------------- Audit & Annahmen
AU = wb.create_sheet('Audit & Annahmen')
AU['A1'] = 'Audit: automatische Checks und Register aller Annahmen'
AU['A1'].font = TITLE
AU['A3'] = 'A) Automatische Checks'
AU['A3'].font = BOLD
for j, t in enumerate(['Check', 'Ist', 'Soll / Grenze', 'Status'], 1):
    c = AU.cell(row=4, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
NG = 'Negotiate!'
LOTEQ = ','.join(f'ABS({EFF[("lot", k)]}-{LOT_IST[k - 5]})<0.001' for k in range(5, 10))
_p0 = comp[('PET', PREV)]   # PET: Lieferant und CI unverändert
_mat0 = (_p0['Purchase value previous round'] - _p0['Transport costs previous round']) / _p0['Amount purchased previous round (piece or liters)']
checks = [
    (f'ROI R{FIN_ROUND} aus FinanceReport nachgerechnet', f'={QL}B34', FINR['ROI'], '=IF(ABS(B5-C5)<0.0005,"✓","✗")', PCT2),
    (f'Einkaufswert R{FIN_ROUND} (Export) = FinanceReport', f'=SUM({DS}N5:N9)', FINR['Gross margin - Cost of goods sold - Purchase value'], '=IF(ABS(B6-C6)<1,"✓","✗")', EUR),
    (f'Zinssatz = Interest ÷ Payment terms (R{FIN_ROUND})', f"={FINR['Operating profit - Indirect cost - Interest']}/{FINR['Investment - Investment - Payment terms']}", '=Parameter!B5', '=IF(ABS(B7-C7)<0.0005,"✓","✗")', PCT2),
    (f'Overtime-Satz = Flex manpower ÷ (Overtime h × 26) (R{FIN_ROUND})', f"={FINR['Gross margin - Cost of goods sold - Production costs - Flexible manpower']}/({BL[FIN_ROUND]['Overtime per week (hours)']}*26)", '=Parameter!B18', '=IF(ABS(B8-C8)<1,"✓","✗")', EUR),
    ('RM-Plätze = Empfehlung (Tab Operations)', '=' + EMPF['rm'], '=' + EFF['rm'], '=IF(B9=C9,"✓","✗")', NUM),
    ('Kein Lieferant mit Vorauszahlung', f'=COUNTIF({QL}Q45:Q49,"⚠ Vorauszahlung*")', 0, '=IF(B10=C10,"✓","✗")', NUM),
    ('Kein Paket über seiner Grenze', f'=COUNTIF({NG}H:H,"Paket zu teuer ✗")', 0, '=IF(B11=C11,"✓","✗")', NUM),
    ('Keine Leitplanke in einem Paket (x)', f'=SUMPRODUCT(({NG}K6:K200="x")*(LEFT({NG}H6:H200,4)="Leit"))', 0, '=IF(B12=C12,"✓","✗")', NUM),
    ('Lot + SS ≤ Haltbarkeit (schlechtester Fall, Wochen Reserve)', '=MIN(' + ','.join(f'{EFF[("shelf", k)]}-{LT}X{k}-{EFF[("ss", k)]}' for k in (7, 8, 9)) + ')', 0, '=IF(B13>=C13,"✓","✗")', NUM1),
    (f'Transport-Kalibrierung: Modell-Faktor vs. Ist R{FIN_ROUND}', f"=SUM({DS}L5:L9)/(SUM('SCM Rechnung'!AA5:AA9)/Parameter!B34*1)*IF(AND({LOTEQ}),1,0)", '=Parameter!B34', '=IF(B14=0,"– (nur prüfbar mit den Ist-Lots)",IF(ABS(B14-C14)<0.02,"✓","✗"))', NUM2),
    (f'Transport im Preis: Materialpreis PET R{PREV} = R{FIN_ROUND} (gleicher Vertrag)', f'={DS}W6', f'={_mat0}', '=IF(ABS(B15-C15)<0.0002,"✓","✗")', EUR4),
    (f'P&L-Spalte R{FIN_ROUND} = FinanceReport', f'={QL}B26', FINR['Operating profit'], '=IF(ABS(B16-C16)<1,"✓","✗")', EUR),
]
for k, (lab, ist, soll, st, fmt) in enumerate(checks):
    r = 5 + k
    put(AU, f'A{r}', lab, None, F())
    put(AU, f'B{r}', ist, fmt)
    put(AU, f'C{r}', soll, fmt, BLUE if not str(soll).startswith('=') else GREEN)
    put(AU, f'D{r}', st, None, BOLD)
r = 5 + len(checks)
put(AU, f'A{r}', 'Gesamtstatus', None, BOLD)
AU_STATUS = r
put(AU, f'D{r}', f'=IF(COUNTIF(D5:D{r - 1},"✗")=0,"✓ alle Checks ok",COUNTIF(D5:D{r - 1},"✗")&" Check(s) ✗")', None, BOLD, PatternFill('solid', fgColor='C6EFCE'))
AU.column_dimensions['A'].width = 52
AU.column_dimensions['B'].width = 16
AU.column_dimensions['C'].width = 16
AU.column_dimensions['D'].width = 26

A0 = r + 3
AU[f'A{A0}'] = 'B) Register der Annahmen (alles, was nicht gemessen ist – mit Wirkung und Prüfidee)'
AU[f'A{A0}'].font = BOLD
for j, t in enumerate(['Annahme', 'Wert', 'Typ', 'Wirkt auf', 'Wie prüfen / wann ändern'], 1):
    c = AU.cell(row=A0 + 1, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
AU.column_dimensions['E'].width = 90
reg = [
    ('Rejection-Faktoren Quality (High/Middle/Poor)', '=TEXT(Parameter!B23,"0.0")&" / "&TEXT(Parameter!B24,"0.0")&" / "&TEXT(Parameter!B25,"0.0")', 'Annahme', 'Lieferantenvergleich, Negotiate (Quality)', 'R2: Philyp (High, zertifiziert) 2,8 % vs. Trio R1 5,5 % → Faktor ≈ 0,51 (Modell 0,6) – passt.'),
    ('Rejection-Faktor zertifiziert', '=Parameter!B26', 'Annahme (Teambericht)', 'Lieferantenvergleich', 'R2 bestätigt (siehe Zeile darüber).'),
    ('Vermiedene Breakdown-h je Qualitätsstufe', '=Parameter!B28', 'Annahme', 'Negotiate Quality (größter Hebel bei Philyp)', 'R2: Breakdowns 9,3 → 3,1 h/Wo (Training + Philyp High + Inspection, nicht trennbar) – 1 h je Stufe bleibt konservativ.'),
    ('Risikofaktor je ungedeckter Woche', '=Parameter!B27', 'Annahme', 'TCO im Lieferantenvergleich, Liefertreue-Hebel', 'Spanne 25–65 %. Bei 65 % bleiben die Bestwahlen gleich (Orange vorbelegt mit Miami).'),
    ('Liefertreue-Lücke (alle Kandidaten)', '=Parameter!B17', 'Abgeleitet (Mono/Philyp R2)', 'Effektive Liefertreue', 'R2: Philyp trotz Zertifikat 2,1 Pkt unter Zusage → gilt jetzt für alle. Jede Runde nachhalten (Tab Forecast vs Ist).'),
    ('Abschlag bei Free capacity < 10 %', '=Parameter!B29', 'Abgeleitet (NO8DO R1/R2)', 'Effektive Liefertreue', 'R2: NO8DO 86 % → 72,6 % geliefert → von 4 auf 8 Pkt angehoben.'),
    ('Kalibrierfaktor Transport', '=Parameter!B34', 'Abgeleitet (R1 und R2: Ist ÷ Formel)', 'Transport je Runde', 'R2 bestätigt für alle 5 Lieferanten (1,10–1,11).'),
    ('Tank-Yard-Kostenfunktion (fix + je Tank)', '=TEXT(Parameter!B31,"#,##0")&" + "&TEXT(Parameter!B30,"#,##0")&" × Tanks"', 'Abgeleitet (2 Punkte)', 'Orange Tank vs. IBC', 'Nur relevant, falls Tank wieder ins Spiel kommt.'),
    ('Puffer-Heuristik', '="1 + LT × (1 − Liefertreue) + ½ Fenster"', 'Annahme', 'Puffer-Kosten, Lieferfenster-Hebel', 'Grobe Faustregel; Unterschiede zwischen Lieferanten zählen, nicht der absolute Wert.'),
    ('Wechselhürde Lieferantenwechsel', '=Parameter!B33', 'Teamentscheidung', 'Bestwahl im Lieferantenvergleich', 'Höher setzen = konservativer (weniger Wechsel).'),
    ('Wirkungsgrad Liefertreue-Zusage; Senken gesperrt', '=Parameter!B37', 'Abgeleitet (R2)', 'Negotiate (Liefertreue-Hebel), Leitplanke „nie senken“', 'R2 widerlegt „wirkt nur bis Ist + 2 Pkt“: NO8DO 92 → 86 % drückte geliefert 84 → 72,6 %. Nach R3: Erhöhungen messen.'),
    ('RM-Plätze fix (Teamentscheidung)', '=IF(Parameter!B35=0,"fix","angepasst")', 'Teamentscheidung', 'Lots, SS, Tank', 'Auf 1 setzen, wenn Ops Plätze abbaut.'),
    ('RM-Overflow-Risikogrenze', '=Parameter!B43', 'Teamentscheidung', 'RM-Plätze (Ops Rechnung F)', 'R3: kein Overflow riskieren (900 Plätze). Nach R3 mit dem Ist-Ø prüfen, ob weniger Plätze reichen.'),
    ('Lot-Planungskapazität RM', '=Parameter!B36', 'Supply Chain', 'Lot-Vorschläge (Sensitivität Lager)', 'R3 fest 900 (Lots stehen); RM-Plätze selbst: Ops Rechnung Teil F.'),
    ('Overflow-Kosten RM je Palette', '=Parameter!B39', 'Abgeleitet (R1, R2)', 'P&L Forecast Overflow RM', 'R2: 13.973 € ÷ 35,8 Paletten = 390 € – bestätigt.'),
    ('Haltbarkeit Säfte/Vitamin 52 Wochen', '=' + EFF[('shelf', 7)], 'Annahme', 'Tank-K.o., Lot-Check', 'Im Spiel bei der Komponente nachsehen (Blatt Supply Chain).'),
    ('Vereinbarte Rest-Haltbarkeit 75 %', '=' + EFF[('shelfc', 0)], 'Annahme (Präsentation)', 'Haltbarkeits-Check FG', 'Sales trägt die echten Werte je Kunde ein (Blatt Sales).'),
    ('Orange-Kandidaten Konditionen (außer Medina/Jugo)', '="wie Miami"', 'Annahme', 'Lieferantenvergleich Orange', 'Nur relevant, falls Miami ersetzt werden soll.'),
    ('Contract index', '="Spiel-Algorithmus"', 'Nicht modellierbar', 'Alle Deals', 'Wird nicht prognostiziert: das Modell liefert nur die Grenze (Break-even), die echte Zahl kommt aus „Calculate“.'),
]
for k, (a, v, t, w, h) in enumerate(reg):
    r = A0 + 2 + k
    put(AU, f'A{r}', a, None, F())
    put(AU, f'B{r}', v, NUM2)
    put(AU, f'C{r}', t, None, F(color='C00000') if t.startswith('Annahme') else F())
    put(AU, f'D{r}', w, None, F())
    put(AU, f'E{r}', h, None, F())
    for col in 'ADE':
        AU[f'{col}{r}'].alignment = WRAP
AU.column_dimensions['C'].width = 24
AU.column_dimensions['D'].width = 34


# ---------------------------------------------------------------- Zahlungsziel-Trade-off je Lieferant (Purchasing-Tab)
PT0 = PUR_END + 2
PS = PUR_SH
PS[f'A{PT0}'] = 'Zahlungsziel-Trade-off: Was kostet die Verlängerung im CI, was bringt sie? (gemessen im Spiel, Testprotokoll Negotiate)'
PS[f'A{PT0}'].font = Font(name=ARIAL, size=12, bold=True)
PS[f'A{PT0 + 1}'] = ('Kürzeres Zahlungsziel = niedrigerer CI (billiger), aber früher zahlen: weniger Lieferantenkredit → mehr Zinsen (7,5 %) und mehr Investment (ROI-Nenner). '
                     'Lohnt nur, wenn der CI-Nachlass je Woche größer ist als die Grenze in Spalte I.')
PS[f'A{PT0 + 1}'].font = F(italic=True)
PS[f'A{PT0 + 1}'].alignment = WRAP
PS.merge_cells(f'A{PT0 + 1}:I{PT0 + 1}')
PS.row_dimensions[PT0 + 1].height = 30
th = ['Lieferant', 'Messung (kürzer → länger)', 'Δ Wochen', 'Δ CI gemessen', 'CI-Kosten €/Runde', 'Zinsersparnis €/Runde', 'Netto nur Zins €/Runde',
      'Netto inkl. ROI-Effekt €/Runde', 'Bewertung']
for j, t in enumerate(th, 1):
    c = PS.cell(row=PT0 + 2, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
    c.alignment = Alignment(wrap_text=True, vertical='center')
PS.row_dimensions[PT0 + 2].height = 30
PTT = [(6, 'Philyp Jones Plastics', 'High · 96 % · 1 day · 4 Wo', 'High · 96 % · 1 day · 8 Wo (final)', 4, 4, ''),
       (5, 'Mono Packaging Materials', '95 % · 4 Wo (Basis)', '95 % · 8 Wo', 4, 4, ''),
       (7, 'Miami Oranges', '98 % · 4 Wo · IBC (Basis)', '99 % · 8 Wo · IBC', 4, 4, ' Messung enthält +1 Pkt Liefertreue → Obergrenze der CI-Kosten.'),
       (8, 'NO8DO Mango', '86 % · 4 Wo', '86 % · 8 Wo (final)', 4, 4, ''),
       (9, 'SYI', '98 % · 6 Wo (Angebot)', '98 % · 8 Wo (final)', 2, 6, '')]
PT_NET = {}
for k, (s_, sup, ta, tb, dw, short, note) in enumerate(PTT):
    r = PT0 + 3 + k
    ca, cb = f'Negotiate!C{LOGROW[(sup, ta)]}', f'Negotiate!C{LOGROW[(sup, tb)]}'
    mat = lvv(s_, 'Einkauf je Runde', f'$A${r}')
    tra = lvv(s_, 'Transport je Runde', f'$A${r}')
    lt_ = lvv(s_, 'Lead time (Tage)', f'$A${r}')
    start = lvv(s_, 'Start payment term', f'$A${r}')
    put(PS, f'A{r}', sup, None, BOLD)
    put(PS, f'B{r}', f'{ta} → {tb}')
    put(PS, f'C{r}', dw, NUM, BLUE)
    put(PS, f'D{r}', f'={cb}-{ca}', '0.0000')
    put(PS, f'E{r}', f'=D{r}/{ca}*{mat}', EUR)
    dlk = f'({mat}*{cb}/{ca}+{tra})/Parameter!$B$4*C{r}'
    put(PS, f'F{r}', f'=Parameter!$B$5*{dlk}', EUR)
    put(PS, f'G{r}', f'=F{r}-E{r}', EUR, BOLD)
    put(PS, f'H{r}', f"=G{r}+'P&L Forecast'!$E$34*{dlk}", EUR, BOLD)
    grenze = f'(Parameter!$B$5+{FIN_ROI1})/Parameter!$B$4*({mat}+{tra})/{mat}'
    eff_s = f'({short}-IF({start}="When ordering",{lt_}/7,0))'
    put(PS, f'I{r}', f'=IF(G{r}>0,"Länger lohnt schon über den Zins","Lohnt nur über den ROI-Effekt")&": gemessen "&TEXT(D{r}/C{r}/{ca},"0.00%")&" CI je Woche, Grenze "&TEXT({grenze},"0.00%")&". Kürzer lohnt nur bei CI-Nachlass > "&TEXT({grenze},"0.00%")&" je Woche."'
                    f'&IF({eff_s}<0," Mit {short} Wo würde vor Lieferung gezahlt (Vorauszahlung "&FIXED(-{eff_s},1)&" Wo).","")&"{note}"')
    PS[f'I{r}'].alignment = WRAP
    PS.row_dimensions[r].height = 44
    PT_NET[s_] = r
r = PT0 + 3 + len(PTT)
put(PS, f'A{r}', 'Summe', None, BOLD)
for col in 'EFGH':
    put(PS, f'{col}{r}', f'=SUM({col}{PT0 + 3}:{col}{r - 1})', EUR, BOLD)
# Begründung der Zahlungsziel-Zeilen oben mit dem Trade-off füllen
for s_ in range(FIRST, LAST + 1):
    sh_, rr_ = FROW[('pt', s_)]
    tr_ = PT_NET[s_]
    PS[f'I{rr_}'] = f'="8 Wo: CI-Kosten "&TEXT(E{tr_},"#,##0")&" € vs. Zins "&TEXT(F{tr_},"#,##0")&" € → netto "&TEXT(G{tr_},"#,##0")&" € (inkl. ROI-Effekt "&TEXT(H{tr_},"#,##0")&" €) je Runde. Details unten."'

# ---------------------------------------------------------------- Ops Rechnung
OR = wb.create_sheet('Ops Rechnung')
SCR = "'SCM Rechnung'!"
OR['A1'] = 'Operations – Rechnung: Lagerplätze, Wareneingang, Kapazitäts-Szenarien und Kosten'
OR['A1'].font = TITLE
OR['A2'] = 'Alle Zahlen kommen aus den „Im Modell“-Werten (Tabs Supply Chain, Operations, Purchasing). Formel steht jeweils daneben.'
OR['A2'].font = F(italic=True)
for col, w in zip('ABCDEFGH', [44, 16, 16, 16, 16, 16, 16, 70]):
    OR.column_dimensions[col].width = w


def ohead(sh, r, labels):
    for j, t in enumerate(labels, 1):
        c = sh.cell(row=r, column=j, value=t)
        c.font = BOLD
        c.fill = HEAD
        c.border = BOX
        c.alignment = Alignment(wrap_text=True, vertical='center')
    sh.row_dimensions[r].height = 40


OR['A4'] = 'A) Rohwarenlager: Wie viele Palettenplätze brauchen die Lots und Sicherheitsbestände?'
OR['A4'].font = BOLD
ohead(OR, 5, ['Komponente', 'Safety stock (TU)', 'Lot (TU)', 'Ø-Plätze = SS + Lot ÷ 2', 'Spitze = SS + Lot', 'Wareneingang TU je Woche', 'Lieferungen je Woche', 'Rechnung'])
for i in range(5):
    s_, r = FIRST + i, 6 + i
    put(OR, f'A{r}', f'={DS}A{s_}', None, GREEN)
    put(OR, f'B{r}', f'={SCR}M{s_}', NUM1, GREEN)
    put(OR, f'C{r}', f'={SCR}G{s_}', NUM, GREEN)
    put(OR, f'D{r}', f'=B{r}+(C{r}+{LTQ}AI{s_}*F{r})/2', NUM)
    put(OR, f'E{r}', f'=B{r}+C{r}+{LTQ}AI{s_}*F{r}', NUM)
    put(OR, f'F{r}', f'={SCR}F{s_}', NUM1, GREEN)
    put(OR, f'G{r}', f'={SCR}J{s_}', NUM2, GREEN)
    put(OR, f'H{r}', f'=TEXT(B{r},"0")&" + ("&TEXT(C{r},"0")&" + Überhang "&TEXT({LTQ}AI{s_}*F{r},"0")&") ÷ 2 = "&TEXT(D{r},"0")&" Ø; Spitze "&TEXT(E{r},"0")')
put(OR, 'A11', 'Summe', None, BOLD)
for col in 'DEFG':
    put(OR, f'{col}11', f'=SUM({col}6:{col}10)', NUM if col in 'DE' else NUM1, BOLD)
rows_a = [
    (13, 'Platzfaktor (0,5 = Ø, 1 = Spitze; Spitzen überlagern sich nur teilweise)', '=Parameter!B10', NUM2),
    (14, 'Puffer für Verzug/Rejects', '=Parameter!B15', PCT),
    (15, 'Faustregel (nur Info) = ⌈(Ø + (Spitze − Ø) × Platzfaktor) × (1 + Puffer)⌉ auf 10', '=ROUNDUP((D11+(E11-D11)*B13)*(1+B14)/10,0)*10', NUM),
    (16, 'Palettenplätze im Modell (Tab Operations)', '=' + EFF['rm'], NUM),
    (17, 'Ø-Auslastung = Ø ÷ Plätze', '=D11/B16', PCT),
    (18, 'Check: Plätze = Empfehlung?', f'=IF(B16={EMPF["rm"]},"✓ ","⚠ ")&"Erwarteter Overflow "&TEXT(G16,"0")&" Paletten = "&TEXT(G17,"#,##0")&" €/Runde (Normalverteilung). Spitze "&TEXT(E11,"0")&" bei "&TEXT(B16,"0")&" Plätzen – Spitzen der Komponenten treffen selten zusammen. Empfehlung (Overflow-Grenze): "&TEXT(B{RM_PICK},"0")&", reines Kostenoptimum "&TEXT(B{RM_OPT},"0")&" Plätze (Teil F)."', None),
]
for r, lab, f, fmt in rows_a:
    OR.cell(row=r, column=1, value=lab).font = F()
    put(OR, f'B{r}', f, fmt, BOLD if r in (15, 18) else None)
OR.merge_cells('B18:H18')
OR['D12'] = 'Erwarteter Overflow (Normalverteilung, an R1/R2 kalibriert)'
OR['D12'].font = BOLD
for _r, _lab, _f, _fmt in [(13, 'Ø erwartet = Modell-Ø × Korrektur', '=D11*Parameter!B40', NUM),
                           (14, 'σ = σ/Ø × Ø [Paletten]', '=G13*Parameter!B41', NUM),
                           (15, 'z = (Plätze − Ø) ÷ σ', '=(B16-G13)/G14', NUM2),
                           (16, 'Erwartete Overflow-Paletten', '=G14*(EXP(0-G15^2/2)/SQRT(2*PI())-G15*(1-NORMSDIST(G15)))', NUM1),
                           (17, 'Overflow-Kosten €/Runde (→ P&L)', '=G16*Parameter!B39', EUR)]:
    OR[f'D{_r}'] = _lab
    OR[f'D{_r}'].font = F()
    put(OR, f'G{_r}', _f, _fmt, BOLD if _r == 17 else None)

OR['A20'] = 'B) Wareneingang (Intake)'
OR['A20'].font = BOLD
rows_b = [
    (21, f"Paletten/IBC je Woche (R{FIN_ROUND}: {de(RMW['Pallets/Tanks per week'])})", '=F11', NUM),
    (22, f"Lieferungen je Woche (R{FIN_ROUND}: {de(RMW['Orderlines per week'], 2)})", '=G11', NUM1),
    (23, f"Wareneingang h/Woche ≈ TU/Wo × {de(RMW['Hours per week'])} h ÷ {de(RMW['Pallets/Tanks per week'])} TU (Verhältnis R{FIN_ROUND}, inkl. Raw materials inspection)", f"=F11*{RMW['Hours per week']}/{RMW['Pallets/Tanks per week']}", NUM1),
    (24, 'Lieferfenster der Lieferanten', '=COUNTIF(' + ','.join([]) + "'SCM Rechnung'!U5:U9,\"4 hours\")&\" × 4 hours, Rest 1 day\"", None),
]
for r, lab, f, fmt in rows_b:
    OR.cell(row=r, column=1, value=lab).font = F()
    put(OR, f'B{r}', f, fmt)

OR['A26'] = 'C) Option für später: weniger RM-Plätze UND kleinere Lots (Rechenkern: Sensitivität Lager) – R3 nicht aktiv, Lots stehen fest'
OR['A26'].font = BOLD
ohead(OR, 27, ['RM-Plätze', 'Platzkosten €/Runde', 'Bestell- + Kapitalkosten €/Runde', 'Gesamt €/Runde inkl. erwartetem Overflow', 'Δ ggü. 900 Plätzen', 'Ø-Auslastung', 'Lot-Strategie λ (€/Platz)', 'Bewertung'])
for k in range(len(SENS_CAPS)):
    r, sr = 28 + k, SENS_BR0 + k
    put(OR, f'A{r}', f'={SS_}A{sr}', NUM, GREEN)
    put(OR, f'B{r}', f'={SS_}C{sr}', EUR, GREEN)
    put(OR, f'C{r}', f'={SS_}E{sr}', EUR, GREEN)
    put(OR, f'D{r}', f'={SS_}F{sr}', EUR, GREEN)
    put(OR, f'E{r}', f'={SS_}G{sr}', EUR, GREEN)
    put(OR, f'F{r}', f'={SS_}H{sr}', PCT, GREEN)
    put(OR, f'G{r}', f'={SS_}D{sr}', EUR, GREEN)
    put(OR, f'H{r}', f'={SS_}N{sr}', None, GREEN)
r = 28 + len(SENS_CAPS)
OR[f'A{r}'] = 'Letzte Zeile = Lot-Planungskapazität (Parameter B36). Jede Zeile passt die Lots an die Platzzahl an. R3: Lots stehen fest → kostenoptimale Plätze bei festen Lots in Teil F.'
OR[f'A{r}'].font = F(italic=True, color='595959')

OR[f'A{r + 2}'] = 'D) Kosten im P&L Forecast (Operations-Zeilen)'
OR[f'A{r + 2}'].font = BOLD
ohead(OR, r + 3, ['Position', f'R{FIN_ROUND} Ist', f'R{PLAN_ROUND} Forecast', 'Δ', '', '', '', 'Herleitung'])
for k, pr in enumerate([9, 11, 14, 15, 17, 20, 23]):
    rr_ = r + 4 + k
    put(OR, f'A{rr_}', f"='P&L Forecast'!A{pr}", None, GREEN)
    put(OR, f'B{rr_}', f"='P&L Forecast'!B{pr}", EUR, GREEN)
    put(OR, f'C{rr_}', f"='P&L Forecast'!E{pr}", EUR, GREEN)
    put(OR, f'D{rr_}', f'=C{rr_}-B{rr_}', EUR, BOLD)
    put(OR, f'H{rr_}', f"=IF('P&L Forecast'!G{pr}=\"\",\"Δ manuell im P&L Forecast eintragen\",'P&L Forecast'!G{pr})", None, F(color='595959'))

# E) Fertigwarenlager: Platzkosten gegen Overflow
fgw = [x for x in rows('Warehouse, Salesarea') if x['Warehouse'] == 'Finished goods warehouse' and x['Round'] == FIN_ROUND][0]
OR[f'A{FG0}'] = 'E) Fertigwarenlager (FG): Wie viele Palettenplätze sind kostenoptimal? (Platzkosten gegen Overflow-Kosten)'
OR[f'A{FG0}'].font = BOLD
OR[f'A{FG0 + 1}'] = ('Zwei Modelle, beide an den Ist-Overflow kalibriert: Gleichverteilung (Sägezahn Ø ± h, Spalten C–E) und Normalverteilung (σ aus R1 und R2, Spalten I–J). '
                     'Empfehlung = robuste Wahl: die Platzzahl mit dem kleinsten maximalen Mehrkosten-Abstand zum Optimum beider Modelle (Spalte K). Forecast-Overflow = Mittel beider Modelle (Spalte L). Gilt, solange SCM SS und Produktionsintervall der Fertigware nicht stark ändert.')
OR[f'A{FG0 + 1}'].font = F(italic=True, color='595959')
OR[f'A{FG0 + 1}'].alignment = WRAP
OR.merge_cells(f'A{FG0 + 1}:H{FG0 + 1}')
OR.row_dimensions[FG0 + 1].height = 30
fgrows = [
    (2, f'FG-Plätze R{FIN_ROUND} (Export Warehouse)', fgw['Capacity'], NUM, BLUE),
    (3, f'Ø-Belegung R{FIN_ROUND} (Paletten)', fgw['Usage'], NUM, BLUE),
    (4, f'Overflow R{FIN_ROUND} (% der Belegung)', fgw['Overflow (%)'], PCT2, BLUE),
    (5, f'Overflow-Kosten FG R{FIN_ROUND} (FinanceReport)', FINR['Operating profit - Indirect cost - Stock costs - Overflow finished goods warehouse'], EUR, BLUE),
    (6, 'Ø Overflow-Paletten = Ø × Overflow %', f'=B{FG0 + 3}*B{FG0 + 4}', '0.0', None),
    (7, 'Kosten je Overflow-Palette und Runde = Kosten ÷ Paletten', f'=IF(B{FG0 + 6}>0,B{FG0 + 5}/B{FG0 + 6},Parameter!B39)', EUR, BOLD),
    (8, 'Schwankung h (Paletten) aus (Ø + h − Plätze)² = 4 × h × Overflow-Paletten', f'=(-(2*(B{FG0 + 3}-B{FG0 + 2})-4*B{FG0 + 6})+SQRT((2*(B{FG0 + 3}-B{FG0 + 2})-4*B{FG0 + 6})^2-4*(B{FG0 + 3}-B{FG0 + 2})^2))/2', '#,##0', None),
    (9, 'Spitze = Ø + h', f'=B{FG0 + 3}+B{FG0 + 8}', '#,##0', BOLD),
    (10, 'Tiefstand = Ø − h', f'=B{FG0 + 3}-B{FG0 + 8}', '#,##0', None),
    (11, 'Platzkosten je Platz und Runde', '=Parameter!B6', EUR, GREEN),
]
for k, lab, v, fmt, font in fgrows:
    OR.cell(row=FG0 + k, column=1, value=lab).font = F()
    put(OR, f'B{FG0 + k}', v, fmt, font)
OR[f'D{FG0 + 8}'] = f'Ø-Belegung R{PLAN_ROUND} geplant = Ø R{FIN_ROUND} + Δ (FG-SS/Intervalle, SCM Rechnung)'
OR[f'D{FG0 + 9}'] = 'Δ FG-Paletten aus SCM Rechnung (Fertigware)'
put(OR, f'G{FG0 + 9}', f"='SCM Rechnung'!C{FGP_TOT}", NUM, GREEN)
put(OR, f'G{FG0 + 8}', f'=B{FG0 + 3}+G{FG0 + 9}', NUM, BOLD)
OR[f'D{FG0 + 2}'] = 'Gegenprobe Normalverteilung: σ/Ø aus dem Ist-Overflow je Runde'
OR[f'D{FG0 + 2}'].font = BOLD
_fs = SIG['Finished goods warehouse']
for _k, (_rd, _v) in enumerate(_fs):
    OR[f'D{FG0 + 3 + _k}'] = f'σ/Ø R{_rd}'
    put(OR, f'G{FG0 + 3 + _k}', _v, NUM2, BLUE)
OR[f'D{FG0 + 5}'] = 'σ/Ø Mittelwert'
put(OR, f'G{FG0 + 5}', f'=AVERAGE(G{FG0 + 3}:G{FG0 + 2 + len(_fs)})', NUM2)
OR[f'D{FG0 + 6}'] = 'σ = σ/Ø × Ø [Paletten]'
put(OR, f'G{FG0 + 6}', f'=G{FG0 + 5}*B{FG0 + 3}', NUM, BOLD)
ohead(OR, FG0 + 12, ['FG-Plätze', 'Platzkosten €/Runde = Plätze × 100', 'Erwartete Overflow-Paletten = (Spitze − Plätze)² ÷ 4h', 'Overflow-Kosten €/Runde',
                     'Summe €/Runde', 'Δ ggü. Plätzen im Modell', 'Auslastung Ø', 'Bewertung', 'Overflow-Paletten Normalverteilung', 'Summe €/Runde Normalverteilung', 'Max. Mehrkosten ggü. Optimum (beide Modelle)', 'Overflow-Kosten €/Runde Mittel beider Modelle (→ P&L)'])
for _c in 'IJKL':
    OR.column_dimensions[_c].width = 14
caps = [f'=ROUND($G${FG0 + 8}/25,0)*25+25*({k}-1)' for k in range(9)]  # 25er-Raster um die geplante Ø-Belegung (Ø − 25 … Ø + 175)
r0_, r1_ = FG0 + 13, FG0 + 13 + len(caps) - 1
for k, cap in enumerate(caps + ['=' + EFF['fg']]):
    r = FG0 + 13 + k
    put(OR, f'A{r}', cap, NUM, None if k < len(caps) else Font(name=ARIAL, size=10, bold=True), None if k < len(caps) else PatternFill('solid', fgColor='DDEBF7'))
    put(OR, f'B{r}', f'=A{r}*B${FG0 + 11}', EUR)
    put(OR, f'C{r}', f'=IF(A{r}<($G${FG0 + 8}-B${FG0 + 8}),$G${FG0 + 8}-A{r},MAX(0,($G${FG0 + 8}+B${FG0 + 8})-A{r})^2/(4*B${FG0 + 8}))', '0.0')
    put(OR, f'D{r}', f'=C{r}*B${FG0 + 7}', EUR)
    put(OR, f'E{r}', f'=B{r}+D{r}', EUR, BOLD)
    put(OR, f'F{r}', f'=E{r}-$E${FG0 + 22}', EUR)
    put(OR, f'G{r}', f'=$G${FG0 + 8}/A{r}', PCT)
    _z = f'((A{r}-$G${FG0 + 8})/$G${FG0 + 6})'
    put(OR, f'I{r}', f'=$G${FG0 + 6}*(EXP(0-{_z}^2/2)/SQRT(2*PI())-{_z}*(1-NORMSDIST({_z})))', '0.0')
    put(OR, f'J{r}', f'=B{r}+I{r}*$B${FG0 + 7}', EUR, BOLD)
    put(OR, f'K{r}', f'=MAX(E{r}-MIN($E${r0_}:$E${r1_}),J{r}-MIN($J${r0_}:$J${r1_}))', EUR)
    put(OR, f'L{r}', f'=(D{r}+I{r}*$B${FG0 + 7})/2', EUR)
    if k < len(caps):
        put(OR, f'H{r}', f'=IF(A{r}=$B${FG_PICK},"★ Empfehlung",IF(E{r}=MIN($E${r0_}:$E${r1_}),"Optimum Gleichverteilung",IF(J{r}=MIN($J${r0_}:$J${r1_}),"Optimum Normalverteilung","bis +"&FIXED(K{r},0)&" € ggü. Optimum")))', None, BOLD)
    else:
        put(OR, f'H{r}', '="← Plätze im Modell (Tab Operations)"', None, F(italic=True))
put(OR, f'A{FG_PICK}', 'Empfehlung (robust über beide Modelle)', None, Font(name=ARIAL, size=11, bold=True), PatternFill('solid', fgColor='C6EFCE'))
_optU = f'INDEX($A${r0_}:$A${r1_},MATCH(MIN($E${r0_}:$E${r1_}),$E${r0_}:$E${r1_},0))'
_optN = f'INDEX($A${r0_}:$A${r1_},MATCH(MIN($J${r0_}:$J${r1_}),$J${r0_}:$J${r1_},0))'
put(OR, f'B{FG_PICK}', f'=INDEX($A${r0_}:$A${r1_},MATCH(MIN($K${r0_}:$K${r1_}),$K${r0_}:$K${r1_},0))', NUM, Font(name=ARIAL, size=11, bold=True), PatternFill('solid', fgColor='C6EFCE'))
_E = lambda col, a: f'INDEX(${col}${r0_}:${col}${r1_},MATCH({a},$A${r0_}:$A${r1_},0))'
put(OR, f'C{FG_PICK}', f'="Optimum Gleichverteilung "&TEXT({_optU},"#,##0")&", Normalverteilung "&TEXT({_optN},"#,##0")&" → robust (kleinste max. Mehrkosten): "&TEXT(B{FG_PICK},"#,##0")&", höchstens "&TEXT(MIN($K${r0_}:$K${r1_}),"#,##0")&" € über dem jeweiligen Optimum. Spiel-Hinweis R2: FG relativ leer. Ersparnis ggü. "&TEXT(B{FG0 + 2},"#,##0")&" Plätzen: "&IFERROR(TEXT({_E("E", f"B{FG0 + 2}")}-{_E("E", f"B{FG_PICK}")},"#,##0"),"–")&" € (Gleichv.) bzw. "&IFERROR(TEXT({_E("J", f"B{FG0 + 2}")}-{_E("J", f"B{FG_PICK}")},"#,##0"),"–")&" € (Normalv.) je Runde. Overflow = teurer Zusatzplatz, kein Umsatzverlust."')
OR.merge_cells(f'C{FG_PICK}:H{FG_PICK}')

# ---- F) Rohwarenlager: kostenoptimale Plätze bei festen Lots/SS
OR[f'A{RM0}'] = 'F) Rohwarenlager (RM): Wie viele Palettenplätze sind kostenoptimal – bei den Lots/SS im Modell (Lots stehen für R3 fest)?'
OR[f'A{RM0}'].font = BOLD
OR[f'A{RM0 + 1}'] = ('Kosten je Runde = Plätze × 100 € + erwartete Overflow-Paletten × Overflow-Kosten je Palette (Parameter B39). Overflow aus der Normalverteilung '
                     'der Belegung (Ø und σ aus Teil A, an R1/R2 kalibriert). Die Spitze aller Komponenten zusammen muss nicht hineinpassen – Lots kommen zeitversetzt an.')
OR[f'A{RM0 + 1}'].font = F(italic=True, color='595959')
ohead(OR, RM0 + 2, ['RM-Plätze', 'Platzkosten €/Runde', 'Ø-Belegung erwartet', 'σ', 'z = (Plätze − Ø) ÷ σ', 'Erwartete Overflow-Paletten',
                    'Overflow-Kosten €/Runde', 'Summe €/Runde', 'Δ ggü. Plätzen im Modell', 'Ø-Auslastung', 'Bewertung', 'Overflow ≤ Grenze? (Plätze, sonst 1E9)',
                    f'Overflow-Kosten bei Ist-Verhalten wie R{FIN_ROUND} (Ø × Abweichung)', 'Summe Ist-Verhalten €/Runde', 'Max. Mehrkosten ggü. Optimum (beide Fälle)', 'Worst case €/Runde = MAX(Plan, Ist-Verhalten) → Empfehlung'])
_r0, _r1 = RM0 + 3, RM0 + 2 + len(RM_CAPS)
for k, cap in enumerate(RM_CAPS + [None]):
    r = RM0 + 3 + k
    if cap is None:
        put(OR, f'A{r}', '=B16', NUM, BOLD)
    else:
        put(OR, f'A{r}', cap, NUM, BLUE, YELLOW)
    put(OR, f'B{r}', f'=A{r}*Parameter!$B$6', EUR)
    put(OR, f'C{r}', '=$G$13', NUM)
    put(OR, f'D{r}', '=$G$14', NUM)
    put(OR, f'E{r}', f'=(A{r}-C{r})/D{r}', NUM2)
    put(OR, f'F{r}', f'=D{r}*(EXP(0-E{r}^2/2)/SQRT(2*PI())-E{r}*(1-NORMSDIST(E{r})))', NUM1)
    put(OR, f'G{r}', f'=F{r}*Parameter!$B$39', EUR)
    put(OR, f'H{r}', f'=B{r}+G{r}', EUR, BOLD)
    put(OR, f'I{r}', f'=H{r}-$H${RM0 + 3 + len(RM_CAPS)}', '+#,##0;-#,##0;0')
    put(OR, f'J{r}', f'=C{r}/A{r}', PCT)
    if cap is not None:
        put(OR, f'L{r}', f'=IF(G{r}<=Parameter!$B$43,A{r},1E+9)', NUM, F(color='A6A6A6'))
        _mu = f'($D$11*{RM_DEV:.4f})'
        _z = f'((A{r}-{_mu})/({_mu}*Parameter!$B$41))'
        put(OR, f'M{r}', f'={_mu}*Parameter!$B$41*(EXP(0-{_z}^2/2)/SQRT(2*PI())-{_z}*(1-NORMSDIST({_z})))*Parameter!$B$39', EUR)
        put(OR, f'N{r}', f'=B{r}+M{r}', EUR)
        put(OR, f'O{r}', f'=MAX(H{r}-MIN($H${RM0 + 3}:$H${RM0 + 2 + len(RM_CAPS)}),N{r}-MIN($N${RM0 + 3}:$N${RM0 + 2 + len(RM_CAPS)}))', EUR)
        put(OR, f'P{r}', f'=MAX(H{r},N{r})', EUR, BOLD)
    if cap is None:
        put(OR, f'K{r}', '="← Plätze im Modell (Tab Operations)"', None, F(italic=True))
    else:
        put(OR, f'K{r}', f'=IF(A{r}=$B${RM_PICK},"★ Empfehlung (robust)",IF(A{r}=$B${RM_OPT},"Kostenoptimum (Overflow "&FIXED(G{r},0)&" €)","+"&FIXED(H{r}-MIN($H${_r0}:$H${_r1}),0)&" € ggü. Kostenoptimum"))', None, BOLD)
put(OR, f'A{RM_PICK}', 'Empfehlung: kleinste Platzzahl mit erwartetem Overflow ≤ Grenze (Annahmen B87, Spalte L)', None, Font(name=ARIAL, size=11, bold=True), PatternFill('solid', fgColor='C6EFCE'))
put(OR, f'A{RM_OPT}', 'Reines Kostenoptimum (Platz + Overflow)', None, BOLD)
put(OR, f'B{RM_OPT}', f'=INDEX($A${_r0}:$A${_r1},MATCH(MIN($H${_r0}:$H${_r1}),$H${_r0}:$H${_r1},0))', NUM, BOLD)
put(OR, f'B{RM_PICK}', f'=MIN(MIN($L${_r0}:$L${_r1}),{RM_CAPS[-1]})', NUM, Font(name=ARIAL, size=11, bold=True), PatternFill('solid', fgColor='C6EFCE'))
_H = lambda a: f'INDEX($H${_r0}:$H${_r1},MATCH({a},$A${_r0}:$A${_r1},0))'
_G = lambda a: f'INDEX($G${_r0}:$G${_r1},MATCH({a},$A${_r0}:$A${_r1},0))'
put(OR, f'C{RM_PICK}', f'="Plan: Overflow "&TEXT({_G(f"B{RM_PICK}")},"#,##0")&" €; Ist-Verhalten wie R{FIN_ROUND} (Ø × {de(RM_DEV, 2)}): Overflow "&TEXT(INDEX($M${_r0}:$M${_r1},MATCH(B{RM_PICK},$A${_r0}:$A${_r1},0)),"#,##0")&" €. Grenze "&TEXT(Parameter!$B$43,"#,##0")&" € (einstellbar). Passt sich an Forecast/Promotion an."')
put(OR, f'C{RM_OPT}', f'="Kostenoptimum "&TEXT(B{RM_OPT},"0")&" Plätze wäre "&TEXT({_H(f"B{RM_PICK}")}-{_H(f"B{RM_OPT}")},"#,##0")&" €/Runde günstiger, nimmt aber "&TEXT({_G(f"B{RM_OPT}")},"#,##0")&" € erwarteten Overflow in Kauf (Option für später)."')
OR.merge_cells(f'C{RM_OPT}:K{RM_OPT}')
# ---- G) Resource selection (Extension a) – gelbe Felder füllt Operations
_YI = PatternFill('solid', fgColor='FFF2CC')
OR[f'A{RES0}'] = 'G) Resource selection: neue Abfüllanlage / Mixer – Daten aus dem Spiel (i-Button) eintragen, „x“ = gewählt → P&L rechnet automatisch'
OR[f'A{RES0}'].font = BOLD
OR[f'A{RES0 + 1}'] = ('Δ Last = Laufzeit ÷ Geschwindigkeit + Rüstzeit × Rüstfaktor − heute (inkl. Forecast und Produktionsintervallen). Mehrlast erst über die freie Kapazität, sonst Overtime (273 €/h). '
                      'Lohnt, wenn die Kostensenkung größer ist als ROI × zusätzliches Investment (Investment steht im ROI-Nenner).')
OR[f'A{RES0 + 1}'].font = F(italic=True, color='595959')
_rh = ['Anlage (Name)', 'Art (Abfüllung/Mixer)', 'Fixkosten €/Jahr', 'Investment €', 'Geschwindigkeit relativ (1,0 = heute)', 'Rüstzeit relativ (1,0 = heute)',
       'Ersetzt bestehende Anlage? (ja/nein)', 'Fixkosten bisherige Anlage €/Jahr (bei Ersatz)', 'Investment-Abgang bisherige Anlage € (bei Ersatz)', 'Δ variable Kosten €/Runde (falls bekannt)',
       'Gewählt (x)', 'Δ Last h/Wo', 'Δ Overtime h/Wo', 'Δ Kosten €/Runde', 'Δ Investment €', 'Bewertung']
for j, t in enumerate(_rh, 1):
    c = OR.cell(row=RES0 + 2, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
    c.alignment = Alignment(wrap_text=True, vertical='center')
OR.row_dimensions[RES0 + 2].height = 58
_S = "'Sales Rechnung'!"
_run4 = f'({_S}$B${SFC_L + 1}+{_S}$B${SFC_L + 5})'
_chg4 = f'({_S}$B${SFC_L + 2}+{_S}$B${SFC_L + 6})'
_unu4 = f'MAX(0,{_S}$B${SFC_L + 3}-{_S}$B${SFC_L + 5}-{_S}$B${SFC_L + 6})'
_ot4 = f'MAX(0,{_S}$B${SFC_L + 4}+{_S}$B${SFC_L + 7})'
for k in range(RES_N):
    r = RES0 + 3 + k
    for col in 'ABCDEFGHIJK':
        put(OR, f'{col}{r}', None, NUM if col in 'CDHIJ' else (NUM2 if col in 'EF' else None), BLUE, _YI)
    put(OR, f'L{r}', f'=IF(OR(A{r}="",B{r}="Mixer"),0,{_run4}/IF(E{r}="",1,E{r})+{_chg4}*IF(F{r}="",1,F{r})-{_run4}-{_chg4})', NUM1)
    put(OR, f'M{r}', f'=IF(L{r}>0,MAX(0,L{r}-{_unu4}),MAX(L{r},-{_ot4}))', NUM1)
    put(OR, f'N{r}', f'=IF(A{r}="",0,C{r}/2-IF(G{r}="ja",H{r}/2,0)+J{r}+M{r}*Parameter!$B$18*26)', EUR, BOLD)
    put(OR, f'O{r}', f'=IF(A{r}="",0,D{r}-IF(G{r}="ja",I{r},0))', EUR)
    put(OR, f'P{r}', f'=IF(A{r}="","",IF(-N{r}-Parameter!$B$13*O{r}>0,"✓ lohnt (ROI steigt)","✗ senkt den ROI"))', None, BOLD)
r = RES0 + 3 + RES_N
put(OR, f'A{r}', 'Summe gewählt (x) → P&L', None, BOLD)
put(OR, f'N{r}', f'=SUMIF(K{RES0 + 3}:K{RES0 + 2 + RES_N},"x",N{RES0 + 3}:N{RES0 + 2 + RES_N})', EUR, BOLD)
put(OR, f'O{r}', f'=SUMIF(K{RES0 + 3}:K{RES0 + 2 + RES_N},"x",O{RES0 + 3}:O{RES0 + 2 + RES_N})', EUR, BOLD)

OR.merge_cells(f'C{RM_PICK}:K{RM_PICK}')
OR[f'C{RM_PICK}'].alignment = WRAP
OR.row_dimensions[RM_PICK].height = 32
OR.freeze_panes = 'B4'

# ---------------------------------------------------------------- Sales Rechnung
SR = wb.create_sheet('Sales Rechnung')
SR['A1'] = f'Sales – Rechnung: Rest-Haltbarkeit, Kunden R{FIN_ROUND} und Komponentenrisiko je Produktgruppe'
SR['A1'].font = TITLE
SR['A2'] = 'Nachfrage ist bis Runde 3 konstant (Präsentation); ab Runde 4 lässt sie sich über Promotional pressure steuern.'
SR['A2'].font = F(italic=True)
for col, w in zip('ABCDEFGH', [30, 16, 16, 16, 16, 16, 16, 70]):
    SR.column_dimensions[col].width = w
SR['A4'] = 'A) Rest-Haltbarkeit: Wie lange darf Fertigware intern liegen?'
SR['A4'].font = BOLD
ohead(SR, 5, ['Kunde', 'Vereinbart (Im Modell)', 'Produkt-Haltbarkeit (Wo)', 'Max. intern = C × (1 − B)', f'Ist-Lagerdauer R{FIN_ROUND} (Days in warehouse ÷ 7)', 'Reserve = D − E', 'Check', 'Rechnung'])
for j, cn in enumerate(CUST):
    r = 6 + j
    put(SR, f'A{r}', cn, None, BOLD)
    put(SR, f'B{r}', '=' + EFF[('shelfc', j)], PCT, GREEN)
    put(SR, f'C{r}', 20, NUM, BLUE)
    put(SR, f'D{r}', f'=C{r}*(1-B{r})', NUM1)
    put(SR, f'E{r}', cust[cn]['Days in warehouse'] / 7, NUM1, BLUE)
    put(SR, f'F{r}', f'=D{r}-E{r}', NUM1, BOLD)
    put(SR, f'G{r}', f'=IF(F{r}>=0,"✓ passt","⚠ Obsolet-Risiko")', None, BOLD)
    put(SR, f'H{r}', f'="20 × (1 − "&TEXT(B{r},"0%")&") = "&TEXT(D{r},"0.0")&" Wo ≥ "&TEXT(E{r},"0.0")&" Wo Ist"')
SR['A10'] = f'B) Kunden Runde {FIN_ROUND} (Ist, Export Customer)'
SR['A10'].font = BOLD
ohead(SR, 11, ['Kunde', 'Attained contract index', 'Service level (pieces)', 'Umsatz je Woche', 'Bruttomarge je Woche', 'Attained shelf life', 'Days in warehouse', ''])
for j, cn in enumerate(CUST):
    r, x = 12 + j, cust[cn]
    put(SR, f'A{r}', cn, None, BOLD)
    for col, key, fmt in [('B', 'Attained contract index', '0.0000'), ('C', 'Service level (pieces)', PCT), ('D', 'Revenue per week', EUR),
                          ('E', 'Gross margin per week', EUR), ('F', 'Attained shelf life (%)', PCT), ('G', 'Days in warehouse', NUM1)]:
        put(SR, f'{col}{r}', x[key], fmt, BLUE)
SR['A16'] = 'C) Komponentenrisiko je Produktgruppe: ungedeckte Wochen = Lead time × (1 − Liefertreue)'
SR['A16'].font = BOLD
ohead(SR, 17, ['Komponente → Produkte', f'Lieferant R{FIN_ROUND}', f'Lieferant R{PLAN_ROUND} (Im Modell)', f'Ungedeckte Wo R{FIN_ROUND}', f'Ungedeckte Wo R{PLAN_ROUND}', 'Umsatz abh. Produkte je Woche', 'Bewertung', ''])
for i in range(5):
    s_, r = FIRST + i, 18 + i
    put(SR, f'A{r}', f'={DS}A{s_}', None, GREEN)
    put(SR, f'B{r}', f'={LV}B{lvr(s_, "Lieferant")}', None, GREEN)
    put(SR, f'C{r}', '=' + EFF[('sup', s_)], None, GREEN)
    put(SR, f'D{r}', f'={LV}B{lvr(s_, "Verfügbarkeitsrisiko (ungedeckte Wochen)")}', NUM2, GREEN)
    put(SR, f'E{r}', f'={SCR}P{s_}/7*(1-{SCR}S{s_})', NUM2, BOLD)
    put(SR, f'F{r}', f'={DS}U{s_}', EUR, GREEN)
    put(SR, f'G{r}', f'=IF(E{r}<D{r}-0.01,"Risiko sinkt",IF(E{r}>D{r}+0.01,"⚠ Risiko steigt","unverändert"))&IF({SCR}S{s_}<0.9," – Liefertreue niedrig: keine Service-Zusagen anheben, Promotions glätten","")', None, BOLD)
SR['A24'] = 'D) Sales-Zeilen im P&L Forecast'
SR['A24'].font = BOLD
ohead(SR, 25, ['Position', f'R{FIN_ROUND} Ist', f'R{PLAN_ROUND} Forecast', 'Δ', '', '', '', 'Herleitung'])
for k, pr in enumerate([5, 6, 19, 22]):
    rr_ = 26 + k
    put(SR, f'A{rr_}', f"='P&L Forecast'!A{pr}", None, GREEN)
    put(SR, f'B{rr_}', f"='P&L Forecast'!B{pr}", EUR, GREEN)
    put(SR, f'C{rr_}', f"='P&L Forecast'!E{pr}", EUR, GREEN)
    put(SR, f'D{rr_}', f'=C{rr_}-B{rr_}', EUR, BOLD)
    put(SR, f'H{rr_}', '="Ohne Δ manuell bleibt die Zeile auf Ist (Nachfrage konstant bis R3)."', None, F(color='595959'))

# ---- E) Forecast & Promotion R(PLAN) – Eingaben Sales, rechnen automatisch durch alle Bereiche
_YI = PatternFill('solid', fgColor='FFF2CC')
SR[f'A{SFC0}'] = f'E) Forecast & Promotion Runde {PLAN_ROUND} – gelbe Felder füllt Sales; alle Bereiche rechnen automatisch mit'
SR[f'A{SFC0}'].font = BOLD
SR[f'A{SFC0 + 1}'] = ('Wirkt auf: Komponentenbedarf → Lots, Safety stock (TU), RM-Lager, Einkauf, Transport (Lot & Trade Unit, SCM Rechnung) · Fertigware → Produktionsintervalle, FG-Bestand, FG-Lager '
                      '(SCM Rechnung, Ops Rechnung E) · Abfüllung → Laufzeit, Overtime, Mixer (unten) · P&L → Umsatz, Produktionskosten. Spielregel: Forecast höchstens ±10 % zur aktuellen Nachfrage.')
SR[f'A{SFC0 + 1}'].font = F(italic=True, color='595959')
for j, t in enumerate(['Produkt', f'Nachfrage R{FIN_ROUND} Stk/Wo', 'Änderung % (Promotion/Forecast) – EINGABE', 'oder Forecast Stk/Wo direkt – EINGABE', 'Forecast im Modell Stk/Wo',
                       'Faktor', f'Umsatz R{FIN_ROUND} €/Wo', f'Marge R{FIN_ROUND} €/Wo', 'Δ Umsatz €/Runde (Volumen)', 'Δ Marge €/Runde (Info)', 'Check Spielregel', 'Liter je Stück'], 1):
    c = SR.cell(row=SFC_P - 1, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
    c.alignment = Alignment(wrap_text=True, vertical='center')
SR.row_dimensions[SFC_P - 1].height = 44
_prs = {x['Product']: x for x in prod}
LITER = {pn: (1.0 if '1 liter' in pn else 0.3) for pn in FG_ORDER}
for k, pn in enumerate(FG_ORDER):
    r = SFC_P + k
    x = _prs[pn]
    put(SR, f'A{r}', pn, None, BOLD)
    put(SR, f'B{r}', round(x['Demand per week (units)'], 0), NUM, BLUE)
    put(SR, f'C{r}', None, PCT, BLUE, _YI, 'Sales: erwartete Mengenänderung durch Promotion/Forecast, z. B. 5 % = +5 %. Leer = wie Runde ' + str(FIN_ROUND) + '.')
    put(SR, f'D{r}', None, NUM, BLUE, _YI, 'Optional: Forecast in Stück/Woche direkt (überschreibt die %-Änderung).')
    put(SR, f'E{r}', f'=IF(D{r}<>"",D{r},B{r}*(1+C{r}))', NUM, BOLD)
    put(SR, f'F{r}', f'=E{r}/B{r}', '0.000')
    put(SR, f'G{r}', round(x['Demand per week (value)'], 2), EUR, BLUE)
    put(SR, f'H{r}', round(x['Gross margin per week'], 2), EUR, BLUE)
    put(SR, f'I{r}', f'=G{r}*(F{r}-1)*26', EUR)
    put(SR, f'J{r}', f'=H{r}*(F{r}-1)*26', EUR)
    put(SR, f'K{r}', f'=IF(ABS(F{r}-1)<=0.1,"✓","⚠ mehr als ±10 %")', None, BOLD)
    put(SR, f'L{r}', LITER[pn], NUM1, BLUE, None, 'inputs.pdf S. 13: 1-l-Karton, 0,3-l-PET-Flasche. Abfüllung (Liter/h), Saft-Komponenten, Energie/Wasser, Warenausgang und FG-Paletten skalieren mit Litern.')
_t = SFC_PT
put(SR, f'A{_t}', 'Summe', None, BOLD)
for col in 'BEGHIJ':
    put(SR, f'{col}{_t}', f'=SUM({col}{SFC_P}:{col}{SFC_P + 5})', NUM if col in 'BE' else EUR, BOLD)
put(SR, f'F{_t}', f'=E{_t}/B{_t}', '0.000', BOLD)
put(SR, f'K{_t}', 'Faktor Liter →', None, BOLD)
put(SR, f'L{_t}', f'=SUMPRODUCT(E{SFC_P}:E{SFC_P + 5},L{SFC_P}:L{SFC_P + 5})/SUMPRODUCT(B{SFC_P}:B{SFC_P + 5},L{SFC_P}:L{SFC_P + 5})', '0.000', BOLD)
# Kunden: Contract index nach Calculate (Promotion senkt ihn)
for j, t in enumerate(['Kunde', f'Umsatz R{FIN_ROUND} €/Wo', f'Contract index R{FIN_ROUND} (vertraglich, ohne Bonus)', f'Contract index R{PLAN_ROUND} nach Calculate – EINGABE',
                       'Promotional pressure (Eingabe, Info)', 'Δ Umsatz €/Runde (Preis)'], 1):
    c = SR.cell(row=SFC_C - 1, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
    c.alignment = Alignment(wrap_text=True, vertical='center')
SR.row_dimensions[SFC_C - 1].height = 44
for j, cn in enumerate(CUST):
    r = SFC_C + j
    x = cust[cn]
    put(SR, f'A{r}', cn, None, BOLD)
    put(SR, f'B{r}', round(FINR['Realized revenue - Contracted sales revenue - Contracted sales revenue - ' + cn] / 26, 2), EUR, BLUE)
    _con = FINR['Realized revenue - Contracted sales revenue - Contracted sales revenue - ' + cn]
    _bon = FINR['Realized revenue - Bonus or penalties - Contracted sales revenue - ' + cn]
    put(SR, f'C{r}', round(x['Attained contract index'] * _con / (_con + _bon), 4), '0.0000', BLUE, None, f'Attained {x["Attained contract index"]:.4f} enthält den Bonus ({_bon:,.0f} €). Vergleichswert für Calculate ist der vertragliche CI = attained × vertraglicher Umsatz ÷ (Umsatz + Bonus).')
    put(SR, f'D{r}', None, '0.0000', BLUE, _YI, 'Sales: Contract index aus „Calculate“ nach Promotion/Vertragsänderung. Leer = unverändert.')
    put(SR, f'E{r}', None, None, BLUE, _YI)
    put(SR, f'F{r}', f'=IF(D{r}="",0,B{r}*26*(D{r}/C{r}-1)*(1+$I${SFC_PT}/26/$G${SFC_PT}))', EUR)
put(SR, f'A{SFC_CT}', 'Summe', None, BOLD)
put(SR, f'F{SFC_CT}', f'=SUM(F{SFC_C}:F{SFC_C + 2})', EUR, BOLD)
put(SR, f'C{SFC_CT}', 'Promotion aktiv (1 = ja) →', None, BOLD)
# zulässiger CI-Nachlass (gleicher % für alle Kunden): (Operating profit ohne CI-Effekt − Ziel-ROI × Investment) ÷ Umsatz mit Promotion
_rev_cust = f'(SUM(B{SFC_C}:B{SFC_C + 2})*26*(1+$I${SFC_PT}/26/$G${SFC_PT}))'
_op_noci = f"('P&L Forecast'!$E$26-F{SFC_CT})"
put(SR, f'H{SFC_CT}', 'max. CI-Nachlass →', None, BOLD)
put(SR, f'I{SFC_CT}', f"=MAX(0,({_op_noci}-{EFF[('roiz', PLAN_ROUND)]}*'P&L Forecast'!$E$32)/{_rev_cust})", PCT, BOLD)
put(SR, f'J{SFC_CT}', f"=MAX(0,({_op_noci}-Parameter!$B$49*'P&L Forecast'!$E$32)/{_rev_cust})", PCT, BOLD)
put(SR, f'D{SFC_CT}', f'=IF(OR(ABS(F{SFC_PT}-1)>0.001,COUNTIF(E{SFC_C}:E{SFC_C + 2},"heavy*")>0),1,0)', NUM, BOLD, None,
    'Aktiv, sobald eine Mengenänderung (Promotion/Forecast) eingetragen ist oder ein Kunde Heavy bekommt. Middle = Niveau R3 (keine Zusatzmenge). Dann Safety-stock-Zuschlag (Annahmen B92) für Komponenten und Fertigware.')
for j, t in ((7, 'Break-even Mehrvolumen = CI-Nachlass ÷ Margenquote'), (8, 'Hinweis Promotion-Leitfaden'),
             (9, f'Mindest-CI für ROI-Ziel R{PLAN_ROUND} (Tab Finance)'), (10, 'Break-even-CI (darunter: keine Promotion, Annahmen B93)'), (11, 'Bewertung des eingetragenen CI')):
    c = SR.cell(row=SFC_C - 1, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
    c.alignment = Alignment(wrap_text=True, vertical='center')
_big = max(CUST, key=lambda c_: cust[c_]['Revenue per week'])
for j, cn in enumerate(CUST):
    r = SFC_C + j
    put(SR, f'G{r}', f'=IF(D{r}="","",MAX(0,(C{r}-D{r})/C{r})/($H${SFC_PT}/$G${SFC_PT}))', PCT)
    put(SR, f'I{r}', f'=IF($F${SFC_PT}=1,"",C{r}*(1-$I${SFC_CT}))', '0.0000', BOLD)
    put(SR, f'J{r}', f'=IF($F${SFC_PT}=1,"",C{r}*(1-$J${SFC_CT}))', '0.0000')
    put(SR, f'K{r}', f'=IF($F${SFC_PT}=1,"keine Mengenänderung eingetragen",IF(D{r}="","→ CI nach Calculate in Spalte D eintragen",IF(D{r}>=I{r},"✓ Deal – ROI-Ziel erreichbar",IF(D{r}>=J{r},"knapp: lohnt, Ziel verfehlt","✗ keine Promotion bei diesem Kunden"))))', None, BOLD)
    put(SR, f'H{r}', (f'="Größter Kunde ({pc(cust[cn]["Revenue per week"] / sum(cust[x]["Revenue per week"] for x in CUST), 0)} Umsatz): Promotion zuerst hier."' if cn == _big
                      else f'="Kleinerer Kunde ({pc(cust[cn]["Revenue per week"] / sum(cust[x]["Revenue per week"] for x in CUST), 0)} Umsatz): nur, wenn das Mehrvolumen den Break-even sicher übertrifft – sonst viel Unruhe für wenig Ertrag."'), None, F(color='595959'))
# Bedarfsfaktor je Komponente
SR[f'A{SFC_K - 1}'] = 'Bedarfsfaktor je Komponente nach Litern (→ Lot & Trade Unit B, SCM Rechnung F)'
SR[f'A{SFC_K - 1}'].font = BOLD
for i, s_ in enumerate(range(FIRST, LAST + 1)):
    r = SFC_K + i
    _rows = [SFC_P + k for k, pn in enumerate(FG_ORDER) if COMP_USE[s_](pn)]
    put(SR, f'A{r}', COMPN[s_] if isinstance(COMPN, dict) else COMPN[i], None, F())
    put(SR, f'B{r}', '=(' + '+'.join(f'E{q}*L{q}' for q in _rows) + ')/(' + '+'.join(f'B{q}*L{q}' for q in _rows) + ')', '0.000', BOLD)
    put(SR, f'C{r}', 'Produkte: ' + ', '.join(FG_ORDER[q - SFC_P] for q in _rows), None, F(color='595959'))
# Kapazität Abfüllung und Produktionskosten
_bl3 = BL[FIN_ROUND]
SR[f'A{SFC_L - 1}'] = 'Abfüllung: Last und Produktionskosten aus Forecast und Produktionsintervallen (→ P&L Produktionskosten)'
SR[f'A{SFC_L - 1}'].font = BOLD
_cap = [(0, 'Volumenfaktor gesamt nach Litern (Abfüllung läuft in Liter/h; auch Energie/Wasser, Warenausgang)', f'=L{SFC_PT}', '0.000', None),
        (1, f'Laufzeit Abfüllung R{FIN_ROUND} (h/Wo)', _bl3['Run time per week (hours)'], NUM1, BLUE),
        (2, f'Rüstzeit R{FIN_ROUND} (h/Wo)', _bl3['Changeover time per week (hours)'], NUM1, BLUE),
        (3, f'Ungenutzte Kapazität R{FIN_ROUND} (h/Wo)', _bl3['Unused capacity per week (hours)'], NUM1, BLUE),
        (4, f'Overtime R{FIN_ROUND} (h/Wo)', _bl3['Overtime per week (hours)'], NUM1, BLUE),
        (5, 'Δ Laufzeit (h/Wo) = Laufzeit × (Faktor − 1)', f'=B{SFC_L + 1}*(B{SFC_L}-1)', NUM1, None),
        (6, 'Δ Rüstzeit durch Produktionsintervalle (h/Wo)', f"='SCM Rechnung'!K{FGP_TOT + 1}-'SCM Rechnung'!E{FGP_TOT + 1}", NUM1, None),
        (7, 'Δ Overtime (h/Wo, 2 Schichten): Mehrlast über die freie Kapazität bzw. Last über 80 h + bisherige Spitzen; Minderlast senkt Overtime',
         f'=MAX(B{SFC_L + 4}+IF(B{SFC_L + 5}+B{SFC_L + 6}>0,MAX(0,B{SFC_L + 5}+B{SFC_L + 6}-B{SFC_L + 3}),MAX(B{SFC_L + 5}+B{SFC_L + 6},-B{SFC_L + 4})),IF(B{SFC_L + 1}+B{SFC_L + 5}+B{SFC_L + 2}+B{SFC_L + 6}+{_bl3["Breakdown time per week (hours)"]:.4f}>80,B{SFC_L + 1}+B{SFC_L + 5}+B{SFC_L + 2}+B{SFC_L + 6}+{_bl3["Breakdown time per week (hours)"]:.4f}-80+B{SFC_L + 4},0))-B{SFC_L + 4}', NUM1, None),
        (8, f'Mixer variable Kosten R{FIN_ROUND} (€/Runde)', FINR['Gross margin - Cost of goods sold - Production costs - Mixer variable costs'], EUR, BLUE),
        (9, 'Δ Produktionskosten €/Runde = Overtime (bzw. 3. Schicht) − Increase speed + Mixer variabel × (Faktor − 1)',
         f'=IF({EFF["shifts"]}>=3,100000-B{SFC_L + 4}*Parameter!$B$18*26,(B{SFC_L + 7}-IF({EFF["speed"]}="ja",B{SFC_L + 20},0))*Parameter!$B$18*26)+B{SFC_L + 8}*(B{SFC_L}-1)', EUR, BOLD)]
_n_in = round(FINR['Operating profit - Indirect cost - Handling costs - Inbound permanent employees'] / 20000)
_n_out = round(FINR['Operating profit - Indirect cost - Handling costs - Outbound permanent employees'] / 20000)
_fl_in = FINR['Operating profit - Indirect cost - Handling costs - Inbound flexible manpower'] / 42 / 26
_fl_out = FINR['Operating profit - Indirect cost - Handling costs - Outbound flexible manpower'] / 42 / 26
_base_tu = '+'.join(f"'{DSN}'!E{q}/'{DSN}'!D{q}" for q in range(FIRST, LAST + 1))
_cap += [
    (19, 'Overtime gesamt h/Wo mit Forecast (2 Schichten)', f'=B{SFC_L + 4}+B{SFC_L + 7}', NUM1, BOLD),
    (20, 'Increase speed spart h/Wo = MIN(Last über 80 h, Laufzeit × (1 − 1/1,1)) – Spitzen-Overtime bleibt (R1/R2: ohne Speed nur +0,5 h)', f'=MIN(MAX(0,B{SFC_L + 10}-80),(B{SFC_L + 1}+B{SFC_L + 5})*(1-1/1.1))', NUM1, None),
    (21, 'Increase speed: Ersparnis €/Runde (lohnt ab 15.000 €)', f'=B{SFC_L + 20}*Parameter!$B$18*26', EUR, BOLD),
    (10, 'Benötigte Linienzeit h/Wo = Lauf + Rüsten + Störung (mit Forecast)', f'=B{SFC_L + 1}+B{SFC_L + 5}+B{SFC_L + 2}+B{SFC_L + 6}+{_bl3["Breakdown time per week (hours)"]:.4f}', NUM1, BOLD),
    (11, 'Regelzeit h/Wo = Schichten × 40 (Tab Operations)', f'={EFF["shifts"]}*40', NUM1, None),
    (12, 'Auslastung Abfüllung (≤ 100 % ohne Overtime-Spitzen)', f'=B{SFC_L + 10}/B{SFC_L + 11}', PCT, BOLD),
    (13, f'Wareneingang R{FIN_ROUND} (h/Wo)', RMW['Hours per week'], NUM1, BLUE),
    (14, 'Wareneingang-Faktor = Paletten/IBC je Woche mit Forecast ÷ Ist', "=SUM('Lot & Trade Unit'!D5:D9)/(" + _base_tu + ")", '0.000', None),
    (15, 'Wareneingang h/Wo mit Forecast', f'=B{SFC_L + 13}*B{SFC_L + 14}', NUM1, BOLD),
    (16, f'Warenausgang R{FIN_ROUND} (h/Wo)', FGW['Hours per week'], NUM1, BLUE),
    (17, 'Warenausgang h/Wo mit Forecast = Ist × Volumenfaktor', f'=B{SFC_L + 16}*B{SFC_L}', NUM1, BOLD),
    (18, 'Δ Handling €/Runde = Δ FTE × 20 k + Δ Flex-Stunden × 42 € × 26 (→ P&L)',
     f'=({EFF["fte_in"]}-{_n_in})*20000+IF(B{SFC_L + 15}-B{SFC_L + 13}>0,MAX(0,B{SFC_L + 15}-B{SFC_L + 13}-({EFF["fte_in"]}-{_n_in})*40),MAX(B{SFC_L + 15}-B{SFC_L + 13},-{_fl_in:.2f}))*42*26'
     f'+({EFF["fte_out"]}-{_n_out})*20000+IF(B{SFC_L + 17}-B{SFC_L + 16}>0,MAX(0,B{SFC_L + 17}-B{SFC_L + 16}-({EFF["fte_out"]}-{_n_out})*40),MAX(B{SFC_L + 17}-B{SFC_L + 16},-{_fl_out:.2f}))*42*26', EUR, BOLD),
]
for k, lab, v, fmt, font in _cap:
    SR.cell(row=SFC_L + k, column=1, value=lab).font = F()
    put(SR, f'B{SFC_L + k}', v, fmt, font)

# ---- F) Promotion-Leitfaden: was das Modell automatisch macht und was jeder Bereich tun muss
LF0 = SFC_L + 25
SR[f'A{LF0}'] = 'F) Promotion-Leitfaden je Bereich – Status im Modell'
SR[f'A{LF0}'].font = BOLD
for j, t in enumerate(['Bereich', 'Maßnahme laut Leitfaden', 'Im Modell', 'Status / Empfehlung'], 1):
    c = SR.cell(row=LF0 + 1, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
_P = f'$D${SFC_CT}'
_lf = [
    ('Sales', 'Promotional pressure zuerst Medium, Heavy erst bei stabiler Produktion', 'Eingabe je Kunde (oben, Spalte E)',
     f'=IF({_P}=0,"keine Promotion eingetragen","Promotion aktiv – Heavy nur, wenn Planerfüllung ≥ 90 % (R{FIN_ROUND}: {pc(BL[FIN_ROUND]["Production plan adherence (%)"])}) und Service > Zusage")'),
    ('Sales', 'Promotion beim größten Kunden (≈ 50 % Volumen) bündeln', 'Spalte H je Kunde, Break-even Spalte G', f'="Größter Kunde: {_big}."'),
    ('Sales', 'Promotion horizon Middle (4 Wo) oder Long – nie Short', 'Extension b (laut Levels-PDF evtl. noch nicht verfügbar)', '="Falls im Spiel wählbar: Middle oder Long."'),
    ('Sales', 'Forecast für den Promotion-Zeitraum +5 bis +10 %', 'Mengenänderung je Produkt (oben), Check ±10 %',
     f'=IF(F{SFC_PT}>1.1,"⚠ über +10 % (Spielregel)",IF({_P}=1,"✓ eingetragen: Faktor "&TEXT(F{SFC_PT},"0.00"),"offen"))'),
    ('Sales', 'Rest-Haltbarkeit bei intensiver Promotion defensiv halten', 'Tab Sales (75 %), Haltbarkeits-Check FG',
     '="Nicht über 75 % erhöhen – Promotion-Spitzen + längere Lagerung erhöhen Obsoletes (R3: 16,9 k)."'),
    ('Supply Chain', 'Safety stock Komponenten und Fertigware +10–15 %', 'Automatisch: Zuschlag Annahmen B92 bei aktiver Promotion',
     f'=IF({_P}=1,"✓ aktiv: +"&TEXT(Parameter!$B$48,"0%")&" auf Komponenten- und FG-SS (SCM Rechnung)","greift, sobald Promotion eingetragen ist")'),
    ('Supply Chain', 'Lots kleiner, Frozen period kürzer (Agilität)', 'Lots: Lot-Optionen in Wochen, Mengen wachsen mit dem Forecast',
     '="Lots in Wochen halten (Mengen skalieren automatisch). Frozen period NICHT kürzen: R3 mit 2 Wo → Planerfüllung −2,7 Pkt, Overtime +2 h/Wo, Service −1 Pkt."'),
    ('Operations', 'Schichtkapazität hochfahren / präventive Wartung', 'Schichten: automatisch 3, wenn Overtime > 100 k/Runde; Wartung A little',
     f"=\"Overtime mit Forecast ≈ \"&TEXT(B{SFC_L + 4}+B{SFC_L + 7},\"0.0\")&\" h/Wo → \"&IF((B{SFC_L + 4}+B{SFC_L + 7})*Parameter!$B$18*26>100000,\"3. Schicht lohnt\",\"2 Schichten reichen\")&\". Lager RM/FG passen sich automatisch an (Tab Operations).\""),
    ('Purchasing', 'Zuverlässige Lieferanten, Lieferfrequenz Verpackung erhöhen', 'Lot-Optimierung: bei mehr Volumen kleinere Lots (Wochen) → mehr Lieferungen, weniger RM-Spitze',
     "=\"PET-Lot \"&TEXT('Supply Chain'!E12,\"0.0\")&\" Wo (\"&TEXT('Lot & Trade Unit'!Z6,\"0.0\")&\" Lieferungen/Runde). Lots nicht fest überschreiben, sonst passt sich die Frequenz nicht an. Dalima High, Mono/Brit-Pack-Regel.\""),
    ('Supply Chain', 'Produktionsintervall für Schnelldreher auf 2–3 Wochen verlängern', 'Am Production interval tool kalibriert: Schnelldreher eher kürzer, Langsamdreher länger; Grenze Haltbarkeit',
     f"=\"Nicht pauschal verlängern: 10 Tage sind schon 2 Wochen. Tool-Kosten Ist \"&TEXT('SCM Rechnung'!M{FGP_TOT},\"#,##0\")&\" → Modell \"&TEXT('SCM Rechnung'!N{FGP_TOT},\"#,##0\")&\" €/Jahr. Längere Intervalle für Orange PET erhöhen den FG-Bestand stärker als sie Rüstkosten sparen.\""),
    ('Supply Chain', 'Safety stock Fertigware 1,5–2 Wochen', 'Basis 2,0 (C-power PET 2,25), +10 % bei Promotion',
     "=\"Im Modell: \"&'Supply Chain'!G22&\" Wo.\""),
    ('Operations', 'Overtime/Zusatzschicht für Promotion-Spitzen; Increase speed', 'Automatisch: 3. Schicht ab 100 k Overtime, Increase speed ab 15 k Ersparnis',
     f"=\"Overtime mit Forecast \"&TEXT(B{SFC_L + 19},\"0.0\")&\" h/Wo, Increase speed spart \"&TEXT(B{SFC_L + 21},\"#,##0\")&\" € → \"&IF(B{SFC_L + 21}>15000,\"Increase speed ja\",\"nein\")&\". FTE Warenausgang/-eingang passen sich an (Tab Operations).\""),
]
for k, (ber, mass, mod, st) in enumerate(_lf):
    r = LF0 + 2 + k
    put(SR, f'A{r}', ber, None, BOLD)
    put(SR, f'B{r}', mass, None, F())
    put(SR, f'C{r}', mod, None, F(color='595959'))
    put(SR, f'D{r}', st, None, BOLD)
    for col in 'BCD':
        SR[f'{col}{r}'].alignment = WRAP

SR.freeze_panes = 'B4'

# ---------------------------------------------------------------- Forecast vs Ist (Finance): archivierter Team-Forecast gegen FinanceReport/Export
LESSONS = {  # Runde -> Position -> Ursache / Lehre (nach jeder Runde ergänzen)
    2: {
        'Umsatz (Contracted sales revenue)': 'Nachfrage unverändert, aber höhere Verkaufspreise (z. B. Fressie Orange 1 l 0,4215 → 0,4408 €): Sales hat die Kundenverträge geändert. War nicht als Δ manuell eingetragen.',
        'Bonus / Penalties': 'Bonus halbiert (66,7 → 33,4 k) bei fast gleichem Service level – Folge der neuen Kundenverträge (höhere Zusagen).',
        'Einkauf (Purchase value inkl. Transport)': 'Purchasing-Modell trifft (+0,6 %). Transportformel Supplier-Info × 1,10 für alle 5 Lieferanten bestätigt; Lots im Spiel größer als geplant (siehe B).',
        'Produktionskosten': 'Overtime 2,1 → 2,6 h/Wo (+3,3 k Flex): Increase speed lief R2 nicht mehr (Laufzeit 53,6 → 59,8 h/Wo); Mixer variabel +1,7 k.',
        'Overhead (Energie, Wasser, Sonstiges)': 'Längere Laufzeit der Linie ohne Increase speed → Energie +2,3 k, Sonstiges +3,5 k. Nicht modelliert.',
        'Zinsen Komponentenbestand': 'RM-Bestand höher als geplant (PET 3,3 statt 2,5 Wo, siehe B).',
        'Zinsen Fertigwarenbestand': 'Fertigware leicht gesunken (FG Ø 911 statt 945 Paletten).',
        'Overflow RM': 'Forecast: „Spitze 832 ≤ 900 → Overflow wie R1“. Ist Ø 769 statt Plan 593 Paletten: im Spiel liefen SS PET ≈ 2,1 Wo (R1-Wert) und größere Lots. Lehre: SCM-Eingaben nach dem Eintragen im Spiel per Screenshot prüfen; Overflow jetzt mit Sägezahn-Formel.',
        'Palettenplätze FG': 'Team stellte 1.200 statt 1.300 Plätze ein (Modell R2 rechnete noch mit 1.300) – richtige Entscheidung.',
        'Overflow FG': 'Folge der 1.200 Plätze: Platzersparnis 10 k ≫ Overflow +1,0 k. Teil E hatte bei 1.200 ≈ 5,0 k erwartet (zu vorsichtig) → mit R2 neu kalibriert.',
        'Verschrottung / Obsoletes': 'Obsoletes je Produkt gestiegen (Orange 1 l 1,3 → 3,9 %). Ursache offen – Sales/SCM: neue Rest-Haltbarkeits-Zusagen in den Kundenverträgen?',
        'Handling (Wareneingang/-ausgang)': 'Wareneingang-Flex 13,4 → 31,2 k €, Stunden 63,8 → 77,7 h/Wo bei gleicher Palettenzahl → Raw materials inspection (Ops, R2 neu). Inspection selbst nur 0,5 k.',
        'Administration': 'Weniger Bestellungen – wie geplant.',
        'Projektkosten': 'Forecast nahm an, Projekte fallen nur einmal an. Ist: SMED 10 k erneut + Training 4 k → Projekte kosten je Runde, solange aktiv. Increase speed (15 k) wurde abgewählt.',
        'Zinsen (Zahlungsziele)': '7,5 % auf die viel kleinere Payment-terms-Position (siehe unten).',
        'Investment: Stock': 'RM höher, FG niedriger als geplant – netto fast getroffen.',
        'Investment: Payment terms': 'Purchasing erklärt ≈ −112 k. Selbst wenn alle Lieferanten volle 8 Wo ab Lieferung gälten (≈ 257 k Verbindlichkeiten), müssten die Forderungen von ≈ 4,1 auf ≈ 3,1 Wochenumsätze gefallen sein → Sales hat vermutlich das Kunden-Zahlungsziel verkürzt. Bitte bestätigen.',
        'Operating profit': 'Sales (+84 k Umsatz netto) und Zahlungsziele (+12,9 k Zins) überdecken die nicht modellierten Mehrkosten (Handling +20 k, Projekte +14 k, Overflow RM +9,6 k, Verschrottung +6,4 k, Overhead/Produktion +10,9 k).',
        'Investment': 'Fast vollständig Payment terms.',
        'ROI': 'Die vom Modell gerechneten Zeilen (Einkauf, Administration, Bestand, Lagerplätze) lagen im Rahmen. Die Abweichung kommt aus Zeilen, die kein Bereich als Δ manuell eingetragen hatte (Sales-Verträge, Projekte, Inspection).',
    }}
LESSONS[3] = {
    'Umsatz (Contracted sales revenue)': 'Höher als Forecast (+33 k): Sales-Verträge (Preise) – wieder nicht als Δ manuell eingetragen.',
    'Bonus / Penalties': 'Bonus 33,4 → 1,8 k: Service aller Kunden −0,7 bis −1,2 Pkt (95,0–95,3 %). Ursachen: Planerfüllung 90,8 → 88,1 % (Frozen period 2), FG-Safety-stock bei 3 Produkten 1,5 Wo (FG-Bestand dort −0,2 bis −0,3 Wo), Mango-Rejects 6,3 %.',
    'Einkauf (Purchase value inkl. Transport)': 'Gut getroffen (+0,3 %). Dalima kostet 80,6 k statt NO8DO 75,0 k (R4-Calculate zeigt Vertrags-CI ≈ 1,0221 – der Mehrpreis kommt aus Dalimas höherem Grundpreis und Transport aus Nigeria).',
    'Produktionskosten': 'Flex manpower 18,4 → 32,7 k: Overtime 2,6 → 4,6 h/Wo bei sinkender Planerfüllung (Frozen period 2).',
    'Overflow RM': 'Ø 693 statt Plan ≈ 536 Paletten (Lots/SS im Spiel größer, z. B. PET-Bestellung 2,6 statt 2,0 Wo) → 2,1 k statt ≈ 0. Trotzdem 14,0 → 2,1 k.',
    'Overflow FG': '1.050 Plätze: Ø 870, Overflow 1,8 % = 6,0 k – unter dem Forecast (10,7 k).',
    'Verschrottung / Obsoletes': 'Leicht gesunken (19,5 → 16,9 k).',
    'Handling (Wareneingang/-ausgang)': 'Wareneingang-Flex 31,2 → 16,6 k (Stunden 77,7 → 65,5 h/Wo), Warenausgang +3,7 k.',
    'Zinsen (Zahlungsziele)': 'Payment-terms-Position −36 k statt +59 k: Zahlungsziele (Kunden/Lieferanten) – größter ROI-Hebel R3, nicht im Forecast.',
    'Investment: Payment terms': 'Siehe Zinsen: −95 k gegenüber Forecast. Gehört als Δ manuell in den Forecast.',
    'Operating profit': '+7,9 k über Forecast: Umsatz +33 k und Lager/Handling besser, aber Bonus −31,6 k und Overtime +14 k.',
    'ROI': '8,68 % statt 8,26 %: vor allem kleineres Investment (Zahlungsziele). Modellierte Zeilen (Einkauf, Lager, Plätze) trafen.',
}
LESSONS[4] = {
    'Umsatz (Contracted sales revenue)': 'Forecast-Fehler im Modell: Vergleich mit dem attained CI (enthält den Bonus). Der vertragliche CI blieb gleich (LAND, Dominicks exakt 0,0 €; F&G −0,8 k). „Middle“ war unverändert, keine Zusatznachfrage.',
    'Bonus / Penalties': 'Service aller Kunden 96,1–96,6 % (R3 95,0–95,3 %) → Bonus 1,8 → 21,1 k; Annahme war halber R2-Bonus (17,6 k).',
    'Einkauf (Purchase value inkl. Transport)': 'Modell: −1,0 k, Ist −5,3 k. Brit Pack und Dalima High günstiger als gerechnet (weniger Rejects = weniger Menge: Mango −2,4 k, Orange −2,4 k).',
    'Produktionskosten': 'Overtime 4,6 → 3,2 h/Wo (−10,1 k Flex); Annahme Frozen period 3 = −14,3 k war zu hoch.',
    'Zinsen Komponentenbestand': 'RM-Bestand höher als geplant: Das Spiel bestellt mehr als das eingetragene Lot (Überhang PET +0,5, Orange +0,4, Pack +0,6, Mango +1,0 Wo).',
    'Overflow RM': 'Ø 632 statt Plan 554 Paletten – fast ganz der Lot-Überhang. Der in V1 genannte „R3-Fall“ (+36 %, 13,8 k) trat nicht ein: Er beruhte großteils darauf, dass für R3 PET-SS 1,0 archiviert war, im Spiel aber ≈ 1,5–1,7 lief.',
    'Overflow FG': 'Getroffen (5,9 statt 5,6 k).',
    'Verschrottung / Obsoletes': 'Orange PET 218 → 37 €/Wo und Orange 1 l 687 → 405 (kürzere Intervalle), C-power 1 l 44 → 122 (Intervall 5 → 10).',
    'Handling (Wareneingang/-ausgang)': 'Nicht im Forecast: Wareneingang-Flex 16,6 → 23,7 k (Last 65,5 → 68,9 h/Wo, u. a. mehr Inspection und Mango-Lieferungen). Die V1-Begründung „Intake 3 Tage reicht ohne Flex“ war falsch – sie ließ Bereitstellung und 20 h/Wo Aufräumen weg.',
    'Investment: Stock': 'RM-Ersparnis überschätzt (Lot-Überhang nicht gerechnet): −6,4 k statt −19,1 k.',
    'Investment: Payment terms': 'Besser als Forecast (−41,6 k statt −33,0 k); Ursache im Export nicht trennbar.',
    'Operating profit': 'Nur +0,6 k Abweichung, aber Summe sich aufhebender Fehler: Bonus +3,5 k, Einkauf +4,3 k, Obsoletes +2,2 k, gegen Handling −5,6 k, Produktion −4,4 k.',
    'ROI': '9,85 % = Forecast. Kein Beweis für das Modell: Einzelzeilen weichen bis ±13 k ab und gleichen sich aus.',
}
_KALIB4 = ['Lot-Überhang (Ist-Bestellmenge − eingetragenes Lot, R4 gemessen) in Lieferungen, Ø-Bestand, RM-Plätzen und Investment Stock eingerechnet (Lot & Trade Unit Spalte AI). Plan-Ø R4 damit 607 × 1,05 = 637 vs. Ist 632.',
           'Contract index je Kunde = vertraglicher CI ohne Bonus. Vorher wurde der attained CI verglichen; R4 hätte das ≈ −21 k Scheinverlust erzeugt.',
           'Produktionsintervalle: Anlaufverlust je Lauf aus dem Export (je Produkt, R2–R4 stabil: 68–134 €), Changeover einheitlich. Die Schätzung „PET-Lauf 484 €, 1-l-Lauf 213 €“ ist verworfen: Die Ist-Rüstzeit stieg nur 10,5 → 10,7 h/Wo, das Tool hatte 8,5 → 9,2 h gezeigt.',
           'Verträge R4: Brit Pack (CI 1,0208), Dalima High (CI 1,0301). Manuelle P&L-Annahmen (Bonus, Overtime) zurückgesetzt – sie stecken jetzt im Ist.',
           'Intake time: Wirkung auf Flex und RM-Bestand bleibt ungerechnet; keine Aussage „ohne Flex“ mehr.',
           'Neu: Tab Extension b (Inflate PET, Fertigwarenlager auslagern) mit Eingabefeldern.']
_KALIB3 = ['Mango: Dalima ist laufender Vertrag (CI ≈ 1,0221 = R4-Calculate High 1,0301 − 0,008), NO8DO nur noch Kandidat. Quality-Hebel rechnet jetzt Rejects wie ausgefallene Lieferungen (Nachlieferung + eine Lead time ungedeckt).',
            'Safety stock aller Komponenten mit der gelieferten Liefertreue R3 (Vorlesungsformel, CSL 99 %).',
            'Frozen period zurück auf 3 Wo (R3: Planerfüllung −2,7 Pkt, Overtime +2 h/Wo, Service −1 Pkt).',
            'Lots wieder aus der Lot-Optimierung (R3 waren sie fest).',
            'Extension a: Dual sourcing, Promotional pressure, Forecast, Category management, Resource selection als Entscheidungszeilen.']
KALIB = {  # Runde -> was im Modell für die nächste Runde angepasst wurde
    2: ['Liefertreue: Zusage nie senken (Parameter B38 = 0). Erhöhung wirkt nur zu ~50 % (B37). Grund: NO8DO 92 → 86 % → geliefert 84 → 72,6 %.',
        'Liefertreue-Lücke (vereinbart − geliefert, B17 = 2,2 Pkt) gilt jetzt auch für zertifizierte Kandidaten (Philyp 96 → 93,9 %).',
        'Free-capacity-Abschlag (B29) 4 → 8 Pkt (NO8DO R1/R2).',
        'Transport: Fix = Supplier-Info × 1,10, variabel aus dem Ist je Lieferung – an allen 5 Lieferanten bestätigt; Annahmen B11/B12 entfallen.',
        'Projektkosten fallen je Runde an, solange das Projekt aktiv ist (SMED 10 k, Training 4 k).',
        'Overflow RM: erwarteter Overflow aus Spitze, Ø und Plätzen (Sägezahn wie FG) statt „wie Vorrunde“.',
        'FG-Lager (Ops Rechnung, Teil E) mit R2-Daten neu kalibriert (1.200 Plätze, Ø 911, Overflow 1,5 k).',
        'Supply Chain: Ist-Spalte zeigt jetzt die im Spiel gelaufenen Werte (aus dem Export abgeleitet). Nach dem Eintragen im Spiel Screenshot gegen „Wert fürs Spiel“ prüfen.',
        'Sales/Finance: Kunden-Zahlungsziel und neue Kundenverträge bestätigen und im Tab Sales bzw. als Δ manuell eintragen.']}
KALIB[3] = _KALIB3
KALIB[4] = _KALIB4
FV = wb.create_sheet('Forecast vs Ist')
FV['A1'] = 'Forecast vs. Ist je Runde – was hat das Modell vorhergesagt, was ist passiert, was lernen wir?'
FV['A1'].font = TITLE
for col, w in zip('ABCDEFGH', [42, 15, 15, 15, 10, 24, 14, 110]):
    FV.column_dimensions[col].width = w
FV_ROI_ROW, FV_RD = None, None
_done = sorted(int(k) for k in ARCH if int(k) <= FIN_ROUND)
if not _done:
    FV['A3'] = 'Noch kein Forecast archiviert: build_purchasing.py mit der gespeicherten Excel der letzten Runde als 4. Argument laufen lassen.'
else:
    FV_RD = _done[-1]
    A_, FA_ = ARCH[str(FV_RD)], FIN_ALL[FV_RD]
    LES = LESSONS.get(FV_RD, {})
    FV['A2'] = (f"Runde {FV_RD}: Forecast = P&L Forecast der Team-Excel {A_['quelle']} (Stand {A_['stand']}), Ist = FinanceReport bzw. Export. "
                'Δ = Ist − Forecast. Bewertung aus Sicht ROI: ▲ besser, ▼ schlechter, ✓ = innerhalb ±2 % bzw. 1.000 €.')
    FV['A2'].font = F(italic=True)
    FV['A2'].alignment = WRAP
    FV.merge_cells('A2:H2')
    FV.row_dimensions[2].height = 30

    def fvhead(r_, labels):
        for j, t in enumerate(labels, 1):
            c = FV.cell(row=r_, column=j, value=t)
            c.font = BOLD
            c.fill = HEAD
            c.border = BOX
            c.alignment = Alignment(wrap_text=True, vertical='center')
        FV.row_dimensions[r_].height = 30

    def fvtitle(r_, t):
        FV[f'A{r_}'] = t
        FV[f'A{r_}'].font = Font(name=ARIAL, size=12, bold=True)

    # A) P&L
    fvtitle(4, f'A) P&L Runde {FV_RD}: Forecast vs. Ist')
    fvhead(5, ['Position', f'Forecast R{FV_RD}', f'Ist R{FV_RD}', 'Δ Ist − Forecast', 'Δ %', 'Bewertung', 'Verantwortlich', 'Ursache / Lehre'])
    UP = {'Umsatz (Contracted sales revenue)', 'Bonus / Penalties', 'Realized revenue', 'Gross margin', 'Operating profit'}
    CALC = {'Realized revenue': 'Realized revenue', 'Gross margin': 'Gross margin', 'Indirekte Kosten': 'Operating profit - Indirect cost',
            'Operating profit': 'Operating profit', 'Investment': 'Investment'}
    r = 6
    for row_, lab, key, dm, man, owner, why, bold in PL:
        fc = A_['pl'].get(lab)
        ist = FA_.get(CALC.get(lab, key))
        if fc is None or ist is None:
            continue
        put(FV, f'A{r}', lab, None, BOLD if bold else F())
        put(FV, f'B{r}', fc, EUR, BLUE)
        put(FV, f'C{r}', ist, EUR, BLUE)
        put(FV, f'D{r}', f'=C{r}-B{r}', EUR, BOLD if bold else None)
        put(FV, f'E{r}', f'=IF(B{r}=0,"",D{r}/ABS(B{r}))', PCT)
        good = f'D{r}>0' if lab in UP else f'D{r}<0'
        put(FV, f'F{r}', f'=IF(ABS(D{r})<=MAX(1000,0.02*ABS(B{r})),"✓ getroffen",IF({good},"▲ besser als Forecast","▼ schlechter als Forecast"))', None, BOLD)
        if owner:
            put(FV, f'G{r}', owner, None, Font(name=ARIAL, size=10, bold=True, color='FFFFFF'), PatternFill('solid', fgColor=DEPT[owner]))
        put(FV, f'H{r}', LES.get(lab, ''), None, F(color='404040'), None if LES.get(lab) or bold else YELLOW)
        FV[f'H{r}'].alignment = WRAP
        if len(LES.get(lab, '')) > 110:
            FV.row_dimensions[r].height = 15 * (len(LES[lab]) // 110 + 1)
        r += 1
    FV_ROI_ROW = r
    put(FV, f'A{r}', 'ROI', None, Font(name=ARIAL, size=11, bold=True))
    put(FV, f'B{r}', A_['roi'], PCT2, Font(name=ARIAL, size=11, bold=True, color='0000FF'))
    put(FV, f'C{r}', FA_['ROI'], PCT2, Font(name=ARIAL, size=11, bold=True, color='0000FF'))
    put(FV, f'D{r}', f'=C{r}-B{r}', PCT2, BOLD)
    put(FV, f'F{r}', f'=IF(ABS(D{r})<0.001,"✓ getroffen",IF(D{r}>0,"▲ besser als Forecast","▼ schlechter als Forecast"))', None, BOLD)
    put(FV, f'H{r}', LES.get('ROI', ''), None, F(color='404040'))
    FV[f'H{r}'].alignment = WRAP
    FV.row_dimensions[r].height = 30
    _pt = lambda x: f'IF({x}<{BANDS[0]},10,IF({x}<{BANDS[1]},{PTS[0]},IF({x}<{BANDS[2]},{PTS[1]},IF({x}<{BANDS[3]},{PTS[2]},{PTS[3]}))))'
    put(FV, f'A{r + 1}', 'Notenstufe (Punkte)', None, BOLD)
    put(FV, f'B{r + 1}', '=' + _pt(f'B{r}'), NUM, BOLD)
    put(FV, f'C{r + 1}', '=' + _pt(f'C{r}'), NUM, BOLD)
    put(FV, f'D{r + 1}', f'=C{r + 1}-B{r + 1}', NUM, BOLD)
    _dv = sorted(((FA_.get(k_) - A_['pl'][l_], l_) for _r, l_, k_, *_x in PL if not k_.startswith('=') and l_ in A_['pl'] and FA_.get(k_) is not None
                  and not l_.startswith('Investment')), key=lambda t: -abs(t[0]))
    FV[f'A{r + 2}'] = ('Größte Abweichungen im Operating profit: ' + ' · '.join(f"{l_} {'+' if d_ > 0 else '−'}{de(abs(d_) / 1000)} k" for d_, l_ in _dv[:6])
                       + '. → Was ein Bereich im Spiel ändert, muss er vorher als Δ manuell eintragen.')
    FV[f'A{r + 2}'].font = F(italic=True, color='C00000')
    FV.merge_cells(f'A{r + 2}:H{r + 2}')

    # B) Treiber je Komponente
    r = r + 4
    fvtitle(r, 'B) Treiber je Komponente: Plan (SCM Rechnung der Team-Excel) vs. Ist (Export)')
    _pl_ = A_['drv']
    _names = [c_[0] for c_ in COMPS]
    fvhead(r + 1, ['Lots & Bestand', 'Lot Plan [TU]', 'Lot Ist [TU] = Order size ÷ TU', 'Lieferungen Plan', 'Lieferungen Ist', 'Bestand Plan [Wo] = SS + Lot/2', 'Bestand Ist [Wo]', 'Befund'])
    r += 2
    for i, k in enumerate(_names):
        d_, c_ = _pl_.get(k), comp.get((k, FV_RD))
        if not d_ or not c_:
            continue
        lot_i = c_['Order size'] / COMPS[i][4]
        st_p = (d_['ss_wk'] or 0) + (d_['lot_wk'] or 0) / 2
        msg = []
        if d_['lot_tu'] and abs(lot_i / d_['lot_tu'] - 1) > 0.1:
            msg.append(f"Lot {de(100 * (lot_i / d_['lot_tu'] - 1), 0)} % ggü. Plan")
        if abs(c_['Stock (weeks)'] - st_p) > 0.3:
            msg.append(f"Bestand {'+' if c_['Stock (weeks)'] > st_p else ''}{de(c_['Stock (weeks)'] - st_p)} Wo ggü. Plan")
        put(FV, f'A{r}', k, None, BOLD)
        for col, v, fmt in [('B', d_['lot_tu'], NUM1), ('C', lot_i, NUM1), ('D', d_['deliv'], NUM1), ('E', c_['Order lines previous round'], NUM1),
                            ('F', st_p, NUM1), ('G', c_['Stock (weeks)'], NUM1)]:
            put(FV, f'{col}{r}', v, fmt, BLUE)
        put(FV, f'H{r}', ('⚠ ' + '; '.join(msg) + ' → im Spiel liefen andere Lots/SS als im Modell.') if msg else '✓ wie geplant', None, BOLD if msg else F())
        r += 1
    r += 1
    fvhead(r, ['Lieferant', 'Liefertreue vereinbart', 'Liefertreue erwartet (Modell)', 'Liefertreue geliefert', 'Rejection erwartet', 'Rejection Ist', 'Transport Plan → Ist [€/Runde]', 'Befund'])
    r += 1
    for i, k in enumerate(_names):
        d_, c_ = _pl_.get(k), comp.get((k, FV_RD))
        if not d_ or not c_:
            continue
        msg = []
        if d_['eff'] is not None and c_['Delivery reliability (%)'] < d_['eff'] - 0.02:
            msg.append(f"geliefert {de(100 * (d_['eff'] - c_['Delivery reliability (%)']))} Pkt unter Erwartung")
        if d_['agreed'] is not None:
            msg.append(f"Lücke zur Zusage {de(100 * (d_['agreed'] - c_['Delivery reliability (%)']))} Pkt")
        if d_['transport']:
            dt = c_['Transport costs previous round'] / d_['transport'] - 1
            msg.append(f"Transport {'+' if dt > 0 else ''}{de(100 * dt, 0)} %" + (' (größere/weniger Lieferungen)' if abs(dt) > 0.1 else ''))
        put(FV, f'A{r}', f"{k} · {d_['sup']}", None, BOLD)
        for col, v, fmt in [('B', d_['agreed'], PCT), ('C', d_['eff'], PCT), ('D', c_['Delivery reliability (%)'], PCT), ('E', d_['rej'], PCT2),
                            ('F', c_['Rejection (%)'], PCT2)]:
            put(FV, f'{col}{r}', v, fmt, BLUE)
        put(FV, f'G{r}', f"{de(d_['transport'] or 0, 0)} → {de(c_['Transport costs previous round'], 0)}", None, F())
        put(FV, f'H{r}', '; '.join(msg), None, BOLD if d_['eff'] is not None and c_['Delivery reliability (%)'] < d_['eff'] - 0.02 else F())
        FV[f'H{r}'].alignment = WRAP
        r += 1

    # C) Lager & Projekte
    r += 1
    fvtitle(r, 'C) Lager und Projekte: Plan vs. Ist')
    fvhead(r + 1, ['Größe', 'Plan', 'Ist', 'Δ Ist − Plan', '', '', '', 'Quelle'])
    r += 2
    _rw, _fw = WH.get(('Raw materials warehouse', FV_RD), {}), WH.get(('Finished goods warehouse', FV_RD), {})
    for lab, pl_, ist_, fmt, src_ in [
        ('RM-Palettenplätze', A_['ops'].get('rm'), _rw.get('Capacity'), NUM, 'Plan: Tab Operations · Ist: Export Warehouse'),
        ('RM Ø-Belegung [Paletten]', A_.get('rm_avg'), _rw.get('Usage'), NUM, 'Plan: SCM Rechnung (Ø SS + Lot/2) · Ist: Export Warehouse (Usage)'),
        ('RM Overflow [€]', A_['pl'].get('Overflow RM'), FA_.get('Operating profit - Indirect cost - Stock costs - Overflow raw materials warehouse'), EUR, 'P&L Forecast · FinanceReport'),
        ('FG-Palettenplätze', A_['ops'].get('fg'), _fw.get('Capacity'), NUM, 'Plan: Tab Operations · Ist: Export Warehouse (Team hat abweichend entschieden)'),
        ('FG Overflow [€]', A_['pl'].get('Overflow FG'), FA_.get('Operating profit - Indirect cost - Stock costs - Overflow finished goods warehouse'), EUR, 'P&L Forecast · FinanceReport'),
        ('Projektkosten [€]', A_['ops'].get('proj'), FA_.get('Operating profit - Indirect cost - Project costs'), EUR, 'Plan: Tab Operations · Ist: FinanceReport')]:
        put(FV, f'A{r}', lab, None, BOLD)
        put(FV, f'B{r}', pl_, fmt, BLUE)
        put(FV, f'C{r}', ist_, fmt, BLUE)
        put(FV, f'D{r}', f'=IF(OR(B{r}="",C{r}=""),"",C{r}-B{r})', fmt, BOLD)
        put(FV, f'H{r}', src_, None, F(color='595959'))
        r += 1

    # D) Kalibrierung
    r += 1
    fvtitle(r, f'D) Was im Modell für Runde {FV_RD + 1} angepasst wurde (Lehren aus Runde {FV_RD})')
    r += 1
    for k, t in enumerate(KALIB.get(FV_RD, ['(noch nichts eingetragen)']), 1):
        put(FV, f'A{r}', f'{k}. {t}', None, F())
        FV.merge_cells(f'A{r}:H{r}')
        r += 1

    # E) Verlauf
    r += 1
    fvtitle(r, 'E) Verlauf: Trefferquote des Modells je Runde')
    fvhead(r + 1, ['Runde', 'ROI Forecast', 'ROI Ist', 'Δ (Pkt)', '', '', '', 'Quelle des Forecasts'])
    r += 2
    for rd_ in _done:
        a_ = ARCH[str(rd_)]
        put(FV, f'A{r}', rd_, '"R"0', BOLD)
        put(FV, f'B{r}', a_['roi'], PCT2, BLUE)
        put(FV, f'C{r}', FIN_ALL[rd_]['ROI'], PCT2, BLUE)
        put(FV, f'D{r}', f'=C{r}-B{r}', PCT2, BOLD)
        put(FV, f'H{r}', f"{a_['quelle']} (Stand {a_['stand']})", None, F(color='595959'))
        r += 1
FV.freeze_panes = 'B6'

# ---------------------------------------------------------------- Start: Ablauf + Farben oben, ROI Ist vs. Plan, Entscheidungen mit Rechnung
from openpyxl.chart import LineChart, Reference
o = wb['Start']
H1 = Font(name=ARIAL, size=12, bold=True)
GOOD = PatternFill('solid', fgColor='C6EFCE')
EMPFILL = PatternFill('solid', fgColor='C6EFCE')
MODFILL = PatternFill('solid', fgColor='DDEBF7')
for col, w in zip('ABCDEF', [34, 40, 22, 78, 34, 18]):
    o.column_dimensions[col].width = w
o['A1'] = f'TFC Runde {PLAN_ROUND} – Entscheidungen aller Bereiche mit Rechnung'
o['A1'].font = TITLE
o['A3'] = 'Ablauf je Runde'
o['A3'].font = H1
steps = [
    '1) Neuen Export + FinanceReport in den Ordner legen, build_purchasing.py mit der gespeicherten Excel der letzten Runde laufen lassen → Ist-Werte, ROI-Verlauf, P&L-Basis und „Forecast vs Ist“ aktualisieren sich.',
    '2) Jeder Bereich öffnet seinen farbigen Tab: EMPFEHLUNG (grün) prüfen, bei Bedarf in der gelben Spalte überschreiben. Die Rechnung steht im hellen Tab daneben.',
    '3) Was das Modell nicht rechnet (Umsatz, Produktion, Handling …), trägt der Bereich im P&L Forecast unter „Δ manuell“ ein.',
    '4) Diese Seite gemeinsam prüfen (⚠ = abweichend/prüfen), dann die blauen Werte („Wert fürs Spiel“) im Spiel eingeben.',
]
for k, t in enumerate(steps):
    c = o.cell(row=4 + k, column=1, value=t)
    c.font = F()
    o.merge_cells(start_row=4 + k, start_column=1, end_row=4 + k, end_column=6)
o['A9'] = 'Farben'
o['A9'].font = H1
cells_leg = [('EMPFEHLUNG (grün, fett)', EMPFILL, Font(name=ARIAL, size=11, bold=True), 'Vorschlag des Bereichs bzw. Modells'),
             ('Eingabe (gelb)', YELLOW, BLUE, 'Hier überschreiben, wenn ihr abweicht'),
             ('Im Modell = Wert fürs Spiel (blau)', MODFILL, Font(name=ARIAL, size=11, bold=True), 'Damit rechnet das ganze Modell'),
             ('Blaue Schrift', None, BLUE, 'Ist-Wert / Datenquelle (hardcoded, mit Quelle)')]
for k, (a_, fill, font, b_) in enumerate(cells_leg):
    put(o, f'A{10 + k}', a_, None, font, fill)
    o[f'B{10 + k}'] = b_
tabs_leg = [('Purchasing', '00B050', 'A9D08E', f'Purchasing · {EMPN} · Negotiate · Lieferantenvergleich'),
            ('Supply Chain', '7030A0', 'CDB8E6', 'Supply Chain · SCM Rechnung · Lot & Trade Unit'),
            ('Operations', 'C65911', 'F4B183', 'Operations · Ops Rechnung · Sensitivität Lager'),
            ('Sales', 'BF8F00', 'FFE699', 'Sales · Sales Rechnung'),
            ('Finance', '2F75B5', '9DC3E6', 'Finance · P&L Forecast · Forecast vs Ist'),
            ('Basis', 'A6A6A6', 'D9D9D9', f'Audit & Annahmen · {DSN}')]
for k, (dept, dark, light, txt) in enumerate(tabs_leg):
    put(o, f'C{10 + k}', dept, None, Font(name=ARIAL, size=10, bold=True, color='FFFFFF'), PatternFill('solid', fgColor=dark))
    put(o, f'D{10 + k}', 'Tabs: ' + txt + '  (kräftig = Entscheidung, hell = Rechnung)', None, F(), PatternFill('solid', fgColor=light))

# ROI Ist vs. Plan
o['A17'] = 'ROI je Runde: Ist vs. Plan (Ziel ≥ 11 % ab Runde 4)'
o['A17'].font = H1
kp = [(f'ROI R{FIN_ROUND} Ist', f'={FIN_ROI1}', PCT2), (f'ROI R{PLAN_ROUND} Forecast', "='P&L Forecast'!E34", PCT2),
      (f'Ziel R{PLAN_ROUND}', '=' + EFF['roiz'], PCT), ('Punkte Ist → Forecast', "=TEXT('P&L Forecast'!B35,\"0\")&\" → \"&TEXT('P&L Forecast'!E35,\"0\")", None)]
if FV_ROI_ROW:
    kp.append((f'R{FV_RD}: Forecast → Ist', f"=TEXT('Forecast vs Ist'!B{FV_ROI_ROW},\"0.00%\")&\" → \"&TEXT('Forecast vs Ist'!C{FV_ROI_ROW},\"0.00%\")&\" (Tab Forecast vs Ist)\"", None))
for k, (lab, f, fmt) in enumerate(kp):
    put(o, f'E{18 + k}', lab, None, BOLD, HEAD)
    put(o, f'F{18 + k}', f, fmt, Font(name=ARIAL, size=11, bold=True), GOOD if k == 1 else None)
o.merge_cells('E24:F27')
put(o, 'E24', "='P&L Forecast'!E36", None, F(italic=True))
o['E24'].alignment = WRAP
o['E23'] = 'Abstand zum Ziel'
o['E23'].font = BOLD
ch = LineChart()
ch.title = 'ROI je Runde – Ist, Forecast, Plan'
ch.y_axis.title = 'ROI'
ch.y_axis.number_format = '0%'
ch.x_axis.title = 'Runde'
ch.height, ch.width = 7.5, 16
data = Reference(FIN_SH, min_col=2, max_col=4, min_row=HB + 1, max_row=HR1)
ch.add_data(data, titles_from_data=True)
ch.set_categories(Reference(FIN_SH, min_col=1, min_row=HR0, max_row=HR1))
for ser, col, dash in zip(ch.series, ['1F4E79', 'ED7D31', '00B050'], [None, 'dash', 'sysDash']):
    ser.graphicalProperties.line.solidFill = col
    ser.graphicalProperties.line.width = 28000
    if dash:
        ser.graphicalProperties.line.dashStyle = dash
    ser.marker.symbol = 'circle'
    ser.marker.size = 7
    ser.smooth = False
o.add_chart(ch, 'A18')

# Entscheidungen mit Rechnung
D0 = 34
o[f'A{D0}'] = f'Entscheidungen Runde {PLAN_ROUND}: Was ins Spiel kommt, warum (Rechnung) und was es bewirkt'
o[f'A{D0}'].font = H1
for j, t in enumerate(['Bereich · Spiel-Eingabe', 'Wert fürs Spiel (Im Modell)', 'EMPFEHLUNG', 'Warum – Rechnung', 'Wirkung', 'Status'], 1):
    c = o.cell(row=D0 + 1, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
    c.alignment = Alignment(wrap_text=True, vertical='center')
LIST = []
COMPNAME = {5: 'Pack 1 liter', 6: 'PET', 7: 'Orange', 8: 'Mango', 9: 'Vitamin C'}
NEGR0 = NEG_TOTAL_ROW - len(NEG_SUM)
nr = lambda col: f'Negotiate!${col}${NEGR0}:${col}${NEG_TOTAL_ROW - 1}'
for s_ in range(FIRST, LAST + 1):
    X = lambda k: EFF[(k, s_)]
    ov = '+'.join(f'(LEFT({STAT[(k, s_)]},1)="⚠")' for k in ('sup', 'ci', 'q', 'rel', 'win', 'pt', 'tu'))
    q = 5 + (s_ - FIRST) + 40   # Zeile in der Zahlungsziel-/Liquiditätstabelle des P&L Forecast (45–49)
    LIST.append(('Purchasing', f'{COMPNAME[s_]}: Lieferant & Konditionen',
                 f'={X("sup")}&" · "&{X("q")}&" · "&TEXT({X("rel")},"0%")&" · "&{X("win")}&" · "&TEXT({X("pt")},"0")&" Wo · "&{X("tu")}&" · CI "&TEXT({X("ci")},"0.0000")',
                 f'={EMPF[("sup", s_)]}&" · CI "&TEXT({EMPF[("ci", s_)]},"0.0000")',
                 f'=IF(COUNTIF({nr("A")},{X("sup")})=0,"Keine Verhandlung erfasst.",IF(INDEX({nr("D")},MATCH({X("sup")},{nr("A")},0))=0,"Vertrag R{FIN_ROUND} bleibt (CI "&TEXT({X("ci")},"0.0000")&"). Neue Tests für R{PLAN_ROUND} im Tab Negotiate eintragen.","Deal: CI "&TEXT(INDEX({nr("B")},MATCH({X("sup")},{nr("A")},0)),"0.0000")&" → "&TEXT(INDEX({nr("C")},MATCH({X("sup")},{nr("A")},0)),"0.0000")&", Nutzen "&TEXT(INDEX({nr("F")},MATCH({X("sup")},{nr("A")},0)),"#,##0")&" € − CI-Kosten "&TEXT(INDEX({nr("E")},MATCH({X("sup")},{nr("A")},0)),"#,##0")&" € = netto "&TEXT(INDEX({nr("G")},MATCH({X("sup")},{nr("A")},0)),"#,##0")&" €/Runde. Lieferant = günstigste TCO inkl. Deals (Lieferantenvergleich)."))',
                 f"=\"Einkauf inkl. Transport \"&TEXT('P&L Forecast'!C{q},\"#,##0\")&\" → \"&TEXT('P&L Forecast'!J{q},\"#,##0\")&\" €/Runde\"",
                 f'=IF({ov}>0,"⚠ überschrieben","✓ Empfehlung")'))
for s_ in range(FIRST, LAST + 1):
    X = lambda k: EFF[(k, s_)]
    tu = f'IF({SCR}D{s_}=1000," IBC"," Paletten")'
    LIST.append(('Supply Chain', f'{COMPNAME[s_]}: Safety stock / Lot size (weeks)',
                 f'=TEXT({X("ss")},"0.0")&" Wo / "&TEXT({X("lot")},"0.0")&" Wo"',
                 f'=TEXT({EMPF[("ss", s_)]},"0.0")&" / "&TEXT({EMPF[("lot", s_)]},"0.0")&" Wo"',
                 f'="Lot: "&TEXT({X("lot")},"0.0")&" Wo × "&TEXT({SCR}F{s_},"0.0")&{tu}&"/Wo = "&TEXT({SCR}G{s_},"0")&{tu}&" (= "&TEXT({SCR}K{s_},"0.0")&" LKW). SS: "&TEXT({X("ss")},"0.0")&" Wo × "&TEXT({SCR}F{s_},"0.0")&" = "&TEXT({SCR}M{s_},"0.0")&{tu}&"."',
                 f'=TEXT({SCR}I{s_},"0.0")&" Lieferungen/Runde · RM Ø "&TEXT({SCR}N{s_},"0")&" / Spitze "&TEXT({SCR}O{s_},"0")',
                 f'=IF(OR(LEFT({STAT[("ss", s_)]},1)="⚠",LEFT({STAT[("lot", s_)]},1)="⚠"),"⚠ überschrieben","✓ Empfehlung")'))
LIST += [
    ('Operations', 'Palettenplätze Rohwarenlager', '=' + EFF['rm'], '=' + EMPF['rm'],
     f"=\"Ist R{FIN_ROUND}: Ø {de(RMW['Usage'])} von {de(RMW['Capacity'])} Plätzen, Overflow {pc(RMW['Overflow (%)'])} → halten, bis das Ist < 70 % Auslastung zeigt. Plan R{PLAN_ROUND}: Ø \"&TEXT('Ops Rechnung'!G13,\"#,##0\")&\" Paletten.\"",
     "='Ops Rechnung'!B18", f'=IF(LEFT({STAT["rm"]},1)="⚠","⚠ überschrieben",IF(LEFT(\'Ops Rechnung\'!B18,1)="⚠","⚠ prüfen","✓ Empfehlung"))'),
    ('Operations', 'Palettenplätze Fertigwarenlager', '=' + EFF['fg'], '=' + EMPF['fg'],
     f"=\"Platzkosten + erwarteter Overflow minimal bei \"&TEXT('Ops Rechnung'!B{FG_PICK},\"#,##0\")&\" Plätzen (R{FIN_ROUND}: Ø \"&TEXT('Ops Rechnung'!B{FG0 + 3},\"#,##0\")&\" belegt, Spitze ca. \"&TEXT('Ops Rechnung'!B{FG0 + 9},\"#,##0\")&\").\"",
     "=\"Kosten \"&TEXT('P&L Forecast'!E17,\"#,##0\")&\" €/Runde (100 € je Platz)\"", f'=IF(LEFT({STAT["fg"]},1)="⚠","⚠ überschrieben","✓ Empfehlung")'),
    ('Operations', 'Projekte je Runde', '=' + EFF['proj'], '=' + EMPF['proj'], '="Projekte kosten je Runde, solange aktiv: SMED 10 k + Training 4 k (R2). Die Inspection steckt im Handling (Wareneingang +14 h/Wo ≈ +18 k €)."',
     "=\"Projektkosten \"&TEXT('P&L Forecast'!E23,\"#,##0\")&\" €\"", f'=IF(LEFT({STAT["proj"]},1)="⚠","⚠ überschrieben","✓ Empfehlung")'),
]
for j, cn in enumerate(CUST):
    LIST.append(('Sales', f'{cn}: vereinbarte Rest-Haltbarkeit', '=' + EFF[('shelfc', j)], '=' + EMPF[('shelfc', j)], f"='Sales Rechnung'!H{6 + j}",
                 f"=\"Reserve \"&TEXT('Sales Rechnung'!F{6 + j},\"0.0\")&\" Wo\"", f"=IF(LEFT({STAT[('shelfc', j)]},1)=\"⚠\",\"⚠ überschrieben\",'Sales Rechnung'!G{6 + j})"))
LIST.append(('Finance', f'ROI-Ziel Runde {PLAN_ROUND}', '=' + EFF['roiz'], '=' + EMPF[('roiz', PLAN_ROUND)],
             "=\"Forecast \"&TEXT('P&L Forecast'!E34,\"0.0%\")&\" = Operating profit \"&TEXT('P&L Forecast'!E26,\"#,##0\")&\" ÷ Investment \"&TEXT('P&L Forecast'!E32,\"#,##0\")&\" €.\"",
             "=TEXT('P&L Forecast'!E35,\"0\")&\" Punkte\"", "=IF('P&L Forecast'!E34>=" + EFF['roiz'] + ",\"✓ Ziel erreicht\",\"⚠ unter Ziel\")"))
for dept_ in ('Purchasing', 'Supply Chain', 'Operations', 'Sales'):
    LIST.append((dept_, 'Weitere Spiel-Variablen (Präsentation, Level 1–3 + KPI)', f"=COUNTIF('{dept_}'!H5:H60,\"⚠ offen*\")&\" offen\"", None,
                 f"=\"Im Tab {dept_} unten: Wert aus dem Spiel bzw. Vorschlag des Bereichs eintragen. Ohne Eingabe rechnet das Modell sie nicht (P&L: Δ manuell).\"",
                 '=""', f"=IF(COUNTIF('{dept_}'!H5:H60,\"⚠ offen*\")=0,\"✓ vollständig\",\"⚠ ausfüllen\")"))
LIGHT = {'Purchasing': 'A9D08E', 'Supply Chain': 'CDB8E6', 'Operations': 'F4B183', 'Sales': 'FFE699', 'Finance': '9DC3E6'}
for k, (dept, lab, val, emp, why, eff, stat) in enumerate(LIST):
    r = D0 + 2 + k
    put(o, f'A{r}', f'{dept} · {lab}', None, BOLD, PatternFill('solid', fgColor=LIGHT[dept]))
    fmt = PCT if dept in ('Sales', 'Finance') else (NUM if dept == 'Operations' and 'Projekte' not in lab else (EUR if 'Projekte' in lab else None))
    put(o, f'B{r}', val, fmt, Font(name=ARIAL, size=10, bold=True), MODFILL)
    put(o, f'C{r}', emp, fmt, Font(name=ARIAL, size=10, bold=True), EMPFILL)
    put(o, f'D{r}', why)
    put(o, f'E{r}', eff)
    put(o, f'F{r}', stat, None, BOLD)
    for col in 'ABCDE':
        o[f'{col}{r}'].alignment = WRAP
    o.row_dimensions[r].height = 44
r = D0 + 2 + len(LIST) + 1
put(o, f'A{r}', 'Audit', None, BOLD, GOOD)
put(o, f'B{r}', f"='Audit & Annahmen'!D{AU_STATUS}", None, BOLD, GOOD)
o[f'D{r}'] = 'Free capacity, Lead time, Certification und Country sind Lieferanten-Eigenschaften (nicht einstellbar).'
o[f'D{r}'].font = F(italic=True, color='595959')
# Brücke: was ändert sich ggü. der gespielten Runde und was bringt jede Änderung?
BR = r + 3
o[f'A{BR}'] = f'Was ändert sich ggü. R{FIN_ROUND} – und was bringt es? (Brücke ROI R{FIN_ROUND} Ist → R{PLAN_ROUND} Forecast)'
o[f'A{BR}'].font = H1
for j, t in enumerate(['Hebel', f'R{FIN_ROUND} gespielt (Ist)', f'R{PLAN_ROUND} Wert fürs Spiel', 'Δ Operating profit €/Runde', 'Δ Investment €', 'Δ ROI (Pkt, ≈)', 'Begründung / Risiko'], 1):
    c = o.cell(row=BR + 1, column=j, value=t)
    c.font = BOLD
    c.fill = HEAD
    c.border = BOX
    c.alignment = Alignment(wrap_text=True, vertical='center')
o.column_dimensions['G'].width = 70
QF_ = "'P&L Forecast'!"
SCD = "'Supply Chain'!"
lst = lambda col, r0: '=' + '&" / "&'.join(f'TEXT({SCD}{col}{r0 + i},"0.0")' for i in range(5))
neg = lambda *rows_: '=-(' + '+'.join(f'{QF_}C{x}' for x in rows_) + ')'
BRIDGE = [
    ('Supply Chain', 'Safety stock (Pack/PET/Orange/Mango/Vit C, Wo)', lst('D', 5), lst('G', 5), None, None,
     'Vorlesungsformel (SCM Rechnung). Wirkung in der nächsten Zeile.'),
    ('Supply Chain', 'Lot size (Wo) – inkl. Transport, Verwaltung, Bestand, RM-Overflow', lst('D', 11), lst('G', 11), neg(8, 12, 15, 21, 24) + f'+({QF_}J48-{QF_}C48)', f'={QF_}C29+{QF_}C31',
     'Lots und SS inkl. Lot-Überhang. Wirkt nur, wenn SCM die Werte wirklich einträgt.'),
    ('Operations', 'Palettenplätze Fertigwarenlager', "='Operations'!D6", "='Operations'!G6", neg(17, 18), None,
     'Robuste Wahl über beide Lagermodelle (Ops Rechnung, Teil E).'),
    ('Operations', 'Palettenplätze Rohwarenlager', "='Operations'!D5", "='Operations'!G5", neg(14), None,
     'Kleinstes Worst case (Ops Rechnung, Teil F).'),
    ('Operations', 'Projekte je Runde', "='Operations'!D7", "='Operations'!G7", neg(23), None, 'SMED + Training laufen weiter (kosten jede Runde).'),
    ('Purchasing', 'Mango-Lieferant (Einkauf inkl. Transport)', '=Purchasing!D29&" · CI "&TEXT(Purchasing!D30,"0.0000")', '=Purchasing!G29&" · CI "&TEXT(Purchasing!G30,"0.0000")', f'=-({QF_}J48-{QF_}C48)-{QF_}C16', None,
     'Verträge wie R4 (Dalima High, Brit Pack).'),
    ('Finance', 'Δ manuell der Bereiche (Umsatz, Projekte, Handling …)', '', '', f'={QF_}D5+{QF_}D6-SUM({QF_}D8:D9)-SUM({QF_}D11:D24)', f'=SUM({QF_}D28:D31)',
     'Was ein Bereich selbst plant (Kundenverträge, Inspection …), muss hier ankommen – R2 kam die halbe Abweichung daher.'),
]
for k, (dept, lab, b_, c_, dop, dinv, why) in enumerate(BRIDGE):
    rr = BR + 2 + k
    put(o, f'A{rr}', f'{dept} · {lab}', None, BOLD, PatternFill('solid', fgColor=LIGHT[dept]))
    put(o, f'B{rr}', b_ or None, NUM if dept == 'Operations' else None)
    put(o, f'C{rr}', c_ or None, NUM if dept == 'Operations' else None, Font(name=ARIAL, size=10, bold=True), MODFILL)
    put(o, f'D{rr}', dop, EUR, BOLD)
    put(o, f'E{rr}', dinv if dinv else (0 if dop else None), EUR)
    put(o, f'F{rr}', f'=IF(D{rr}="","",(D{rr}-{QF_}$B$34*E{rr})/{QF_}$E$32)' if dop else None, PCT2)
    put(o, f'G{rr}', why, None, F(color='404040'))
    for col in 'ABCG':
        o[f'{col}{rr}'].alignment = WRAP
    o.row_dimensions[rr].height = 44
rr = BR + 2 + len(BRIDGE)
put(o, f'A{rr}', f'Summe: ROI R{FIN_ROUND} Ist → R{PLAN_ROUND} Forecast', None, BOLD, GOOD)
put(o, f'B{rr}', f'={QF_}B34', PCT2, BOLD)
put(o, f'C{rr}', f'={QF_}E34', PCT2, BOLD, GOOD)
put(o, f'D{rr}', f'={QF_}E26-{QF_}B26', EUR, BOLD)
put(o, f'E{rr}', f'={QF_}E32-{QF_}B32', EUR, BOLD)
put(o, f'F{rr}', f'={QF_}E34-{QF_}B34', PCT2, BOLD)
put(o, f'G{rr}', f'=IF(ABS(SUM(D{BR + 2}:D{rr - 1})-D{rr})<1,"✓ Summe der Hebel = P&L Forecast","⚠ Hebel ≠ P&L – prüfen")', None, BOLD)
o.freeze_panes = 'A3'
o.page_setup.orientation = 'landscape'
o.page_setup.fitToWidth = 1
o.page_setup.fitToHeight = 0
o.sheet_properties.pageSetUpPr.fitToPage = True

# ---------------------------------------------------------------- Blätter zusammenlegen: Parameter -> Eingaben, Break-even -> Lot & Trade Unit
import copy as _copy
from openpyxl.formula.tokenizer import Tokenizer as _Tok, Token as _T
import re as _re0
_CELL = _re0.compile(r'(\$?)([A-Z]{1,3})(\$?)(\d+)')
BE_OFF = 13
MOVES = {'Parameter': ('Audit & Annahmen', POFF, {'C': 'E', 'D': 'C'}), 'Break-even': ('Lot & Trade Unit', BE_OFF, {})}
SCM_COLMAP = {'D': 'E', 'E': 'F', 'F': 'G', 'G': 'I', 'I': 'K', 'J': 'L', 'K': 'M', 'L': 'N', 'M': 'O', 'N': 'P', 'O': 'Q',
              'P': 'R', 'Q': 'S', 'R': 'T', 'S': 'U', 'T': 'V', 'U': 'W', 'V': 'X'}   # alte → neue Spalten der SCM-Rechnung (Zeilen 4–11)


def _scm(ref):
    def f(m):
        col, row = m.group(2), int(m.group(4))
        if 4 <= row <= 11:
            col = SCM_COLMAP.get(col, col)
        return f'{m.group(1)}{col}{m.group(3)}{row}'
    return _CELL.sub(f, ref)



def _shift(ref, dr):
    return _CELL.sub(lambda m: f'{m.group(1)}{m.group(2)}{m.group(3)}{int(m.group(4)) + dr}', ref)


def _remap(f, home):
    out = []
    for t in _Tok(f).items:
        v = t.value
        if t.type == _T.OPERAND and t.subtype == _T.RANGE:
            if '!' in v:
                sh, ref = v.rsplit('!', 1)
                nm = sh.strip("'")
                if nm == 'SCM Rechnung':
                    v = f"'{nm}'!" + _scm(ref)
                elif nm in MOVES:
                    ns, dr, _ = MOVES[nm]
                    v = f"'{ns}'!" + _shift(ref, dr) if ' ' in ns or '&' in ns else f'{ns}!' + _shift(ref, dr)
            elif home in MOVES:
                v = _shift(v, MOVES[home][1])
        out.append(v)
    return '=' + ''.join(out)


_PROSE = [(_re0.compile(r'Parameter B(\d+)'), lambda m: f'Annahmen B{int(m.group(1)) + POFF}'),
          (_re0.compile(r'Parameter B(\d+)–B(\d+)'), lambda m: f'Annahmen B{int(m.group(1)) + POFF}–B{int(m.group(2)) + POFF}'),
          (_re0.compile(r'Blatt Parameter'), lambda m: 'Blatt Audit & Annahmen (Modellannahmen)'),
          (_re0.compile(r'Break-even ([A-Z])\b'), lambda m: f'Lot & Trade Unit, Break-even-Block {m.group(1)}')]
for _ws in wb.worksheets:
    for _row in _ws.iter_rows():
        for _c in _row:
            v = _c.value
            if isinstance(v, str):
                if v.startswith('='):
                    v = _remap(v, _ws.title)
                for rx, fn in _PROSE[1:2] + _PROSE[:1] + _PROSE[2:]:
                    v = rx.sub(fn, v)
                _c.value = v
            if _c.comment:
                t = _c.comment.text
                for rx, fn in _PROSE[1:2] + _PROSE[:1] + _PROSE[2:]:
                    t = rx.sub(fn, t)
                _c.comment = Comment(t, _c.comment.author)
for src_name, (dst_name, dr, cmap) in MOVES.items():
    src, dst = wb[src_name], wb[dst_name]
    for _row in src.iter_rows():
        for _c in _row:
            if _c.value is None and not _c.has_style:
                continue
            col = cmap.get(_c.column_letter, _c.column_letter)
            d = dst[f'{col}{_c.row + dr}']
            d.value = _c.value
            if _c.has_style:
                d._style = _copy.copy(_c._style)
            if _c.comment:
                d.comment = Comment(_c.comment.text, _c.comment.author)
    for rr_, dim in src.row_dimensions.items():
        if dim.height:
            dst.row_dimensions[rr_ + dr].height = dim.height
    wb.remove(src)
LTS = wb['Lot & Trade Unit']
LTS['A1'] = 'Lot & Trade Unit + Break-even (Rechenkern Schnittstellen: Lots, Sicherheitsbestände, Grenzwerte)'
LTS.column_dimensions['A'].width = 40
LTS[f'A{BE_OFF + 1}'].font = TITLE

TAB = {'Start': '262626',
       'Purchasing': '00B050', EMPN: 'A9D08E', 'Negotiate': 'A9D08E', 'Lieferantenvergleich': 'A9D08E',
       'Supply Chain': '7030A0', 'SCM Rechnung': 'CDB8E6', 'Lot & Trade Unit': 'CDB8E6',
       'Operations': 'C65911', 'Ops Rechnung': 'F4B183', 'Sensitivität Lager': 'F4B183',
       'Sales': 'BF8F00', 'Sales Rechnung': 'FFE699',
       'Finance': '2F75B5', 'P&L Forecast': '9DC3E6', 'Forecast vs Ist': '9DC3E6',
       'Audit & Annahmen': 'A6A6A6', DSN: 'A6A6A6'}
wb._sheets = [wb[n] for n in TAB]
for n, col in TAB.items():
    wb[n].sheet_properties.tabColor = col
wb.active = 0
for s in wb.worksheets:
    s.sheet_view.zoomScale = 90
for s in (DSN, 'Lot & Trade Unit'):
    wb[s].freeze_panes = 'B5'
AUS_ = wb['Audit & Annahmen']
AUS_[f'A{POFF}'] = 'C) Modellannahmen (Kostenparameter mit Quelle und Typ)'
AUS_[f'A{POFF}'].font = BOLD

import re as _re

# ---------------------------------------------------------------- Extension b (Runde 5): Überschlag der neuen Hebel
XB = wb.create_sheet('Extension b')
XB['A1'] = 'Extension b (Runde 5 laut Vorlesung): Überschlag mit R4-Ist und den Regeln aus „Simulationsvariablen TFC.pdf“'
XB['A1'].font = TITLE
XB['A2'] = ('Keine Prognose, sondern eine Entscheidungshilfe: gelbe Felder sind Annahmen und im Spiel zu prüfen, bevor etwas bestätigt wird. Nichts davon ist im P&L Forecast enthalten.')
XB['A2'].font = F(italic=True, color='C00000')
XB.column_dimensions['A'].width = 62
for _c in 'BCD':
    XB.column_dimensions[_c].width = 17
XB.column_dimensions['E'].width = 95


def xh(r_, labels):
    for j, t in enumerate(labels, 1):
        c = XB.cell(row=r_, column=j, value=t)
        c.font = BOLD
        c.fill = HEAD
        c.border = BOX
        c.alignment = Alignment(wrap_text=True, vertical='center')


def xr(r_, lab, vals, fmt, note='', inp=False, bold=False):
    put(XB, f'A{r_}', lab, None, BOLD if bold else F())
    for col, v in zip('BCD', vals):
        put(XB, f'{col}{r_}', v, fmt, BLUE if inp else (BOLD if bold else None), YELLOW if inp else (PatternFill('solid', fgColor='DDEBF7') if bold else None))
    put(XB, f'E{r_}', note, None, F(color='595959'))
    XB[f'E{r_}'].alignment = WRAP


_pet = comp[('PET', FIN_ROUND)]
_HK = 'Operating profit - Indirect cost - Handling costs - '
xh(4, ['A) Inflate PET bottles (Operations)', 'vorsichtig', 'mittel', 'optimistisch', 'Herleitung / im Spiel prüfen'])
xr(5, f'PET-Material R{FIN_ROUND} €/Runde (ohne Transport)', [round(_pet['Purchase value previous round'] - _pet['Transport costs previous round'], 2)] * 3, EUR, 'Export Component: Purchase value − Transport.')
xr(6, f'PET-Transport R{FIN_ROUND} €/Runde', [round(_pet['Transport costs previous round'], 2)] * 3, EUR, 'Im Einkaufspreis enthalten.')
xr(7, 'Ersparnis Material (Anteil)', [0.5, 0.5, 0.5], PCT, 'Regel 2.3.1.3: Kosten je PET-Flasche halbieren sich. Prüfen: gilt das für den verhandelten Preis?', True)
xr(8, 'Ersparnis Transport (Anteil)', [0, 0.5, 0.9], PCT, 'Nicht in der Regel genannt. 0 % = nur Material halbiert; 50 % = gesamter Preis halbiert; 90 % = zehnmal weniger Paletten fahren.', True)
xr(9, f'PET Ø-Paletten R{FIN_ROUND}', [round(_pet['Stock (pieces or liters)'] / 1080, 1)] * 3, NUM, 'Export: Bestand ÷ 1.080.')
xr(10, 'Entfallende RM-Plätze', ['=B9*0.9*0.7', '=C9*0.9', '=D9*0.9'], NUM, 'Regel: Lagerplatz Faktor 10 → 90 % weniger PET-Paletten; vorsichtig nur 70 % davon abgebaut.')
xr(11, 'Ersparnis RM-Plätze €/Runde', [f"={c_}10*'Audit & Annahmen'!$B$50" for c_ in 'BCD'], EUR, '100 € je Platz und Runde.')
xr(12, 'Ersparnis Flex Wareneingang (Anteil)', [0.5, 0.9, 1], PCT, 'Weniger Paletten (≈ 179 → 18 PET-Paletten/Wo) anzunehmen und bereitzustellen.', True)
xr(13, 'Ersparnis Flex Wareneingang €/Runde', [f'={c_}12*{FINR[_HK + "Inbound flexible manpower"]:.2f}' for c_ in 'BCD'], EUR, f'FinanceReport R{FIN_ROUND}: Flex Wareneingang.')
xr(14, 'Laufende Kosten €/Runde', [70000, 70000, 70000], EUR, '140.000 € pro Jahr ÷ 2.', True)
xr(15, 'Investition €', [700000, 700000, 700000], EUR, 'Einmalig; erhöht das Investment (ROI-Nenner). Abschreibung/Zins auf Maschinen zeigt der FinanceReport bisher nicht.', True)
xr(16, 'Δ Operating profit €/Runde', [f'={c_}5*{c_}7+{c_}6*{c_}8+{c_}11+{c_}13-{c_}14' for c_ in 'BCD'], EUR, '', False, True)
xr(17, 'ROI mit Inflate PET', [f"=('P&L Forecast'!$E$26+{c_}16)/('P&L Forecast'!$E$32+{c_}15)" for c_ in 'BCD'], PCT2, 'Basis: P&L Forecast. Vergleich mit dem ROI ohne Inflate PET in der nächsten Zeile.', False, True)
xr(18, 'ROI ohne Inflate PET (P&L Forecast)', ["='P&L Forecast'!$E$34"] * 3, PCT2)
xr(19, 'Nötiges Δ Operating profit, damit der ROI nicht sinkt', [f"='P&L Forecast'!$E$34*{c_}15" for c_ in 'BCD'], EUR, 'ROI × Investition. Liegt Zeile 16 darunter: nicht machen.')
xr(20, 'Ergebnis', [f'=IF({c_}17>{c_}18+0.0005,"lohnt","lohnt nicht")' for c_ in 'BCD'], None, 'In Runde 6 sind keine Änderungen mehr möglich – die Investition wirkt also in R5 und R6.', False, True)

xh(23, ['B) Fertigwarenlager auslagern (MCC, Operations)', 'konventionell', 'automatisiert', 'konv., 182 Tage', 'Herleitung / im Spiel prüfen'])
xr(24, 'Gebühr je Palette und Tag €', [1.30, 1.50, 1.30], '0.00', 'Regel 2.4.1.', True)
xr(25, 'Abgerechnete Tage je Runde', [130, 130, 182], NUM, 'Entscheidend! 130 = 26 Wo × 5 Tage (passt zum Overflow: 3 €/Tag × 130 = 390 € je Palette, wie gemessen). Bei 182 Tagen kippt das Ergebnis.', True)
xr(26, f'Ø Paletten R{FIN_ROUND}', [round(FGW['Usage'], 1)] * 3, NUM, 'Export Warehouse.')
xr(27, 'Eingangsgebühr je Palette €', [1.25, 1.00, 1.25], '0.00', 'Regel 2.4.1.', True)
xr(28, 'Paletten je Runde', [round(FGW['Pallets/Tanks per week'] * 26)] * 3, NUM, 'Export Warehouse × 26.')
xr(29, 'Versandgebühr je Auftragsposition €', [3.00, 2.50, 3.00], '0.00', 'Regel 2.4.1.', True)
xr(30, 'Auftragspositionen je Runde', [round(FGW['Orderlines per week'] * 5 * 26)] * 3, NUM, 'Abgeleitet: Exportwert 17,8 wird als „je Tag“ gelesen (passt zu den 100 h/Wo im Warenausgang). Prüfen.', True)
xr(31, 'Kosten ausgelagert €/Runde', [f'={c_}24*{c_}25*{c_}26+{c_}27*{c_}28+{c_}29*{c_}30' for c_ in 'BCD'], EUR, '', False, True)
xr(32, 'Eigene Kosten heute €/Runde', [round(FINR['Operating profit - Indirect cost - Stock costs - Pallet locations finished goods warehouse'] + FINR['Operating profit - Indirect cost - Stock costs - Overflow finished goods warehouse'] + FINR[_HK + 'Outbound handling'], 2)] * 3, EUR, f'FinanceReport R{FIN_ROUND}: FG-Plätze + Overflow + Warenausgang.')
xr(33, 'Δ Operating profit €/Runde', [f'={c_}32-{c_}31' for c_ in 'BCD'], EUR, 'Fixes Investment (Gebäude) unverändert angenommen.', False, True)
xr(34, 'ROI mit Auslagerung', [f"=('P&L Forecast'!$E$26+{c_}33)/'P&L Forecast'!$E$32" for c_ in 'BCD'], PCT2, '', False, True)

xh(37, ['C) Purchasing: VMI und Supplier development', 'Kosten €/Runde', 'Einkauf R' + str(FIN_ROUND) + ' €', 'nötiger Preisnachlass', 'Herleitung'])
for k_, (_lab, _cost, _cn) in enumerate([('VMI Brit Pack (Pack)', 2500, 'Pack 1 liter'), ('VMI Philyp (PET)', 2500, 'PET'), ('VMI Miami (Orange)', 2500, 'Orange'), ('VMI Dalima (Mango)', 2500, 'Mango'),
                                         ('Supplier development Philyp (PET)', 30000, 'PET'), ('Supplier development Dalima (Mango)', 30000, 'Mango')]):
    r_ = 38 + k_
    put(XB, f'A{r_}', _lab, None, F())
    put(XB, f'B{r_}', _cost, EUR, BLUE, YELLOW)
    put(XB, f'C{r_}', round(comp[(_cn, FIN_ROUND)]['Purchase value previous round'], 2), EUR, BLUE)
    put(XB, f'D{r_}', f'=B{r_}/C{r_}', PCT2, BOLD)
    put(XB, f'E{r_}', 'VMI: 5.000 €/Jahr je Lieferant; lohnt, wenn der Einkaufspreis um mehr als den Wert in Spalte D sinkt (Calculate) und die Bestandsgrenzen die Versorgung sichern.' if _cost == 2500
        else '60.000 €/Jahr; verbessert Liefertreue und Rejection. Der Nutzen müsste so viel wert sein wie dieser Preisnachlass – nach den R4-Zahlen unwahrscheinlich.', None, F(color='595959'))
    XB[f'E{r_}'].alignment = WRAP
XB['A46'] = 'D) Sales: Promotion horizon (Short 1 / Middle 4 / Long 7 Wochen Vorlauf) und VMI mit Kunden (5.000 €/Jahr; Handelseinheit wird Palette, Order deadline 14:00): Wirkung auf den Contract index nur über Calculate messbar.'
XB['A46'].font = F(italic=True)
XB.freeze_panes = 'B5'

_MAP = {'0.0000': ('{e}', 4, ''), '0.0': ('{e}', 1, ''), '0.00': ('{e}', 2, ''), '0': ('{e}', 0, ''), '#,##0': ('{e}', 0, ''),
        '0.0%': ('({e})*100', 1, '&" %"'), '0.00%': ('({e})*100', 2, '&" %"'), '0%': ('({e})*100', 0, '&" %"')}
def _fix(m):
    e, fmt = m.group(1), m.group(2)
    expr, dec, suf = _MAP[fmt]
    return f'FIXED({expr.format(e=e)},{dec}){suf}'
_n = 0
for _ws in wb.worksheets:
    for _row in _ws.iter_rows():
        for _c in _row:
            if isinstance(_c.value, str) and _c.value.startswith('=') and 'TEXT(' in _c.value:
                _c.value = _re.sub(r'TEXT\(([^"]+?),"([^"]+)"\)', _fix, _c.value)
                _n += 1
                assert 'TEXT(' not in _c.value, _c.value
print('TEXT->FIXED cells:', _n)
from openpyxl.workbook.properties import CalcProperties
wb.calculation = CalcProperties(fullCalcOnLoad=True)
wb.save(OUT)
print('saved', OUT)
