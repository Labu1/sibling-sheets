"""Creates the test workbooks: trap files plus randomized files in three languages.
Expected answers go to tests/data/truth.json. Usage: python generate.py [--samples FOLDER]"""
import json, os, random, shutil, sys, zipfile
import openpyxl
from openpyxl.styles import Font

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, 'data')
LANG = {
    'en': dict(title='BEAM CALCULATION', loads='Loads', ground='Ground floor loads', roof='Roof loads', dead='Dead load', live='Live load',
               door='Door height', factor='Live load reduction factor', geo='Geometry', span='Span', width='Tributary width', depth='Section depth',
               res='Results', design='Design load', moment='Design moment', cap='Moment capacity', ratio='Utilization ratio', check='Check',
               ok='OK', fail='NOT OK', summary='Summary', sumratio='Beam utilization ratio', sheet='Calc', other=['Wind load', 'Snow load'],
               variants=['Live Load', 'LIVE LOAD', 'Live load (q)', 'Live laod', 'Live load:', 'Live load roof']),
    'tr': dict(title='KİRİŞ HESABI', loads='Yükler', ground='Zemin kat yükleri', roof='Çatı yükleri', dead='Ölü yük', live='Hareketli yük',
               door='Kapı yüksekliği', factor='Hareketli yük azaltma katsayısı', geo='Geometri', span='Açıklık', width='Yük genişliği', depth='Kesit yüksekliği',
               res='Sonuçlar', design='Tasarım yükü', moment='Tasarım momenti', cap='Moment kapasitesi', ratio='Kullanım oranı', check='Kontrol',
               ok='UYGUN', fail='UYGUN DEĞİL', summary='Özet', sumratio='Kiriş kullanım oranı', sheet='Hesap', other=['Rüzgar yükü', 'Kar yükü'],
               variants=['Hareketli Yük', 'HAREKETLİ YÜK', 'Hareketli yük (q)', 'Haraketli yük', 'Har. yük', 'Hareketli yük çatı']),
    'de': dict(title='TRÄGERBERECHNUNG', loads='Lasten', ground='Lasten Erdgeschoss', roof='Lasten Dach', dead='Eigenlast', live='Verkehrslast',
               door='Türhöhe', factor='Abminderungsfaktor Verkehrslast', geo='Geometrie', span='Spannweite', width='Einflussbreite', depth='Querschnittshöhe',
               res='Ergebnisse', design='Bemessungslast', moment='Bemessungsmoment', cap='Momententragfähigkeit', ratio='Ausnutzungsgrad', check='Nachweis',
               ok='ERFÜLLT', fail='NICHT ERFÜLLT', summary='Übersicht', sumratio='Ausnutzungsgrad Träger', sheet='Berechnung', other=['Windlast', 'Schneelast'],
               variants=['VERKEHRSLAST', 'verkehrslast', 'Verkehrslast (q)', 'Verkerslast', 'Verkehrslast:', 'Verkehrslast Dach']),
}
truth = {}


def build(path, t, rows=0, cols=0, q=3.5, label=None, unit='kN/m²', sheet=None, raw=None, double=False, absent=False, extra=None, reverse=False, similar=False, g=5, span=6):
    label = label or t['live']; sheet = sheet or t['sheet']
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = sheet; r = 1 + rows; c = 1 + cols
    at = lambda rr, cc: ws.cell(rr, cc).coordinate
    head = lambda rr, text: setattr(ws.cell(rr, c, text), 'font', Font(bold=True))
    head(r, t['title']); r += 2

    def loads(title, r):
        head(r, title); r += 1
        items = [(t['dead'], 'g', g, 'kN/m²'), (label, 'q', q, unit)]
        if absent: items[1] = (t['door'], 'h', 3.5, 'm')
        if similar: items.append((t['factor'], 'n', 3.5, ''))
        pos = {}
        for l, s, v, u in (items[::-1] if reverse else items):
            ws.cell(r, c, l); ws.cell(r, c + 1, s); ws.cell(r, c + 2, v)
            if u: ws.cell(r, c + 3, u)
            pos[s] = (r, c + 2); r += 1
        return pos, r

    pos, r = loads(t['ground'] if double else t['loads'], r)
    if double: pos2, r = loads(t['roof'], r + 1)
    key = 'h' if absent else 'q'
    if raw is not None: ws.cell(*pos[key]).value = raw
    r += 1; head(r, t['geo']); r += 1; geo = {}
    for l, s, v in [(t['span'], 'L', span), (t['width'], 'B', 3.5), (t['depth'], 'hs', 0.5)]:
        ws.cell(r, c, l); ws.cell(r, c + 1, s); ws.cell(r, c + 2, v); ws.cell(r, c + 3, 'm'); geo[s] = at(r, c + 2); r += 1
    r += 1; head(r, t['res']); r += 1
    G, Q = at(*pos['g']), at(*pos[key]); scale = '/100' if unit == 'kg/m²' else ''
    total = f'=(1.4*{G}+1.6*{Q}{scale})*{geo["B"]}'
    if double: total = f'=(1.4*({G}+{at(*pos2["g"])})+1.6*({Q}+{at(*pos2["q"])}))*{geo["B"]}'
    ws.cell(r, c, t['design']); ws.cell(r, c + 2, total); ws.cell(r, c + 3, 'kN/m'); p = at(r, c + 2); r += 1
    ws.cell(r, c, t['moment']); ws.cell(r, c + 2, f'={p}*{geo["L"]}^2/8'); ws.cell(r, c + 3, 'kNm'); m = at(r, c + 2); r += 1
    ws.cell(r, c, t['cap']); ws.cell(r, c + 2, 215); ws.cell(r, c + 3, 'kNm'); mr = at(r, c + 2); r += 1
    ws.cell(r, c, t['ratio']); ws.cell(r, c + 2, f'={m}/{mr}'); u = at(r, c + 2); r += 1
    ws.cell(r, c, t['check']); ws.cell(r, c + 2, f'=IF({u}<=1,"{t["ok"]}","{t["fail"]}")')
    w2 = wb.create_sheet(t['summary']); w2['A1'] = t['sumratio']; w2['B1'] = f"='{sheet}'!{u}"
    for w in (ws, w2): w.column_dimensions['A'].width = 30
    if extra: extra(wb, ws, pos)
    wb.save(path)
    return None if absent else f'{sheet}!{at(*pos[key])}'


def traps(folder, prefix):
    t = LANG['en']; os.makedirs(os.path.join(folder, 'Subfolder'))

    def trap(name, expect, cell='auto', **k):
        found = build(os.path.join(folder, name), t, **k)
        truth[prefix + name] = dict(expect=expect, cell=found if cell == 'auto' else cell)

    def input_sheet(wb, ws, pos):
        w = wb.create_sheet('Input'); w['A1'] = 'Live load'; w['B1'] = 3.5; w['C1'] = 'kN/m²'; ws.cell(*pos['q']).value = '=Input!B1'

    def protect(wb, ws, pos): ws.protection.sheet = True

    trap('00 example.xlsx', 'Strong')
    trap('01 same layout.xlsx', 'Strong', span=5)
    trap('02 rows shifted.xlsx', 'Strong', rows=4)
    trap('03 columns shifted.xlsx', 'Strong', cols=2)
    trap('04 label punctuation.xlsx', 'Strong Unsure', label='Live load:')
    trap('05 unit in kg.xlsx', 'Unsure', unit='kg/m²', q=350)
    trap('06 different old value.xlsx', 'Unsure', q=2.0)
    trap('07 two floors.xlsx', 'Unsure', double=True)
    trap('08 formula in cell.xlsx', 'NotFound', None, raw='=2+1.5')
    trap('09 separate input sheet.xlsx', 'Strong Unsure', 'Input!B1', extra=input_sheet)
    trap('10 number stored as text.xlsx', 'NotFound', None, raw='3.5')
    trap('11 cell missing.xlsx', 'NotFound', absent=True)
    trap('12 already updated.xlsx', 'AlreadyNew', q=5.0)
    trap('13 protected sheet.xlsx', 'Strong', extra=protect)
    trap('14 different sheet name.xlsx', 'Strong', sheet='Beam B-101')
    trap('15 typo in label.xlsx', 'Strong Unsure', label='Live laod')
    trap('16 similar label.xlsx', 'Strong Unsure', similar=True)
    trap('17 reversed order.xlsx', 'Strong', reverse=True)
    trap('Subfolder/18 in subfolder.xlsx', 'Strong', span=7)
    trap('19 unit missing.xlsx', 'Unsure', unit='')
    ole = b'\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1' + b'\0' * 600
    for name, data in {'20 damaged.xlsx': b'PK\x03\x04damaged' * 30, '21 password.xlsx': ole, '22 macros.xlsm': b'PK\x03\x04', '23 old format.xls': ole}.items():
        with open(os.path.join(folder, name), 'wb') as f: f.write(data)
        truth[prefix + name] = dict(expect='Skipped', cell=None)


def randomized(lang, n, seed):
    rnd = random.Random(seed); t = LANG[lang]; folder = os.path.join(OUT, lang); os.makedirs(folder)
    truth[f'{lang}/example.xlsx'] = dict(expect='Strong', cell=build(os.path.join(folder, 'example.xlsx'), t))
    labels = [t['live']] * 8 + t['variants'] + t['other']
    for i in range(n):
        label = rnd.choice(labels); absent = rnd.random() < .06
        cell = build(os.path.join(folder, f'file {i:03}.xlsx'), t, rows=rnd.choice([0, 0, 1, 2, 5]), cols=rnd.choice([0, 0, 0, 1]), q=rnd.choice([3.5] * 8 + [2.0, 5.0]),
                     label=label, unit=rnd.choice(['kN/m²'] * 9 + ['kN/m2', 'kN/m2', '']), sheet=rnd.choice([t['sheet'], t['sheet'], 'Sheet1', 'B1']), absent=absent,
                     double=rnd.random() < .08 and not absent, reverse=rnd.random() < .33, similar=rnd.random() < .15, g=rnd.choice([3.5, 4, 5, 6]), span=rnd.choice([5, 6, 7]))
        truth[f'{lang}/file {i:03}.xlsx'] = dict(expect='', cell=None if label in t['other'] else cell)


def tax():
    os.makedirs(OUT + '/tax')

    def f(name, label, v, fmt=None, top=0, div=''):
        wb = openpyxl.Workbook(); w = wb.active; w.title = 'Invoice'
        for _ in range(top): w.append(['Note', 'line'])
        w.append(['Subtotal', 1000]); w.append([label, v]); w.append(['Discount rate', 0.18 if fmt else 18]); r = w.max_row - 1
        if fmt: w.cell(r, 2).number_format = fmt; w.cell(r + 1, 2).number_format = fmt
        w.append(['Tax amount', f'=B{r-1}*B{r}{div}']); w.append(['Total', f'=B{r-1}+B{r+2}']); wb.save(f'{OUT}/tax/{name}'); return wb
    wb = f('0 example.xlsx', 'Tax rate', .18, '0%'); f('1 shifted.xlsx', 'Tax rate', .18, '0.0%', 3); f('2 whole number.xlsx', 'Tax rate (%)', 18, None, 0, '/100')
    f('3 no format.xlsx', 'Tax rate', .18); f('4 different.xlsx', 'Tax rate', .08, '0%'); f('5 already new.xlsx', 'Tax rate', .20, '0%')
    wb['Invoice']['B2'] = .2; wb['Invoice']['B1'] = 999; wb['Invoice']['B4'] = '=B1*B3'; wb.save(OUT + '/tampered copy.xlsx')


def shared_formula():
    w = openpyxl.Workbook(); s = w.active
    for i in range(1, 5): s.cell(i, 1, i)
    s['D1'] = 3; s['B2'] = '=A2*$D$1'; w.save(OUT + '/tmp.xlsx')
    with zipfile.ZipFile(OUT + '/tmp.xlsx') as zi, zipfile.ZipFile(OUT + '/shared formula.xlsx', 'w') as zo:
        for n in zi.namelist():
            d = zi.read(n)
            if n == 'xl/worksheets/sheet1.xml':
                x = d.decode().replace('<f>A2*$D$1</f>', '<f t="shared" ref="B2:B4" si="0">A2*$D$1</f>')
                for r in (3, 4): x = x.replace(f'<c r="A{r}" t="n"><v>{r}</v></c>', f'<c r="A{r}" t="n"><v>{r}</v></c><c r="B{r}"><f t="shared" si="0"/><v>1</v></c>')
                d = x.encode()
            zo.writestr(n, d)
    os.remove(OUT + '/tmp.xlsx')


if __name__ == '__main__':
    if '--samples' in sys.argv:
        folder = sys.argv[sys.argv.index('--samples') + 1]; shutil.rmtree(folder, ignore_errors=True); traps(folder, '')
    else:
        shutil.rmtree(OUT, ignore_errors=True); os.makedirs(OUT); traps(OUT + '/traps', 'traps/')
        for i, lang in enumerate(LANG): randomized(lang, 200, 7 + i)
        tax(); shared_formula()
        with open(OUT + '/truth.json', 'w', encoding='utf-8') as f: json.dump(truth, f, ensure_ascii=False)
