"""Agrega facturas nuevas (JSON) al Excel de Canavida y genera el PDF 'Facturas por Mes'.
Uso: python3 actualizar_facturas.py prev.xlsx nuevas.json out.xlsx out.pdf DD/MM/YYYY [pdf_original ...]
Los PDF originales opcionales se anexan al final del reporte.
Las filas de tipo PreFactura / En disputa / Emitida por Canavida no se pasan a Gastos Diarios.
"""
import sys, json, datetime as dt, copy
import openpyxl
from openpyxl.styles import PatternFill
from reportlab.lib.pagesizes import letter, landscape
from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

prev, newj, outx, outp, hoy = sys.argv[1:6]
originales = sys.argv[6:]
TC = 459
MESES = ['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre']
EXCL = ('PreFactura', 'En disputa', 'Emitida por Canavida')
NEW_FILL = PatternFill('solid', fgColor='FFF2CC')

wb = openpyxl.load_workbook(prev)
fm = wb['Facturas por Mes']; gd = wb['Gastos Diarios']
nuevas = json.load(open(newj))

# consecutivos existentes (evitar duplicados)
exist = {str(r[8]) for r in fm.iter_rows(min_row=5, values_only=True) if r[8]}
nuevas = [n for n in nuevas if n['consecutivo'] not in exist]

# limpiar resaltado de la corrida anterior
for row in fm.iter_rows(min_row=5):
    for c in row:
        if c.fill is not None and c.fill.fgColor is not None and c.fill.fgColor.rgb in ('00FFF2CC', 'FFFFF2CC'):
            c.fill = PatternFill()

# localizar la sección del último mes (debe ser el mes de las nuevas)
total_row = max(r for r in range(1, fm.max_row + 1) if fm.cell(r, 7).value == 'Total USD (sin pre-facturas):')
sec_title = max(r for r in range(1, total_row) if isinstance(fm.cell(r, 1).value, str) and fm.cell(r, 2).value is None and fm.cell(r,1).value.split(' ')[0] in MESES)
first = sec_title + 2
mes_actual = fm.cell(sec_title, 1).value
for n in nuevas:
    d = dt.datetime.strptime(n['fecha'], '%Y-%m-%d')
    assert f"{MESES[d.month-1]} {d.year}" == mes_actual, f"mes distinto: {n}"

style_src = [copy.copy(fm.cell(total_row - 1, c)._style) for c in range(1, 13)]
tot_vals = [fm.cell(total_row, c).value for c in range(1, 13)]
tot_style = [copy.copy(fm.cell(total_row, c)._style) for c in range(1, 13)]
r = total_row
for n in nuevas:
    usd = round(n['monto'] / TC, 2) if n['moneda'] == 'CRC' else n['monto']
    if n['tipo'].startswith('NotaCredito'):
        usd = -abs(usd)
    vals = [dt.datetime.strptime(n['fecha'], '%Y-%m-%d'), n['proveedor'], n['categoria'], n['descripcion'], n['metodo'],
            n['moneda'], n['monto'], usd, n['consecutivo'], n['tipo'], 'No' if n['tipo'] in EXCL else 'Agregada', n['archivo']]
    for c, v in enumerate(vals, 1):
        cell = fm.cell(r, c, v); cell._style = copy.copy(style_src[c-1]); cell.fill = NEW_FILL
    r += 1
last = r - 1
for c in range(1, 13):
    cell = fm.cell(r, c, tot_vals[c-1]); cell._style = tot_style[c-1]
fm.cell(r, 8).value = (f'=SUMIFS(H{first}:H{last},' + ','.join(f'J{first}:J{last},"<>{e}"' for e in EXCL) + ')')
fm['A2'] = f'Actualizado: {hoy} · Fuente: Gmail · Tipo de cambio usado para colones: ₡{TC} por $'

# Gastos Diarios
g = max(x for x in range(6, gd.max_row + 1) if gd.cell(x, 1).value is not None)
gstyle = [copy.copy(gd.cell(g, c)._style) for c in range(1, 9)]
for n in nuevas:
    if n['tipo'] in EXCL:
        continue
    g += 1
    sign = -1 if n['tipo'].startswith('NotaCredito') else 1
    if n['moneda'] == 'CRC':
        monto = f"={sign*n['monto']}/{TC}"
    else:
        monto = sign * n['monto']
    vals = [dt.datetime.strptime(n['fecha'], '%Y-%m-%d'), n['categoria'], n['descripcion'][:80], n['proveedor'], n['metodo'],
            monto, int(n['consecutivo'][-10:]), 'Auto Gmail']
    for c, v in enumerate(vals, 1):
        cell = gd.cell(g, c, v); cell._style = copy.copy(gstyle[c-1])
wb.save(outx)

# ---------- PDF ----------
pdfmetrics.registerFont(TTFont('DV', '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf'))
pdfmetrics.registerFont(TTFont('DVB', '/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf'))
ss = getSampleStyleSheet()
P = ParagraphStyle('p', parent=ss['Normal'], fontName='DV', fontSize=6.5, leading=8)
H1 = ParagraphStyle('h1', parent=ss['Title'], fontName='DVB', fontSize=14)
H2 = ParagraphStyle('h2', parent=ss['Heading2'], fontName='DVB', fontSize=11)
SM = ParagraphStyle('sm', parent=P, fontSize=8, leading=10)
newset = {n['consecutivo'] for n in nuevas}

secciones = []; cur = None
for row in fm.iter_rows(min_row=4, values_only=True):
    a = row[0]
    if isinstance(a, str) and row[1] is None and a.split(' ')[0] in MESES:
        cur = {'mes': a, 'rows': []}; secciones.append(cur); continue
    if isinstance(a, dt.datetime) and cur is not None:
        cur['rows'].append(row)
def tot(rows): return sum((x[7] or 0) for x in rows if x[9] not in EXCL)

doc = SimpleDocTemplate(outp, pagesize=landscape(letter), leftMargin=24, rightMargin=24, topMargin=24, bottomMargin=24)
el = [Paragraph('Canavida – Facturas recibidas por correo (PDF), organizadas por mes', H1),
      Paragraph(f'Actualizado: {hoy} · Fuente: Gmail · Tipo de cambio usado para colones: ₡{TC} por $ · Filas resaltadas = nuevas en esta actualización', SM),
      Spacer(1, 8), Paragraph('Resumen por mes', H2)]
res = [['Mes', 'Facturas', 'Total USD']] + [[s['mes'], len(s['rows']), f"{tot(s['rows']):,.2f}"] for s in secciones]
res.append(['Total', sum(len(s['rows']) for s in secciones), f"{sum(tot(s['rows']) for s in secciones):,.2f}"])
t = Table(res, colWidths=[140, 70, 90])
t.setStyle(TableStyle([('FONT', (0,0), (-1,-1), 'DV', 9), ('FONT', (0,0), (-1,0), 'DVB', 9), ('FONT', (0,-1), (-1,-1), 'DVB', 9),
    ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#1F4E78')), ('TEXTCOLOR', (0,0), (-1,0), colors.white),
    ('ALIGN', (1,0), (-1,-1), 'RIGHT'), ('GRID', (0,0), (-1,-1), 0.3, colors.grey)]))
el += [t, Spacer(1, 10)]
cw = [48, 105, 95, 190, 72, 28, 62, 55, 95]
for s in secciones:
    el.append(Paragraph(s['mes'], H2))
    data = [['Fecha', 'Proveedor', 'Categoría', 'Descripción', 'Método', 'Mon.', 'Monto orig.', 'USD', 'Consecutivo']]
    hl = []
    for i, x in enumerate(s['rows'], 1):
        data.append([x[0].strftime('%d/%m/%Y'), Paragraph(str(x[1] or ''), P), Paragraph(str(x[2] or ''), P), Paragraph(str(x[3] or '')[:160], P),
                     Paragraph(str(x[4] or ''), P), x[5] or '', f"{x[6]:,.2f}" if isinstance(x[6], (int, float)) else '',
                     f"{x[7]:,.2f}" if isinstance(x[7], (int, float)) else '', str(x[8] or x[9] or '')])
        if str(x[8]) in newset: hl.append(i)
    data.append(['', '', '', '', '', '', 'Total USD', f"{tot(s['rows']):,.2f}", ''])
    t = Table(data, colWidths=cw, repeatRows=1)
    st = [('FONT', (0,0), (-1,-1), 'DV', 6.5), ('FONT', (0,0), (-1,0), 'DVB', 7), ('FONT', (0,-1), (-1,-1), 'DVB', 7.5),
          ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#1F4E78')), ('TEXTCOLOR', (0,0), (-1,0), colors.white),
          ('VALIGN', (0,0), (-1,-1), 'TOP'), ('ALIGN', (6,0), (7,-1), 'RIGHT'),
          ('LINEBELOW', (0,0), (-1,-2), 0.25, colors.lightgrey)]
    st += [('BACKGROUND', (0,i), (-1,i), colors.HexColor('#FFF2CC')) for i in hl]
    t.setStyle(TableStyle(st)); el += [t, Spacer(1, 12)]
doc.build(el)
if originales:
    from pypdf import PdfWriter
    w = PdfWriter()
    for f in [outp] + originales:
        w.append(f)
    with open(outp, 'wb') as fh:
        w.write(fh)
print(json.dumps({s['mes']: [len(s['rows']), round(tot(s['rows']), 2)] for s in secciones}, ensure_ascii=False))
print('nuevas', len(nuevas))
