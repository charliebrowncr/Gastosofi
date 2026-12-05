#!/usr/bin/env python3
"""Procesa las facturas descargadas del correo y genera el reporte diario.

Entrada : carpeta de staging con una subcarpeta por hilo de Gmail
          (<thread_id>/meta.json + PDF + XML de Hacienda).
Salida  : facturas/AAAA-MM/*.pdf          (PDF acomodados por mes)
          data/facturas.json              (registro acumulado, evita duplicados)
          reportes/Facturas_Gastos_<fecha>.xlsx  (formato "Gastos Diarios" por mes)
          reportes/Reporte_Facturas_<fecha>.pdf  (resumen + PDFs nuevos)

Uso: python3 tools/procesar_facturas.py <staging_dir> [--fecha AAAA-MM-DD]
"""
import argparse, datetime as dt, json, re, shutil, sys, unicodedata
from collections import defaultdict
from pathlib import Path
import xml.etree.ElementTree as ET

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pypdf import PdfReader, PdfWriter
from reportlab.lib import colors
from reportlab.lib.pagesizes import landscape, letter
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import (PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle)

ROOT = Path(__file__).resolve().parent.parent
PLANTILLA = ROOT / "Copy of Canavida Gastos Ingresos Oficial (2).xlsx"
LEDGER = ROOT / "data" / "facturas.json"
TC_DEFECTO = 459.0  # ₡ por $, el mismo que usa la plantilla en sus registros más recientes
MESES = ["", "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto",
         "Septiembre", "Octubre", "Noviembre", "Diciembre"]
VERDE = "1F5C4A"

# Palabras clave (proveedor + detalle) -> categoría de la hoja "Listas"
REGLAS = [
    (r"booking\.com|airbnb|expedia|comision", "Comisiones de plataformas"),
    (r"supermercado|walmart|maxi ?pali|mas x menos|\bpali\b|automercado|megasuper|ekono|perimercado|\bbm de uvita|pequeno mundo|carniceria|panaderia|verduler|fruta|licor|spirits|wine|vino|cerveza|\bpops\b|aliment|burrito|restaurante|\bsoda\b|pizza|\bcafe\b|cocina|zaika|half moon|ceviche", "Alimentos y bebidas"),
    (r"\bice\b|kolbi|factura digital|instituto costarricense de electricidad|\bclaro\b|liberty|telefon|internet|wireless|direccion de agua|acueducto|\basada\b|water|electricidad|coopeguanacaste", "Servicios públicos e internet"),
    (r"ferreter|materiales|construc|madera|coopemadereros|colono|fixsur|\bepa\b|pintura|electrica|plomer|tornill|cemento|acarreo|agregado|bambu|puertas|ventana|loseta|silicon|cerradura|llave chorro|armadura|industrial|lona|tecno soluciones|mano de obra|quimica|primer|diluyente|mantenimiento y reparacion", "Mantenimiento y reparaciones"),
    (r"instituto nacional de seguros|\bins\b|seguro|poliza|mapfre", "Seguros"),
    (r"ccss|caja costarricense", "Cargas sociales (CCSS/INS)"),
    (r"contador|iva|declaraci|municipalidad|patente|hacienda|impuesto|meic", "Impuestos y patentes"),
    (r"software|anthropic|sistemas de tiempo|pricelabs|\bquo\b|openphone|google|microsoft|lodgify|zoom|adobe", "Software y tecnología"),
    (r"combustible|gasolin|diesel|servicentro|estacion de servicio|mecanic|motor|moto |clutch|llanta|repuesto|faja automotriz|transporte", "Combustible y transporte"),
    (r"lavander|limpieza|clean|desengrasante|detergent|papel higienico", "Limpieza y lavandería"),
    (r"piscina|pool|clarificador|vivero|jardin|cloro|agro|canero|insecticida|aceite cadena", "Jardinería y piscinas"),
    (r"mueble|colchon|tapic", "Muebleria"),
    (r"publicidad|marketing|facebook|meta platforms", "Marketing y publicidad"),
    (r"amenit|blancos|toalla|sabana|cilindros|gas lp|libreria|bazar", "Suministros y amenities"),
]


def norm(s):
    s = unicodedata.normalize("NFKD", s or "").encode("ascii", "ignore").decode()
    return s.lower()


def categoria(proveedor, detalle):
    texto = norm(f"{proveedor} {detalle}")
    for patron, cat in REGLAS:
        if re.search(norm(patron), texto):
            return cat
    return "Imprevistos y otros"


def local(tag):
    return tag.rsplit("}", 1)[-1]


def find(el, *path):
    """Busca por nombre local ignorando namespaces."""
    cur = [el]
    for name in path:
        nxt = []
        for c in cur:
            nxt.extend(ch for ch in c if local(ch.tag) == name)
        if not nxt:
            return None
        cur = nxt
    return cur[0]


def text(el, *path):
    e = find(el, *path)
    return e.text.strip() if e is not None and e.text else None


def leer_xml(path):
    try:
        root = ET.parse(path).getroot()
    except ET.ParseError:
        return None
    tipo = local(root.tag)
    if tipo not in ("FacturaElectronica", "TiqueteElectronico", "NotaCreditoElectronica",
                    "NotaDebitoElectronica", "FacturaElectronicaCompra"):
        return None
    total = text(root, "ResumenFactura", "TotalComprobante")
    moneda = text(root, "ResumenFactura", "CodigoTipoMoneda", "CodigoMoneda") or "CRC"
    tc = text(root, "ResumenFactura", "CodigoTipoMoneda", "TipoCambio")
    detalles = [text(l, "Detalle") for l in (find(root, "DetalleServicio") or [])]
    detalles = [d for d in detalles if d]
    desc = detalles[0] if detalles else ""
    if len(detalles) > 1:
        desc += f" (+{len(detalles) - 1} líneas)"
    medio = text(root, "MedioPago") or text(root, "ResumenFactura", "MedioPago", "TipoMedioPago")
    signo = -1 if tipo == "NotaCreditoElectronica" else 1
    return {
        "tipo": tipo,
        "clave": text(root, "Clave"),
        "consecutivo": text(root, "NumeroConsecutivo"),
        "fecha": (text(root, "FechaEmision") or "")[:10],
        "proveedor": text(root, "Emisor", "NombreComercial") or text(root, "Emisor", "Nombre"),
        "razon_social": text(root, "Emisor", "Nombre"),
        "cedula_emisor": text(root, "Emisor", "Identificacion", "Numero"),
        "receptor": text(root, "Receptor", "Nombre"),
        "moneda": moneda,
        "tipo_cambio": float(tc) if tc else None,
        "total": signo * float(total) if total else None,
        "descripcion": desc[:120],
        "medio_pago": {"01": "Efectivo", "02": "Tarjeta", "04": "Transferencia / SINPE",
                       "06": "Transferencia / SINPE"}.get(medio or "", None),
    }


MONTO_RE = re.compile(r"(?:total\s*(?:comprobante|a pagar|factura|general)?|monto total)\D{0,25}?([\d.,]{3,})", re.I)
FECHA_RE = re.compile(r"(\d{1,2})[/-](\d{1,2})[/-](20\d{2})")


def a_numero(s):
    s = s.strip(".,")
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".") if len(s.split(",")[-1]) == 2 else s.replace(",", "")
    try:
        return float(s)
    except ValueError:
        return None


def leer_pdf(path, meta):
    """Respaldo cuando no hay XML: saca total y fecha del texto del PDF."""
    try:
        txt = "\n".join((p.extract_text() or "") for p in PdfReader(str(path)).pages[:3])
    except Exception:
        txt = ""
    montos = [a_numero(m) for m in MONTO_RE.findall(txt)]
    montos = [m for m in montos if m]
    f = FECHA_RE.search(txt)
    fecha = f"{f.group(3)}-{int(f.group(2)):02d}-{int(f.group(1)):02d}" if f else (meta.get("date") or "")[:10]
    usd = bool(re.search(r"\bUSD\b|US\$|d[oó]lares|\$\s?\d", txt, re.I)) and not re.search(r"₡|\bCRC\b|colones", txt, re.I)
    clave = re.search(r"\b(506\d{47})\b", txt)
    return {
        "tipo": "PDF (sin XML)",
        "clave": clave.group(1) if clave else None,
        "consecutivo": clave.group(1)[21:41] if clave else None,
        "fecha": fecha,
        "proveedor": proveedor_desde_meta(meta),
        "moneda": "USD" if usd else "CRC",
        "tipo_cambio": None,
        "total": max(montos) if montos else None,
        "descripcion": (meta.get("subject") or "").replace("RV: ", "")[:120],
        "medio_pago": None,
        "revisar": "Monto leído del PDF, verificar",
    }


def proveedor_desde_meta(meta):
    of = meta.get("original_from") or ""
    nombres = [n.strip() for n in re.findall(r"(?:De|From):\s*\"?([^<\"\n|]+)", of) if n.strip()]
    nombres = [n for n in nombres if "seguin" not in n.lower() and "canavida" not in n.lower()]
    if nombres:
        return nombres[-1]
    return (meta.get("subject") or "").replace("RV: ", "")[:60]


def slug(s, n=40):
    s = re.sub(r"[^A-Za-z0-9]+", "_", norm(s)).strip("_")
    return s[:n] or "proveedor"


ES_FACTURA = re.compile(r"factura|invoice|comprobante|recibo|receipt|tiquete|total", re.I)


def grupos_de_hilo(d, meta):
    """Un correo puede traer varias facturas: empareja cada XML con su(s) PDF por la clave."""
    pdfs = sorted(p for p in d.iterdir() if p.suffix.lower() == ".pdf")
    xmls = [(x, leer_xml(x)) for x in sorted(d.iterdir()) if x.suffix.lower() == ".xml"]
    xmls = [(x, dx) for x, dx in xmls if dx]
    vistos, grupos, usados = set(), [], set()
    for x, dx in xmls:
        if dx.get("clave") in vistos:
            continue
        vistos.add(dx.get("clave"))
        ids = [i for i in (dx.get("clave"), dx.get("consecutivo"), x.stem.split("_")[0]) if i]
        mios = [p for p in pdfs if any(i in p.name for i in ids)]
        usados.update(mios)
        grupos.append([dx, mios])
    sobrantes = [p for p in pdfs if p not in usados]
    if len(grupos) == 1 and not grupos[0][1]:
        grupos[0][1] = sobrantes  # una sola factura: todos los PDF son suyos
        sobrantes = []
    for p in sobrantes:  # PDF sin XML: leer el texto del PDF
        dp = leer_pdf(p, meta)
        try:
            txt = " ".join((pg.extract_text() or "") for pg in PdfReader(str(p)).pages[:2])
        except Exception:
            txt = ""
        if dp.get("total") is None and not ES_FACTURA.search(txt + " " + p.name):
            continue  # p.ej. catálogos u hojas de check-in
        if dp.get("total") is not None and any(g[0].get("total") == dp["total"] for g in grupos):
            continue  # mismo monto en el mismo correo (factura + recibo)
        if dp.get("total") is None:
            dp["revisar"] = "Sin monto legible, verificar"
        grupos.append([dp, [p]])
    return [g for g in grupos if g[1]]  # solo facturas que vienen en PDF


def procesar(staging, ledger):
    nuevas = []
    claves = {f["clave"] for f in ledger.values() if f.get("clave")}
    for d in sorted(p for p in Path(staging).iterdir() if p.is_dir()):
        meta_p = d / "meta.json"
        meta = json.loads(meta_p.read_text()) if meta_p.exists() else {"thread_id": d.name}
        tid = meta.get("thread_id") or d.name
        if re.search(r"pre-?factura|proforma|cotizaci", norm(meta.get("subject") or "")):
            continue  # proformas: no son facturas
        for n, (datos, pdfs) in enumerate(grupos_de_hilo(d, meta)):
            receptor = norm(datos.get("receptor") or "")
            if "canavida" in norm(datos.get("razon_social") or "") and "canavida" not in receptor:
                continue  # factura emitida por Canavida (ingreso), no es gasto
            if receptor and "canavida" not in receptor:
                datos["revisar"] = f"Receptor: {datos.get('receptor')}"
            clave_id = datos.get("clave") or f"hilo-{tid}-{n}"
            if clave_id in claves or clave_id in ledger:
                continue
            claves.add(clave_id)
            datos.update(thread_id=tid, asunto=meta.get("subject"), recibido=(meta.get("date") or "")[:10])
            if not datos.get("fecha"):
                datos["fecha"] = datos["recibido"]
            datos["categoria"] = categoria(datos.get("proveedor") or "", datos.get("descripcion") or "")
            mes = datos["fecha"][:7]
            destino = ROOT / "facturas" / mes
            destino.mkdir(parents=True, exist_ok=True)
            base = f"{datos['fecha']}_{slug(datos.get('proveedor') or 'proveedor')}_{(datos.get('consecutivo') or clave_id)[-10:]}"
            archivos = []
            for i, p in enumerate(pdfs):
                nombre = base + (f"_{i + 1}" if i else "") + ".pdf"
                shutil.copy2(p, destino / nombre)
                archivos.append(f"facturas/{mes}/{nombre}")
            datos["pdf"] = archivos
            ledger[clave_id] = datos
            nuevas.append(clave_id)
    return nuevas


def usd(f):
    if f.get("total") is None:
        return None
    if f.get("moneda") == "USD":
        return round(f["total"], 2)
    tc = f.get("tipo_cambio")
    tc = tc if tc and tc > 1 else TC_DEFECTO
    return round(f["total"] / tc, 2)


def registros_oficiales():
    """Montos en ₡ ya anotados a mano en la plantilla, para marcar posibles duplicados."""
    vistos = []
    try:
        ws = openpyxl.load_workbook(PLANTILLA)["Gastos Diarios"]
        for r in ws.iter_rows(min_row=6, values_only=True):
            if r[0] and r[5] is not None:
                m = re.match(r"=\s*([\d.]+)\s*/", str(r[5]))
                vistos.append((r[0].date() if hasattr(r[0], "date") else r[0],
                               float(m.group(1)) if m else None,
                               float(r[5]) if not m and isinstance(r[5], (int, float)) else None))
    except Exception:
        pass
    return vistos


def posible_duplicado(f, oficiales):
    try:
        fecha = dt.date.fromisoformat(f["fecha"])
    except Exception:
        return False
    for d, crc, usd_v in oficiales:
        if not isinstance(d, dt.date) or abs((d - fecha).days) > 3:
            continue
        if f.get("moneda") != "USD" and crc and f.get("total") and abs(crc - f["total"]) < 1:
            return True
        if usd_v and usd(f) and abs(usd_v - usd(f)) < 0.05:
            return True
    return False


# ---------------------------------------------------------------- Excel
def estilo_encabezado(ws, fila, ncol):
    for c in range(1, ncol + 1):
        cell = ws.cell(row=fila, column=c)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=VERDE)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def excel(ledger, nuevas, fecha_hoy, salida):
    oficiales = registros_oficiales()
    wb = openpyxl.Workbook()
    res = wb.active
    res.title = "Resumen por mes"
    por_mes = defaultdict(list)
    for k, f in ledger.items():
        por_mes[f["fecha"][:7]].append((k, f))
    meses = sorted(por_mes)
    borde = Border(bottom=Side(style="thin", color="DDDDDD"))
    cols = ["Fecha", "Categoría", "Descripción", "Proveedor", "Método de pago", "Monto (USD)",
            "Nº factura / Notas", "Monto original", "Moneda", "Tipo de cambio", "Nueva hoy",
            "¿Ya en registro oficial?", "Archivo PDF"]
    anchos = [12, 28, 44, 34, 20, 13, 24, 15, 8, 10, 10, 14, 60]
    for mes in meses:
        a, m = mes.split("-")
        ws = wb.create_sheet(f"{MESES[int(m)]} {a}")
        ws["A1"] = f"Facturas del correo – {MESES[int(m)]} {a}"
        ws["A1"].font = Font(bold=True, size=16, color=VERDE)
        ws["A2"] = ("Mismo formato que la hoja 'Gastos Diarios'. Columnas A–G se pueden copiar y pegar "
                    f"en la plantilla oficial. Colones convertidos a ₡{TC_DEFECTO:.0f} por $ salvo que la factura indique otro tipo de cambio.")
        ws["A2"].font = Font(italic=True, size=9, color="555555")
        ws["A4"], ws["E4"] = "Registros:", "TOTAL DEL MES"
        ws.append([])
        ws.append(cols)
        estilo_encabezado(ws, 5, len(cols))
        filas = sorted(por_mes[mes], key=lambda kf: (kf[1]["fecha"], kf[1].get("proveedor") or ""))
        for k, f in filas:
            tc = f.get("tipo_cambio") if f.get("tipo_cambio") and f["tipo_cambio"] > 1 else TC_DEFECTO
            r = ws.max_row + 1
            monto = (f"=H{r}/J{r}" if f.get("moneda") != "USD" else f"=H{r}") if f.get("total") is not None else None
            notas = f.get("consecutivo") or ""
            if f.get("revisar"):
                notas = f"{notas} · {f['revisar']}".strip(" ·")
            ws.append([
                dt.date.fromisoformat(f["fecha"]), f["categoria"], f.get("descripcion"), f.get("proveedor"),
                f.get("medio_pago"), monto, notas, f.get("total"), f.get("moneda"),
                tc if f.get("moneda") != "USD" else 1, "Sí" if k in nuevas else "",
                "Posible" if posible_duplicado(f, oficiales) else "", ", ".join(f.get("pdf", [])),
            ])
            ws.cell(row=r, column=1).number_format = "DD/MM/YYYY"
            ws.cell(row=r, column=6).number_format = '"$"#,##0.00'
            ws.cell(row=r, column=8).number_format = "#,##0.00"
            for c in range(1, len(cols) + 1):
                ws.cell(row=r, column=c).border = borde
            if k in nuevas:
                ws.cell(row=r, column=11).fill = PatternFill("solid", fgColor="E3F1EA")
        ult = ws.max_row
        ws["B4"] = f"=COUNT(A6:A{ult})"
        ws["F4"] = f"=SUM(F6:F{ult})"
        ws["F4"].number_format = '"$"#,##0.00'
        ws["F4"].font = Font(bold=True)
        for i, w in enumerate(anchos, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A6"
        ws.auto_filter.ref = f"A5:{get_column_letter(len(cols))}{ult}"

    # Resumen tipo "Gastos e Ingresos": categoría x mes
    res["A1"] = "Canavida – Facturas recibidas por correo"
    res["A1"].font = Font(bold=True, size=16, color=VERDE)
    res["A2"] = f"Actualizado: {fecha_hoy.strftime('%d/%m/%Y')} · Moneda: USD · Fuente: facturas PDF del correo"
    res["A2"].font = Font(italic=True, size=9, color="555555")
    hojas = [wb.worksheets[i + 1].title for i in range(len(meses))]
    res.append([])
    res.append(["GASTOS"] + hojas + ["Total", "% del total"])
    estilo_encabezado(res, 4, len(hojas) + 3)
    cats = sorted({f["categoria"] for f in ledger.values()})
    fila_total = 5 + len(cats)
    for i, c in enumerate(cats):
        r = 5 + i
        fila = [c]
        for h in hojas:
            fila.append(f"=SUMIFS('{h}'!$F:$F,'{h}'!$B:$B,$A{r})")
        tl = get_column_letter(len(hojas) + 2)
        fila += [f"=SUM(B{r}:{get_column_letter(len(hojas) + 1)}{r})", f"=IF(${tl}${fila_total}=0,0,{tl}{r}/${tl}${fila_total})"]
        res.append(fila)
    tot = ["TOTAL GASTOS"] + [f"=SUM({get_column_letter(j)}5:{get_column_letter(j)}{fila_total - 1})" for j in range(2, len(hojas) + 3)] + [1]
    res.append(tot)
    for r in range(5, fila_total + 1):
        for j in range(2, len(hojas) + 3):
            res.cell(row=r, column=j).number_format = '"$"#,##0.00'
        res.cell(row=r, column=len(hojas) + 3).number_format = "0.0%"
    for j in range(1, len(hojas) + 4):
        res.cell(row=fila_total, column=j).font = Font(bold=True)
        res.cell(row=fila_total, column=j).fill = PatternFill("solid", fgColor="E3F1EA")
    res.column_dimensions["A"].width = 38
    for j in range(2, len(hojas) + 4):
        res.column_dimensions[get_column_letter(j)].width = 16
    r = fila_total + 2
    res.cell(row=r, column=1, value=f"Facturas nuevas en esta actualización: {len(nuevas)}").font = Font(bold=True)
    res.cell(row=r + 1, column=1, value=f"Facturas acumuladas: {len(ledger)}")
    res.cell(row=r + 2, column=1, value="Las filas marcadas 'Posible' en '¿Ya en registro oficial?' coinciden en fecha y monto con un gasto ya anotado a mano; revíselas antes de copiarlas.").font = Font(italic=True, size=9)
    wb.save(salida)


# ---------------------------------------------------------------- PDF
def pdf(ledger, nuevas, fecha_hoy, salida, adjuntar_max_mb=8):
    st = getSampleStyleSheet()
    h1 = ParagraphStyle("h1", parent=st["Title"], textColor=colors.HexColor("#" + VERDE), fontSize=18)
    h2 = ParagraphStyle("h2", parent=st["Heading2"], textColor=colors.HexColor("#" + VERDE))
    small = ParagraphStyle("s", parent=st["BodyText"], fontSize=7.5, leading=9)
    doc = SimpleDocTemplate(str(salida) + ".tmp", pagesize=landscape(letter),
                            leftMargin=1.2 * cm, rightMargin=1.2 * cm, topMargin=1.2 * cm, bottomMargin=1.2 * cm)
    el = [Paragraph("Canavida – Reporte diario de facturas", h1),
          Paragraph(f"Actualizado el {fecha_hoy.strftime('%d/%m/%Y')} · {len(nuevas)} facturas nuevas · "
                    f"{len(ledger)} acumuladas · montos en USD (CRC {TC_DEFECTO:.0f} por USD si la factura no indica tipo de cambio)", st["BodyText"]),
          Spacer(1, 10)]
    por_mes = defaultdict(list)
    for k, f in ledger.items():
        por_mes[f["fecha"][:7]].append((k, f))
    meses = sorted(por_mes)
    cats = sorted({f["categoria"] for f in ledger.values()})
    nombres = [f"{MESES[int(m[5:])]} {m[:4]}" for m in meses]
    data = [["Categoría"] + nombres + ["Total"]]
    tot_mes = [0.0] * len(meses)
    for c in cats:
        fila, t = [c], 0.0
        for i, m in enumerate(meses):
            v = sum(usd(f) or 0 for _, f in por_mes[m] if f["categoria"] == c)
            tot_mes[i] += v
            t += v
            fila.append(f"${v:,.2f}" if v else "–")
        data.append(fila + [f"${t:,.2f}"])
    data.append(["TOTAL"] + [f"${v:,.2f}" for v in tot_mes] + [f"${sum(tot_mes):,.2f}"])
    t = Table(data, hAlign="LEFT")
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#" + VERDE)), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"), ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E3F1EA")), ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
        ("FONTSIZE", (0, 0), (-1, -1), 9), ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#CCCCCC"))]))
    el += [Paragraph("Resumen por categoría y mes", h2), t]

    def tabla(filas, titulo):
        d = [["Fecha", "Proveedor", "Descripción", "Categoría", "Nº factura", "Original", "USD"]]
        for k, f in filas:
            d.append([f["fecha"], Paragraph(f.get("proveedor") or "", small), Paragraph(f.get("descripcion") or "", small),
                      Paragraph(f["categoria"], small), Paragraph((f.get("consecutivo") or "")[-10:], small),
                      f"{f.get('moneda', '')} {f['total']:,.2f}" if f.get("total") is not None else "?",
                      f"${usd(f):,.2f}" if usd(f) is not None else "?"])
        tb = Table(d, colWidths=[2.0 * cm, 5.2 * cm, 7.4 * cm, 4.2 * cm, 2.6 * cm, 2.9 * cm, 2.2 * cm], repeatRows=1)
        tb.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#" + VERDE)), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTSIZE", (0, 0), (-1, -1), 7.5), ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("ALIGN", (5, 0), (-1, -1), "RIGHT"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F4F8F6")])]))
        return [Paragraph(titulo, h2), tb]

    nuevas_f = sorted(((k, ledger[k]) for k in nuevas), key=lambda kf: kf[1]["fecha"])
    if nuevas_f:
        el += [PageBreak()] + tabla(nuevas_f, f"Facturas nuevas en esta actualización ({len(nuevas_f)})")
    for m, n in zip(meses, nombres):
        filas = sorted(por_mes[m], key=lambda kf: kf[1]["fecha"])
        el += [PageBreak()] + tabla(filas, f"{n} – {len(filas)} facturas – ${sum(usd(f) or 0 for _, f in filas):,.2f}")
    doc.build(el)

    # Anexar los PDF originales de las facturas nuevas (máx. 8 MB: el correo admite 10 MB por archivo)
    w = PdfWriter()
    w.append(str(salida) + ".tmp")
    usados, omitidos = 0, 0
    for k, f in nuevas_f:
        for rel in f.get("pdf", []):
            p = ROOT / rel
            if usados + p.stat().st_size > adjuntar_max_mb * 1024 * 1024:
                omitidos += 1
                continue
            try:
                w.append(str(p))
                usados += p.stat().st_size
            except Exception:
                omitidos += 1
    with open(salida, "wb") as fh:
        w.write(fh)
    Path(str(salida) + ".tmp").unlink()
    return omitidos


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("staging")
    ap.add_argument("--fecha", default=dt.date.today().isoformat())
    a = ap.parse_args()
    hoy = dt.date.fromisoformat(a.fecha)
    ledger = json.loads(LEDGER.read_text()) if LEDGER.exists() else {}
    nuevas = procesar(a.staging, ledger)
    LEDGER.parent.mkdir(exist_ok=True)
    LEDGER.write_text(json.dumps(ledger, ensure_ascii=False, indent=1, sort_keys=True))
    (ROOT / "reportes").mkdir(exist_ok=True)
    xl = ROOT / "reportes" / f"Facturas_Gastos_{hoy.isoformat()}.xlsx"
    pd = ROOT / "reportes" / f"Reporte_Facturas_{hoy.isoformat()}.pdf"
    excel(ledger, nuevas, hoy, xl)
    omitidos = pdf(ledger, nuevas, hoy, pd)
    sin_monto = [k for k in nuevas if ledger[k].get("total") is None or ledger[k].get("revisar")]
    print(json.dumps({"nuevas": len(nuevas), "total": len(ledger), "excel": str(xl), "pdf": str(pd),
                      "pdf_omitidos_por_tamano": omitidos, "revisar": sin_monto,
                      "usd_nuevas": round(sum(usd(ledger[k]) or 0 for k in nuevas), 2)}, ensure_ascii=False))


if __name__ == "__main__":
    main()
