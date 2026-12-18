import os
import csv
from datetime import date
from collections import defaultdict
import collections

from django.conf import settings
from django.shortcuts import render, redirect
from django.http import HttpResponse
from django.forms import inlineformset_factory
from django.http import HttpResponse, HttpResponseForbidden
from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.shortcuts import redirect
from collections import defaultdict
from .models import ProductionDisplay 



from .models import Presentation, Shipment, ShipmentItem
from .forms import (
    ShipmentForm,
    ShipmentItemForm,
    BaseShipmentItemFormSet,
)

from django.contrib.auth.decorators import login_required, permission_required

import json
from datetime import datetime, timedelta
from pathlib import Path

from django.views.decorators.http import require_http_methods
from django.utils.dateparse import parse_date
from django.shortcuts import render, redirect
from django.http import HttpResponse, HttpResponseBadRequest

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

from .models import Shipment, ShipmentItem
from .production_config import ALLOWED_COMBOS, ORDERED_ALIASES

# --- PRODUCCIÓN DEL DÍA (sin migraciones) ------------------------------------
import json
from datetime import date as _date
from django.utils.timezone import localdate
from django.views.decorators.http import require_http_methods
from django.contrib.auth.decorators import login_required
from django.shortcuts import render, redirect
from django.http import HttpResponse, Http404
from django.conf import settings
from django.utils.text import slugify
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.worksheet.page import PageMargins

from .models import Shipment, ShipmentItem
from .production_config import ALLOWED_COMBOS, ORDERED_ALIASES
from .models import Presentation, ProductionDisplay

def _is_agricola(label: str) -> bool:
            canon = _canon_company_label(label).upper()
            try:
                if canon in SPECIAL_EQ11_ROUND_CLIENTS:
                    return True
            except NameError:
                pass
            canon = canon.replace('&', ' ').replace('  ', ' ').strip()
            return 'AGRICOLA' in canon
def _pd_combos_active():
    """
    Devuelve [(presentation_name, size), ...] en el orden de ProductionDisplay (activos).
    """
    return list(
        ProductionDisplay.objects
        .filter(is_active=True)
        .select_related("presentation")
        .order_by("order", "presentation__name", "size")
        .values_list("presentation__name", "size")
    )

import unicodedata, re
# ---- Lista de clientes ----
clientes = [
    "La Cima Produce",
    "RC Organics",
    "GH Farms",
    "Gourmet Baja Farms",
    "GBF Farms",
    "AGRICOLA DH&G GONZALO",
    "AGRICOLA DH&G CRUCES",
    "PRODUCTORA EL GARAL",
    "AGRICOLA DH&G AVILA",
    "AGRICOLA DH&G OTATES",
    "AGRICOLA DH&G LOPEZ",
    "AGRICOLA DH&G VENTURA",
    "AGRICOLA DH&G FAVELA",
    "AGRICOLA DH&G CRISOFORO",
    "AGRICOLA ANGEL DEL NORTE",
]
LEGAL_CLIENT_NAME = {
"La Cima Produce": "La Cima Produce, S.P.R. DE R.L",
"RC Organics": "Empaque N.1 S. DE R.L. DE C.V.",
"GH Farms": "Empaque N.1 S. DE R.L. DE C.V.",
"Gourmet Baja Farms": "Gourmet Baja Farms S. DE R.L. DE C.V.",
"GBF Farms": "GBF Farms S. DE R.L. DE C.V.",
"AGRICOLA DH&G GONZALO": "AGRICOLA DH&G GONZALO",
"AGRICOLA DH&G CRUCES":  "AGRICOLA DH&G CRUCES",
"PRODUCTORA EL GARAL":   "PRODUCTORA EL GARAL",
"AGRICOLA DH&G AVILA":   "AGRICOLA DH&G AVILA",
"AGRICOLA DH&G OTATES":  "AGRICOLA DH&G OTATES",
"AGRICOLA DH&G LOPEZ":   "AGRICOLA DH&G LOPEZ",
"AGRICOLA DH&G VENTURA": "AGRICOLA DH&G VENTURA",
"AGRICOLA DH&G FAVELA":  "AGRICOLA DH&G FAVELA",
"AGRICOLA DH&G CRISOFORO": "AGRICOLA DH&G CRISOFORO",
# Sale como Empaque N.1 en los Excel, igual que RC Organics y GH Farms
"AGRICOLA ANGEL DEL NORTE": "Empaque N.1 S. DE R.L. DE C.V.",
}
LOGO_SLUG = {
    'RC': 'rc-organics',
    'LACIMA': 'la-cima-produce',
    'GH': 'gh-farms',
    'GOURMET': 'gourmet-baja-farms',
    'GBF': 'gbf-farms',
    'AGRICOLA DH & G': 'AGRICOLA',
    'AGRICOLA DH&G GONZALO': 'AGRICOLA',
}

clientes_slug = [(c, slugify(c)) for c in clientes]

def _canon_client(s: str) -> str:
    """
    Normaliza el nombre del cliente a uno de:
      RC / LACIMA / GH / GOURMET / GBF
    Acepta variantes como:
      "La Cima Produce", "RC Organics", "Gourmet Baja Farms",
      razones sociales largas (S. DE R.L. DE C.V., etc.), puntos, espacios raros, etc.
    """
    if not s:
        return ""

    # 1) quitar acentos y bajar a ascii
    t = ''.join(c for c in unicodedata.normalize('NFD', s) if unicodedata.category(c) != 'Mn')
    t = t.lower()

    # 2) reemplazar separadores raros por espacio, colapsar espacios
    t = t.replace('&', ' and ')
    t = t.replace('.', ' ')
    t = re.sub(r'[^a-z0-9]+', ' ', t)
    t = ' '.join(t.split())

    # 3) detección por palabras clave
    #    (no depende de que venga exactamente "la cima" o "rc")
    if 'cima' in t:                   # la cima produce, la cima spr de rl...
        return 'LACIMA'
    if re.search(r'(^| )rc( |$)', t) or 'rcorganics' in t:
        return 'RC'
    if 'gourmet' in t:                # gourmet baja farms, ...
        return 'GOURMET'
    if re.search(r'(^| )gh( |$)', t) or 'ghfarms' in t:
        return 'GH'
    if 'gbf' in t:                    # gbf farms, ...
        return 'GBF'

    # 4) fallback (no reconocido)
    return t.upper()




# --- Empresas soportadas (normalización) ---
COMPANY_CANON = {
    'rc': 'RC',
    'lacima': 'LACIMA', 'la cima': 'LACIMA', 'la_cima': 'LACIMA',
    'gh': 'GH',
    'gourmet': 'GOURMET',
    'gbf': 'GBF',
    'AGRICOLA DH & G': 'agricola dh & g',
    'agricola dh & g': 'AGRICOLA DH & G',
    'agricola dh and g': 'AGRICOLA DH & G',
    'agricola': 'AGRICOLA DH & G',
    'dhg': 'AGRICOLA DH & G',
    'agricola dh g': 'AGRICOLA DH & G',     # opcional (por si llega sin &)
    'agricola': 'AGRICOLA DH & G',
    'AGRICOLA DH&G GONZALO': 'AGRICOLA DH&G GONZALO',
    'agricola dh&g gonzalo': 'AGRICOLA DH&G GONZALO',
    'agricola dh & g gonzalo': 'AGRICOLA DH&G GONZALO',
    'agricola gonzalo': 'AGRICOLA DH&G GONZALO',
    'gonzalo': 'AGRICOLA DH&G GONZALO',
    'AGRICOLA DH&G CRUCES': 'AGRICOLA DH&G CRUCES',
    'agricola dh&g cruces': 'AGRICOLA DH&G CRUCES',
    'agricola dh & g cruces': 'AGRICOLA DH&G CRUCES',
    'agricola cruces': 'AGRICOLA DH&G CRUCES',
    'cruces': 'AGRICOLA DH&G CRUCES',
    'PRODUCTORA EL GARAL': 'PRODUCTORA EL GARAL',
    'productora el garal': 'PRODUCTORA EL GARAL',
    'el garal': 'PRODUCTORA EL GARAL',
    'garal': 'PRODUCTORA EL GARAL',
    'AGRICOLA DH&G AVILA': 'AGRICOLA DH&G AVILA',
    'agricola dh&g avila': 'AGRICOLA DH&G AVILA',
    'agricola dh & g avila': 'AGRICOLA DH&G AVILA',
    'agricola avila': 'AGRICOLA DH&G AVILA',
    'avila': 'AGRICOLA DH&G AVILA',
    'AGRICOLA DH&G OTATES': 'AGRICOLA DH&G OTATES',
    'agricola dh&g otates': 'AGRICOLA DH&G OTATES',
    'agricola dh & g otates': 'AGRICOLA DH&G OTATES',
    'agricola otates': 'AGRICOLA DH&G OTATES',
    'otates': 'AGRICOLA DH&G OTATES',
    'AGRICOLA DH&G LOPEZ': 'AGRICOLA DH&G LOPEZ',
    'agricola dh&g lopez': 'AGRICOLA DH&G LOPEZ',
    'agricola dh & g lopez': 'AGRICOLA DH&G LOPEZ',
    'agricola lopez': 'AGRICOLA DH&G LOPEZ',
    'lopez': 'AGRICOLA DH&G LOPEZ',
    'AGRICOLA DH&G VENTURA': 'AGRICOLA DH&G VENTURA',
    'agricola dh&g ventura': 'AGRICOLA DH&G VENTURA',
    'agricola dh & g ventura': 'AGRICOLA DH&G VENTURA',
    'agricola ventura': 'AGRICOLA DH&G VENTURA',
    'ventura': 'AGRICOLA DH&G VENTURA',
    'AGRICOLA DH&G FAVELA': 'AGRICOLA DH&G FAVELA',
    'agricola dh&g favela': 'AGRICOLA DH&G FAVELA',
    'agricola dh & g favela': 'AGRICOLA DH&G FAVELA',
    'agricola favela': 'AGRICOLA DH&G FAVELA',
    'favela': 'AGRICOLA DH&G FAVELA',
    'AGRICOLA DH&G CRISOFORO': 'AGRICOLA DH&G CRISOFORO',
    'agricola dh&g crisoforo': 'AGRICOLA DH&G CRISOFORO',
    'agricola dh & g crisoforo': 'AGRICOLA DH&G CRISOFORO',
    'agricola crisoforo': 'AGRICOLA DH&G CRISOFORO',
    'crisoforo': 'AGRICOLA DH&G CRISOFORO',
    'AGRICOLA ANGEL DEL NORTE': 'AGRICOLA ANGEL DEL NORTE',
    'agricola angel del norte': 'AGRICOLA ANGEL DEL NORTE',
    'agricola angel': 'AGRICOLA ANGEL DEL NORTE',
    'angel del norte': 'AGRICOLA ANGEL DEL NORTE',
    'angel': 'AGRICOLA ANGEL DEL NORTE',
}
COMPANY_CHOICES = ['RC', 'LACIMA', 'GH', 'GOURMET', 'GBF', 'AGRICOLA DH & G', 'AGRICOLA DH&G GONZALO', 'AGRICOLA DH&G CRUCES', 'PRODUCTORA EL GARAL', 'AGRICOLA DH&G AVILA', 'AGRICOLA DH&G OTATES', 'AGRICOLA DH&G LOPEZ', 'AGRICOLA DH&G VENTURA', 'AGRICOLA DH&G FAVELA', 'AGRICOLA DH&G CRISOFORO', 'AGRICOLA ANGEL DEL NORTE']
DEFAULT_COMPANY = 'LACIMA'  # elige el que prefieras por defecto

import unicodedata
import re

def _canon_size(sz: str) -> str:
    s = (sz or "").strip().upper()
    import unicodedata, re
    s = ''.join(c for c in unicodedata.normalize('NFD', s) if unicodedata.category(c) != 'Mn')
    s = s.replace('-', ' ').replace('_',' ')
    s = re.sub(r'\s+', ' ', s).strip()
    aliases = {
        "X LARGE": "XLARGE",
        "X-LARGE": "XLARGE",
        "XL": "XLARGE",
        "XLG": "XLARGE",
        "LGE": "LARGE",
        "LG": "LARGE",
        "STD": "STANDARD",
        "STANDAR": "STANDARD",
        "STANDART": "STANDARD",
    }
    s = aliases.get(s, s)
    return s.replace(" ", "")  # queda "XLARGE", "STANDARD", etc.
from decimal import Decimal, ROUND_HALF_UP
P340 = Decimal('3.40')

SPECIAL_EQ11_ROUND_CLIENTS = {"AGRICOLA DH & G", "BAJA MIST"}

def _canon_company(name: str | None) -> str | None:
    if not name:
        return None
    n = (name or "").strip().upper()
    if n in {"AGRICOLA DH & G", "BAJA MIST"}:
        return "AGRICOLA DH & G"
    return n

def _round_half_up_to_int(x) -> int:
    return int(Decimal(str(x)).quantize(Decimal('0'), rounding=ROUND_HALF_UP))

def _canon_pair(pres: str, size: str):
    """(PRESENTACIÓN en MAYÚSCULAS compacta, TAMAÑO canónico)"""
    return ((pres or "").strip().upper(), _canon_size(size))


def canon_company(s: str | None) -> str | None:
    if not s:
        return None
    k = (s or '').strip().lower().replace('_', ' ').replace('-', ' ')
    k = " ".join(k.split())
    k = k.replace("&", "&")  # (opcional, aquí lo dejas)
    return COMPANY_CANON.get(k)

def company_slug(canon: str | None) -> str:
    return (canon or 'all').lower()



PROD_DIR = Path(settings.BASE_DIR) / "data" / "production"
PROD_DIR.mkdir(parents=True, exist_ok=True)
def _row_has_numbers(saved_row, per4):
    """Devuelve True si hay algún número > 0 ya sea en manuales o en las 4 columnas de embarques."""
    if not saved_row:
        saved_row = {}
    manuales = [
        saved_row.get("exist_prev", 0),
        saved_row.get("exist_almacen", 0),
        saved_row.get("debe", 0),
        saved_row.get("pago", 0),
        saved_row.get("presto", 0),
        saved_row.get("le_pagaron", 0),
        saved_row.get("prod_dia", 0),
    ]
    return any((x or 0) for x in manuales + list(per4 or []))


# === HELPERS DE DISEÑO PARA SEMANAL ===
P340 = Decimal("3.40")
P200 = Decimal("2.00")
def _is_alcachofa(pres_name: str) -> bool:
    return str(pres_name or "").strip().upper().startswith("ALCACHOFA")
def _is_alcachofa_item(it) -> bool:
    pres = (getattr(it.presentation, "name", "") or "").upper()
    return "ALCACHOFA" in pres  # con esto agarra ALCACHOFA QV MED. 12, etc.

P_ESPAR = Decimal("3.40")
P_ALCA  = Decimal("2.00")
Q01     = Decimal("0.01")



def _week_single_company_sheet(wb, monday, sunday, empresa_label, rows_iter):
    """Hoja estilo 'anterior' para una sola empresa."""
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.utils import get_column_letter
    import os

    ws = wb.create_sheet(f"Semana - {empresa_label}")
    ws.title = f"Semana - {empresa_label}"

    # Estilos
    title_font   = Font(name='Calibri', size=18, bold=True, color="3C78D8")
    subtitle_font= Font(name='Calibri', size=11, italic=True, color="6D6D6D")
    th_font      = Font(name='Calibri', size=12, bold=True, color="FFFFFF")
    th_fill      = PatternFill("solid", fgColor="225577")
    thin_border  = Border(
        left=Side(style='thin', color='AAAAAA'),
        right=Side(style='thin', color='AAAAAA'),
        top=Side(style='thin', color='AAAAAA'),
        bottom=Side(style='thin', color='AAAAAA'),
    )

    # Logo
    LOGO_SLUG_MAP = {
        "La Cima Produce": "la-cima-produce",
        "RC Organics": "gh-farms",
        "GH Farms": "gh-farms",
        "Gourmet Baja Farms": "gourmet-baja-farms",
        "GBF Farms": "gbf-farms",
        "AGRICOLA DH & G": "AGRICOLA",
        "AGRICOLA DH&G GONZALO": "AGRICOLA",
        "AGRICOLA ANGEL DEL NORTE": "gh-farms",   # logo de Empaque N.1
    }
    logo_slug = LOGO_SLUG_MAP.get(empresa_label)
    if logo_slug:
        logo_path = os.path.join(settings.BASE_DIR, "static", "logos", f"{logo_slug}.png")
        if os.path.exists(logo_path):
            img = XLImage(logo_path)
            target_h = 120
            scale = target_h / img.height
            img.width  = int(img.width * scale)
            img.height = int(img.height * scale)
            ws.add_image(img, "A1")

    # Título
    ws.merge_cells(start_row=1, start_column=4, end_row=2, end_column=10)  # D1:J2
    title = f"Resumen semanal {monday.strftime('%d/%m/%Y')} – {sunday.strftime('%d/%m/%Y')} – {empresa_label}"
    tcell = ws.cell(row=1, column=4, value=title)
    tcell.font = title_font
    tcell.alignment = Alignment(horizontal="left", vertical="center")

    ws.cell(row=3, column=4, value="Detalle de embarques y totales por semana") \
      .font = subtitle_font

    # Encabezados
    headers = ["N° EMBARQUE", "N° FACTURA", "FECHA", "PRESENTACIÓN", "TAMAÑO",
               "CANTIDAD", "EQUIV. 11 LBS", "IMPORTE ($)"]
    row = 7
    for col, h in enumerate(headers, start=1):
        c = ws.cell(row=row, column=col, value=h)
        c.font = th_font; c.fill = th_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border
    ws.row_dimensions[row].height = 22
    row += 1

    # Ancho cómodo (grande)
    for idx in range(1, len(headers)+1):
        ws.column_dimensions[get_column_letter(idx)].width = 24
    ws.freeze_panes = "A8"

    total_boxes = 0
    total_eq    = 0.0
    total_amt   = 0.0

    # rows_iter: iterable de dicts con keys: num_emb, inv, date, pres, size, qty, eq, amt
    for r in rows_iter:
        ws.cell(row=row, column=1, value=r["num_emb"])
        ws.cell(row=row, column=2, value=r["inv"])
        ws.cell(row=row, column=3, value=r["date"].strftime('%d/%m/%Y'))
        ws.cell(row=row, column=4, value=r["pres"])
        ws.cell(row=row, column=5, value=r["size"])
        ws.cell(row=row, column=6, value=r["qty"])
        ws.cell(row=row, column=7, value=round(r["eq"], 2))
        ws.cell(row=row, column=8, value=round(r["amt"], 2))
        for c in range(1, 9):
            ws.cell(row=row, column=c).border = thin_border
            if c in (6, 7, 8):
                ws.cell(row=row, column=c).alignment = Alignment(horizontal="right")
            else:
                ws.cell(row=row, column=c).alignment = Alignment(horizontal="center")
        total_boxes += r["qty"]; total_eq += r["eq"]; total_amt += r["amt"]
        row += 1

    # Totales
    row += 1
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    ws.cell(row=row, column=1, value="TOTALES:") \
      .font = Font(name='Calibri', size=12, bold=True, color="225577")
    ws.cell(row=row, column=6, value=total_boxes).font = Font(bold=True)
    ws.cell(row=row, column=7, value=round(total_eq, 2)).font = Font(bold=True)
    ws.cell(row=row, column=8, value=round(total_amt, 2)).font = Font(bold=True)
    return ws


def _week_multi_company_sheet(wb, monday, sunday, company_sections, grand_totals):
    """Hoja multiempresa (nueva) con secciones por empresa y totales generales."""
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    ws = wb.create_sheet("Resumen por empresa")

    title_font   = Font(name='Calibri', size=18, bold=True, color="3C78D8")
    th_font      = Font(name='Calibri', size=12, bold=True, color="FFFFFF")
    th_fill      = PatternFill("solid", fgColor="225577")
    thin_border  = Border(
        left=Side(style='thin', color='AAAAAA'),
        right=Side(style='thin', color='AAAAAA'),
        top=Side(style='thin', color='AAAAAA'),
        bottom=Side(style='thin', color='AAAAAA'),
    )

    r = 1
    ws.cell(row=r, column=1, value=f"Resumen semanal {monday:%d/%m/%Y} – {sunday:%d/%m/%Y}").font = title_font
    r += 2

    # company_sections: iterable de (empresa_label, pres_info, totals, detalle_rows)
    for comp, write_func in company_sections:
        r = write_func(ws, r, thin_border, th_font, th_fill, comp)

    # Totales generales
    ws.cell(row=r, column=1, value="TOTALES GENERALES").font = Font(size=14, bold=True); r += 1
    headers_tot = ["Métrica", "Total"]
    for c, txt in enumerate(headers_tot, start=1):
        cell = ws.cell(row=r, column=c, value=txt)
        cell.font = th_font; cell.fill = th_fill
    r += 1
    for label, val in grand_totals:
        ws.cell(row=r, column=1, value=label)
        ws.cell(row=r, column=2, value=val)
        r += 1
    return ws

def load_prod(d: date):
    p = _prod_path(d)
    if p.exists():
        with p.open("r", encoding="utf-8") as f:
            return json.load(f)
    return None

def save_prod(d: date, payload: dict):
    p = _prod_path(d)
    with p.open("w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)

def make_key(pres: str, size: str) -> str:
    return f"{slugify(pres)}__{slugify(size)}"

@login_required
def production_yesterday(request):
    today = date.today()
    yday = today - timedelta(days=1)
    data = load_prod(yday)

    ctx = {
        "prod_date": yday,
        "data": data,  # puede ser None si nunca se guardó ayer
    }
    return render(request, "empaques/production_yesterday.html", ctx)

def _ensure_prod_dir():
    PROD_DIR.mkdir(parents=True, exist_ok=True)

def _prod_path(d: _date, company: str | None = None) -> Path:
    subdir = PROD_DIR / company_slug(company)
    subdir.mkdir(parents=True, exist_ok=True)
    return subdir / f"{d.isoformat()}.json"

def _load_prod(d: _date, company: str | None = None):
    p = _prod_path(d, company)
    if p.exists():
        return json.loads(p.read_text(encoding="utf-8"))
    return None


def _day_increments(fday, empresa):
    """
    Devuelve (cajas_trabajadas, eq11_dia) calculados SOLO con datos del día y del día previo real.
    No usa ni confía en 'acum_*' guardados.
    """
    data = _load_prod(fday, empresa) or {}

    exist_piso_hoy  = int(data.get("exist_piso_hoy") or 0)
    recibidas       = int(data.get("cajas_campo_recibidas") or 0)

    prev = _load_last_before(fday, empresa) or {}
    exist_piso_ayer = int(prev.get("exist_piso_hoy") or 0)

    cajas_trabajadas = (exist_piso_ayer + recibidas) - exist_piso_hoy
    if cajas_trabajadas < 0:
        cajas_trabajadas = 0 

    # Eq. 11 lb del día = sum(prod_dia * factor_presentación) por cada fila
    rows = (data.get("rows") or {}) #
    pres_cf = { (n or "").strip().upper(): float(cf or 1.0)
                for (n, cf) in Presentation.objects.values_list("name", "conversion_factor") }
    eq11_dia = 0.0 #que pedo tet
    for key, r in rows.items():
        pres = key.split("|", 1)[0] if "|" in key else key 
        cf = pres_cf.get((pres or "").strip().upper(), 1.0)
        prod_dia = int(r.get("prod_dia", 0))
        eq11_dia += prod_dia * cf 

    return int(cajas_trabajadas or 0), float(eq11_dia or 0.0)

def _season_acum_until(d, empresa):
    """
    Suma incremental estricta desde el inicio de temporada hasta 'd' INCLUIDO.
    Ignora por completo cualquier 'acum_*' guardado en los JSON.
    """
    start, _ = _season_bounds(d)
    subdir = PROD_DIR / company_slug(empresa)
    if not subdir.exists():
        return (0, 0.0)

    acum_cosechadas = 0
    acum_empacadas  = 0.0

    for fname in sorted(os.listdir(subdir)):
        if not fname.endswith(".json"):
            continue
        try:
            fday = _date.fromisoformat(fname[:-5])
        except ValueError:
            continue
        if fday < start or fday > d:
            continue

        ct, eq11 = _day_increments(fday, empresa)
        acum_cosechadas += ct
        acum_empacadas  += eq11

    return int(acum_cosechadas or 0), float(acum_empacadas or 0.0)



def _save_prod(d: _date, payload: dict, company: str | None = None):
    p = _prod_path(d, company)
    p.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def _combo_key(pres, size):
    """Alias para mantener compatibilidad: misma normalización que _canon_pair."""
    return _canon_pair(pres, size)


def _norm_pres_key(pres, size):
    """
    Clave normalizada de (presentación, tamaño) para localizar filas guardadas.

    Ignora mayúsculas/minúsculas y espacios repetidos, de modo que
    'ALCACHOFA  MED. 12|STANDARD' y 'Alcachofa Med. 12|Standard'
    se traten como la MISMA presentación.
    """
    p = re.sub(r"\s+", " ", str(pres or "")).strip().upper()
    return (p, _canon_size(size))


def _row_weight(row):
    """Cuánta información trae una fila guardada (para desempatar duplicados)."""
    total = 0
    for k in ("exist_almacen", "exist_prev", "debe", "pago", "presto",
              "le_pagaron", "prod_dia"):
        try:
            total += abs(float((row or {}).get(k, 0) or 0))
        except (TypeError, ValueError):
            pass
    return total


def _rows_by_norm(rows):
    """
    Indexa las filas guardadas de un JSON por clave normalizada.

    Si dos claves distintas normalizan a la misma presentación (por ejemplo por
    diferencias de mayúsculas), se conserva la que trae datos.
    """
    out = {}
    for ks, val in (rows or {}).items():
        if "|" in str(ks):
            pres, size = str(ks).split("|", 1)
        else:
            pres, size = str(ks), ""
        k = _norm_pres_key(pres, size)
        if k not in out or _row_weight(val) > _row_weight(out[k]):
            out[k] = val
    return out

def _combos_from_db():
    """
    TODAS las combinaciones (presentación, tamaño) que existen en la BD,
    deduplicadas y normalizadas, ordenadas.
    """
    qs = (
        ShipmentItem.objects
        .select_related('presentation')
        .values_list('presentation__name', 'size')
        .distinct()
    )
    combos = {_canon_pair(p, s) for (p, s) in qs}
    return sorted(combos)  # lista de tuplas [(PRES, SIZE), ...]



def _group_shipments_by_combo(target_date, empresa=None):
    """
    Devuelve:
      - cols: ids (o trackings) de hasta 4 embarques del día para esa empresa
      - totals: {(PRES,SIZE): total_del_día}
      - per_ship: {(PRES,SIZE): [q1,q2,q3,q4]}
      - eq11_by_combo: {(PRES,SIZE): eq_11_lbs_total}
    """
    from django.db.models import Q

    qs = (Shipment.objects
          .filter(date=target_date)
          .order_by("id")
          .prefetch_related("items", "items__presentation"))

    ships = list(qs)
    if not ships:
        return [], {}, {}, {}

    emp = _canon_client(empresa) if empresa else None

    def shipment_matches_company(s):
        if not emp:
            return bool(s.items.all())
        # 1) ¿Algún item tiene cliente = empresa?
        item_match = any(_canon_client(it.cliente) == emp for it in s.items.all())
        if item_match:
            return True
        # 2) Respaldo: flags a nivel Shipment (si los usas)
        flag = False
        if emp == "LACIMA":
            flag = bool(getattr(s, "order_lacima", None))
        elif emp == "RC":
            flag = bool(getattr(s, "order_rc", None))
        elif emp == "GOURMET":
            flag = bool(getattr(s, "order_gourmet", None))
        elif emp == "GBF":
            flag = bool(getattr(s, "order_gbf", None))
        elif emp == "GH":
            flag = bool(getattr(s, "order_gh", None))
        return flag

    candidate_ids = [s.id for s in ships if shipment_matches_company(s)]
    if not candidate_ids:
        return [], {}, {}, {}

    cols = candidate_ids[:4]

    totals = {}
    per_ship = {}
    eq11_by_combo = {}

    for s in ships:
        col_idx = cols.index(s.id) if s.id in cols else None

        # ¿este embarque fue “asignado” a la empresa por el flag?
        assigned_to_emp = shipment_matches_company(s) if emp else True

        for it in s.items.select_related("presentation").all():
            if emp:
                # usa el item si coincide cliente, o si el item no tiene cliente
                # pero el embarque está asignado a esa empresa por flag
                if _canon_client(it.cliente) != emp and not (not it.cliente and assigned_to_emp):
                    continue

            pres = getattr(it.presentation, "name", "")
            size = it.size
            key  = _canon_pair(pres, size)  # <-- usa tamaño canónico
            qty  = int(it.quantity or 0)
            cf   = float(getattr(it.presentation, "conversion_factor", 1.0))

            totals[key] = totals.get(key, 0) + qty
            eq11_by_combo[key] = eq11_by_combo.get(key, 0.0) + qty * cf

            if key not in per_ship:
                per_ship[key] = [0, 0, 0, 0]
            if col_idx is not None:
                per_ship[key][col_idx] += qty

    return cols, totals, per_ship, eq11_by_combo

from datetime import date as _date
from django.utils import timezone

# Ajusta aquí tu inicio de temporada real
SEASON_START_MONTH = 4
SEASON_START_DAY   = 1

def _season_bounds(hoy=None):
    hoy = hoy or timezone.localdate()
    season_start = _date(hoy.year if hoy.month >= SEASON_START_MONTH else hoy.year - 1,
                         SEASON_START_MONTH, SEASON_START_DAY)
    return season_start, hoy

def _load_last_before(d, empresa):
    subdir = PROD_DIR / company_slug(empresa)
    if not subdir.exists():
        return {}
    best_day = None
    for fname in os.listdir(subdir):
        if not fname.endswith(".json"):
            continue
        try:
            fday = _date.fromisoformat(fname[:-5])
        except ValueError:
            continue
        if fday < d and (best_day is None or fday > best_day):
            best_day = fday
    return _load_prod(best_day, empresa) or {} if best_day else {}

def _effective_acum_base(day, empresa, saved_today):
    """
    Devuelve (base_cosechadas, base_empacadas) para 'hasta AYER'.
    Si 'use_manual_acum' está activo en el día, usa campos manuales del día.
    Si no, usa el último día previo con JSON. Si tampoco hay, usa los manuales del propio día (primer día).
    """
    prev = _load_prod(day - timedelta(days=1), empresa) or _load_last_before(day, empresa) or {}
    base_c_auto = prev.get("acum_cosechadas")
    base_e_auto = prev.get("acum_empacadas")

    man_c = saved_today.get("acum_cosechadas_ayer")
    man_e = saved_today.get("acum_empacadas_ayer")
    use_manual = bool(saved_today.get("use_manual_acum"))

    if use_manual:
        return int(man_c or 0), float(man_e or 0.0)

    base_c = base_c_auto if base_c_auto is not None else int(saved_today.get("acum_cosechadas_ayer", 0))
    base_e = base_e_auto if base_e_auto is not None else float(saved_today.get("acum_empacadas_ayer", 0.0))
    return int(base_c or 0), float(base_e or 0.0)


def _live_prod_rows(d, empresa, combos):
    """
    Filas de producción del día RECALCULADAS EN VIVO, con la misma fórmula que
    la vista web (production_today).

    Las capturas manuales (exist_almacen, debe, pago, presto, le_pagaron) sí
    salen del JSON del día, pero los derivados (exist_prev, total_emb, prod_dia)
    se recalculan, para que los reportes reflejen correcciones hechas a los
    embarques DESPUÉS de haber guardado la hoja.

    Fuente única para el Excel diario y el semanal: así no pueden divergir.
    """
    saved      = _load_prod(d, empresa) or {}
    # Indexadas por clave normalizada: así se encuentran aunque la presentación
    # se haya guardado con otras mayúsculas o espacios.
    rows_saved = _rows_by_norm(saved.get("rows"))
    rows_yday  = _rows_by_norm((_load_prod(d - timedelta(days=1), empresa) or {}).get("rows"))
    _cols, totals, per_ship, _eq = _group_shipments_by_combo(d, empresa)

    out = []
    for pres, size in combos:
        ks     = f"{pres}|{size}"
        nk     = _norm_pres_key(pres, size)
        sr     = rows_saved.get(nk, {})
        k_norm = _combo_key(pres, size)

        exist_alm  = int(sr.get("exist_almacen", 0) or 0)
        debe       = int(sr.get("debe", 0) or 0)
        pago       = int(sr.get("pago", 0) or 0)
        presto     = int(sr.get("presto", 0) or 0)
        le_pagaron = int(sr.get("le_pagaron", 0) or 0)

        exist_prev = int((rows_yday.get(nk) or {}).get("exist_almacen", 0) or 0)
        total_emb  = totals.get(k_norm, 0)

        out.append({
            "pres": pres, "size": size, "key": ks,
            "per4": per_ship.get(k_norm, [0, 0, 0, 0]),
            "exist_prev": exist_prev,
            "exist_almacen": exist_alm,
            "debe": debe, "pago": pago, "presto": presto, "le_pagaron": le_pagaron,
            "total_emb": total_emb,
            "prod_dia": exist_alm - exist_prev - debe + pago + presto - le_pagaron + total_emb,
        })
    return out


def _live_prod_totals(d, empresa, combos, pres_cf):
    """(cartones, eq11) del día, recalculados en vivo con _live_prod_rows."""
    cartones = 0
    eq11 = 0.0
    for rr in _live_prod_rows(d, empresa, combos):
        cartones += rr["prod_dia"]
        eq11 += rr["prod_dia"] * pres_cf.get((rr["pres"] or "").strip().upper(), 1.0)
    return cartones, eq11







def _ordered_combos():
    # Ordena según ORDERED_ALIASES (si no está, lo manda al final)
    with_index = []
    for pres, size in ALLOWED_COMBOS:
        with_index.append((ORDERED_ALIASES.get((pres, size), 9999), pres, size))
    with_index.sort(key=lambda x: x[0])
    return [(p, s) for _, p, s in with_index]

from datetime import timedelta, date as _date
from django.utils.text import slugify
from django.http import Http404, HttpResponse
from django.views.decorators.http import require_http_methods
from django.contrib.auth.decorators import login_required


def _all_combos_from_db():
    pres_list = [ (p or "").strip().upper()
                  for p in Presentation.objects.values_list('name', flat=True)
                  if (p or "").strip() ]

    sizes_db = list(ShipmentItem.objects.values_list('size', flat=True).distinct())
    sizes_allowed = [s for (_, s) in ALLOWED_COMBOS]

    size_set = set()
    for s in sizes_db + sizes_allowed:
        cs = _canon_size(s)
        if cs:
            size_set.add(cs)

    default_size_order = ["JUMBO", "XLARGE", "LARGE", "STANDARD", "SMALL"]
    order_map = {name: i for i, name in enumerate(default_size_order, start=1)}
    ordered_sizes = sorted(size_set, key=lambda s: order_map.get(s, 999))

    combos = [ ( (p or "").strip().upper(), cs ) for p in pres_list for cs in ordered_sizes ]
    return combos
def _display_combos():
    """
    Devuelve la lista [(presentación, tamaño), ...] desde el catálogo admin.
    """
    qs = (ProductionDisplay.objects
          .filter(is_active=True)
          .select_related("presentation")
          .order_by("order", "presentation__name", "size"))
    return [(d.presentation.name, d.size) for d in qs]

# Helpers arriba del view:
from decimal import Decimal, ROUND_HALF_UP

SPECIAL_EQ11_ROUND_CLIENTS = {"AGRICOLA DH & G", "BAJA MIST"}

def _canon_company_label(name: str | None) -> str:
    if not name:
        return ""
    n = str(name).strip().lower()
    if "cima" in n:
        return "La Cima Produce"
    if n.startswith("rc"):
        return "RC Organics"
    if "gourmet" in n:
        return "Gourmet Baja Farms"
    if n == "gbf" or "gbf" in n:
        return "GBF Farms"
    if "gh" in n:
        return "GH Farms"
    # Variantes específicas antes del genérico (todas contienen "agricola")
    if "gonzalo" in n:
        return "AGRICOLA DH&G GONZALO"
    if "cruces" in n:
        return "AGRICOLA DH&G CRUCES"
    if "avila" in n:
        return "AGRICOLA DH&G AVILA"
    if "otates" in n:
        return "AGRICOLA DH&G OTATES"
    if "lopez" in n:
        return "AGRICOLA DH&G LOPEZ"
    if "ventura" in n:
        return "AGRICOLA DH&G VENTURA"
    if "favela" in n:
        return "AGRICOLA DH&G FAVELA"
    if "crisoforo" in n:
        return "AGRICOLA DH&G CRISOFORO"
    if "angel" in n:
        return "AGRICOLA ANGEL DEL NORTE"
    if "agricola" in n or "dhg" in n or "dh&g" in n or "dh & g" in n:
        return "AGRICOLA DH & G"
    return name.strip()

def _client_order_for(shipment, company_label):
    lbl = (company_label or "").lower()

    if "cima" in lbl:
        return getattr(shipment, "order_lacima", None)

    if lbl.startswith("rc"):
        return getattr(shipment, "order_rc", None)

    if "gh" in lbl and "rc" not in lbl:
        return getattr(shipment, "order_gh", None)

    if "gourmet" in lbl:
        return getattr(shipment, "order_gourmet", None)

    if "gbf" in lbl:
        return getattr(shipment, "order_gbf", None)

    # IMPORTANTE: variantes específicas primero (gonzalo y cruces), luego el genérico
    if "gonzalo" in lbl:
        return getattr(shipment, "order_dhg_gonzalo", None)

    if "cruces" in lbl:
        return getattr(shipment, "order_dhg_cruces", None)

    if "avila" in lbl:
        return getattr(shipment, "order_dhg_avila", None)

    if "otates" in lbl:
        return getattr(shipment, "order_dhg_otates", None)

    if "lopez" in lbl:
        return getattr(shipment, "order_dhg_lopez", None)

    if "ventura" in lbl:
        return getattr(shipment, "order_dhg_ventura", None)

    if "favela" in lbl:
        return getattr(shipment, "order_dhg_favela", None)

    if "crisoforo" in lbl:
        return getattr(shipment, "order_dhg_crisoforo", None)

    if "angel" in lbl:
        return getattr(shipment, "order_angel_norte", None)

    if "agricola" in lbl or "dhg" in lbl or "dh&g" in lbl or "dh & g" in lbl:
        return getattr(shipment, "order_dhg", None)

    if "garal" in lbl or "productora" in lbl:
        return getattr(shipment, "order_el_garal", None)

    return None

def _client_invoice_for(shipment, company_label):
    """
    Número de factura del embarque para un cliente concreto.
    Si el cliente no tiene factura propia, cae a la factura general del embarque.
    """
    if not shipment:
        return None

    lbl = (company_label or "").lower()
    field = None

    if "cima" in lbl:
        field = "invoice_lacima"
    elif lbl.startswith("rc"):
        field = "invoice_rc"
    elif "gh" in lbl and "rc" not in lbl:
        field = "invoice_gh"
    elif "gourmet" in lbl:
        field = "invoice_gourmet"
    elif "gbf" in lbl:
        field = "invoice_gbf"
    # IMPORTANTE: variantes específicas primero (gonzalo y cruces), luego el genérico
    elif "gonzalo" in lbl:
        field = "invoice_dhg_gonzalo"
    elif "cruces" in lbl:
        field = "invoice_dhg_cruces"
    elif "avila" in lbl:
        field = "invoice_dhg_avila"
    elif "otates" in lbl:
        field = "invoice_dhg_otates"
    elif "lopez" in lbl:
        field = "invoice_dhg_lopez"
    elif "ventura" in lbl:
        field = "invoice_dhg_ventura"
    elif "favela" in lbl:
        field = "invoice_dhg_favela"
    elif "crisoforo" in lbl:
        field = "invoice_dhg_crisoforo"
    elif "angel" in lbl:
        field = "invoice_angel_norte"
    elif "agricola" in lbl or "dhg" in lbl or "dh&g" in lbl or "dh & g" in lbl:
        field = "invoice_dhg"
    elif "garal" in lbl or "productora" in lbl:
        field = "invoice_el_garal"

    if field:
        val = getattr(shipment, field, None)
        if val not in (None, ""):
            return val

    return getattr(shipment, "invoice_number", None)

def _round_half_up_to_int(x: float | Decimal) -> int:
    return int(Decimal(str(x)).quantize(Decimal('0'), rounding=ROUND_HALF_UP))
def _pass_mode(it, mode: str) -> bool:
    is_aran = bool(getattr(getattr(it, "presentation", None), "is_arandano", False))
    if mode == "arandano":
        return is_aran
    if mode == "esparrago":
        return not is_aran
    return True  # all

def _iter_company_items(embarques, empresa_filter: str | None, mode: str = "esparrago"):
    """
    Genera (empresa_normalizada, s, it) para cada item que encaje con el filtro de empresa y modo.
    mode: esparrago | arandano | all
    """

    def _canon_cliente_local(valor):
        txt = str(valor or "").strip()
        low = txt.lower().replace("  ", " ")

        # IMPORTANTE: las variantes específicas van primero, porque todas
        # contienen "agricola" y si no caerían en el genérico de abajo.
        if "gonzalo" in low:
            return "AGRICOLA DH&G GONZALO"
        if "cruces" in low:
            return "AGRICOLA DH&G CRUCES"
        if "avila" in low:
            return "AGRICOLA DH&G AVILA"
        if "otates" in low:
            return "AGRICOLA DH&G OTATES"
        if "lopez" in low:
            return "AGRICOLA DH&G LOPEZ"
        if "ventura" in low:
            return "AGRICOLA DH&G VENTURA"
        if "favela" in low:
            return "AGRICOLA DH&G FAVELA"
        if "crisoforo" in low:
            return "AGRICOLA DH&G CRISOFORO"
        if "angel" in low:
            return "AGRICOLA ANGEL DEL NORTE"

        if "agricola" in low or "dhg" in low or "dh&g" in low or "dh & g" in low:
            return "AGRICOLA DH & G"

        return _canon_company_label(txt)

    want_general = (not empresa_filter) or (str(empresa_filter).lower() == "general")
    mode = (mode or "esparrago").lower()

    empresa_filter_norm = None
    if not want_general:
        empresa_filter_norm = _canon_cliente_local(empresa_filter)

    for s in embarques:
        for it in s.items.select_related("presentation").all():
            # ===== filtro por modo (is_arandano) =====
            is_ar = bool(getattr(it.presentation, "is_arandano", False))
            if mode != "all":
                if mode == "arandano" and not is_ar:
                    continue
                if mode == "esparrago" and is_ar:
                    continue

            comp = _canon_cliente_local(getattr(it, "cliente", None))

            if want_general:
                yield comp, s, it
            else:
                if empresa_filter_norm == comp:
                    yield comp, s, it
def _compute_company_summary(company_name, tuples_cs):
    """
    Recibe todos los (s, it) de LA empresa y regresa:
    - presentaciones_info: {(pres,size): {'cajas': int, 'dinero': float}}
    - totales: dict con 'total_cajas', 'total_eq11', 'total_dinero' (ajustado si es AGRICOLA)
    - detalle_items: lista [(fecha, tracking, factura, pres, size, qty, importe)]
    """
    from collections import defaultdict
    presentaciones_info = collections.defaultdict(lambda: {'cajas': 0, 'dinero': 0.0})
    detalle = []
    total_cajas = 0
    total_eq11  = 0.0
    total_dinero_normal = 0.0  # suma normal (precio * qty)
    

    for s, it in tuples_cs:
        pres = getattr(it.presentation, "name", "")
        size = it.size
        qty  = int(it.quantity or 0)
        price = float(getattr(it.presentation, "price", 0.0))
        cf    = float(getattr(it.presentation, "conversion_factor", 1.0))
        importe = qty * price

        presentaciones_info[(pres, size)]['cajas']  += qty
        presentaciones_info[(pres, size)]['dinero'] += importe

        total_cajas += qty
        total_eq11  += qty * cf
        total_dinero_normal += importe

        detalle.append((
            s.date.strftime("%d/%m/%Y"),
            s.tracking_number,
            _client_invoice_for(s, company_name),
            pres, size, qty, round(importe, 2)
        ))

    # Ajuste SOLO para AGRICOLA: redondeo HALF-UP del total Eq.11 → * 3.40
    if _canon_company_label(company_name).upper() in SPECIAL_EQ11_ROUND_CLIENTS:
        eq11_billable = _round_half_up_to_int(total_eq11)
        total_dinero_final = float(Decimal('3.40') * Decimal(eq11_billable))
    else:
        total_dinero_final = total_dinero_normal

    return presentaciones_info, {
        'total_cajas': total_cajas,
        'total_eq11': round(total_eq11, 2),
        'total_dinero': round(total_dinero_final, 2),
        'total_dinero_normal': round(total_dinero_normal, 2),  # por si lo quieres mostrar en notas
    }, detalle

def _write_company_section(ws, start_row, border, th_font, th_fill, company_name,
                           presentaciones_info, totals, detalle):
    """
    Escribe: Título empresa, tabla de presentaciones, totales de empresa,
             tabla de detalle (opcional).
    Devuelve el 'r' siguiente.
    """
    from openpyxl.styles import Alignment, Font
    r = start_row
    title_font = Font(name="Calibri", size=14, bold=True)

    # Título empresa
    ws.cell(row=r, column=1, value=f"EMPRESA: {company_name}").font = title_font
    r += 1

    # Tabla de presentaciones
    headers_pres = ["Presentación", "Tamaño", "Total cajas", "Total dinero"]
    for c, txt in enumerate(headers_pres, start=1):
        cell = ws.cell(row=r, column=c, value=txt)
        cell.font = th_font; cell.fill = th_fill
        cell.alignment = Alignment(horizontal="center"); cell.border = border
    r += 1

    if presentaciones_info:
        for (n_pres, sz), info in sorted(presentaciones_info.items()):
            ws.cell(row=r, column=1, value=n_pres).border = border
            ws.cell(row=r, column=2, value=sz).border = border
            ws.cell(row=r, column=3, value=info['cajas']).border = border
            ws.cell(row=r, column=4, value=round(info['dinero'], 2)).border = border
            for c in range(1, 5):
                ws.cell(row=r, column=c).alignment = Alignment(horizontal="center")
            r += 1
    else:
        ws.cell(row=r, column=1, value="(Sin datos)").border = border
        r += 1

    # Totales de la empresa
    r += 1
    ws.cell(row=r, column=1, value="TOTAL CAJAS").border = border
    ws.cell(row=r, column=2, value=totals['total_cajas']).border = border
    r += 1
    ws.cell(row=r, column=1, value="TOTAL Eq. 11 lbs").border = border
    ws.cell(row=r, column=2, value=totals['total_eq11']).border = border
    r += 1
    ws.cell(row=r, column=1, value="TOTAL IMPORTE ").border = border
    ws.cell(row=r, column=2, value=totals['total_dinero']).border = border
    r += 2

    # (Opcional) Detalle
    headers_det = ["Fecha", "N° Embarque", "N° Factura", "Presentación", "Tamaño", "Cantidad", "Importe"]
    for c, txt in enumerate(headers_det, start=1):
        cell = ws.cell(row=r, column=c, value=txt)
        cell.font = th_font; cell.fill = th_fill
        cell.alignment = Alignment(horizontal="center"); cell.border = border
    r += 1

    for fila in sorted(detalle, key=lambda x: (x[0], x[1], x[3], x[4])):  # ordena por fecha/embarque/pres/size
        for c, v in enumerate(fila, start=1):
            ws.cell(row=r, column=c, value=v).border = border
            ws.cell(row=r, column=c).alignment = Alignment(horizontal="center")
        r += 1

    r += 2
    return r
def _write_company_section_facturacion(ws, start_row, border, th_font, th_fill, company_name,
                                       fact_info, totals):
    """
    Sección semanal de facturación:
    Agrupa por presentación + tamaño y muestra precio unitario.
    """
    from openpyxl.styles import Alignment, Font, PatternFill

    r = start_row
    title_font = Font(name="Calibri", size=14, bold=True)

    # Título empresa
    ws.cell(row=r, column=1, value=f"EMPRESA: {company_name}").font = title_font
    r += 1

    # Tabla de presentaciones agrupadas
    headers = [
        "Presentación",
        "Tamaño",
        "Total cajas",
        "Eq. 11 lbs",
        "Total dinero",
        "Precio unitario",
    ]

    for c, txt in enumerate(headers, start=1):
        cell = ws.cell(row=r, column=c, value=txt)
        cell.font = th_font
        cell.fill = th_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    r += 1

    if fact_info:
        for (n_pres, sz), info in sorted(fact_info.items(), key=lambda x: (x[0][0].lower(), str(x[0][1]).lower())):
            ws.cell(row=r, column=1, value=n_pres).border = border
            ws.cell(row=r, column=2, value=sz).border = border
            ws.cell(row=r, column=3, value=info["cajas"]).border = border
            ws.cell(row=r, column=4, value=round(info["eq11"], 2)).border = border
            ws.cell(row=r, column=5, value=round(info["dinero"], 2)).border = border
            ws.cell(row=r, column=6, value=round(info["precio_unitario"], 2)).border = border

            for c in range(1, 7):
                ws.cell(row=r, column=c).alignment = Alignment(horizontal="center", vertical="center")

            ws.cell(row=r, column=4).number_format = '#,##0.00'
            ws.cell(row=r, column=5).number_format = '$#,##0.00'
            ws.cell(row=r, column=6).number_format = '$#,##0.00'

            r += 1
    else:
        ws.cell(row=r, column=1, value="(Sin datos)").border = border
        r += 1

    # Totales de la empresa
    r += 1
    total_fill = PatternFill("solid", fgColor="BBDDFF")

    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws.cell(row=r, column=1, value="TOTALES").font = Font(bold=True, color="225577")
    ws.cell(row=r, column=1).alignment = Alignment(horizontal="right", vertical="center")

    ws.cell(row=r, column=3, value=totals["total_cajas"])
    ws.cell(row=r, column=4, value=round(totals["total_eq11"], 2))
    ws.cell(row=r, column=5, value=round(totals["total_dinero"], 2))

    for c in range(1, 7):
        cell = ws.cell(row=r, column=c)
        cell.border = border
        cell.fill = total_fill
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.cell(row=r, column=4).number_format = '#,##0.00'
    ws.cell(row=r, column=5).number_format = '$#,##0.00'

    r += 3
    return r
def _compute_company_summary_facturacion(pairs):
    """
    Recibe [(shipment, item), ...]
    Agrupa por presentación + tamaño.
    """
    from collections import defaultdict
    from decimal import Decimal, ROUND_HALF_UP

    Q2 = Decimal("0.01")

    def _q2(x):
        if not isinstance(x, Decimal):
            x = Decimal(str(x))
        return x.quantize(Q2, rounding=ROUND_HALF_UP)

    fact_info = defaultdict(lambda: {
        "cajas": 0,
        "eq11": Decimal("0"),
        "dinero": Decimal("0"),
        "precio_unitario": Decimal("0"),
    })

    total_cajas = 0
    total_eq11 = Decimal("0")
    total_dinero = Decimal("0")

    for s, it in pairs:
        qty = int(it.quantity or 0)
        if qty <= 0:
            continue

        pres = it.presentation
        pres_name = str(getattr(pres, "name", "") or "").strip()
        size_name = str(getattr(it, "size", "") or "").strip()

        conversion_factor = Decimal(str(getattr(pres, "conversion_factor", 1) or 1))
        precio_unitario = Decimal(str(getattr(pres, "price", 0) or 0))

        eq11 = Decimal(qty) * conversion_factor
        dinero = Decimal(qty) * precio_unitario

        key = (pres_name, size_name)

        fact_info[key]["cajas"] += qty
        fact_info[key]["eq11"] += eq11
        fact_info[key]["dinero"] += dinero
        fact_info[key]["precio_unitario"] = precio_unitario

        total_cajas += qty
        total_eq11 += eq11
        total_dinero += dinero

    fact_info_out = {
        key: {
            "cajas": data["cajas"],
            "eq11": float(_q2(data["eq11"])),
            "dinero": float(_q2(data["dinero"])),
            "precio_unitario": float(_q2(data["precio_unitario"])),
        }
        for key, data in fact_info.items()
    }

    totals = {
        "total_cajas": int(total_cajas),
        "total_eq11": float(_q2(total_eq11)),
        "total_dinero": float(_q2(total_dinero)),
    }

    return fact_info_out, totals
def _weekly_general_build(weeks_qs):
    """Workbook con:
       - 'Resumen por empresa' (secciones por empresa)
       - 'GENERAL' (matriz una fila: Semana, Rango, columnas por empresa, TOTAL_EQ11)
    """
    wb = Workbook()
    th_font = Font(name='Calibri', size=12, bold=True, color="FFFFFF")
    th_fill = PatternFill("solid", fgColor="225577")
    thin = Border(left=Side(style='thin', color='AAAAAA'),
                  right=Side(style='thin', color='AAAAAA'),
                  top=Side(style='thin', color='AAAAAA'),
                  bottom=Side(style='thin', color='AAAAAA'))

    # 1) Hoja por empresa
    ws = wb.active
    ws.title = "Resumen por empresa"
    ws.cell(row=1, column=1, value="Resumen semanal – General por empresa").font = Font(size=18, bold=True, color="3C78D8")
    r = 3

    from collections import defaultdict
    company_pairs = defaultdict(list)  # lbl -> [(shipment,item),...]
    for comp, s, it in _iter_company_items(weeks_qs, None):
        company_pairs[comp].append((s, it))

    grand_cajas = grand_eq = grand_amt = 0.0
    for comp in sorted(company_pairs.keys(), key=lambda x: x.upper()):
        pres_info, totals, detalle = _compute_company_summary(comp, company_pairs[comp])
        r = _write_company_section(ws, r, thin, th_font, th_fill, comp, pres_info, totals, detalle)
        grand_cajas += totals["total_cajas"]
        grand_eq    += totals["total_eq11"]
        grand_amt   += totals["total_dinero"]

    ws.cell(row=r, column=1, value="TOTALES GENERALES").font = Font(size=14, bold=True); r += 1
    for label, val in [("TOTAL CAJAS", int(grand_cajas)),
                       ("TOTAL Eq. 11 lbs", round(grand_eq, 2)),
                       ("TOTAL IMPORTE", round(grand_amt, 2))]:
        ws.cell(row=r, column=1, value=label).border = thin
        ws.cell(row=r, column=2, value=val).border = thin
        r += 1

    # 2) Hoja matriz GENERAL
    ws2 = wb.create_sheet("GENERAL")
    empresas = sorted(company_pairs.keys(), key=lambda s: s.upper())
    headers = ["Semana", "Rango"] + empresas + ["TOTAL_EQ11"]
    for c, h in enumerate(headers, start=1):
        cell = ws2.cell(row=1, column=c, value=h)
        cell.font = th_font; cell.fill = th_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    if weeks_qs:
        d1 = min(s.date for s in weeks_qs)
        d2 = max(s.date for s in weeks_qs)
        week_label = f"{d1.isocalendar().week}"
        rango = f"{d1.strftime('%d/%m/%Y')} – {d2.strftime('%d/%m/%Y')}"
    else:
        week_label = ""; rango = ""

    # Importe por empresa + Eq11 total
    from collections import defaultdict as _dd
    per_company_amt = {e: 0.0 for e in empresas}
    comp_eq11 = _dd(float)
    total_eq11 = 0.0
    for comp, s, it in _iter_company_items(weeks_qs, None):
        qty = int(it.quantity or 0)
        cf  = float(getattr(it.presentation, "conversion_factor", 1.0))
        prc = float(getattr(it.presentation, "price", 0.0))
        total_eq11 += qty * cf
        comp_eq11[comp] += qty * cf
        per_company_amt[comp] += qty * prc

    # Ajuste especial por empresa
    for comp in empresas:
        if _canon_company_label(comp).upper() in SPECIAL_EQ11_ROUND_CLIENTS:
            per_company_amt[comp] = float(Decimal('3.40') * Decimal(_round_half_up_to_int(comp_eq11[comp])))

    row = 2
    ws2.cell(row=row, column=1, value=week_label)
    ws2.cell(row=row, column=2, value=rango)
    c = 3
    for emp in empresas:
        ws2.cell(row=row, column=c, value=round(per_company_amt[emp], 2)); c += 1
    ws2.cell(row=row, column=c, value=round(total_eq11, 2))

    # anchos
    ws2.column_dimensions['A'].width = 10
    ws2.column_dimensions['B'].width = 28
    for i in range(3, 3+len(empresas)+1):
        ws2.column_dimensions[chr(ord('A')+i-1)].width = 16

    return wb
def _month_weeks_iter(year:int, month:int):
    """Devuelve lista de (monday, sunday) que cubren TODAS las semanas que tocan ese mes."""
    import calendar
    from datetime import timedelta, date
    first = date(year, month, 1)
    last  = date(year, month, calendar.monthrange(year, month)[1])
    # ir al lunes de la semana del 'first'
    monday = first - timedelta(days=(first.weekday()))  # weekday: 0=Mon
    buckets = []
    while monday <= last:
        sunday = monday + timedelta(days=6)
        # si la semana toca el mes
        if monday.month == month or sunday.month == month:
            buckets.append((monday, sunday))
        monday += timedelta(days=7)
    return buckets

def _matrix_sheet_for_month(wb, year, month, empresa_filter):
    """Agrega hoja 'GENERAL SEMANAS' con filas por semana del mes (solo GENERAL)."""
    from openpyxl.styles import Font, Alignment, PatternFill
    from collections import defaultdict

    ws = wb.create_sheet("GENERAL SEMANAS")
    th_font = Font(name='Calibri', size=12, bold=True, color="FFFFFF")
    th_fill = PatternFill("solid", fgColor="225577")

    # Descubrimos empresas presentes en el mes
    # (usamos _canon_company_label para normalizar nombres)
    companies = set()
    for s in Shipment.objects.filter(date__year=year, date__month=month).prefetch_related('items','items__presentation'):
        for it in s.items.all():
            companies.add(_canon_company_label(getattr(it, "cliente", None)))
    empresas = sorted(companies, key=lambda x: x.upper())

    headers = ["Semana", "Rango"] + empresas + ["TOTAL_EQ11"]
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = th_font; cell.fill = th_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    row = 2
    for monday, sunday in _month_weeks_iter(year, month):
        qs = (Shipment.objects
              .filter(date__range=(monday, sunday))
              .order_by('date','id')
              .prefetch_related('items','items__presentation'))

        per_company_amt = {e: 0.0 for e in empresas}
        comp_eq11 = defaultdict(float)
        total_eq11 = 0.0

        for s in qs:
            for it in s.items.all():
                comp = _canon_company_label(getattr(it, "cliente", None))
                qty  = int(it.quantity or 0)
                cf   = float(getattr(it.presentation, "conversion_factor", 1.0))
                prc  = float(getattr(it.presentation, "price", 0.0))
                total_eq11 += qty * cf
                per_company_amt[comp] += qty * prc
                comp_eq11[comp] += qty * cf

        # Ajuste BAJA MIST/AGRICOLA
        for comp in empresas:
            if _canon_company_label(comp).upper() in SPECIAL_EQ11_ROUND_CLIENTS:
                per_company_amt[comp] = float(Decimal('3.40') * Decimal(_round_half_up_to_int(comp_eq11[comp])))

        week_no = monday.isocalendar().week
        ws.cell(row=row, column=1, value=week_no)
        ws.cell(row=row, column=2, value=f"{monday.strftime('%d/%m/%Y')} – {sunday.strftime('%d/%m/%Y')}")
        c = 3
        for emp in empresas:
            ws.cell(row=row, column=c, value=round(per_company_amt[emp], 2)); c += 1
        ws.cell(row=row, column=c, value=round(total_eq11, 2))
        row += 1

    # anchos
    ws.column_dimensions['A'].width = 10
    ws.column_dimensions['B'].width = 28
    for i in range(3, 3+len(empresas)+1):
        ws.column_dimensions[chr(ord('A')+i-1)].width = 16

def _matrix_sheet_for_year(wb, year):
    """Agrega hoja 'GENERAL MESES' con filas por MES del año (solo GENERAL)."""
    from collections import defaultdict
    from openpyxl.styles import Font, Alignment, PatternFill
    ws = wb.create_sheet("GENERAL MESES")
    th_font = Font(name='Calibri', size=12, bold=True, color="FFFFFF")
    th_fill = PatternFill("solid", fgColor="225577")

    # Empresas observadas en todo el año
    companies = set()
    qs_all = (Shipment.objects.filter(date__year=year)
              .order_by('date','id')
              .prefetch_related('items','items__presentation'))
    for s in qs_all:
        for it in s.items.all():
            companies.add(_canon_company_label(getattr(it, "cliente", None)))
    empresas = sorted(companies, key=lambda x: x.upper())

    headers = ["Mes", "Rango"] + empresas + ["TOTAL_EQ11"]
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = th_font; cell.fill = th_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    from datetime import date as _d, timedelta as _td
    row = 2
    for month in range(1,13):
        # rango del mes
        import calendar
        d1 = _d(year, month, 1)
        d2 = _d(year, month, calendar.monthrange(year, month)[1])
        qs = (Shipment.objects.filter(date__range=(d1, d2))
              .order_by('date','id')
              .prefetch_related('items','items__presentation'))

        per_company_amt = {e: 0.0 for e in empresas}
        comp_eq11 = defaultdict(float)
        total_eq11 = 0.0
        for s in qs:
            for it in s.items.all():
                comp = _canon_company_label(getattr(it, "cliente", None))
                qty  = int(it.quantity or 0)
                cf   = float(getattr(it.presentation, "conversion_factor", 1.0))
                prc  = float(getattr(it.presentation, "price", 0.0))
                total_eq11 += qty * cf
                per_company_amt[comp] += qty * prc
                comp_eq11[comp] += qty * cf

        for comp in empresas:
            if _canon_company_label(comp).upper() in SPECIAL_EQ11_ROUND_CLIENTS:
                per_company_amt[comp] = float(Decimal('3.40') * Decimal(_round_half_up_to_int(comp_eq11[comp])))

        ws.cell(row=row, column=1, value=month)
        ws.cell(row=row, column=2, value=f"{d1.strftime('%d/%m/%Y')} – {d2.strftime('%d/%m/%Y')}")
        c = 3
        for emp in empresas:
            ws.cell(row=row, column=c, value=round(per_company_amt[emp], 2)); c += 1
        ws.cell(row=row, column=c, value=round(total_eq11, 2))
        row += 1

    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 28
    for i in range(3, 3+len(empresas)+1):
        ws.column_dimensions[chr(ord('A')+i-1)].width = 16



@login_required
@require_http_methods(["GET", "POST"])
def production_today(request):
    from .models import Presentation

    raw_empresa = request.GET.get("empresa") or request.POST.get("empresa")
    empresa = canon_company(raw_empresa) or DEFAULT_COMPANY

    # Fecha
    qdate = request.GET.get("date") or localdate().isoformat()
    try:
        prod_date = _date.fromisoformat(qdate)
    except ValueError:
        raise Http404("Fecha inválida")

    # Estado del día actual + 'ayer'
    saved_today = _load_prod(prod_date, empresa) or {}
    saved_yday  = _load_prod(prod_date - timedelta(days=1), empresa) or {}
    # Indexadas por clave normalizada (ver _rows_by_norm): una presentación
    # guardada con otras mayúsculas/espacios se sigue reconociendo.
    rows_yday   = _rows_by_norm(saved_yday.get("rows"))
    rows_today  = _rows_by_norm(saved_today.get("rows"))
    order_number = (saved_today.get("order_number") or "")

    # Embarques del día (filtrados por empresa)
    ship_cols, totals, per_ship, eq11_map = _group_shipments_by_combo(prod_date, empresa)

    # Combos a mostrar
    combos = _display_combos() or (_all_combos_from_db() or _ordered_combos())

    # Factores por presentación
    pres_cf = { (n or "").strip().upper(): float(cf or 1.0)
                for n, cf in Presentation.objects.values_list("name", "conversion_factor") }

    # --- Filas y total eq. 11 lb de la PRODUCCIÓN DEL DÍA ---
    rows = []
    total_eq11_produccion = 0.0

    for pres, size in combos:
        k_totals = _combo_key(pres, size)
        k_norm   = _norm_pres_key(pres, size)
        k_form   = f"{slugify(pres)}__{slugify(size)}"

        exist_prev = int((rows_yday.get(k_norm) or {}).get("exist_almacen", 0))
        row_today  = rows_today.get(k_norm) or {}

        exist_almacen = int(row_today.get("exist_almacen", 0))
        debe          = int(row_today.get("debe", 0))
        pago          = int(row_today.get("pago", 0))
        presto        = int(row_today.get("presto", 0))
        le_pagaron    = int(row_today.get("le_pagaron", 0))

        per4       = per_ship.get(k_totals, [0, 0, 0, 0])
        total_emb  = totals.get(k_totals, 0)
        eq11_today = round(eq11_map.get(k_totals, 0.0), 2)

        prod_dia = exist_almacen - exist_prev - debe + pago + presto - le_pagaron + total_emb

        rows.append({
            "pres": pres, "size": size,
            "form_prefix": k_form,
            "per_ship": per4,
            "total_emb": total_emb,
            "exist_prev": exist_prev,
            "exist_almacen": exist_almacen,
            "debe": debe, "pago": pago, "presto": presto, "le_pagaron": le_pagaron,
            "prod_dia": prod_dia,
            "eq11": eq11_today,
        })

        cf = pres_cf.get((pres or "").strip().upper(), 1.0)
        total_eq11_produccion += (prod_dia or 0) * cf

    # --- Bloque inferior del día ---
    exist_piso_hoy  = int((saved_today or {}).get("exist_piso_hoy", 0))
    cajas_campo_recibidas = int((saved_today or {}).get("cajas_campo_recibidas", 0))
    exist_piso_ayer = int((saved_yday  or {}).get("exist_piso_hoy", 0))
    total_cajas_trabajar   = exist_piso_ayer + cajas_campo_recibidas
    cajas_campo_trabajadas = total_cajas_trabajar - exist_piso_hoy

    # --- Base efectiva "hasta AYER" ---
    base_c_hayer, base_e_hayer = _effective_acum_base(prod_date, empresa, saved_today)

    # --- Acumulados mostrados (con HOY) ---
    total_cosechadas_acumulado = int(base_c_hayer) + int(cajas_campo_trabajadas or 0)
    total_empacadas_acumulado  = float(base_e_hayer) + float(total_eq11_produccion or 0.0)
    factor_global = (total_empacadas_acumulado / total_cosechadas_acumulado) if total_cosechadas_acumulado else 0.0

    # --- POST: Guardar ---
    if request.method == "POST":
        def _num(prefix, name):
            raw = request.POST.get(f"{prefix}__{name}", "0")
            try:
                return int(raw or 0)
            except ValueError:
                try:
                    return float(raw or 0)
                except ValueError:
                    return 0

        def _num_global(name):
            raw = request.POST.get(name, "0")
            try:
                return int(raw or 0)
            except ValueError:
                try:
                    return float(raw or 0)
                except ValueError:
                    return 0

        new_rows = {}
        total_eq11_produccion_post = 0.0
        for pres, size in combos:
            k_saved  = f"{pres}|{size}"
            k_totals = _combo_key(pres, size)
            k_form   = f"{slugify(pres)}__{slugify(size)}"

            exist_prev    = int((rows_yday.get(_norm_pres_key(pres, size)) or {}).get("exist_almacen", 0))
            exist_almacen = _num(k_form, "exist_almacen")
            debe          = _num(k_form, "debe")
            pago          = _num(k_form, "pago")
            presto        = _num(k_form, "presto")
            le_pagaron    = _num(k_form, "le_pagaron")

            total_emb = totals.get(k_totals, 0)
            prod_dia  = exist_almacen - exist_prev - debe + pago + presto - le_pagaron + total_emb

            new_rows[k_saved] = {
                "exist_prev": exist_prev,
                "exist_almacen": exist_almacen,
                "debe": debe, "pago": pago, "presto": presto, "le_pagaron": le_pagaron,
                "prod_dia": prod_dia,
            }

            cf = pres_cf.get((pres or "").strip().upper(), 1.0)
            total_eq11_produccion_post += (prod_dia or 0) * cf

        exist_piso_hoy_post        = _num_global("exist_piso_hoy")
        cajas_campo_recibidas_post = _num_global("cajas_campo_recibidas")
        exist_piso_ayer_post       = int((saved_yday or {}).get("exist_piso_hoy", 0))
        total_cajas_trabajar_post  = exist_piso_ayer_post + cajas_campo_recibidas_post
        cajas_campo_trabajadas_post = total_cajas_trabajar_post - exist_piso_hoy_post

        # Manual vs automático
        use_manual_acum = bool(request.POST.get("use_manual_acum"))
        man_c = int(_num_global("acum_cosechadas_ayer") or 0)
        man_e = float(_num_global("acum_empacadas_ayer") or 0.0)

        if use_manual_acum:
            base_c = man_c
            base_e = man_e
        else:
            prev = _load_prod(prod_date - timedelta(days=1), empresa) or _load_last_before(prod_date, empresa) or {}
            base_c = prev.get("acum_cosechadas")
            base_e = prev.get("acum_empacadas")
            if base_c is None:
                base_c = int(saved_today.get("acum_cosechadas_ayer", 0))
            if base_e is None:
                base_e = float(saved_today.get("acum_empacadas_ayer", 0.0))
            base_c = int(base_c or 0)
            base_e = float(base_e or 0.0)

        new_acum_cosechadas = base_c + int(cajas_campo_trabajadas_post or 0)
        new_acum_empacadas  = base_e + float(total_eq11_produccion_post or 0.0)

        order_number_post = (request.POST.get("order_number") or "").strip()

        payload = {
            "date": prod_date.isoformat(),
            "ship_cols": ship_cols,
            "rows": new_rows,
            "exist_piso_hoy": exist_piso_hoy_post,
            "cajas_campo_recibidas": cajas_campo_recibidas_post,

            # guardamos lo manual capturado y la bandera
            "acum_cosechadas_ayer": man_c,
            "acum_empacadas_ayer": round(man_e, 2),
            "use_manual_acum": use_manual_acum,

            # Acumulados de temporada (con HOY)
            "acum_cosechadas": int(new_acum_cosechadas),
            "acum_empacadas": round(float(new_acum_empacadas), 2),

            "order_number": order_number_post,
        }
        _save_prod(prod_date, payload, empresa)
        return redirect(f"{request.path}?date={prod_date.isoformat()}&empresa={empresa.lower()}")

    # Totales ligeros (si los usas en <tfoot>)
    totals_row = [0]*11
    totals_row_eq11 = [0.0]*11

    # Contexto
    ctx = {
        "prod_date": prod_date,
        "rows": rows,
        "ship_cols_labels": ship_cols,
        "empresa": empresa,
        "empresas": ["RC", "LACIMA", "GH", "GOURMET", "GBF", "AGRICOLA DH & G", "AGRICOLA DH&G GONZALO", "AGRICOLA DH&G CRUCES", "PRODUCTORA EL GARAL", "AGRICOLA DH&G AVILA", "AGRICOLA DH&G OTATES", "AGRICOLA DH&G LOPEZ", "AGRICOLA DH&G VENTURA", "AGRICOLA DH&G FAVELA", "AGRICOLA DH&G CRISOFORO", "AGRICOLA ANGEL DEL NORTE"],

        # Bloque inferior
        "exist_piso_ayer": exist_piso_ayer,
        "cajas_campo_recibidas": cajas_campo_recibidas,
        "total_cajas_trabajar": total_cajas_trabajar,
        "exist_piso_hoy": exist_piso_hoy,
        "cajas_campo_trabajadas": cajas_campo_trabajadas,

        # Manual capturado + checkbox
        "acum_cosechadas_ayer": int(saved_today.get("acum_cosechadas_ayer", 0)),
        "acum_empacadas_ayer": float(saved_today.get("acum_empacadas_ayer", 0.0)),
        "use_manual_acum": bool(saved_today.get("use_manual_acum")),

        # Calculado (base efectiva hasta AYER) para mostrar en los campos “Calculado”
        "acum_cosechadas_hasta_ayer": int(base_c_hayer),
        "acum_empacadas_hasta_ayer": round(float(base_e_hayer), 2),

        # Acumulado con HOY (la tarjeta grande)
        "total_cosechadas_acumulado": total_cosechadas_acumulado,
        "total_empacadas_acumulado": round(total_empacadas_acumulado, 2),
        "factor_global": round(factor_global, 4),

        "totals_row": totals_row,
        "totals_row_eq11": [round(x, 2) for x in totals_row_eq11],
        "order_number": order_number,
        "legal_client_name": LEGAL_CLIENT_NAME.get(empresa, empresa),
    }
    return render(request, "empaques/production_today.html", ctx)







@login_required
def production_days(request):
    raw_empresa = request.GET.get("empresa")
    empresa = canon_company(raw_empresa) or DEFAULT_COMPANY
    subdir = PROD_DIR / company_slug(empresa)
    subdir.mkdir(parents=True, exist_ok=True)

    files = []
    for fname in sorted(os.listdir(subdir)):
        if fname.endswith(".json"):
            files.append(fname[:-5])  # YYYY-MM-DD
    return render(request, "empaques/production_days.html", {
        "days": files,
        "empresa": empresa,
    })


@login_required
def production_xlsx(request, prod_date):
    """Excel de Producción del día (filtrado por empresa) — alineado con la vista."""
    from io import BytesIO
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.worksheet.page import PageMargins
    from openpyxl.drawing.image import Image as XLImage
    from datetime import timedelta as _timedelta
    from .models import Presentation
    import os

    # --- Empresa (canon) + nombre legal + slug de logo ---
    empresa = canon_company(request.GET.get("empresa")) or DEFAULT_COMPANY
    LEGAL_COMPANY = {
        "LACIMA":  "La Cima Produce, S.P.R. DE R.L",
        "RC":      "Empaque N.1 S. DE R.L. DE C.V.",
        "GH":      "Empaque N.1 S. DE R.L. DE C.V.",
        "GOURMET": "Gourmet Baja Farms S. DE R.L. DE C.V.",
        "GBF":     "GBF Farms S. DE R.L. DE C.V.",
        "AGRICOLA DH & G": "AGRICOLA DH & G",
        "AGRICOLA DH&G GONZALO": "AGRICOLA DH&G GONZALO",
        "AGRICOLA DH&G CRUCES": "AGRICOLA DH&G CRUCES",
        "PRODUCTORA EL GARAL": "PRODUCTORA EL GARAL",
        "AGRICOLA DH&G AVILA": "AGRICOLA DH&G AVILA",
        "AGRICOLA DH&G OTATES": "AGRICOLA DH&G OTATES",
        "AGRICOLA DH&G LOPEZ": "AGRICOLA DH&G LOPEZ",
        "AGRICOLA DH&G VENTURA": "AGRICOLA DH&G VENTURA",
        "AGRICOLA DH&G FAVELA": "AGRICOLA DH&G FAVELA",
        "AGRICOLA DH&G CRISOFORO": "AGRICOLA DH&G CRISOFORO",
        # Sale como Empaque N.1, igual que RC y GH
        "AGRICOLA ANGEL DEL NORTE": "Empaque N.1 S. DE R.L. DE C.V.",
    }
    LOGO_SLUG = {
        "LACIMA":  "la-cima-produce",
        "RC":      "rc-organics",
        "GH":      "gh-farms",
        "GOURMET": "gourmet-baja-farms",
        "GBF":     "gbf-farms",
        "AGRICOLA DH & G": "AGRICOLA",
        "AGRICOLA DH&G GONZALO": "AGRICOLA",
        "AGRICOLA DH&G CRUCES": "AGRICOLA",
        "PRODUCTORA EL GARAL": "garal",
        "AGRICOLA DH&G AVILA": "AGRICOLA",
        "AGRICOLA DH&G OTATES": "AGRICOLA",
        "AGRICOLA DH&G LOPEZ": "AGRICOLA",
        "AGRICOLA DH&G VENTURA": "AGRICOLA",
        "AGRICOLA DH&G FAVELA": "AGRICOLA",
        "AGRICOLA DH&G CRISOFORO": "AGRICOLA",
        "AGRICOLA ANGEL DEL NORTE": "gh-farms",   # logo de Empaque N.1
    }
    legal_name = LEGAL_COMPANY.get(empresa, empresa)
    logo_slug  = LOGO_SLUG.get(empresa)

    # --- Fecha ---
    d = _date.fromisoformat(prod_date)

    # --- Estado guardado + embarques del día (FILTRADOS POR EMPRESA) ---
    saved = _load_prod(d, empresa) or {}
    ship_cols, totals, per_ship, _eq11_map = _group_shipments_by_combo(d, empresa)

    # --- Combos y factores de conversión ---
    combos = _display_combos()
    if not combos:
        combos = _all_combos_from_db() or _ordered_combos()

    pres_cf = { (n or "").strip().upper(): float(cf or 1.0)
                for n, cf in Presentation.objects.values_list("name", "conversion_factor") }

    # --- Excel base ---
    wb = Workbook()
    ws = wb.active
    ws.title = f"Prod. {empresa}"

    # Estilos básicos
    title_font = Font(name="Calibri", size=16, bold=True, color="2E67D1")
    th_font    = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
    th_fill    = PatternFill("solid", fgColor="225577")
    border     = Border(
        left=Side(style='thin',  color='AAAAAA'),
        right=Side(style='thin', color='AAAAAA'),
        top=Side(style='thin',   color='AAAAAA'),
        bottom=Side(style='thin',color='AAAAAA'),
    )

    # --- Encabezado con logo/fecha/títulos/número de hoja ---
    # Logo en A1
    if logo_slug:
        _logos_dir = os.path.join(settings.BASE_DIR, "static", "logos")
        logo_path = next(
            (os.path.join(_logos_dir, f"{logo_slug}{ext}") for ext in (".png", ".jpg", ".jpeg")
             if os.path.exists(os.path.join(_logos_dir, f"{logo_slug}{ext}"))),
            None
        )
        if logo_path:
            try:
                img = XLImage(logo_path)
                _fixed = {"garal": (149, 85)}
                if logo_slug in _fixed:
                    img.width, img.height = _fixed[logo_slug]
                else:
                    scale = 85 / float(img.height)
                    img.width  = int(img.width * scale)
                    img.height = 85
                ws.add_image(img, "A1")
            except Exception:
                pass

    # Fecha bajo el logo (A2)
    ws.cell(row=2, column=1, value=d.strftime("%d/%m/%Y")).font = Font(name="Calibri", size=11)
    ws.cell(row=2, column=1).alignment = Alignment(horizontal="left", vertical="center")

    # H1: título
    ws.merge_cells("H1:K1")
    c_h1 = ws.cell(row=1, column=8, value="PRODUCCIÓN DIARIA DE EMPAQUE")
    c_h1.font = Font(name="Calibri", size=16, bold=True)
    c_h1.alignment = Alignment(horizontal="left", vertical="center")

    # H2: nombre legal
    ws.merge_cells("H2:K2")
    c_h2 = ws.cell(row=2, column=8, value=legal_name)
    c_h2.font = Font(name="Calibri", size=14, bold=True, color="444444")
    c_h2.alignment = Alignment(horizontal="left", vertical="center")

    # "Hoja num.:" (E1) + NÚMERO DE ORDEN (F1)
    ws.cell(row=1, column=5, value="Hoja num.:").font = Font(name="Calibri", size=11, bold=True)
    ws.cell(row=1, column=5).alignment = Alignment(horizontal="right", vertical="center")
    hoja_num = saved.get("order_number") or saved.get("hoja_num") or ""
    ws.cell(row=1, column=6, value=str(hoja_num)).font = Font(name="Calibri", size=12, bold=True, color="1F4E79")
    ws.cell(row=1, column=6).alignment = Alignment(horizontal="left", vertical="center")

    # Subtítulo
    r = 3
    ws.cell(row=r, column=1, value=f"Fecha – {d.strftime('%d/%m/%Y')}").font = title_font
    r += 2

    # --- Encabezados de tabla ---
    headers = [
        "Empaque", "Exist. anterior", "Producción del día", "Exist. almacén",
        "Emb. 1", "Emb. 2", "Emb. 3", "Emb. 4",
        "Debe", "Pago", "Presto", "Le pagaron",
    ]
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=r, column=c, value=h)
        cell.font = th_font
        cell.fill = th_fill
        cell.alignment = Alignment(horizontal="center")
        cell.border = border
    ws.row_dimensions[r].height = 28
    r += 1
    first_data_row = r

    # --- Totales auxiliares ---
    tot_norm = [0]*11
    tot_eq11 = [0.0]*11
    total_eq11_produccion = 0.0  # Eq. 11 lb de la PRODUCCIÓN DEL DÍA

    # --- Datos de AYER (se usan abajo para 'existencia de piso') ---
    yday       = d - _timedelta(days=1)
    saved_yday = _load_prod(yday, empresa) or {}

    # --- Filas de datos (recalculadas en vivo, ver _live_prod_rows) ---
    for rr in _live_prod_rows(d, empresa, combos):
        pres, size = rr["pres"], rr["size"]
        per4       = rr["per4"]
        prod_dia   = rr["prod_dia"]

        row_vals = [
            f"{pres} / {size}",
            rr["exist_prev"], prod_dia, rr["exist_almacen"],
            per4[0], per4[1], per4[2], per4[3],
            rr["debe"], rr["pago"], rr["presto"], rr["le_pagaron"],
        ]
        for c, v in enumerate(row_vals, start=1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
        ws.cell(row=r, column=1).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[r].height = 22
        r += 1

        cf = pres_cf.get((pres or "").strip().upper(), 1.0)
        nums = row_vals[1:]
        for i, n in enumerate(nums):
            n = n or 0
            tot_norm[i] += n
            tot_eq11[i] += n * cf
        total_eq11_produccion += (prod_dia or 0) * cf

    if r == first_data_row:
        ws.cell(row=r, column=1, value="(Sin datos)").border = border
        for c in range(2, 13):
            ws.cell(row=r, column=c).border = border
        ws.row_dimensions[r].height = 22
        r += 1

    # --- Totales normales --- 
    ws.cell(row=r, column=1, value="TOTAL").font = Font(bold=True)
    ws.cell(row=r, column=1).alignment = Alignment(horizontal="right", vertical="center")
    for i, n in enumerate(tot_norm, start=2):
        c = ws.cell(row=r, column=i, value=n)
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
    ws.row_dimensions[r].height = 24
    r += 1

    # --- Totales Eq. 11 lbs ---
    ws.cell(row=r, column=1, value="TOTAL (Eq. 11 lbs)").font = Font(bold=True)
    ws.cell(row=r, column=1).alignment = Alignment(horizontal="right", vertical="center")
    for i, n in enumerate(tot_eq11, start=2):
        c = ws.cell(row=r, column=i, value=round(n, 2))
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
    ws.row_dimensions[r].height = 24
    r += 1

    # === Resumen inferior (incluye acumulados y factores) ===
    # Bloque del propio día (coincide con la vista)
    # 'yday' / 'saved_yday' ya se cargaron arriba para 'Exist. anterior'
    exist_piso_ayer = int((saved_yday or {}).get("exist_piso_hoy", 0))
    exist_piso_hoy  = int((saved or {}).get("exist_piso_hoy", 0))
    cajas_campo_recibidas = int((saved or {}).get("cajas_campo_recibidas", 0))
    total_cajas_trabajar   = exist_piso_ayer + cajas_campo_recibidas
    cajas_campo_trabajadas = total_cajas_trabajar - exist_piso_hoy

    # MISMA base efectiva “hasta AYER” que la vista (respeta manual si use_manual_acum)
    base_c_hayer, base_e_hayer = _effective_acum_base(d, empresa, saved)

    # Acumulados SIEMPRE recalculados sobre la base efectiva + HOY, igual que la
    # vista web. No se leen del JSON: si se corrigió un embarque después de
    # guardar la hoja, el valor guardado quedaría viejo y no cuadraría con el
    # 'TOTAL (Eq. 11 lbs)' de esta misma hoja, que sí es en vivo.
    acum_cosechadas = int(base_c_hayer) + int(cajas_campo_trabajadas or 0)
    acum_empacadas  = float(base_e_hayer) + float(total_eq11_produccion or 0.0)

    factor_dia    = (total_eq11_produccion / cajas_campo_trabajadas) if cajas_campo_trabajadas else 0.0
    factor_global = (float(acum_empacadas) / int(acum_cosechadas)) if acum_cosechadas else 0.0

    r += 2
    label_font = Font(bold=True)
    pairs = [
        ("EXISTENCIA PISO DÍA ANTERIOR:", exist_piso_ayer),
        ("CAJAS DE CAMPO RECIBIDAS:", cajas_campo_recibidas),
        ("TOTAL CAJAS A TRABAJAR:", total_cajas_trabajar),
        ("CAJAS CAMPO TRABAJADAS:", cajas_campo_trabajadas),
        ("EXISTENCIA DE PISO HOY:", exist_piso_hoy),
        ("FACTOR DEL DÍA (Eq. 11 lb prod. / Cajas trabajadas):", round(factor_dia, 4)),
        ("ACUM. COSECHADAS (TEMPORADA):", int(acum_cosechadas or 0)),
        ("ACUM. EMPACADAS (TEMPORADA, Eq. 11 lb):", round(float(acum_empacadas or 0.0), 2)),
        ("FACTOR GLOBAL (Empacadas / Cosechadas):", round(float(factor_global or 0.0), 4)),
    ]
    for label, value in pairs:
        ws.cell(row=r, column=1, value=label).font = label_font
        ws.cell(row=r, column=2, value=value)
        ws.cell(row=r, column=1).border = border
        ws.cell(row=r, column=2).border = border
        ws.row_dimensions[r].height = 22
        r += 1

    # --- Anchos y alturas por defecto ---
    ws.sheet_format.defaultRowHeight = 22.5
    ws.row_dimensions[1].height = 40
    ws.row_dimensions[2].height = 26

    ws.column_dimensions["A"].width = 34
    for col in "BCDEFGHIJKL":
        ws.column_dimensions[col].width = 14

    # --- Setup de impresión ---
    last_col_idx = 12
    last_col_letter = chr(ord('A') + last_col_idx - 1)
    ws.print_area = f"A1:{last_col_letter}{r}"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins = PageMargins(left=0.25, right=0.25, top=0.3, bottom=0.3, header=0.2, footer=0.2)
    ws.print_options.horizontalCentered = True

    # --- Respuesta ---
    out = BytesIO()
    wb.save(out); out.seek(0)
    resp = HttpResponse(out, content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    resp["Content-Disposition"] = f'attachment; filename="produccion_{empresa.lower()}_{d.isoformat()}.xlsx"'
    return resp

from datetime import date as _date, timedelta
from django.http import HttpResponse, Http404
from django.contrib.auth.decorators import login_required
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

@login_required
def production_weekly_xlsx(request):
    """
    Excel semanal (Lun-Dom) basado en los JSON guardados por empresa/día.

    TABLA 1: Cartones y Total Lbs (Eq11) por día + total semana
    TABLA 2: Cajas campo y Factor (Eq11/Cajas Campo) por día + total semana
    TABLA 3: Acumulado de temporada (Factor global + Acum. empacadas Eq11) por empresa
    """
    iso_week = (request.GET.get("iso_week") or "").strip()  # "2026-W15"
    if not iso_week:
        return HttpResponse("Falta iso_week (ej: 2026-W15).", status=400)

    # Parse ISO week -> Monday..Sunday
    try:
        y_str, w_str = iso_week.split("-W")
        year = int(y_str)
        week = int(w_str)
        monday = _date.fromisocalendar(year, week, 1)
        sunday = monday + timedelta(days=6)
    except Exception:
        return HttpResponse("iso_week inválido. Usa formato YYYY-Www (ej: 2026-W15).", status=400)

    days = [monday + timedelta(days=i) for i in range(7)]
    day_headers = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]

    # ---- Factores por presentación ----
    from .models import Presentation
    pres_cf = {
        (n or "").strip().upper(): float(cf or 1.0)
        for n, cf in Presentation.objects.values_list("name", "conversion_factor")
    }

    # Combos a considerar (mismos que el diario)
    combos = _display_combos() or (_all_combos_from_db() or _ordered_combos())

    # Helper: calcular cajas campo trabajadas (no dependemos de que esté guardado)
    def _calc_cajas_campo_trabajadas(d, empresa, saved_today):
        saved_yday = _load_prod(d - timedelta(days=1), empresa) or {}
        exist_piso_ayer = int(saved_yday.get("exist_piso_hoy", 0) or 0)

        exist_piso_hoy = int((saved_today or {}).get("exist_piso_hoy", 0) or 0)
        cajas_campo_rec = int((saved_today or {}).get("cajas_campo_recibidas", 0) or 0)

        total_a_trabajar = exist_piso_ayer + cajas_campo_rec
        trabajadas = total_a_trabajar - exist_piso_hoy
        return int(trabajadas or 0)

    # ---- Armar dataset semanal por empresa ----
    empresas_con_datos = []
    data = {}  # empresa -> dict con arrays por día

    for emp in COMPANY_CHOICES:
        empresa = canon_company(emp) or emp  # por si te mandan slug raro
        # Revisar si hay algo en la semana
        has_any = False
        cartones_by_day = []
        eq11_by_day = []
        cajas_campo_by_day = []
        factor_by_day = []

        last_saved_in_week = None
        last_day_in_week = None

        for d in days:
            saved = _load_prod(d, empresa) or {}
            if saved:
                has_any = True
                last_saved_in_week = saved
                last_day_in_week = d

            cart, eq11 = _live_prod_totals(d, empresa, combos, pres_cf)
            cartones_by_day.append(cart)
            eq11_by_day.append(round(eq11, 2))

            cajas_trab = _calc_cajas_campo_trabajadas(d, empresa, saved)
            cajas_campo_by_day.append(cajas_trab)

            f = (eq11 / cajas_trab) if cajas_trab else 0.0
            factor_by_day.append(round(f, 4))

        if not has_any:
            continue

        empresas_con_datos.append(empresa)

        # Acumulado de temporada al último día con datos de la semana.
        # Se RECALCULA (base efectiva hasta ayer + ese día) en vez de leer los
        # acum_* guardados, que quedan viejos si se corrige un embarque después
        # de guardar la hoja. Misma fórmula que la vista web y que el Excel diario.
        acum_emp = 0.0
        acum_cos = 0
        factor_global = 0.0
        if last_day_in_week:
            _c, eq11_ese_dia = _live_prod_totals(last_day_in_week, empresa, combos, pres_cf)
            base_c, base_e = _effective_acum_base(last_day_in_week, empresa, last_saved_in_week or {})
            trabajadas = _calc_cajas_campo_trabajadas(
                last_day_in_week, empresa, last_saved_in_week or {})
            acum_cos = int(base_c) + int(trabajadas or 0)
            acum_emp = float(base_e) + float(eq11_ese_dia or 0.0)
            factor_global = (acum_emp / acum_cos) if acum_cos else 0.0

        data[empresa] = {
            "cartones": cartones_by_day,
            "eq11": eq11_by_day,
            "cajas_campo": cajas_campo_by_day,
            "factor": factor_by_day,
            "acum_emp": round(acum_emp, 2),
            "factor_global": round(factor_global, 4),
        }

    if not empresas_con_datos:
        return HttpResponse("No hay datos guardados en esa semana para ninguna empresa.", status=404)

    # ---- Construir Excel ----
    wb = Workbook()
    ws = wb.active
    ws.title = f"Semana {year}-W{week}"

    th_font = Font(bold=True, color="FFFFFF")
    th_fill = PatternFill("solid", fgColor="225577")
    th_fill2 = PatternFill("solid", fgColor="6D5FA7")
    thin = Border(
        left=Side(style="thin", color="AAAAAA"),
        right=Side(style="thin", color="AAAAAA"),
        top=Side(style="thin", color="AAAAAA"),
        bottom=Side(style="thin", color="AAAAAA"),
    )
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    right = Alignment(horizontal="right", vertical="center", wrap_text=True)

    # Columnas: A Empresa, B Métrica, C..I Lunes..Domingo, J Total
    headers = ["Empresa", "Métrica"] + day_headers + ["TOTAL"]
    row = 1

    # Título
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=len(headers))
    c = ws.cell(row=row, column=1, value=f"Producción semanal – {monday.strftime('%d/%m/%Y')} a {sunday.strftime('%d/%m/%Y')}")
    c.font = Font(size=16, bold=True, color="3C78D8")
    c.alignment = Alignment(horizontal="left", vertical="center")
    row += 2

    def _write_table_title(title):
        nonlocal row
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=len(headers))
        cc = ws.cell(row=row, column=1, value=title)
        cc.font = Font(size=13, bold=True, color="225577")
        cc.alignment = Alignment(horizontal="left", vertical="center")
        row += 1

    def _write_headers():
        nonlocal row
        for col, h in enumerate(headers, start=1):
            cell = ws.cell(row=row, column=col, value=h)
            cell.font = th_font
            cell.fill = th_fill
            cell.border = thin
            cell.alignment = center
        row += 1

    def _write_company_two_rows(empresa, label1, arr1, fmt1, label2, arr2, fmt2,
                                tot1_override=None, tot2_override=None):
        """
        Escribe 2 filas por empresa con la celda de empresa fusionada verticalmente.

        El TOTAL de cada fila es la suma de los días, salvo que se pase un
        *_override. Eso hace falta para métricas que NO son aditivas (el FACTOR
        se calcula Eq11 de la semana / cajas campo de la semana, no sumando los
        factores diarios).
        """
        nonlocal row

        start_row = row
        ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row+1, end_column=1)
        cemp = ws.cell(row=start_row, column=1, value=empresa)
        cemp.border = thin
        cemp.alignment = center
        cemp.font = Font(bold=True)

        # Fila 1
        ws.cell(row=start_row, column=2, value=label1).border = thin
        ws.cell(row=start_row, column=2).alignment = center
        vals1 = list(arr1)
        tot1 = sum(vals1) if tot1_override is None else tot1_override
        for i, v in enumerate(vals1, start=0):
            cell = ws.cell(row=start_row, column=3+i, value=v)
            cell.border = thin
            cell.alignment = right
            if fmt1: cell.number_format = fmt1
        cell = ws.cell(row=start_row, column=3+7, value=tot1)
        cell.border = thin
        cell.alignment = right
        if fmt1: cell.number_format = fmt1

        # Fila 2
        ws.cell(row=start_row+1, column=2, value=label2).border = thin
        ws.cell(row=start_row+1, column=2).alignment = center
        vals2 = list(arr2)
        tot2 = sum(vals2) if tot2_override is None else tot2_override
        for i, v in enumerate(vals2, start=0):
            cell = ws.cell(row=start_row+1, column=3+i, value=v)
            cell.border = thin
            cell.alignment = right
            if fmt2: cell.number_format = fmt2
        cell = ws.cell(row=start_row+1, column=3+7, value=tot2)
        cell.border = thin
        cell.alignment = right
        if fmt2: cell.number_format = fmt2

        row += 2

    # ===== TABLA 1 =====
    _write_table_title("Cajas y Total Lbs (Eq. 11 lb) por día")
    _write_headers()

    for empresa in empresas_con_datos:
        dct = data[empresa]
        _write_company_two_rows(
            empresa,
            "CARTONES", dct["cartones"], "#,##0",
            "TOTAL LBS", dct["eq11"], "#,##0.00",
        )

    row += 2

    # ===== TABLA 2 =====
    _write_table_title("Cajas campo y Factor (Eq. 11 lb / Cajas campo)")
    _write_headers()

    for empresa in empresas_con_datos:
        dct = data[empresa]
        # El factor de la semana NO es la suma de los factores diarios:
        # es el Eq. 11 lb empacado en la semana entre las cajas de campo de la semana.
        eq11_semana  = sum(dct["eq11"])
        cajas_semana = sum(dct["cajas_campo"])
        factor_semana = round(eq11_semana / cajas_semana, 4) if cajas_semana else 0.0
        _write_company_two_rows(
            empresa,
            "CAJAS CAMPO", dct["cajas_campo"], "#,##0",
            "FACTOR", dct["factor"], "0.0000",
            tot2_override=factor_semana,
        )

    row += 2 

    # ===== TABLA 3 =====
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    cc = ws.cell(row=row, column=1, value="Acumulado de temporada") #
    cc.font = Font(size=13, bold=True, color="225577")
    cc.alignment = Alignment(horizontal="left", vertical="center") #
    row += 1

    headers3 = ["Empresa", "Factor global", "Acum. empacadas (Eq. 11 lb)"]
    for col, h in enumerate(headers3, start=1):
        cell = ws.cell(row=row, column=col, value=h)
        cell.font = th_font
        cell.fill = th_fill2
        cell.border = thin
        cell.alignment = center
    row += 1

    for empresa in empresas_con_datos:
        dct = data[empresa]
        ws.cell(row=row, column=1, value=empresa).border = thin
        ws.cell(row=row, column=1).alignment = center

        c1 = ws.cell(row=row, column=2, value=float(dct["factor_global"]))
        c1.border = thin; c1.alignment = right; c1.number_format = "0.0000"

        c2 = ws.cell(row=row, column=3, value=float(dct["acum_emp"]))
        c2.border = thin; c2.alignment = right; c2.number_format = "#,##0.00"


        row += 1

    # anchos
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 18
    for i in range(3, 11):  # C..J
        ws.column_dimensions[get_column_letter(i)].width = 14

    out = BytesIO()
    wb.save(out)
    out.seek(0)

    filename = f"produccion_semanal_{year}-W{week}.xlsx"
    resp = HttpResponse(out.getvalue(), content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    resp["Content-Disposition"] = f'attachment; filename="{filename}"'
    return resp





def production_list_view(request):
    # Alias a la lista de días guardados
    return production_days(request)

def es_capturista(user):
    return user.is_authenticated and user.groups.filter(name="capturista").exists()


@login_required
def post_login_redirect(request):
    """
    Redirige según el rol:
    - capturista -> nuevo embarque
    - demás -> lista de embarques
    """
    if es_capturista(request.user):
        return redirect("shipment_create")
    return redirect("shipment_list")

from django.utils.crypto import get_random_string
from django.db import transaction
from django.forms import inlineformset_factory
from django.contrib.auth.decorators import login_required, permission_required
@login_required
@permission_required('empaques.add_shipment', raise_exception=True)
def shipment_create(request):
    ItemFormSet = inlineformset_factory(
        Shipment,
        ShipmentItem,
        form=ShipmentItemForm,
        formset=BaseShipmentItemFormSet,
        extra=26,
        can_delete=True,
    )

    # Inicializa la lista de tokens usados en sesión
    used_tokens = request.session.get('used_form_tokens', [])
    if not isinstance(used_tokens, list):
        used_tokens = []
    request.session['used_form_tokens'] = used_tokens

    if request.method == 'POST':
        token = request.POST.get('form_token')
        used = set(request.session.get('used_form_tokens', []))

        # Si no hay token o ya se usó, no duplica
        if (not token) or (token in used):
            return redirect('shipment_list')

        form = ShipmentForm(request.POST)
        formset = ItemFormSet(request.POST)

        if form.is_valid() and formset.is_valid():
            # Marcamos token como usado ANTES de guardar (bloquea multi-clics)
            used.add(token)
            request.session['used_form_tokens'] = list(used)
            request.session.modified = True

            with transaction.atomic():
                shipment = form.save()
                formset.instance = shipment
                formset.save()

            return redirect('shipment_list')

        # Si hay errores, generamos un nuevo token
        new_token = get_random_string(32)
        request.session['current_form_token'] = new_token
        request.session.modified = True
        return render(request, 'empaques/shipment_form.html', {
            'form': form,
            'formset': formset,
            'form_token': new_token,
        })

    # GET: token nuevo
    token = get_random_string(32)
    request.session['current_form_token'] = token
    # Limpieza de tokens antiguos
    if len(used_tokens) > 100:
        request.session['used_form_tokens'] = used_tokens[-50:]
    request.session.modified = True

    form = ShipmentForm()
    formset = ItemFormSet()
    return render(request, 'empaques/shipment_form.html', {
        'form': form,
        'formset': formset,
        'form_token': token,
    })
from django.contrib.auth.decorators import login_required
from django.shortcuts import render
from django.http import HttpResponse
from datetime import date
from collections import defaultdict

from .models import Shipment, ShipmentItem
EMPRESAS = ["RC", "LACIMA", "GH", "GOURMET", "GBF"]

def _empresa_param(request):
    raw = (request.GET.get("empresa") or "").strip()
    if not raw or raw.lower() == "general":
        return None  # None = todas
    return raw  # devuelve el nombre tal cual: "La Cima Produce", "RC Organics", etc.

@login_required
def shipment_list(request):
    from datetime import date, timedelta
    from io import BytesIO
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from decimal import Decimal, ROUND_HALF_UP
    if "mode" not in request.GET and not request.GET.get("descargar"):
        from django.shortcuts import redirect
        from django.http import QueryDict

        q = request.GET.copy()
        q["mode"] = "all"
        return redirect(f"{request.path}?{q.urlencode()}")

    def q2(x) -> Decimal:
        """Redondeo a 2 decimales con HALF_UP."""
        if not isinstance(x, Decimal):
            x = Decimal(str(x))
        return x.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)

    def round_half_up_to_int(x) -> int:
        """Entero con HALF_UP (.49 ↓, .50/.51 ↑)."""
        if not isinstance(x, Decimal):
            x = Decimal(str(x))
        return int(x.to_integral_value(rounding=ROUND_HALF_UP))
    def _round_half_up_to_int_dec(x: Decimal) -> int:
        return int(x.to_integral_value(rounding=ROUND_HALF_UP))
    def _q2_dec(x: Decimal) -> Decimal:
        return x.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    
    def agricola_importe_por_renglon(it, qty: int) -> Decimal:
        """
        AGRÍCOLA:
        - Espárrago (normal): 3.40 * round_half_up(Eq11_del_renglón)
        - Alcachofa:          2.00 * round_half_up(Eq11_del_renglón)
        """
        P340 = Decimal("3.40")
        P200 = Decimal("2.00")

        cf = Decimal(str(getattr(it.presentation, "conversion_factor", 1.0) or 1.0))
        eq_line = Decimal(str(int(qty or 0))) * cf

        rate = P200 if _is_alcachofa(getattr(it.presentation, "name", "")) else P340
        importe = rate * Decimal(_round_half_up_to_int_dec(eq_line))
        return _q2_dec(importe)

    # --- Lista de embarques para la tabla ---
    shipments = Shipment.objects.order_by('-date', '-id')

    # --- Permiso para descargar/exportar ---
    can_download = request.user.has_perm('empaques.can_download_reports')

    mode = (request.GET.get("mode") or "all").lower().strip()

    if mode not in ("all", "esparrago", "arandano"):
        mode = "all"

    def item_match_mode(it) -> bool:
        is_ar = bool(getattr(it.presentation, "is_arandano", False))
        if mode == "all":
            return True
        if mode == "arandano": #
            return is_ar
        # default: esparrago
        return not is_ar

    # --- Parámetros de periodo ---
    try:
        year = int(request.GET.get('year') or date.today().year)
    except ValueError: #
        year = date.today().year
    try:
        month = int(request.GET.get('month') or date.today().month)
    except ValueError:
        month = date.today().month

    # --------------------------
    # Helper: genera XLSX común 
    # --------------------------
    

    def build_summary_xlsx(title_text, subtitle_text, embarques_qs):
        from collections import defaultdict
        items = ShipmentItem.objects.filter(shipment__in=embarques_qs).select_related('presentation')
        if mode == "arandano":
            items = items.filter(presentation__is_arandano=True)
        elif mode == "esparrago":
            items = items.filter(presentation__is_arandano=False)

        # Agregados por presentación/tamaño
        presentaciones_info = collections.defaultdict(lambda: {'cajas': 0, 'dinero': 0.0})
        for it in items:
            k = (it.presentation.name, it.size)
            presentaciones_info[k]['cajas'] += it.quantity
            presentaciones_info[k]['dinero'] += it.quantity * float(it.presentation.price)

        total_cajas = sum(i.quantity for i in items)
        total_eq_11lbs = sum(i.quantity * float(i.presentation.conversion_factor) for i in items)
        total_dinero = sum(i.quantity * float(i.presentation.price) for i in items)

        wb = Workbook()
        ws = wb.active
        ws.title = "Resumen"

        # Estilos
        title_font = Font(name="Calibri", size=16, bold=True, color="3C78D8")
        h_font = Font(name="Calibri", size=12, bold=True)
        th_font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
        th_fill = PatternFill("solid", fgColor="225577")
        border = Border(
            left=Side(style='thin', color='AAAAAA'),
            right=Side(style='thin', color='AAAAAA'),
            top=Side(style='thin', color='AAAAAA'),
            bottom=Side(style='thin', color='AAAAAA'),
        )

        r = 1
        ws.cell(row=r, column=1, value=title_text).font = title_font
        r += 1
        if subtitle_text:
            ws.cell(row=r, column=1, value=subtitle_text)
            r += 2

        # Presentaciones
        ws.cell(row=r, column=1, value="Presentaciones utilizadas").font = h_font
        r += 1
        headers_pres = ["Presentación", "Tamaño", "Total cajas", "Total dinero"]
        for c, txt in enumerate(headers_pres, start=1): #if
            cell = ws.cell(row=r, column=c, value=txt)
            cell.font = th_font
            cell.fill = th_fill
            cell.alignment = Alignment(horizontal="center")
            cell.border = border
        r += 1

        if presentaciones_info:
            for (n_pres, sz), info in sorted(presentaciones_info.items()):
                ws.cell(row=r, column=1, value=n_pres)
                ws.cell(row=r, column=2, value=sz)
                ws.cell(row=r, column=3, value=info['cajas'])
                ws.cell(row=r, column=4, value=round(info['dinero'], 2))
                for c in range(1, 5):
                    ws.cell(row=r, column=c).border = border
                    ws.cell(row=r, column=c).alignment = Alignment(horizontal="center")
                r += 1
        else:
            ws.cell(row=r, column=1, value="(Sin datos)")
            r += 1

        r += 1
        # Totales
        ws.cell(row=r, column=1, value="Número total de cajas:").font = h_font
        ws.cell(row=r, column=2, value=total_cajas)
        r += 1
        ws.cell(row=r, column=1, value="Total equivalente en 11 lbs:").font = h_font
        ws.cell(row=r, column=2, value=round(total_eq_11lbs, 2))
        r += 1
        ws.cell(row=r, column=1, value="Total de dinero:").font = h_font
        ws.cell(row=r, column=2, value=round(total_dinero, 2))
        r += 2

        # Detalle
        ws.cell(row=r, column=1, value="Detalle de embarques").font = h_font
        r += 1
        headers_det = ["Fecha", "N# Embarque", "N# Factura", "Presentación", "Tamaño", "Cantidad", "Importe"]
        for c, txt in enumerate(headers_det, start=1):
            cell = ws.cell(row=r, column=c, value=txt)
            cell.font = th_font
            cell.fill = th_fill
            cell.alignment = Alignment(horizontal="center")
            cell.border = border
        r += 1

        for sh in embarques_qs.prefetch_related("items__presentation"):
            for it in sh.items.select_related("presentation").all():
                if not item_match_mode(it):
                    continue
                importe = it.quantity * float(it.presentation.price)
                ws.cell(row=r, column=1, value=sh.date.strftime("%d/%m/%Y"))
                ws.cell(row=r, column=2, value=sh.tracking_number)
                ws.cell(row=r, column=3, value=_client_invoice_for(sh, it.cliente))
                ws.cell(row=r, column=4, value=it.presentation.name)
                ws.cell(row=r, column=5, value=it.size)
                ws.cell(row=r, column=6, value=it.quantity)
                ws.cell(row=r, column=7, value=round(importe, 2))
                for c in range(1, 7 + 1):
                    ws.cell(row=r, column=c).border = border
                    ws.cell(row=r, column=c).alignment = Alignment(horizontal="center")
                r += 1

        # Anchos
        ws.column_dimensions['A'].width = 14
        ws.column_dimensions['B'].width = 16
        ws.column_dimensions['C'].width = 16
        ws.column_dimensions['D'].width = 26
        ws.column_dimensions['E'].width = 10
        ws.column_dimensions['F'].width = 20.29
        ws.column_dimensions['G'].width = 14
        ws.column_dimensions['L'].width = 20.29

        return wb

    # Solo aceptamos descargas si tiene permiso
    descargar = request.GET.get('descargar') if can_download else None
    if descargar == "semanal_facturacion":
        if not request.user.has_perm("empaques.can_download_reports"):
            return HttpResponse("No tienes permiso para descargar reportes.", status=403)

        from collections import defaultdict
        from datetime import date, timedelta
        from decimal import Decimal, ROUND_HALF_UP
        from io import BytesIO
        import os

        from django.http import HttpResponse
        from django.utils.text import slugify
        from django.conf import settings as django_settings

        from openpyxl import Workbook
        from openpyxl.drawing.image import Image as XLImage
        from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

        iso_week = request.GET.get("iso_week")
        empresa = (request.GET.get("empresa") or "general").strip()
        mode = (request.GET.get("mode") or "all").lower().strip()

        if mode not in ("all", "esparrago", "arandano"):
            mode = "all"

        if not iso_week:
            return HttpResponse("Falta la semana (iso_week).", status=400)

        if empresa.lower() == "general":
            return HttpResponse("Este reporte de facturación debe descargarse por empresa. Selecciona una empresa.", status=400)

        try:
            year_str, week_str = iso_week.split("-W")
            year = int(year_str)
            week = int(week_str)
            monday = date.fromisocalendar(year, week, 1)
            sunday = monday + timedelta(days=6)
        except Exception:
            return HttpResponse("Semana inválida.", status=400)

        def _q2(x: Decimal) -> Decimal:
            if not isinstance(x, Decimal):
                x = Decimal(str(x))
            return x.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

        def _match_mode_item(it):
            pres = getattr(it, "presentation", None)
            is_ar = bool(getattr(pres, "is_arandano", False)) if pres else False

            if mode == "all":
                return True
            if mode == "arandano":
                return is_ar
            return not is_ar

        weeks_qs = (
            Shipment.objects
            .filter(date__range=(monday, sunday))
            .order_by("date", "id")
            .prefetch_related("items", "items__presentation")
        )

        emp_label = _canon_company_label(empresa)

        # ======================================================
        # AGRUPADO FACTURACIÓN:
        # SOLO por presentación, sin importar embarque, factura,
        # fecha ni tamaño.
        # ======================================================
        agrupado = defaultdict(lambda: {
            "cantidad": 0,
            "eq11": Decimal("0"),
            "importe": Decimal("0"),
            "precio_unitario": Decimal("0"),
            "cliente": emp_label,
        })

        try:
            iter_items = _iter_company_items(weeks_qs, emp_label, mode=mode)
        except TypeError:
            iter_items = _iter_company_items(weeks_qs, emp_label)

        for comp, s, it in iter_items:
            if not _match_mode_item(it):
                continue

            qty = int(it.quantity or 0)
            if qty <= 0:
                continue

            pres = it.presentation
            pres_name = str(getattr(pres, "name", "") or "").strip()

            cf = Decimal(str(getattr(pres, "conversion_factor", 1) or 1))
            precio_unitario = Decimal(str(getattr(pres, "price", 0) or 0))

            # Agrupa SOLO por presentación
            key = pres_name

            agrupado[key]["cantidad"] += qty
            agrupado[key]["eq11"] += Decimal(qty) * cf
            agrupado[key]["importe"] += Decimal(qty) * precio_unitario
            agrupado[key]["precio_unitario"] = precio_unitario
            agrupado[key]["cliente"] = emp_label

        if not agrupado:
            return HttpResponse("No hay datos para esa semana / empresa / modo.", status=404)

        # ======================================================
        # DISEÑO IGUAL AL SEMANAL POR EMPRESA
        # ======================================================
        wb = Workbook()
        ws = wb.active
        ws.title = "Semana"

        th_font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
        th_fill = PatternFill("solid", fgColor="225577")
        thin = Border(
            left=Side(style="thin", color="AAAAAA"),
            right=Side(style="thin", color="AAAAAA"),
            top=Side(style="thin", color="AAAAAA"),
            bottom=Side(style="thin", color="AAAAAA"),
        )

        # --- Logo en A1 ---
        LOGO_SLUG_MAP = {
            "La Cima Produce": "la-cima-produce",
            "RC Organics": "gh-farms",
            "GH Farms": "gh-farms",
            "Gourmet Baja Farms": "gourmet-baja-farms",
            "GBF Farms": "gbf-farms",
            "Agricola DH & G": "AGRICOLA",
            "AGRICOLA DH & G GONZALO": "AGRICOLA",
            "AGRICOLA ANGEL DEL NORTE": "gh-farms",   # logo de Empaque N.1
        }

        logo_slug = LOGO_SLUG_MAP.get(emp_label)
        if logo_slug:
            logo_path = os.path.join(django_settings.BASE_DIR, "static", "logos", f"{logo_slug}.png")
            if os.path.exists(logo_path):
                try:
                    img = XLImage(logo_path)
                    target_h = 120
                    scale = target_h / float(img.height)
                    img.width = int(img.width * scale)
                    img.height = int(img.height * scale)
                    ws.add_image(img, "A1")
                except Exception:
                    pass

        # --- Título en D1:I2 + subtítulo D3 ---
        ws.merge_cells(start_row=1, start_column=4, end_row=2, end_column=9)
        tcell = ws.cell(
            row=1,
            column=4,
            value=f"Resumen semanal facturación {monday.strftime('%d/%m/%Y')} – {sunday.strftime('%d/%m/%Y')} – {emp_label}"
        )
        tcell.font = Font(name="Calibri", size=18, bold=True, color="3C78D8")
        tcell.alignment = Alignment(horizontal="left", vertical="center")

        scell = ws.cell(row=3, column=4, value="Presentaciones agrupadas por semana para facturación")
        scell.font = Font(name="Calibri", size=11, italic=True, color="6D6D6D")
        scell.alignment = Alignment(horizontal="left")

        # --- Encabezados fila 7 ---
        headers = [
            "PRESENTACIÓN",
            "CANTIDAD",
            "EQUIV. 11 LBS",
            "IMPORTE ($)",
            "PRECIO UNITARIO",
            "CLIENTE",
        ]

        r = 7
        for c, h in enumerate(headers, start=1):
            cell = ws.cell(row=r, column=c, value=h)
            cell.font = th_font
            cell.fill = th_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin

        ws.row_dimensions[r].height = 22
        ws.auto_filter.ref = f"A{r}:F{r}"
        ws.freeze_panes = "A8"
        r += 1

        # --- Anchos ---
        widths = {
            "A": 34,  # Presentación
            "B": 14,  # Cantidad
            "C": 16,  # Eq 11
            "D": 16,  # Importe
            "E": 18,  # Precio unitario
            "F": 22,  # Cliente
        }

        for col, width in widths.items():
            ws.column_dimensions[col].width = width

        total_cajas = 0
        total_eq11 = Decimal("0")
        total_importe = Decimal("0")

        # --- Filas agrupadas ---
        for pres_name, data in sorted(
            agrupado.items(),
            key=lambda x: x[0].lower()
        ):
            cantidad = int(data["cantidad"] or 0)
            eq11 = _q2(data["eq11"])
            importe = _q2(data["importe"])
            precio_unitario = _q2(data["precio_unitario"])
            cliente = data["cliente"]

            vals = [
                pres_name,
                cantidad,
                float(eq11),
                float(importe),
                float(precio_unitario),
                cliente,
            ]

            for c, v in enumerate(vals, start=1):
                cell = ws.cell(row=r, column=c, value=v)
                cell.border = thin

                if c in (2, 3, 4, 5):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            ws.cell(row=r, column=3).number_format = "#,##0.00"
            ws.cell(row=r, column=4).number_format = "$#,##0.00"
            ws.cell(row=r, column=5).number_format = "$#,##0.00"

            total_cajas += cantidad
            total_eq11 += eq11
            total_importe += importe
            r += 1

        # --- Fila de TOTALES (misma banda azul) ---
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=1)
        lbl = ws.cell(row=r, column=1, value="TOTALES:")
        lbl.font = Font(name="Calibri", size=12, bold=True, color="225577")
        lbl.alignment = Alignment(horizontal="right", vertical="center")

        c_cajas = ws.cell(row=r, column=2, value=total_cajas)
        c_eq = ws.cell(row=r, column=3, value=float(_q2(total_eq11)))
        c_amt = ws.cell(row=r, column=4, value=float(_q2(total_importe)))

        for c in range(1, 7):
            cc = ws.cell(row=r, column=c)
            cc.font = Font(name="Calibri", size=12, bold=True)
            cc.fill = PatternFill("solid", fgColor="BBDDFF")
            cc.alignment = Alignment(horizontal="center", vertical="center")
            cc.border = thin

        c_cajas.number_format = "#,##0"
        c_eq.number_format = "#,##0.00"
        c_amt.number_format = "$#,##0.00"

        # --- Config impresión similar ---
        ws.print_area = f"A1:F{r}" #
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

        # --- Salida ---
        out = BytesIO() #KEK jeje lol que pasa teteeee, 
        wb.save(out)
        out.seek(0)

        filename = f"semanal_facturacion_{year}-W{week}_{slugify(emp_label)}_{mode}.xlsx"
        resp = HttpResponse(
            out.getvalue(),
            content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        resp["Content-Disposition"] = f'attachment; filename="{filename}"'
        return resp

    from datetime import date, timedelta
    from django.http import HttpResponse
    from django.utils.text import slugify
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side



    # ...
    if request.GET.get('descargar') == 'semana':
        from collections import defaultdict
        from io import BytesIO
        from datetime import date, timedelta
        from openpyxl import Workbook
        from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
        from openpyxl.utils import get_column_letter
        from decimal import Decimal

        iso_week = request.GET.get('iso_week')  # ej: "2025-W35"
        empresa  = (request.GET.get('empresa') or 'general').strip()

        if not iso_week:
            return HttpResponse("Falta la semana (iso_week).", status=400)

        # Parsear ISO week -> lunes..domingo
        try:
            year_str, week_str = iso_week.split('-W')
            year = int(year_str); week = int(week_str)
            monday = date.fromisocalendar(year, week, 1)  # 1 = lunes
            sunday = monday + timedelta(days=6)
        except Exception:
            return HttpResponse("Semana inválida.", status=400)

        # Query base de la semana de la semana eh, no os flipeis,
        weeks_qs = (
            Shipment.objects
            .filter(date__range=(monday, sunday))
            .order_by('date', 'id')
            .prefetch_related('items', 'items__presentation')
        )

        # ===== Estilos comunes =====
        th_font = Font(name='Calibri', size=12, bold=True, color="FFFFFF")
        th_fill = PatternFill("solid", fgColor="225577")
        thin    = Border(
            left=Side(style='thin', color='AAAAAA'),
            right=Side(style='thin', color='AAAAAA'),
            top=Side(style='thin', color='AAAAAA'),
            bottom=Side(style='thin', color='AAAAAA'),
        )

        # ------------------------------------------------------------------
        # 1) DISEÑO EMPRESA ESPECÍFICA (con Decimal y regla AGRÍCOLA) m
        # ------------------------------------------------------------------
        #
        if empresa.lower() != 'general': #
            from decimal import Decimal, ROUND_HALF_UP 
            from openpyxl.drawing.image import Image as XLImage
            from openpyxl.utils import get_column_letter
            import os

            def _q2(x: Decimal) -> Decimal:
                return x.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)

            def _round_half_up_to_int(x: Decimal) -> int:
                # x viene en Eq.11 del embarque (no del total)
                # Regla: .49 ↓, .50/.51 ↑ (half-up estándar)
                return int(x.to_integral_value(rounding=ROUND_HALF_UP))

            wb = Workbook()
            ws = wb.active
            ws.title = "Semana"

            emp_label = _canon_company_label(empresa)

            # --- Logo en A1 (escalado) ---
            LOGO_SLUG_MAP = {
                "La Cima Produce": "la-cima-produce",
                "RC Organics": "gh-farms",              # comparte logo con Empaque N.1/GH
                "GH Farms": "gh-farms",
                "Gourmet Baja Farms": "gourmet-baja-farms",
                "GBF Farms": "gbf-farms",
                "Agricola DH & G": "AGRICOLA",
                "Agricola DH & G GONZALO": "AGRICOLA",
                "AGRICOLA ANGEL DEL NORTE": "gh-farms",   # logo de Empaque N.1
            }
            logo_slug = LOGO_SLUG_MAP.get(emp_label)
            if logo_slug:
                logo_path = os.path.join(settings.BASE_DIR, "static", "logos", f"{logo_slug}.png")
                if os.path.exists(logo_path):
                    try:
                        img = XLImage(logo_path)
                        target_h = 120  # px aprox
                        scale = target_h / float(img.height)
                        img.width  = int(img.width * scale)
                        img.height = int(img.height * scale)
                        ws.add_image(img, "A1")
                    except Exception:
                        pass

            # --- Título en D1 (merge) + subtítulo D3 ---
            ws.merge_cells(start_row=1, start_column=4, end_row=2, end_column=9)  # D1:I2
            tcell = ws.cell(
                row=1, column=4,
                value=f"Resumen semanal {monday.strftime('%d/%m/%Y')} – {sunday.strftime('%d/%m/%Y')} – {emp_label}"
            )
            tcell.font = Font(name='Calibri', size=18, bold=True, color="3C78D8")
            tcell.alignment = Alignment(horizontal="left", vertical="center")
            scell = ws.cell(row=3, column=4, value="Detalle de embarques y totales por semana")
            scell.font = Font(name='Calibri', size=11, italic=True, color="6D6D6D")
            scell.alignment = Alignment(horizontal="left")

            # --- Encabezados (fila 7) ---
            headers = ["N° EMBARQUE", "N° FACTURA", "FECHA", "PRESENTACIÓN",
                    "TAMAÑO", "CANTIDAD", "EQUIV. 11 LBS", "IMPORTE ($)", "CLIENTE"]
            r = 7
            for c, h in enumerate(headers, start=1): #que
                cell = ws.cell(row=r, column=c, value=h)
                cell.font = th_font
                cell.fill = th_fill
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = thin
            ws.row_dimensions[r].height = 22
            ws.auto_filter.ref = f"A{r}:I{r}"
            r += 1
            #but house mormont remembers, the north remembers,we know no king but the king in the north whose name is stark idc if he's a bastard, ned's stark blood run thourgh his veins, he is my king from this day, until his last day

            # --- Anchos + freeze panes --- 
            for col_idx in range(1, 9 + 1):
                ws.column_dimensions[get_column_letter(col_idx)].width = 24
            ws.freeze_panes = "A8"

            # --- Helper: número de orden mostrado por cliente ---
            # --- Helper: número de orden mostrado por cliente ---
            def _client_order_for(embarque, cliente_name):
                cname = (cliente_name or "").lower()

                if "cima" in cname:
                    return getattr(embarque, "order_lacima", None)

                if "rc" in cname:
                    return getattr(embarque, "order_rc", None)

                if "gh" in cname:
                    return getattr(embarque, "order_gh", None)

                if "gourmet" in cname:
                    return getattr(embarque, "order_gourmet", None)

                if "gbf" in cname:
                    return getattr(embarque, "order_gbf", None)

                # IMPORTANTE: variantes específicas primero (gonzalo y cruces), luego el genérico
                if "gonzalo" in cname:
                    return getattr(embarque, "order_dhg_gonzalo", None)

                if "cruces" in cname:
                    return getattr(embarque, "order_dhg_cruces", None)

                if "avila" in cname:
                    return getattr(embarque, "order_dhg_avila", None)

                if "otates" in cname:
                    return getattr(embarque, "order_dhg_otates", None)

                if "lopez" in cname:
                    return getattr(embarque, "order_dhg_lopez", None)

                if "ventura" in cname:
                    return getattr(embarque, "order_dhg_ventura", None)

                if "favela" in cname:
                    return getattr(embarque, "order_dhg_favela", None)

                if "crisoforo" in cname:
                    return getattr(embarque, "order_dhg_crisoforo", None)

                if "angel" in cname:
                    return getattr(embarque, "order_angel_norte", None)

                if "agricola" in cname or "dhg" in cname or "dh&g" in cname or "dh & g" in cname:
                    return getattr(embarque, "order_dhg", None)

                if "garal" in cname or "productora" in cname:
                    return getattr(embarque, "order_el_garal", None)

                return None

            # --- Filas (una por ítem; importes con Decimal) ---
            total_boxes = 0
            total_eq    = Decimal('0')
            total_amt   = Decimal('0')
            is_agricola = _is_agricola(emp_label)

            for comp, s, it in _iter_company_items(weeks_qs, emp_label, mode=mode):
                qty = int(it.quantity or 0)
                cf  = Decimal(str(getattr(it.presentation, "conversion_factor", 1.0) or 1.0))
                eq_line = Decimal(qty) * cf

                # Importe por RENGLÓN (no por embarque)
                if is_agricola:
                    amt_line = agricola_importe_por_renglon(it, qty)   # <-- aquí aplica 3.40 o 2.00 (alcachofa)
                else:
                    prc = Decimal(str(getattr(it.presentation, "price", 0.0) or 0.0))
                    amt_line = _q2(Decimal(qty) * prc)

                num_emb = _client_order_for(s, emp_label) or str(s.tracking_number)

                vals = [
                    num_emb,
                    _client_invoice_for(s, emp_label),
                    s.date.strftime('%d/%m/%Y'),
                    str(it.presentation.name).strip(),
                    str(it.size).strip(),
                    qty,
                    float(_q2(eq_line)),         # Eq11 del renglón
                    float(amt_line),             # Importe del renglón
                    emp_label,
                ]

                for c, v in enumerate(vals, start=1):
                    cc = ws.cell(row=r, column=c, value=v)
                    cc.border = thin
                    if c in (6, 7, 8):
                        cc.alignment = Alignment(horizontal="right")
                    else:
                        cc.alignment = Alignment(horizontal="center")
                r += 1

                total_boxes += qty
                total_eq    += eq_line
                total_amt   += amt_line

            # --- Fila de TOTALES (banda azul claro) ---
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
            lbl = ws.cell(row=r, column=1, value="TOTALES:")
            lbl.font = Font(name='Calibri', size=12, bold=True, color="225577")
            lbl.alignment = Alignment(horizontal="right", vertical="center")

            c_cajas = ws.cell(row=r, column=6, value=total_boxes)
            c_eq    = ws.cell(row=r, column=7, value=float(_q2(total_eq)))
            c_amt   = ws.cell(row=r, column=8, value=float(_q2(total_amt)))
            for c in (6, 7, 8):
                cc = ws.cell(row=r, column=c)
                cc.font = Font(name='Calibri', size=12, bold=True)
                cc.fill = PatternFill("solid", fgColor="BBDDFF")
                cc.alignment = Alignment(horizontal="right", vertical="center")
                cc.border = thin
            c_cajas.number_format = '#,##0'
            c_eq.number_format    = '#,##0.00'
            c_amt.number_format   = '$#,##0.00'

            # --- Salida ---
            out = BytesIO()
            wb.save(out)
            out.seek(0)
            filename = f"semana_{year}-W{week}_{slugify(emp_label)}.xlsx"
            resp = HttpResponse(out, content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            resp["Content-Disposition"] = f'attachment; filename="{filename}"'
            return resp



        # ================================================================
        # 2) DISEÑO GENERAL (misma hoja + matriz al final) 
        # ================================================================
        # Mapa {empresa: [(shipment,item), ...]}
        company_pairs = defaultdict(list)
        for comp, s, it in _iter_company_items(weeks_qs, None, mode=mode):
            company_pairs[comp].append((s, it))

        wb = Workbook()

        # 2.1 Hoja por empresa
        ws = wb.active
        ws.title = "Resumen por empresa"
        ws.cell(
            row=1, column=1,
            value=f"Resumen semanal {monday.strftime('%d/%m/%Y')} – {sunday.strftime('%d/%m/%Y')} – GENERAL"
        ).font = Font(size=18, bold=True, color="3C78D8")
        r = 3

        from decimal import Decimal, ROUND_HALF_UP
        from collections import defaultdict

        Q01  = Decimal('0.01')
        P340 = Decimal('3.40')

        def _q2(x: Decimal) -> Decimal:
            if not isinstance(x, Decimal):
                x = Decimal(str(x))
            return x.quantize(Q01, rounding=ROUND_HALF_UP)

        def _round_half_up_to_int(x: Decimal) -> int:
            if not isinstance(x, Decimal):
                x = Decimal(str(x))
            return int(x.to_integral_value(rounding=ROUND_HALF_UP))

        def is_agricola(label: str) -> bool:
            """Detección tolerante de AGRICOLA DH & G."""
            canon = _canon_company_label(label).upper()
            try:
                if canon in SPECIAL_EQ11_ROUND_CLIENTS:
                    return True
            except NameError:
                pass
            canon = canon.replace('&', ' ').replace('  ', ' ').strip()
            return 'AGRICOLA' in canon

        def _company_section_data_for_general(comp_label_norm: str, pairs: list[tuple]) -> tuple:
            """
            Devuelve (pres_info, totals, detalle) en el formato esperado por _write_company_section,
            aplicando la regla AGRÍCOLA por EMBARQUE.
            """
            is_agri = _is_agricola(comp_label_norm)

            pres_info = defaultdict(lambda: {'cajas': 0, 'dinero': Decimal('0')})
            total_cajas = 0
            total_eq11  = Decimal('0')
            total_din   = Decimal('0') 
            detalle = []

            for s, it in pairs:
                qty = int(it.quantity or 0)
                cf  = Decimal(str(getattr(it.presentation, "conversion_factor", 1.0) or 1.0))
                prc = Decimal(str(getattr(it.presentation, "price", 0.0) or 0.0))
                pres_name = str(it.presentation.name).strip()
                size_name = str(it.size).strip()

                eq = Decimal(qty) * cf

                if is_agri:
                    # ✅ AGRÍCOLA: importe por RENGLÓN (3.40 o 2.00 según presentación)
                    importe = agricola_importe_por_renglon(it, qty)   # retorna Decimal ya con 2 decimales
                else:
                    importe = _q2(Decimal(qty) * prc)

                pres_info[(pres_name, size_name)]['cajas']  += qty
                pres_info[(pres_name, size_name)]['dinero'] += importe

                total_cajas += qty
                total_eq11  += eq
                total_din   += importe

                detalle.append((
                    s.date.strftime('%d/%m/%Y'),
                    s.tracking_number,
                    _client_invoice_for(s, comp_label_norm),
                    pres_name,
                    size_name,
                    qty,
                    float(importe),
                ))

            pres_info_out = {
                (pname, sz): {'cajas': data['cajas'], 'dinero': float(_q2(data['dinero']))}
                for (pname, sz), data in pres_info.items()
            }
            totals_out = {
                'total_cajas':  int(total_cajas),
                'total_eq11':   float(_q2(total_eq11)),
                'total_dinero': float(_q2(total_din)),
            }
            return pres_info_out, totals_out, detalle

        grand_cajas = grand_eq = grand_amt = 0.0
        for comp in sorted(company_pairs.keys(), key=lambda x: x.upper()):
            comp_norm = _canon_company_label(comp)
            pres_info, totals, detalle = _company_section_data_for_general(comp_norm, company_pairs[comp])
            r = _write_company_section(ws, r, thin, th_font, th_fill, comp_norm, pres_info, totals, detalle)
            grand_cajas += totals["total_cajas"]
            grand_eq    += totals["total_eq11"]
            grand_amt   += totals["total_dinero"]

        # Totales generales de la hoja
        ws.cell(row=r, column=1, value="TOTALES GENERALES").font = Font(size=14, bold=True); r += 1
        for label, val in [("TOTAL CAJAS", int(grand_cajas)),
                        ("TOTAL Eq. 11 lbs", round(grand_eq, 2)),
                        ("TOTAL IMPORTE", round(grand_amt, 2))]:
            ws.cell(row=r, column=1, value=label).border = thin
            ws.cell(row=r, column=2, value=val).border = thin
            r += 1

        # 2.2 Matriz (Resumen) al final de la MISMA hoja
        r += 2
        ws.cell(row=r, column=1, value="Matriz (Resumen)").font = Font(size=13, bold=True, color="225577")
        r += 1

        # --- Empresas normalizadas (claves canónicas) ---
        empresas_raw = sorted(company_pairs.keys(), key=str.upper)
        empresas = sorted({_canon_company_label(e) for e in empresas_raw}, key=str.upper)

        # Headers con etiquetas normalizadas
        headers = ["Semana", "Rango"] + empresas + ["TOTAL_EQ11"]
        for c, h in enumerate(headers, start=1):
            cell = ws.cell(row=r, column=c, value=h)
            cell.font = th_font
            cell.fill = th_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin
        r += 1

        # Etiquetas
        if weeks_qs:
            week_label = f"{monday.isocalendar().week}"
            rango = f"{monday.strftime('%d/%m/%Y')} – {sunday.strftime('%d/%m/%Y')}"
        else:
            week_label = ""; rango = ""

        # --- Importes por empresa + total eq11 (AGRICOLA: redondeo POR EMBARQUE) ---
        # mismas llaves que tus columnas
        per_company_amt: dict[str, Decimal] = {e: Decimal('0') for e in empresas}
        per_company_eq:  dict[str, Decimal] = {e: Decimal('0') for e in empresas}

        # IMPORTANTÍSIMO: usar el MISMO mode aquí
        total_eq11 = Decimal('0')

        for comp_raw, s, it in _iter_company_items(weeks_qs, None, mode=mode):
            comp = _canon_company_label(comp_raw)

            # Si por cualquier razón sale una empresa que no está en "empresas", la ignoramos
            # (así nunca truena y mantiene coherencia con headers)
            if comp not in per_company_eq:
                continue

            qty_i = int(it.quantity or 0)
            qty   = Decimal(str(qty_i))

            cf  = Decimal(str(getattr(it.presentation, "conversion_factor", 1.0) or 1.0))
            prc = Decimal(str(getattr(it.presentation, "price", 0.0) or 0.0))

            eq = qty * cf
            total_eq11 += eq
            per_company_eq[comp] += eq

            # ✅ IMPORTE
            if _is_agricola(comp):
                # AGRÍCOLA: por renglón (la función decide 3.40 o 2.00)
                per_company_amt[comp] += agricola_importe_por_renglon(it, qty_i)  # Decimal
            else:
                per_company_amt[comp] += _q2(qty * prc)

        # (coherencia visual del total Eq11)
        total_eq11 = _q2(total_eq11)

        # === Escribir fila de la matriz (una sola vez) ===
        ws.cell(row=r, column=1, value=week_label).border = thin
        ws.cell(row=r, column=2, value=rango).border = thin

        cidx = 3
        for emp in empresas:
            val = float(_q2(per_company_amt.get(emp, Decimal('0'))))
            cell = ws.cell(row=r, column=cidx, value=val)
            cell.border = thin
            cell.alignment = Alignment(horizontal="right", vertical="center")
            cell.number_format = '$#,##0.00'
            cidx += 1

        cell = ws.cell(row=r, column=cidx, value=float(total_eq11))
        cell.border = thin
        cell.alignment = Alignment(horizontal="right", vertical="center")
        cell.number_format = '#,##0.00'

        # Anchos cómodos
        ws.column_dimensions['A'].width = 12
        ws.column_dimensions['B'].width = 28
        for i in range(3, 3 + len(empresas) + 1):
            ws.column_dimensions[get_column_letter(i)].width = 18

        # ======= COBRO DE MAQUILA (debajo de la Matriz) =======
        r += 2
        ws.cell(row=r, column=1, value="Cobro de maquila").font = Font(size=13, bold=True, color="225577")
        r += 1

        # Excluir La Cima y RC (por etiqueta “bonita”)
        EXCLUDE = {"LA CIMA PRODUCE", "RC ORGANICS"}
        empresas_mq = [e for e in empresas if _canon_company_label(e).upper() not in EXCLUDE]

        # Encabezados: Semana | Rango | <empresas sin LC/RC> | TOTAL_IMPORTE
        headers_mq = ["Semana", "Rango"] + empresas_mq + ["TOTAL_IMPORTE"]
        for c, h in enumerate(headers_mq, start=1):
            cell = ws.cell(row=r, column=c, value=h)
            cell.font = th_font
            cell.fill = th_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin
        r += 1

        # Fila de datos (reutiliza week_label, rango, per_company_amt calculados arriba)
        cidx = 1
        c = ws.cell(row=r, column=cidx, value=week_label); c.border = thin; c.alignment = Alignment(horizontal="center"); cidx += 1
        c = ws.cell(row=r, column=cidx, value=rango);      c.border = thin; c.alignment = Alignment(horizontal="center"); cidx += 1

        total_importe_mq = 0.0
        for emp in empresas_mq:
            amt = round(float(per_company_amt.get(emp, 0.0)), 2)
            cell = ws.cell(row=r, column=cidx, value=amt)
            cell.border = thin
            cell.alignment = Alignment(horizontal="right", vertical="center")
            cell.number_format = '$#,##0.00'
            total_importe_mq += amt
            cidx += 1

        # Total importe (suma de importes de las empresas incluidas)
        cell = ws.cell(row=r, column=cidx, value=round(total_importe_mq, 2))
        cell.border = thin
        cell.alignment = Alignment(horizontal="right", vertical="center")
        cell.number_format = '$#,##0.00'

        # Ajuste de anchos (opcional)
        ws.column_dimensions['A'].width = max(ws.column_dimensions.get('A').width or 0, 12)
        ws.column_dimensions['B'].width = max(ws.column_dimensions.get('B').width or 0, 28)
        for i in range(3, 3 + len(empresas_mq) + 1):
            col = get_column_letter(i)
            dim = ws.column_dimensions[col]
            dim.width = max(dim.width or 0, 18)

        # ======= COBRO LC + RC por Eq. 11 lbs (x $6.00) =======
        r += 2
        ws.cell(row=r, column=1, value="Cobro LC + RC (Eq. 11 lbs × $6.00)").font = Font(size=13, bold=True, color="225577")
        r += 1

        def _find_display_name(label_list, canon_target):
            canon_target = canon_target.upper()
            for e in label_list:
                if _canon_company_label(e).upper() == canon_target:
                    return e
            return canon_target.title()

        LC_LABEL = _find_display_name(empresas, "LA CIMA PRODUCE")
        RC_LABEL = _find_display_name(empresas, "RC ORGANICS")

        headers_lcrc = ["Semana", "Rango", LC_LABEL, RC_LABEL, "TOTAL Eq. 11 lbs", "IMPORTE ($)"]
        for c, h in enumerate(headers_lcrc, start=1):
            cell = ws.cell(row=r, column=c, value=h)
            cell.font = th_font
            cell.fill = th_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin
        r += 1

        eq_lc = float(per_company_eq.get(LC_LABEL, 0.0))
        eq_rc = float(per_company_eq.get(RC_LABEL, 0.0))
        total_eq_lcrc = eq_lc + eq_rc
        importe_lcrc = round(total_eq_lcrc * 6.0, 2)

        cidx = 1
        c = ws.cell(row=r, column=cidx, value=week_label); c.border = thin; c.alignment = Alignment(horizontal="center"); cidx += 1
        c = ws.cell(row=r, column=cidx, value=rango);      c.border = thin; c.alignment = Alignment(horizontal="center"); cidx += 1

        c = ws.cell(row=r, column=cidx, value=round(eq_lc, 2)); c.border = thin; c.alignment = Alignment(horizontal="right"); c.number_format = '#,##0.00'; cidx += 1
        c = ws.cell(row=r, column=cidx, value=round(eq_rc, 2)); c.border = thin; c.alignment = Alignment(horizontal="right"); c.number_format = '#,##0.00'; cidx += 1

        c = ws.cell(row=r, column=cidx, value=round(total_eq_lcrc, 2)); c.border = thin; c.alignment = Alignment(horizontal="right"); c.number_format = '#,##0.00'; cidx += 1
        c = ws.cell(row=r, column=cidx, value=importe_lcrc);             c.border = thin; c.alignment = Alignment(horizontal="right"); c.number_format = '$#,##0.00'

        # Anchos cómodos (opcional)
        ws.column_dimensions['A'].width = max(ws.column_dimensions.get('A').width or 0, 12)
        ws.column_dimensions['B'].width = max(ws.column_dimensions.get('B').width or 0, 28)
        for i in range(3, 7):  # columnas C..F
            col = get_column_letter(i)
            dim = ws.column_dimensions[col]  # <- esto garantiza que exista
            dim.width = max(dim.width or 0, 18)

        # Salida
        out = BytesIO(); wb.save(out); out.seek(0)
        filename = f"semana_{year}-W{week}_general.xlsx"
        resp = HttpResponse(out, content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        resp["Content-Disposition"] = f'attachment; filename="{filename}"'
        return resp





    # --------------------------
    # Descarga por RANGO (XLSX)
    # --------------------------
    if descargar == 'rango':
        if not request.user.has_perm('empaques.can_download_reports'):
            return HttpResponse("No tienes permiso para descargar reportes.", status=403)

        start_str = request.GET.get('start')
        end_str   = request.GET.get('end')
        if not start_str or not end_str:
            return HttpResponse("Debes indicar 'start' y 'end' en formato YYYY-MM-DD.", status=400)

        try:
            start_d = date.fromisoformat(start_str)
            end_d   = date.fromisoformat(end_str)
        except ValueError:
            return HttpResponse("Fechas inválidas. Usa formato YYYY-MM-DD.", status=400)

        if end_d < start_d:
            return HttpResponse("El fin de rango no puede ser menor que el inicio.", status=400)
        else:

            embarques = Shipment.objects.filter(date__range=(start_d, end_d))

        wb = build_summary_xlsx(
            "Resumen de Embarques – Rango de fechas",
            f"Rango: {start_d.strftime('%d/%m/%Y')} – {end_d.strftime('%d/%m/%Y')}",
            embarques
        )

        output = BytesIO(); wb.save(output); output.seek(0)
        filename = f"resumen_rango_{start_d.strftime('%Y%m%d')}_{end_d.strftime('%Y%m%d')}.xlsx"
        resp = HttpResponse(
            output,
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        resp['Content-Disposition'] = f'attachment; filename="{filename}"'
        return resp

    # ================================
    # Descarga mensual o anual (XLSX) con formato de "semana"
    # ================================
    from django.utils.text import slugify
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

    if descargar in ('mes', 'ano'):
        from collections import defaultdict
        empresa = _empresa_param(request)  # None => general (todas)


        # --- Helper para número de orden por cliente (igual que en semana) ---
        def get_client_order_number_for(embarque, cliente_name):
            if not embarque or not cliente_name:
                return None
            cname = str(cliente_name).lower()
            if "cima" in cname:
                return getattr(embarque, "order_lacima", None)
            if "rc" in cname:
                return getattr(embarque, "order_rc", None)
            if "gh" in cname:
                return getattr(embarque, "order_gh", None)
            if "gourmet" in cname:
                return getattr(embarque, "order_gourmet", None)
            if "gbf" in cname:
                return getattr(embarque, "order_gbf", None)
            if "gonzalo" in cname:
                return getattr(embarque, "order_dhg_gonzalo", None)
            if "cruces" in cname:
                return getattr(embarque, "order_dhg_cruces", None)
            if "avila" in cname:
                return getattr(embarque, "order_dhg_avila", None)
            if "otates" in cname:
                return getattr(embarque, "order_dhg_otates", None)
            if "lopez" in cname:
                return getattr(embarque, "order_dhg_lopez", None)
            if "ventura" in cname:
                return getattr(embarque, "order_dhg_ventura", None)
            if "favela" in cname:
                return getattr(embarque, "order_dhg_favela", None)
            if "crisoforo" in cname:
                return getattr(embarque, "order_dhg_crisoforo", None)
            if "angel" in cname:
                return getattr(embarque, "order_angel_norte", None)
            if "agricola dh & g" in cname or "agricola" in cname or "dhg" in cname:
                return getattr(embarque, "order_dhg", None)
            if "garal" in cname or "productora" in cname:
                return getattr(embarque, "order_el_garal", None)
            return None

        # --- Query base ---
        if descargar == 'mes':
            embarques = (
                Shipment.objects
                .filter(date__year=year, date__month=month)
                .order_by('date', 'id')
                .prefetch_related('items', 'items__presentation')
            )
            base_filename = f"resumen_mes_{year}_{month:02d}"
            titulo = f"Resumen mensual {year}-{month:02d}"
        else:
            embarques = (
                Shipment.objects
                .filter(date__year=year)
                .order_by('date', 'id')
                .prefetch_related('items', 'items__presentation')
            )
            base_filename = f"resumen_anual_{year}"
            titulo = f"Resumen anual {year}"

        # Si viene empresa específica, ajústalo en título/archivo
        emp_label = (empresa or "general")
        if empresa:
            titulo = f"{titulo} – {empresa}"
            base_filename = f"{base_filename}_{slugify(empresa)}"

        # ===================== Construir Excel (MES/AÑO) – MULTIEMPRESA =====================
        empresa_filter = empresa  # ya viene de _empresa_param(request) (None => general)

        # Arma mapa {empresa: [(s,it), ...]}
        company_map = defaultdict(list)
        for comp, s, it in _iter_company_items(embarques, empresa_filter, mode=mode):
            label = _canon_company_label(comp)
            company_map[label].append((s, it))

        # Si es empresa específica, fuerza a una sola sección
        if empresa_filter:
            only = _canon_company_label(empresa_filter)
            company_map = { only: company_map.get(only, []) }

        wb = Workbook()
        ws = wb.active
        ws.title = "Resumen por empresa"

        title_font   = Font(name='Calibri', size=18, bold=True, color="3C78D8")
        th_font      = Font(name='Calibri', size=12, bold=True, color="FFFFFF")
        th_fill      = PatternFill("solid", fgColor="225577")
        thin_border  = Border(
            left=Side(style='thin', color='AAAAAA'),
            right=Side(style='thin', color='AAAAAA'),
            top=Side(style='thin', color='AAAAAA'),
            bottom=Side(style='thin', color='AAAAAA'),
        )

        r = 1
        ws.cell(row=r, column=1, value=titulo if empresa_filter else f"{titulo} – General por empresa").font = title_font
        r += 2

        grand_cajas = 0
        grand_eq11  = 0.0
        grand_dinero = 0.0

        for comp in sorted(company_map.keys(), key=lambda x: x.upper()):
            tuples_cs = company_map[comp]
            pres_info, totals, detalle = _compute_company_summary(comp, tuples_cs)

            r = _write_company_section(ws, r, thin_border, th_font, th_fill, comp,
                                    pres_info, totals, detalle)

            grand_cajas  += totals['total_cajas']
            grand_eq11   += float(totals['total_eq11'] or 0.0)
            grand_dinero += float(totals['total_dinero'] or 0.0)

        # ===== TOTALES GENERALES =====
        ws.cell(row=r, column=1, value="TOTALES GENERALES").font = Font(name="Calibri", size=14, bold=True)
        r += 1
        headers_tot = ["Métrica", "Total"]
        for c, txt in enumerate(headers_tot, start=1):
            cell = ws.cell(row=r, column=c, value=txt)
            cell.font = th_font; cell.fill = th_fill
            cell.alignment = Alignment(horizontal="center", vertical="center"); cell.border = thin_border
        r += 1
        pairs = [
            ("TOTAL CAJAS", int(grand_cajas)),
            ("TOTAL Eq. 11 lbs", round(grand_eq11, 2)),
            ("TOTAL IMPORTE", round(grand_dinero, 2)),
        ]
        for label, val in pairs:
            ws.cell(row=r, column=1, value=label).border = thin_border
            ws.cell(row=r, column=2, value=val).border = thin_border
            ws.cell(row=r, column=1).alignment = Alignment(horizontal="right")
            ws.cell(row=r, column=2).alignment = Alignment(horizontal="center")
            r += 1

        # Anchos
        ws.column_dimensions['A'].width = 32
        ws.column_dimensions['B'].width = 16
        ws.column_dimensions['C'].width = 16
        ws.column_dimensions['D'].width = 26
        ws.column_dimensions['E'].width = 12
        ws.column_dimensions['F'].width = 14
        ws.column_dimensions['G'].width = 16

        thin = thin_border

        # ======= MATRIZ (RESUMEN) — al final de la hoja =======
        from openpyxl.utils import get_column_letter
        from decimal import Decimal

        r += 2
        ws.cell(row=r, column=1, value="Matriz (Resumen)").font = Font(size=13, bold=True, color="225577")
        r += 1

        # Empresas detectadas en el periodo
        empresas = sorted(company_map.keys(), key=str.upper)

        # Headers
        headers = ["Periodo", "Rango"] + empresas + ["TOTAL_EQ11"]
        for c, h in enumerate(headers, start=1):
            cell = ws.cell(row=r, column=c, value=h)
            cell.font = th_font; cell.fill = th_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin
        r += 1

        # Etiquetas de periodo y rango
        if descargar == 'mes':
            periodo_label = f"{year}-{month:02d}"
            # Rango mes: primer día..último día del mes
            from calendar import monthrange
            d1 = date(year, month, 1)
            d2 = date(year, month, monthrange(year, month)[1])
            rango_label = f"{d1.strftime('%d/%m/%Y')} – {d2.strftime('%d/%m/%Y')}"
        else:
            periodo_label = f"{year}"
            d1 = date(year, 1, 1)
            d2 = date(year, 12, 31)
            rango_label = f"{d1.strftime('%d/%m/%Y')} – {d2.strftime('%d/%m/%Y')}"

        # Importes por empresa + total eq11 del periodo (AGRÍCOLA: por embarque)
        from collections import defaultdict
        from decimal import Decimal, ROUND_HALF_UP

        Q01  = Decimal('0.01')
        P340 = Decimal('3.40')

        def _q2(x: Decimal) -> Decimal:
            if not isinstance(x, Decimal):
                x = Decimal(str(x))
            return x.quantize(Q01, rounding=ROUND_HALF_UP)

        def _round_half_up_to_int(x: Decimal) -> int:
            if not isinstance(x, Decimal):
                x = Decimal(str(x))
            return int(x.to_integral_value(rounding=ROUND_HALF_UP))

        

        # Estructuras (usar etiquetas normalizadas como claves)
        from collections import defaultdict
        from decimal import Decimal

        per_company_amt = defaultdict(lambda: Decimal('0'))
        per_company_eq  = defaultdict(lambda: Decimal('0'))
        ship_eq         = defaultdict(lambda: defaultdict(lambda: Decimal('0')))
        total_eq11      = Decimal('0')

        # OJO: aquí SÍ respeta empresa_filter (si viene una empresa específica)
        for comp_raw, s, it in _iter_company_items(embarques, empresa_filter):
            label = _canon_company_label(comp_raw)

            qty = Decimal(str(int(it.quantity or 0)))
            cf  = Decimal(str(getattr(it.presentation, "conversion_factor", 1.0)))
            prc = Decimal(str(getattr(it.presentation, "price", 0.0)))

            eq = qty * cf
            total_eq11 += eq

            per_company_eq[label]  += eq
            per_company_amt[label] += (qty * prc)
            ship_eq[label][s.id]   += eq

        # Si la lista empresas la usas para headers, reconstruyela desde lo realmente visto:
        empresas = sorted(per_company_eq.keys(), key=str.upper)
        # AGRÍCOLA DH & G: sustituir importe por sum( 3.40 * round_half_up(Eq11_emb) )
        for emp in empresas:
            if _is_agricola(emp):
                total_importe = Decimal('0')
                for _, eq_emb in ship_eq.get(emp, {}).items():
                    bill_units = _round_half_up_to_int(eq_emb)
                    total_importe += (P340 * Decimal(bill_units))
                per_company_amt[emp] = _q2(total_importe)

        # Escribir fila de la matriz
        ws.cell(row=r, column=1, value=periodo_label).border = thin
        ws.cell(row=r, column=2, value=rango_label).border  = thin
        ws.cell(row=r, column=1).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=r, column=2).alignment = Alignment(horizontal="center", vertical="center")

        cidx = 3
        for emp in empresas:
            val = float(_q2(per_company_amt.get(emp, Decimal('0'))))
            cell = ws.cell(row=r, column=cidx, value=val)
            cell.border = thin
            cell.alignment = Alignment(horizontal="right", vertical="center")
            cell.number_format = '$#,##0.00'
            cidx += 1

        cell = ws.cell(row=r, column=cidx, value=float(_q2(total_eq11)))
        cell.border = thin
        cell.alignment = Alignment(horizontal="right", vertical="center")
        cell.number_format = '#,##0.00'

        # Anchos cómodos
        ws.column_dimensions['A'].width = 12
        ws.column_dimensions['B'].width = 28
        for i in range(3, 3 + len(empresas) + 1):
            ws.column_dimensions[get_column_letter(i)].width = 18



        # Salida
        output = BytesIO(); wb.save(output); output.seek(0)
        filename = f"{base_filename}.xlsx"
        resp = HttpResponse(
            output,
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        resp['Content-Disposition'] = f'attachment; filename="{filename}"'
        return resp
    
    if descargar == "acumulados":
        if not request.user.has_perm("empaques.can_download_reports"):
            return HttpResponse("No tienes permiso para descargar reportes.", status=403)

        from collections import defaultdict, OrderedDict
        from openpyxl import Workbook
        from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
        from openpyxl.utils import get_column_letter
        from io import BytesIO
        from django.utils.text import slugify

        empresa = (request.GET.get("empresa") or "").strip()
        mode    = (request.GET.get("mode") or "esparrago").lower().strip()

        if not empresa:
            return HttpResponse("Falta empresa.", status=400)

        # ---- helper modo ----
        def item_match_mode(it):
            pres = getattr(it, "presentation", None)
            is_ar = bool(getattr(pres, "is_arandano", False)) if pres else False
            if mode == "all":
                return True
            if mode == "arandano":
                return is_ar
            return not is_ar  # esparrago

        # ---- Query: TODOS los embarques donde exista al menos un item de ese cliente ----
        embarques = (
            Shipment.objects
            .filter(items__cliente=empresa)
            .distinct()
            .order_by("date", "id")
            .prefetch_related("items", "items__presentation")
        )

        # Armar dataset por embarque -> {(pres_name, size): qty_sum}
        ship_rows = []
        pres_sizes_set = set()

        for s in embarques:
            items_emp = [it for it in s.items.all() if (it.cliente == empresa and item_match_mode(it))]
            if not items_emp:
                continue

            by_key = defaultdict(int)
            total_boxes = 0
            eq11_total = 0.0

            for it in items_emp:
                pres_name = (it.presentation.name or "").strip()
                size_name = (it.size or "").strip()
                qty = int(it.quantity or 0)

                by_key[(pres_name, size_name)] += qty
                pres_sizes_set.add((pres_name, size_name))

                total_boxes += qty
                cf = float(getattr(it.presentation, "conversion_factor", 1.0) or 1.0)
                eq11_total += (qty * cf)

            ship_rows.append({
                "ship": s,
                "by_key": dict(by_key),
                "total_boxes": total_boxes,
                "eq11_total": eq11_total,
            })

        if not ship_rows:
            return HttpResponse("Sin datos para esa empresa/modo.", status=404)

        # Orden de tamaños (ajústalo si quieres)
        SIZE_ORDER = ["Jumbo", "XLarge", "Large", "Standard", "Stándar", "Small", "Tips"]
        def size_sort_key(sz):
            try:
                return (0, SIZE_ORDER.index(sz))
            except Exception:
                return (1, sz.lower())

        # Orden de presentaciones y tamaños detectados
        pres_to_sizes = defaultdict(set)
        for pres_name, size_name in pres_sizes_set:
            pres_to_sizes[pres_name].add(size_name)

        pres_names = sorted(pres_to_sizes.keys(), key=lambda x: x.lower())
        pres_to_sizes_sorted = OrderedDict()
        for pn in pres_names:
            pres_to_sizes_sorted[pn] = sorted(list(pres_to_sizes[pn]), key=size_sort_key)

        start_col = 5
        col_ptr = start_col
        # ======================
        # Columnas de TOTALES (al final)
        # ======================
        tot_cols = [
            ("TOTAL CAJAS", 12),
            ("EQ 11 LBS", 12),
            ("PRECIO VTA", 14),        # suma de "Total Vta." (de cada tamaño)
            ("VENTA", 14),             # manual
            ("COMISION 10%", 14),      # =VENTA*0.1
            ("TOTAL NETO", 14),        # =VENTA-COMISION
            ("MATERIAL EMPAQUE", 16),  # manual
            ("JAPON/AUSTRALIA", 16),   # manual
            ("FLETE", 12),             # manual
            ("CUARTO FRIO", 14),       # manual
            ("RETORNO", 14),           # =TOTAL_NETO - MATERIAL - J/A - FLETE - CUARTO
            ("P&P", 12),               # =EQ11*6
            ("RETORNO POR CAJA", 18),  # =VENTA/EQ11
        ]


        # ======================
        # Excel
        # ======================
        wb = Workbook()
        ws = wb.active
        ws.title = "Acumulados"
        ws.sheet_view.showZeros = True

        th_font = Font(bold=True, color="FFFFFF")
        th_fill = PatternFill("solid", fgColor="225577")
        th_fill2 = PatternFill("solid", fgColor="6D5FA7")
        thin = Border(
            left=Side(style="thin", color="AAAAAA"),
            right=Side(style="thin", color="AAAAAA"),
            top=Side(style="thin", color="AAAAAA"),
            bottom=Side(style="thin", color="AAAAAA"),
        )
        center = Alignment(horizontal="center", vertical="center", wrap_text=True)
        right  = Alignment(horizontal="right", vertical="center", wrap_text=True)

        # Anchos base
        ws.column_dimensions["A"].width = 8
        ws.column_dimensions["B"].width = 14
        ws.column_dimensions["C"].width = 12
        ws.column_dimensions["D"].width = 12

        r_title = 1
        r_pres  = 2
        r_sz    = 3
        r_sub   = 4
        data_row_start = 5



        # Encabezados fijos (fila 3)
        fixed_headers = ["#", "Embarque", "Factura", "Fecha"]
        for col, h in enumerate(fixed_headers, start=1):
            cell = ws.cell(row=r_sub, column=col, value=h)
            cell.font = th_font
            cell.fill = th_fill
            cell.alignment = center
            cell.border = thin

        # Dinámicas desde E
        

        for pres_name, sizes in pres_to_sizes_sorted.items():
            pres_block_start = col_ptr

            for sz in sizes:
                sz_start = col_ptr
                sz_end = col_ptr + 2

                # ===== Tamaño (fila r_sz) =====
                ws.merge_cells(start_row=r_sz, start_column=sz_start, end_row=r_sz, end_column=sz_end)
                for cc in range(sz_start, sz_end + 1):
                    cell = ws.cell(row=r_sz, column=cc, value=None)
                    cell.border = thin
                    cell.fill = th_fill2
                    cell.font = th_font
                    cell.alignment = center
                ws.cell(row=r_sz, column=sz_start, value=str(sz).upper())

                # ===== Subheaders (fila r_sub) =====
                for i, sh in enumerate(["Cant.", "Vta.", "Total Vta."]):
                    cell = ws.cell(row=r_sub, column=sz_start + i, value=sh)
                    cell.font = th_font
                    cell.fill = th_fill
                    cell.alignment = center
                    cell.border = thin

                # anchos
                ws.column_dimensions[get_column_letter(sz_start)].width = 10
                ws.column_dimensions[get_column_letter(sz_start + 1)].width = 10
                ws.column_dimensions[get_column_letter(sz_start + 2)].width = 12

                col_ptr += 3

            pres_block_end = col_ptr - 1



            # ===== Presentación (fila r_pres) =====
            ws.merge_cells(start_row=r_pres, start_column=pres_block_start, end_row=r_pres, end_column=pres_block_end)
            for cc in range(pres_block_start, pres_block_end + 1):
                cell = ws.cell(row=r_pres, column=cc, value=None)
                cell.border = thin
                cell.fill = th_fill
                cell.font = th_font
                cell.alignment = center
            ws.cell(row=r_pres, column=pres_block_start, value=pres_name.upper())


        ws.freeze_panes = "E5"

        # ==== TOTALES (headers verticales) ====
        tot_start_col = col_ptr

        for i, (label, w) in enumerate(tot_cols):
            ccol = tot_start_col + i

            ws.merge_cells(start_row=r_pres, start_column=ccol, end_row=r_sub, end_column=ccol)
            cell = ws.cell(row=r_pres, column=ccol, value=label)
            cell.font = th_font
            cell.fill = th_fill
            cell.alignment = center
            cell.border = thin

            # bordes en filas mergeadas
            for rr in range(r_pres, r_sub + 1):
                cc = ws.cell(row=rr, column=ccol)
                cc.border = thin
                cc.fill = th_fill
                cc.font = th_font
                cc.alignment = center

            ws.column_dimensions[get_column_letter(ccol)].width = w

        # ==== Título (UNA SOLA VEZ) ====
        last_col = tot_start_col + len(tot_cols) - 1
        ws.merge_cells(start_row=r_title, start_column=1, end_row=r_title, end_column=last_col)
        c = ws.cell(row=r_title, column=1, value=f"{empresa} – Acumulados ({mode})")
        c.font = Font(size=16, bold=True, color="3C78D8")
        c.alignment = Alignment(horizontal="left", vertical="center")


        # ======================
        # Datos
        # ======================
        row = data_row_start
        for idx, pack in enumerate(ship_rows, start=1):
            s = pack["ship"]
            by_key = pack["by_key"]

            ws.cell(row=row, column=1, value=idx).border = thin
            ws.cell(row=row, column=1).alignment = center

            ws.cell(row=row, column=2, value=str(getattr(s, "tracking_number", "") or "")).border = thin
            ws.cell(row=row, column=2).alignment = center

            ws.cell(row=row, column=3, value=str(_client_invoice_for(s, empresa) or "")).border = thin
            ws.cell(row=row, column=3).alignment = center

            c_fecha = ws.cell(row=row, column=4, value=s.date)   # guarda como fecha real
            c_fecha.border = thin
            c_fecha.alignment = center
            c_fecha.number_format = "dd-mm-yy"

            start_col = 5
            col_ptr = start_col
            row_total_vta_cells = []

            for pres_name, sizes in pres_to_sizes_sorted.items():
                for sz in sizes:
                    sz_start = col_ptr  # Cant
                    # sz_start+1 => Vta
                    # sz_start+2 => Total Vta

                    qty = int(by_key.get((pres_name, sz), 0) or 0)

                    # Cant.
                    c_cant = ws.cell(row=row, column=sz_start, value=qty)
                    c_cant.border = thin
                    c_cant.alignment = right
                    c_cant.number_format = "#,##0"

                    # Vta. (manual)
                    c_vta = ws.cell(row=row, column=sz_start + 1, value=None)
                    c_vta.border = thin
                    c_vta.alignment = right
                    c_vta.number_format = "#,##0.00"

                    # Total Vta. = IF(Vta="", "", Cant*Vta)
                    cant_ref = c_cant.coordinate
                    vta_ref  = c_vta.coordinate
                    c_tot = ws.cell(
                        row=row,
                        column=sz_start + 2,
                        value=f'=IF(OR({vta_ref}="",{cant_ref}=0),"",{cant_ref}*{vta_ref})'
                    )
                    c_tot.border = thin
                    c_tot.alignment = right
                    c_tot.number_format = "#,##0.00"

                    row_total_vta_cells.append(c_tot.coordinate)

                    col_ptr += 3  # avanzar al siguiente tamaño

                # (NO muevas col_ptr aquí otra vez; ya avanzó por tamaños)
                # pres_block_end = col_ptr - 1  # esto era solo para headers si los haces aquí

            # ======================
            # Totales por fila (al final)
            # ======================
            c_total_cajas = tot_start_col
            c_eq11        = tot_start_col + 1
            c_precio_vta  = tot_start_col + 2
            c_venta       = tot_start_col + 3
            c_comision    = tot_start_col + 4
            c_total_neto  = tot_start_col + 5
            c_mat         = tot_start_col + 6
            c_japon       = tot_start_col + 7
            c_flete       = tot_start_col + 8
            c_cuarto      = tot_start_col + 9
            c_retorno     = tot_start_col + 10
            c_pp          = tot_start_col + 11
            c_ret_x_caja  = tot_start_col + 12

            # TOTAL CAJAS (valor fijo)
            cell = ws.cell(row=row, column=c_total_cajas, value=int(pack.get("total_boxes", 0)))
            cell.border = thin; cell.alignment = right; cell.number_format = "#,##0"

            # EQ11 (valor fijo)
            cell = ws.cell(row=row, column=c_eq11, value=float(pack.get("eq11_total", 0.0)))
            cell.border = thin; cell.alignment = right; cell.number_format = "#,##0.00"

            # PRECIO VTA = suma de todos los "Total Vta." de los tamaños
            if row_total_vta_cells:
                formula_precio_vta = "=SUM(" + ",".join(row_total_vta_cells) + ")"
            else:
                formula_precio_vta = "=0"
            cell = ws.cell(row=row, column=c_precio_vta, value=formula_precio_vta)
            cell.border = thin; cell.alignment = right; cell.number_format = "#,##0.00"

            # VENTA (manual)
            cell_venta = ws.cell(row=row, column=c_venta, value=0)
            cell_venta.border = thin
            cell_venta.alignment = right
            cell_venta.number_format = "0.00"

            venta_ref = cell_venta.coordinate

            # COMISION 10% = VENTA*0.10 (si vacío -> vacío)
            cell = ws.cell(row=row, column=c_comision, value=f"={venta_ref}*0.10")
            cell.border = thin; cell.alignment = right; cell.number_format = "#,##0.00"

            com_ref = cell.coordinate

            # TOTAL NETO = VENTA - COMISION
            cell = ws.cell(row=row, column=c_total_neto, value=f"={venta_ref}-{com_ref}")
            cell.border = thin; cell.alignment = right; cell.number_format = "#,##0.00"

            neto_ref = cell.coordinate

            # MATERIAL EMPAQUE (manual)
            cell_mat = ws.cell(row=row, column=c_mat, value=None)
            cell_mat.border = thin; cell_mat.alignment = right; cell_mat.number_format = "#,##0.00"

            # JAPON/AUSTRALIA (manual)
            cell_jp = ws.cell(row=row, column=c_japon, value=None)
            cell_jp.border = thin; cell_jp.alignment = right; cell_jp.number_format = "#,##0.00"

            # FLETE (manual)
            cell_fl = ws.cell(row=row, column=c_flete, value=None)
            cell_fl.border = thin; cell_fl.alignment = right; cell_fl.number_format = "#,##0.00"

            # CUARTO FRIO (manual)
            cell_cf = ws.cell(row=row, column=c_cuarto, value=None)
            cell_cf.border = thin; cell_cf.alignment = right; cell_cf.number_format = "#,##0.00"

            mat_ref = cell_mat.coordinate
            jp_ref  = cell_jp.coordinate
            fl_ref  = cell_fl.coordinate
            cf_ref  = cell_cf.coordinate

            # RETORNO = TOTAL NETO - material - japon - flete - cuarto (si VENTA vacío -> vacío)
            cell = ws.cell(
                row=row,
                column=c_retorno,
                value=f'=IF({venta_ref}="","",{neto_ref}-IF({mat_ref}="",0,{mat_ref})-IF({jp_ref}="",0,{jp_ref})-IF({fl_ref}="",0,{fl_ref})-IF({cf_ref}="",0,{cf_ref}))'
            )
            cell.border = thin; cell.alignment = right; cell.number_format = "#,##0.00"

            # P&P = EQ11 * 6
            eq_ref = ws.cell(row=row, column=c_eq11).coordinate
            cell = ws.cell(row=row, column=c_pp, value=f"={eq_ref}*6")
            cell.border = thin; cell.alignment = right; cell.number_format = "#,##0.00"

            # RETORNO POR CAJA = VENTA / EQ11 (si VENTA vacío o EQ11=0 -> vacío)
            cell = ws.cell(
                row=row,
                column=c_ret_x_caja,
                value=f'=IF({eq_ref}=0,"",{venta_ref}/{eq_ref})'
            )
            cell.border = thin; cell.alignment = right; cell.number_format = "#,##0.00"

            row += 1

        out = BytesIO()
        wb.save(out)
        out.seek(0)

        fname = f"acumulados_{slugify(empresa)}_{mode}.xlsx"
        resp = HttpResponse(out.getvalue(), content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        resp["Content-Disposition"] = f'attachment; filename="{fname}"'
        return resp



    # ================================
    # Render normal (sin descargas)
    # ================================
    return render(request, 'empaques/shipment_list.html', {
        'shipments': shipments,
        'today': date.today(),
        'can_download': can_download,
        'mode': mode,
    })




from datetime import date
from django.utils.text import slugify
from io import BytesIO
import os
from django.conf import settings 
from django.http import HttpResponse
@login_required

def daily_report(request, shipment_id=None):
    mode = (request.GET.get("mode") or "").lower().strip()

    # Si vienen a ver un embarque específico, por defecto muestra TODO
    if request.GET.get("shipment_id") or request.GET.get("tracking"):
        if mode not in ("all", "arandano", "esparrago"):
            mode = "all"
    else:
        # Para vista por fecha puedes dejar tu default (si quieres)
        if mode not in ("all", "arandano", "esparrago"):
            mode = "esparrago"   # o "all" si prefieres
    ship_id  = request.GET.get('shipment_id') or shipment_id
    tracking = request.GET.get('tracking')
    if not (request.user.has_perm('empaques.view_shipment') or request.user.has_perm('empaques.export_reports')):
        return HttpResponseForbidden("No tienes permiso para ver reportes.")  # <-- usa HttpResponseForbidden

    fmt = request.GET.get('format')
    if fmt and not request.user.has_perm('empaques.export_reports'):
        return HttpResponseForbidden("No tienes permiso para exportar reportes.") 
    from io import BytesIO
    import os
    from datetime import date
    from django.conf import settings
    from django.utils.text import slugify
    from django.http import HttpResponse
    from openpyxl import Workbook
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
    ORDER_FIELD_BY_SLUG = {
        # nombres cortos
        'la-cima-produce':                 'order_lacima',
        'rc-organics':                     'order_rc',
        'gh-farms':                     'order_gh',
        'gourmet-baja-farms':              'order_gourmet',
        'gbf-farms':                       'order_gbf',

        # variantes largas (razón social completa)
        'la-cima-produce-s-p-r-de-r-l':                'order_lacima',
        'rc-organics-s-de-r-l-de-c-v':                 'order_rc',
        'empaque-n-1-s-de-r-l-de-c-v':                 'order_gh',
        'gourmet-baja-farms-s-de-r-l-de-c-v':          'order_gourmet',
        'gbf-farms-s-de-r-l-de-c-v':                   'order_gbf',
    }

    def get_client_order_number(embarque, cliente):
        """Devuelve el número de orden específico del cliente si existe."""
        cname = (cliente or "").lower()
        if "cima" in cname:
            return getattr(embarque, "order_lacima", None)
        if "rc" in cname:
            return getattr(embarque, "order_rc", None)
        if "gourmet" in cname:
            return getattr(embarque, "order_gourmet", None)
        if "gbf" in cname:
            return getattr(embarque, "order_gbf", None)
        if "gh" in cname:
            return getattr(embarque, "order_gh", None)
        return None
    def fecha_es(d):
        """Devuelve la fecha en español: LUNES 31 DE AGOSTO DEL 2025 (en mayúsculas)."""
        if not d: # 
            return ""
    # Opción A: Babel (recomendado) 
        try:
            from babel.dates import format_date
            txt = format_date(d, format="EEEE d 'DE' MMMM 'DEL' y", locale='es_MX')
            return txt.upper()
        except Exception:
            # Opción B: fallback manual si Babel no está disponible
            dias = ["LUNES","MARTES","MIÉRCOLES","JUEVES","VIERNES","SÁBADO","DOMINGO"]
            meses = ["ENERO","FEBRERO","MARZO","ABRIL","MAYO","JUNIO","JULIO","AGOSTO","SEPTIEMBRE","OCTUBRE","NOVIEMBRE","DICIEMBRE"]
            return f"{dias[d.weekday()]} {d.day:02d} DE {meses[d.month-1]} DEL {d.year}"
    

 


    # ---- Fecha a reportar ----
    qdate = request.GET.get('date')
    try:
        report_date = date.fromisoformat(qdate) if qdate else date.today()
    except ValueError:
        report_date = date.today()

    if ship_id:
        try:
            sid = int(ship_id)
            qs = (
                Shipment.objects
                .filter(id=sid)
                .prefetch_related('items', 'items__presentation')
            )
        except ValueError:
            qs = Shipment.objects.none()
    elif tracking:
        qs = (
            Shipment.objects
            .filter(tracking_number=tracking)
            .prefetch_related('items', 'items__presentation')
        )
    else:
        qs = (
            Shipment.objects
            .filter(date=report_date)
            .order_by('-id')
            .prefetch_related('items', 'items__presentation')
        )

    # Si vino selección específica, ajusta report_date para mostrarlo bonito
    if (ship_id or tracking) and qs.exists():
        report_date = qs.first().date
     # Si me pasaron shipment_id o tracking, fuerzo a 1 solo embarque
    if shipment_id or tracking:
        base_qs = Shipment.objects.all().prefetch_related('items', 'items__presentation')
        if shipment_id:
            qs = base_qs.filter(id=shipment_id)
        else:
            qs = base_qs.filter(tracking_number=tracking).order_by('-id')[:1]
        # ajusta la fecha para que los títulos/encabezados muestren el día real del embarque
        if qs:
            report_date = qs[0].date
    

    # Totales del día (para el general) - precomputar total_boxes = sum(item.quantity)
    mode = (request.GET.get("mode") or "esparrago").lower()
    if mode not in ("esparrago", "arandano", "all"):
        mode = "esparrago"
    def item_match_mode(it):
            is_ar = bool(getattr(it.presentation, "is_arandano", False))
            if mode == "all":
                return True
            if mode == "arandano":
                return is_ar
            # default esparrago
            return not is_ar
    
    total_boxes = sum(
        int(item.quantity or 0)
        for s in qs for item in s.items.all()
        if item_match_mode(item)
    )

    total_eq_11lbs = sum(
        (int(item.quantity or 0)) * float(item.presentation.conversion_factor)
        for s in qs for item in s.items.all()
        if item_match_mode(item)
    )

    total_amount = sum(
        (int(item.quantity or 0)) * float(item.presentation.price)
        for s in qs for item in s.items.all()
        if item_match_mode(item)
    )

    # ---------------- Helpers ----------------
    def _str(v):
        if v is None:
            return ""
        if isinstance(v, bool):
            return "Sí" if v else "No" 
        return str(v)

    def write_shipment_info(ws, start_row, start_col, embarque, include_peco=False, cliente=None):
        """Escribe bloque con datos del embarque. Devuelve el último row usado."""
        label_font = Font(name='Calibri', size=18, bold=True, color="666666")
        value_font = Font(name='Calibri', size=16)
        seals = ", ".join([s for s in [embarque.seal_1, embarque.seal_2, embarque.seal_3, embarque.seal_4] if s])
        factura = _client_invoice_for(embarque, cliente) if cliente else embarque.invoice_number
        info = [
            ("Núm. Orden",     _str(embarque.tracking_number)),
            ("FECHA", fecha_es(getattr(embarque, "date", None))),
            ("Transportista",  _str(embarque.carrier)),
            ("Placas Tractor", _str(embarque.tractor_plates)),
            ("Placas Caja",    _str(embarque.box_plates)),
            ("Operador",       _str(embarque.driver)),
            ("Hora Salida",    _str(embarque.departure_time)),
            ("Caja",           _str(embarque.box)),
            ("Cond. de Caja",  _str(embarque.box_conditions)),
            ("Caja sin Olores",_str(embarque.box_free_of_odors)),
            ("Ryan",           _str(embarque.ryan)),
            ("Sellos",         seals),
            ("Chismógrafo",    _str(embarque.chismografo)),
            ("Firma Entrega",  _str(embarque.delivery_signature)),
            ("Firma Operador", _str(embarque.driver_signature)),
            ("Factura",        _str(factura)),
            ("Dirección",      "H. GALEANA N. 85 LOC A-B, C. ZARAGOZA"),
            ("Y R. ZAPATA COL. CENTRO, 23600", ""),
        ]
         # Insertar Tarimas PECO SOLO si include_peco=True 
        if include_peco:
            info.append(("Tarimas PECO", _str(getattr(embarque, "tarimas_peco", None))))


         # Escribir en hoja
        r = start_row
        for label, value in info:
            ws.cell(row=r, column=start_col,     value=label + ":").font = label_font
            ws.cell(row=r, column=start_col + 1, value=value).font     = value_font
            r += 1

        return r - 1

    def score_shipment(s):
        """Para el general: prioriza más ítems, más campos llenos, más reciente."""
        items_count = len(s.items.all())
        header_values = [
            s.box_conditions, s.box_free_of_odors, s.ryan,
            s.seal_1, s.seal_2, s.seal_3, s.seal_4,
            s.chismografo, s.delivery_signature, s.driver_signature, s.invoice_number
        ]
        filled_count = sum(1 for v in header_values if v not in (None, "", False))
        return (items_count, filled_count, s.id)
    

    def tarima_temp_text(items_list, tarima):
        """Busca la primera temperatura no vacía en esa tarima y devuelve texto pretty."""
        for it in items_list:
            if it.tarima == tarima and it.temperatura not in (None, ""):
                try:
                    return f"{float(it.temperatura):.1f} °F"
                except Exception:
                    return str(it.temperatura)
        return ""
    

    def pintar_bloque_tarima(ws_, top_row, left_col, temp_col, items_, temp_text):
        
        from openpyxl.styles import Alignment, Border, Side, Font

        thin  = Side(style='thin',   color='999999')
        thick = Side(style='medium', color='000000')
        thick_all = Border(top=thick, bottom=thick, left=thick, right=thick)

        # Marco 2x4 (bordes internos finos, exteriores gruesos)
        for rr in (top_row, top_row + 1):
            for cc in range(left_col, left_col + 4):
                cell = ws_.cell(row=rr, column=cc, value="")
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                top_side    = thick if rr == top_row else thin
                bottom_side = thick if rr == (top_row + 1) else thin
                left_side   = thick if cc == left_col else thin
                right_side  = thick if cc == (left_col + 3) else thin
                cell.border = Border(top=top_side, bottom=bottom_side, left=left_side, right=right_side)

        # Celda única de temperatura (fusionada verticalmente)
        ws_.merge_cells(start_row=top_row, start_column=temp_col, end_row=top_row + 1, end_column=temp_col)
        for rr in (top_row, top_row + 1):
            c = ws_.cell(row=rr, column=temp_col, value=(temp_text or "") if rr == top_row else None)
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = thick_all

        # Hasta 4 ítems (slots: (fila, col_label, col_qty))
        slots = [
            (top_row,     left_col,     left_col + 1),
            (top_row,     left_col + 2, left_col + 3),
            (top_row + 1, left_col,     left_col + 1),
            (top_row + 1, left_col + 2, left_col + 3),
        ]

        # Un poco más alto para que quepan 2 líneas
        ws_.row_dimensions[top_row].height     = 32
        ws_.row_dimensions[top_row + 1].height = 32

        for it, (r, c_label, c_qty) in zip(items_[:4], slots):
            # Texto con salto de línea: Tipo + Tamaño
            label_text = f"{_str(it.presentation.name)}\n{_str(it.size)}"
            lbl = ws_.cell(row=r, column=c_label, value=label_text)
            lbl.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            qty = ws_.cell(row=r, column=c_qty, value=it.quantity)
            qty.alignment = Alignment(horizontal="center", vertical="center")
            qty.font = Font(bold=True)

    def write_datos(ws_, start_row, embarque, order_override=None):
        from openpyxl.styles import Font, Alignment
        lf = Font(name='Calibri', size=12, bold=True, color="000000")
        vf = Font(name='Calibri', size=13)

        r = start_row
        if not embarque:
            return r - 1

        # 1) elegir el número de orden a mostrar (cliente > general)
        #    usamos "no vacío" (None o "" cae al general)
        if order_override is not None and str(order_override).strip() != "":
            orden_val = str(order_override).strip()
        else:
            orden_val = _str(embarque.tracking_number)

        # 2) texto de fecha en español (usa tu helper si existe)
        try:
            fecha_txt = fecha_es(getattr(embarque, "date", None))
        except NameError:
            fecha_txt = embarque.date.strftime("%A %d DE %B DEL %Y").upper() if getattr(embarque, "date", None) else ""

        seals = ", ".join([s for s in [embarque.seal_1, embarque.seal_2, embarque.seal_3, embarque.seal_4] if s])

        info = [
            ("NUM. DE ORDEN", orden_val),
            ("FECHA",         fecha_txt),
            ("TRANSPORTISTA", _str(embarque.carrier)),
            ("PLACAS TRACTOR", _str(embarque.tractor_plates)),
            ("PLACAS CAJA",    _str(embarque.box_plates)),
            ("OPERADOR",       _str(embarque.driver)),
            ("HORA DE SALIDA", _str(embarque.departure_time)),
            ("CAJA",           _str(embarque.box)),
            ("CONDICIONES DE LA CAJA", _str(embarque.box_conditions)),
            ("CAJA LIBRE DE OLORES",   _str(embarque.box_free_of_odors)),
            ("RYAN",           _str(embarque.ryan)),
            ("SELLOS",         seals),
            ("CHISMÓGRAFO",    _str(embarque.chismografo)),
            ("FIRMA DEL QUE ENTREGA", _str(embarque.delivery_signature)),
            ("FIRMA DEL OPERADOR",    _str(embarque.driver_signature)),
            ("DEBERÁ MANTENERSE UNA TEMPERATURA CONTINUA DE 35°F", ""),
            ("T. PECO",        _str(getattr(embarque, "tarimas_peco", None))),
            ("DIRECCIÓN",      "H. GALEANA N. 85 LOC A-B, C. ZARAGOZA"),
            ("Y R. ZAPATA COL. CENTRO, 23600", ""),
            ("TELÉFONO",       "01 (613) 132-19-08"),
            ("CEL",            "613 111-71-87, 613 122-01-05"),
        ]

        for label, value in info:
            lbl_up = (label or "").upper()

            # Dirección: valor en B..C (fusionado) y etiqueta en A
            if lbl_up.startswith("DIRECCIÓN"):
                ws_.cell(row=r, column=1, value=f"{label}:").font = lf  # A
                ws_.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
                vcell = ws_.cell(row=r, column=2, value=value)         # B (superior-izq del merge)
                vcell.font = vf
                vcell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                r += 1
                continue

            # 2ª línea de dirección sin etiqueta, solo valor en B..C
            if lbl_up.startswith("Y R. ZAPATA"):
                ws_.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
                vcell = ws_.cell(row=r, column=2, value=value)
                vcell.font = vf
                vcell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                r += 1
                continue

            # Resto normal: etiqueta en A, valor en C
            ws_.cell(row=r, column=1, value=label + ":").font = lf  # A
            ws_.cell(row=r, column=3, value=value).font = vf        # C
            r += 1

        return r - 1


    # =================== EXCEL GENERAL (diseño) ===================
    if request.GET.get('format') == 'xlsx':
        wb = Workbook()
        ws = wb.active
        ws.title = "Reporte General"

        header_font = Font(name='Calibri', size=16, bold=True, color="3C78D8")
        table_header_font = Font(name='Calibri', size=14, bold=True, color="FFFFFF")
        th_fill = PatternFill("solid", fgColor="225577")
        border = Border(
            left=Side(style='thin', color='AAAAAA'),
            right=Side(style='thin', color='AAAAAA'),
            top=Side(style='thin', color='AAAAAA'),
            bottom=Side(style='thin', color='AAAAAA'),
        )

        row = 1
        ws.cell(row=row, column=1, value=f"Reporte General – {report_date.strftime('%d/%m/%Y')}")
        ws.cell(row=row, column=1).font = header_font
        row += 2

        # Elegir embarque representativo
        ships = list(qs)
        if ships:
            rep = max(ships, key=score_shipment)
            last = write_shipment_info(ws, start_row=row, start_col=1, embarque=rep)
            row = last + 2
            
        # Encabezados tabla
        headers = [
            "N# EMBARQUE", "N# FACTURA", "PRESENTACIÓN", "TAMAÑO",
            "CANTIDAD", "EQUIV. 11 LBS", "IMPORTE ($)", "CLIENTE"
        ]
        for col, val in enumerate(headers, start=1):
            cell = ws.cell(row=row, column=col, value=val)
            cell.font = table_header_font
            cell.fill = th_fill
            cell.alignment = Alignment(horizontal="center")
            cell.border = border
        row += 1
         

        # Filas
        for s in qs:
            for item in s.items.all():
                if not item_match_mode(item):
                    continue
                eq = item.quantity * float(item.presentation.conversion_factor)
                amt = item.quantity * float(item.presentation.price)
                ws.cell(row=row, column=1, value=_str(s.tracking_number))
                ws.cell(row=row, column=2, value=_str(_client_invoice_for(s, item.cliente)))
                ws.cell(row=row, column=3, value=_str(item.presentation.name))
                ws.cell(row=row, column=4, value=_str(item.size))
                ws.cell(row=row, column=5, value=item.quantity)
                ws.cell(row=row, column=6, value=round(eq, 2))
                ws.cell(row=row, column=7, value=round(amt, 2))
                ws.cell(row=row, column=8, value=_str(item.cliente))
                for c in range(1, 9):
                    ws.cell(row=row, column=c).alignment = Alignment(horizontal="center")
                    ws.cell(row=row, column=c).border = border
                row += 1
                

        # Totales
        ws.merge_cells(start_row=row+1, start_column=1, end_row=row+1, end_column=4)
        ws.cell(row=row+1, column=1, value="TOTALES:").alignment = Alignment(horizontal="right")
        ws.cell(row=row+1, column=1).font = Font(bold=True, color="225577")
        ws.cell(row=row+1, column=5, value=total_boxes)
        ws.cell(row=row+1, column=6, value=round(total_eq_11lbs, 2))
        ws.cell(row=row+1, column=7, value=round(total_amount, 2))
        for c in range(1, 9):
            ws.cell(row=row+1, column=c).font = Font(bold=True)
            ws.cell(row=row+1, column=c).fill = PatternFill("solid", fgColor="BBDDFF")
            ws.cell(row=row+1, column=c).alignment = Alignment(horizontal="center")

        # Anchos
        ws.column_dimensions['C'].width = 25
        ws.column_dimensions['H'].width = 20
        output = BytesIO()
        wb.save(output)
        output.seek(0)
        filename = f"reporte_{report_date}.xlsx"
        response = HttpResponse(
            output,
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        response['Content-Disposition'] = f'attachment; filename="{filename}"'
        return response
         
    fmt = (request.GET.get('format') or "").strip().lower()
    if fmt.startswith('xlsx_'):
        cliente_slug = fmt[5:]
        cliente = next((c for c in clientes if slugify(c) == cliente_slug), None)
        if not cliente:
            return HttpResponse("Cliente no válido para este reporte.", status=400)

        wb = Workbook()
        ws = wb.active
        ws.title = slugify(cliente)[:31] or "Cliente"

        # --- Anchos A..R (exactos) ---
        widths = {
            'A': 11.43, 'B': 8.57,  'C': 8.57,  'D':10.29, 'E': 7.14,
            'F': 5.43,  'G': 6.14,  'H': 5.57,  'I': 6.86, 'J': 2.86,
            'K': 5.86,  'L': 5.71,  'M': 5.43,  'N': 6.29, 'O': 6.86,
            'P': 3.57,  'Q': 5.00,  'R': 1.71,
        }
        for col, w in widths.items():
            ws.column_dimensions[col].width = w

        # --- Alturas (todas 18.75) ---
        for r in range(1, 80):
            ws.row_dimensions[r].height = 18.75

        # --- Logo en A1 (escalado) ---
        _logo_override = {
            "PRODUCTORA EL GARAL": "garal.jpg",
            # Empaque N.1: comparte el logo de RC Organics / GH Farms
            "AGRICOLA ANGEL DEL NORTE": "gh-farms.png",
        }
        _logo_file = _logo_override.get(cliente, f'{slugify(cliente)}.png')
        logo_path = os.path.join(settings.BASE_DIR, 'static', 'logos', _logo_file)
        if os.path.exists(logo_path):
            img = XLImage(logo_path)
            target_h = 140
            scale = target_h / img.height
            img.width  = int(img.width * scale)
            img.height = int(img.height * scale)
            ws.add_image(img, "A1")

        # --- Título y subtítulo en I1/I2 ---
        title_font = Font(name="Calibri", size=12, bold=True)
        subtitle_font = Font(name="Calibri", size=11, bold=True)
        display_name = LEGAL_CLIENT_NAME.get(cliente, cliente)

        c1 = ws.cell(row=1, column=9, value=display_name)  # I1
        c1.font = title_font
        c1.alignment = Alignment(horizontal="left", vertical="center")
        c2 = ws.cell(row=2, column=9, value="ESPÁRRAGO MANIFIESTO DE EMBARQUE")  # I2
        c2.font = subtitle_font
        c2.alignment = Alignment(horizontal="left", vertical="center")

        # === Selección del embarque del CLIENTE (solo UNO) ===
        shipments_cliente = [s for s in qs if s.items.filter(cliente=cliente).exists()]

        ship_id  = request.GET.get('shipment_id')
        tracking = request.GET.get('tracking')

        rep_cli = None
        # 1) Prioriza ?shipment_id= (si viene numérico)
        if ship_id:
            try:
                sid = int(ship_id)
            except (TypeError, ValueError):
                sid = None
            if sid is not None:
                rep_cli = next((s for s in shipments_cliente if s.id == sid), None)

        # 2) Si no hubo match por id y viene ?tracking=, intenta por tracking_number
        if rep_cli is None and tracking:
            rep_cli = next((s for s in shipments_cliente if _str(s.tracking_number) == tracking), None)

        # 3) Fallback: si no se especificó nada, usa el primero de ese cliente en la fecha
        if rep_cli is None and shipments_cliente:
            rep_cli = shipments_cliente[0]


        # --- Cabecera "EMBARQUE:" (P2:Q2 etiqueta, R2 valor) con NÚMERO POR CLIENTE ---
        label_font = Font(name="Calibri", size=10, bold=True)
        num_font   = Font(name="Calibri", size=18, bold=True, color="FF0000")
        ws.merge_cells(start_row=2, start_column=16, end_row=2, end_column=17)  # P2:Q2
        ws.cell(row=2, column=16, value="EMBARQUE:").font = label_font

        numero_final = ""
        if rep_cli:
            num_cli = get_client_order_number(rep_cli, cliente)  # puede ser None/""
            numero_final = num_cli or _str(rep_cli.tracking_number)
        ws.cell(row=2, column=18, value=numero_final).font = num_font  # R2

        numero_final = ""
        if rep_cli:
            num_cli = get_client_order_number(rep_cli, cliente)  # puede ser None/""
            numero_final = num_cli or _str(rep_cli.tracking_number)
        ws.cell(row=2, column=18, value=numero_final).font = num_font  # R2

        # --- Datos del embarque (izquierda), SOLO UNA VEZ ---
        datos_start_row = 7
        rptr = datos_start_row
        if rep_cli:
            orden_cliente = get_client_order_number(rep_cli, cliente)
            rptr = write_datos(ws, rptr, rep_cli, order_override=orden_cliente) + 2

        # --- GRID de tarimas ---
        grid_start_row = 5
        number_font = Font(name='Calibri', size=8, bold=True, color="444444")
        thick = Side(style='medium', color='000000')
        thick_all = Border(top=thick, bottom=thick, left=thick, right=thick)

        # Ítems SOLO del embarque rep_cli
        items_cliente = list(rep_cli.items.filter(cliente=cliente).select_related("presentation")) if rep_cli else []
        items_cliente = [it for it in items_cliente if item_match_mode(it)]

        def temp_txt(tarima_n):
            for it in items_cliente:
                if it.tarima == tarima_n and it.temperatura not in (None, ""):
                    try:
                        return f"{float(it.temperatura):.1f}°F"
                    except Exception:
                        return str(it.temperatura)
            return ""

        # Ajustes de columnas “recorridos 1 a la izquierda”
        ws.column_dimensions['T'].width = 9.57
        ws.column_dimensions['B'].width = 14.86
        ws.column_dimensions['G'].width = 5.86
        ws.column_dimensions['F'].width = 8.86
        ws.column_dimensions['K'].width = 9.57
        ws.column_dimensions['A'].width = 16
        ws.column_dimensions['Q'].width = 9.57
        ws.column_dimensions['J'].width = 22
        ws.column_dimensions['H'].width = 22
        ws.column_dimensions['M'].width = 22
        ws.column_dimensions['I'].width = 10.29
        ws.column_dimensions['P'].width = 10.29
        ws.column_dimensions['L'].width = 9.57
        ws.column_dimensions['N'].width = 10.29
        ws.column_dimensions['R'].width = 5.86
        ws.column_dimensions['S'].width = 5.71
        ws.column_dimensions['O'].width = 22
        for rr in range(5, 57):
            ws.row_dimensions[rr].height = 32.25

        for i in range(13):
            top = grid_start_row + i * 2
            t_impar = 1 + 2*i
            t_par   = 2 + 2*i

            num_left_col  = 7   # G
            block_left    = 8   # H..K
            temp_left_l   = 12  # L..M
            block_right   = 13  # N..Q
            temp_right_l  = 17  # R..S
            num_right_col = 18  # T

            # número izquierdo
            for rr in (top, top + 1):
                c = ws.cell(row=rr, column=num_left_col)
                c.font = number_font
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.border = thick_all
            ws.merge_cells(start_row=top, start_column=num_left_col, end_row=top + 1, end_column=num_left_col)
            ws.cell(row=top, column=num_left_col, value=str(t_impar))

            # bloque izquierdo + temp
            items_impar = [it for it in items_cliente if it.tarima == t_impar][:4]
            pintar_bloque_tarima(ws, top, block_left, temp_left_l, items_impar, temp_txt(t_impar))

            # bloque derecho + temp
            items_par   = [it for it in items_cliente if it.tarima == t_par][:4]
            pintar_bloque_tarima(ws, top, block_right, temp_right_l, items_par, temp_txt(t_par))

            # número derecho
            for rr in (top, top + 1):
                c = ws.cell(row=rr, column=num_right_col)
                c.font = number_font
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.border = thick_all
            ws.merge_cells(start_row=top, start_column=num_right_col, end_row=top + 1, end_column=num_right_col)
            ws.cell(row=top, column=num_right_col, value=str(t_par))

        # ===== Resumen inferior =====
        from collections import defaultdict
        th_font = Font(name='Calibri', size=16, bold=True, color="FFFFFF")
        th_fill = PatternFill("solid", fgColor="225577")
        thin_border = Border(
            left=Side(style='thin', color='AAAAAA'),
            right=Side(style='thin', color='AAAAAA'),
            top=Side(style='thin', color='AAAAAA'),
            bottom=Side(style='thin', color='AAAAAA'),
        )
        body_font = Font(name='Calibri', size=14)

        grid_last_row = grid_start_row + 13*2 - 1
        data_block_last_row = (rptr - 1) if rep_cli else (datos_start_row - 1)
        summary_top = max(grid_last_row, data_block_last_row) + 2

        # Agregar/agrup ar solo items del rep_cli:
        presentaciones_info = defaultdict(lambda: {'cajas': 0, 'eq11': 0.0})
        total_cajas = 0
        total_eq11  = 0.0

        for it in items_cliente:
            k = (it.presentation.name, it.size)
            presentaciones_info[k]['cajas'] += it.quantity
            eq = it.quantity * float(it.presentation.conversion_factor)
            presentaciones_info[k]['eq11']  += eq
            total_cajas += it.quantity
            total_eq11  += eq

        def merge_pair(row, c1, c2, value=None, *, font=None, fill=None, border=None):
            for cc in range(c1, c2 + 1):
                cell = ws.cell(row=row, column=cc)
                if font:  cell.font = font
                if fill:  cell.fill = fill
                if border: cell.border = border
                cell.alignment = Alignment(horizontal="center", vertical="center")
            ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
            if value is not None:
                ws.cell(row=row, column=c1, value=value)

        # Encabezados (2 col por campo)
        header_pairs = [(1,2), (3,4), (5,6), (7,8)]
        headers = ["Presentación", "Tamaño", "Cantidad", "Equiv. 11 lbs"]
        for (c1, c2), txt in zip(header_pairs, headers):
            merge_pair(summary_top, c1, c2, txt, font=th_font, fill=th_fill, border=thin_border)

        # Filas
        r = summary_top + 1
        if presentaciones_info:
            for (pres, size), info in sorted(presentaciones_info.items(),
                                     key=lambda kv: (kv[0][0].lower(), str(kv[0][1]).lower())):
                merge_pair(r, 1, 2, pres,               font=body_font, border=thin_border)
                merge_pair(r, 3, 4, size,               font=body_font, border=thin_border)
                merge_pair(r, 5, 6, info['cajas'],      font=body_font, border=thin_border)
                merge_pair(r, 7, 8, round(info['eq11'],2), font=body_font, border=thin_border)
                r += 1
        else:
            merge_pair(r, 1, 8, "(Sin datos)", font=body_font, border=thin_border)
            r += 1

        # Totales
        r += 1
        tot_fill = PatternFill("solid", fgColor="BBDDFF")
        bold = Font(bold=True)
        tot_label_font = Font(name='Calibri', size=16, bold=True)  # etiqueta "TOTALES"
        tot_num_font   = Font(name='Calibri', size=18, bold=True)  # números grandes
        merge_pair(r, 1, 2, "TOTALES",               font=tot_label_font, fill=tot_fill, border=thin_border)
        merge_pair(r, 3, 4, "",                      font=tot_label_font, fill=tot_fill, border=thin_border)
        merge_pair(r, 5, 6, total_cajas,             font=tot_num_font,   fill=tot_fill, border=thin_border)
        merge_pair(r, 7, 8, round(total_eq11, 2),    font=tot_num_font,   fill=tot_fill, border=thin_border)



        # ===== Totales por Presentación (a la derecha) =====
        # Arranca en J32 (columna 10), 2 columnas por campo, mismo look & feel
        tot_pres = defaultdict(lambda: {'cajas': 0, 'eq11': 0.0})
        for it in items_cliente:  # <- SOLO del embarque rep_cli
            tot_pres[it.presentation.name]['cajas'] += it.quantity
            tot_pres[it.presentation.name]['eq11']  += it.quantity * float(it.presentation.conversion_factor)

        right_top_row = 32
        col_left = 10  # J

        def merge_pair_abs(row, c1, c2, value=None, *, font=None, fill=None, border=None):
            # Igual que merge_pair pero con columnas absolutas
            for cc in range(c1, c2 + 1):
                cell = ws.cell(row=row, column=cc)
                if font:  cell.font = font
                if fill:  cell.fill = fill
                if border: cell.border = border
                cell.alignment = Alignment(horizontal="center", vertical="center")
            ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
            if value is not None:
                ws.cell(row=row, column=c1, value=value)

        # Encabezados: Presentación (J–K), Total (L–M), Equiv. 11 lbs (N–O)
        merge_pair_abs(right_top_row,     col_left,     col_left+1, "Presentación",   font=th_font, fill=th_fill, border=thin_border)
        merge_pair_abs(right_top_row,     col_left+2,   col_left+3, "Total",          font=th_font, fill=th_fill, border=thin_border)
        merge_pair_abs(right_top_row,     col_left+4,   col_left+5, "Equiv. 11 lbs",  font=th_font, fill=th_fill, border=thin_border)

        rr = right_top_row + 1
        if tot_pres:
            for pres, agg in sorted(tot_pres.items(), key=lambda kv: kv[0].lower()):
                merge_pair_abs(rr, col_left,   col_left+1, pres,                 font=body_font, border=thin_border)
                merge_pair_abs(rr, col_left+2, col_left+3, agg['cajas'],         font=body_font, border=thin_border)
                merge_pair_abs(rr, col_left+4, col_left+5, round(agg['eq11'],2), font=body_font, border=thin_border)
                rr += 1
        else:
            merge_pair_abs(rr, col_left, col_left+5, "(Sin datos)", font=body_font, border=thin_border)
            rr += 1

        # Fila de total general (mismo estilo que la izquierda)
        rr += 1
        tot_fill_right = PatternFill("solid", fgColor="BBDDFF")
        merge_pair_abs(rr, col_left,   col_left+1, "TOTAL", font=tot_label_font, fill=tot_fill_right, border=thin_border)
        merge_pair_abs(rr, col_left+2, col_left+3, sum(v['cajas'] for v in tot_pres.values()), font=tot_num_font, fill=tot_fill_right, border=thin_border)
        merge_pair_abs(rr, col_left+4, col_left+5, round(sum(v['eq11'] for v in tot_pres.values()), 2), font=tot_num_font, fill=tot_fill_right, border=thin_border)


        # --- Exportar ---
        output = BytesIO()
        wb.save(output)
        output.seek(0)
        filename = f"reporte_{report_date}_{slugify(cliente)}.xlsx"
        response = HttpResponse(
            output,
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        response['Content-Disposition'] = f'attachment; filename="{filename}"'
        return response


    # ---- HTML normal -----

    # Agrupar ítems por shipment → tarima (lista ordenada)
    shipments_data = []
    for s in qs:
        tarimas = {}
        for item in s.items.select_related('presentation').all():
            if not item_match_mode(item):
                continue
            item.eq_11lbs_calc = (int(item.quantity or 0)) * float(item.presentation.conversion_factor)
            item.amount_calc   = (int(item.quantity or 0)) * float(item.presentation.price)
            t = item.tarima or 1
            tarimas.setdefault(t, []).append(item)

        # Lista ordenada: [{'num': n, 'items': [...], 'temp': '36.0°F'}, ...]
        tarima_list = []
        for t_num in sorted(tarimas.keys()):
            items = tarimas[t_num]
            temp = ''
            for it in items:
                if it.temperatura not in (None, ''):
                    try:
                        temp = f"{float(it.temperatura):.1f}°F"
                    except Exception:
                        temp = str(it.temperatura)
                    break
            tarima_list.append({'num': t_num, 'items': items, 'temp': temp})

        shipments_data.append({
            'shipment':    s,
            'tarimas':     tarima_list,
            'has_items':   bool(tarimas),
        })

    return render(request, 'empaques/daily_report.html', {
        'report_date':    report_date,
        'shipments_data': shipments_data,
        'total_boxes':    total_boxes,
        'total_eq_11lbs': total_eq_11lbs,
        'total_amount':   total_amount,
        'clientes':       clientes_slug,
        'mode':           mode,
    })
