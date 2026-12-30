#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ETL automático para Dashboard de Ventas VGM (GitHub Actions)
Genera:
  1) data/dashboard_data.json  -> Resumen ejecutivo, matrices, vendedores, radar clientes y Top SKUs.
  2) data/sales_detail.json    -> Historial completo línea a línea (para pestaña Buscador Histórico).
  3) data/stock_costos.json    -> Stock y Costo Unitario (PMP) desde datos_stock/ (Mayor Auxiliar + Inventario).

Soporta .csv, .xlsx y .xls (incluyendo el .xls HTML cp1252 crudo de Defontana).
- AÑO y MES son opcionales (se calculan desde Fecha).
- Deduplica ventas por (Nombre Doc, Número del Documento, Línea), ganando el archivo más reciente.
- Normaliza apóstrofe inicial en Cod. Producto (ej: '95831 -> 95831) para cruzar con stock/costos.
- Protege el histórico si datos_base/ está vacío.
- Filtra filas de totales ("Total General") en Mayor Auxiliar / Inventario.
- Si por error subes un archivo de Mayor Auxiliar o Inventario a datos_mensuales/, lo enruta automáticamente a stock.
"""
from datetime import datetime, timezone
from html.parser import HTMLParser
import json
import os
import re
import sys
import numpy as np
import pandas as pd

MES_MAP = {
    'ENE': 1, 'FEB': 2, 'MAR': 3, 'ABR': 4, 'MAY': 5, 'JUN': 6,
    'JUL': 7, 'AGO': 8, 'SEP': 9, 'OCT': 10, 'NOV': 11, 'DIC': 12
}
REQUIRED_COLS = [
    'Código del Cliente', 'Nombre del Cliente', 'Nombre Doc',
    'Número del Documento', 'Fecha', 'Nombre del Vendedor', 'Cond. Pago',
    'Línea', 'Cod. Producto', 'Desc. Producto', 'Cantidad', 'Precio Unitario',
    'Descuento', 'Total Detalle'
]


class _HTMLTableParser(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.table_depth = 0
        self.tables = []
        self.cur_table = None
        self.cur_row = None
        self.cur_cell = None

    def handle_starttag(self, tag, attrs):
        t = tag.lower()
        if t == 'table':
            if self.table_depth == 0:
                self.cur_table = []
            self.table_depth += 1
        elif t == 'tr' and self.table_depth == 1:
            self.cur_row = []
        elif t in ('td', 'th') and self.cur_row is not None:
            self.cur_cell = []

    def handle_data(self, data):
        if self.cur_cell is not None:
            self.cur_cell.append(data)

    def handle_endtag(self, tag):
        t = tag.lower()
        if t in ('td', 'th') and self.cur_cell is not None:
            text = ''.join(self.cur_cell).replace('\xa0', ' ').strip()
            self.cur_row.append(text)
            self.cur_cell = None
        elif t == 'tr' and self.cur_row is not None:
            if any(c != '' for c in self.cur_row):
                self.cur_table.append(self.cur_row)
            self.cur_row = None
        elif t == 'table' and self.table_depth > 0:
            self.table_depth -= 1
            if self.table_depth == 0 and self.cur_table:
                self.tables.append(self.cur_table)
                self.cur_table = None


def decode_smart(raw_bytes):
    for enc in ('utf-8-sig', 'utf-8', 'cp1252', 'latin1'):
        try:
            return raw_bytes.decode(enc), enc
        except UnicodeDecodeError:
            continue
    return raw_bytes.decode('latin1', errors='replace'), 'latin1'


def read_html_xls(raw_bytes, path):
    text, enc = decode_smart(raw_bytes)
    parser = _HTMLTableParser()
    parser.feed(text)
    if not parser.tables:
        raise ValueError(f"No se encontró tabla HTML válida en {path}")
    rows = max(parser.tables, key=len)
    if len(rows) < 2:
        return pd.DataFrame()
    headers = [str(h).replace('\ufeff', '').strip() for h in rows[0]]
    data = [r[:len(headers)] for r in rows[1:] if len(r) >= len(headers)]
    print(f"  Leyendo HTML .xls: {path} (enc={enc}, {len(data):,} filas)")
    return pd.DataFrame(data, columns=headers)


def read_tabular(path):
    ext = os.path.splitext(path)[1].lower()
    if ext in ('.xlsx', '.xls'):
        with open(path, 'rb') as f:
            head = f.read(1024)
        head_low = head.decode('cp1252', errors='ignore').lower()
        if '<html' in head_low or '<table' in head_low or '<tr' in head_low:
            with open(path, 'rb') as f:
                raw_bytes = f.read()
            df = read_html_xls(raw_bytes, path)
        else:
            engine = 'xlrd' if ext == '.xls' else 'openpyxl'
            xls = pd.ExcelFile(path, engine=engine)
            sheet = 'BBDD VENTA' if 'BBDD VENTA' in xls.sheet_names else xls.sheet_names[0]
            print(f"  Leyendo Excel ({engine}): {path} (hoja: {sheet})")
            df = pd.read_excel(path, sheet_name=sheet, engine=engine)
    elif ext == '.csv':
        with open(path, 'rb') as f:
            raw_sample = f.read(4096)
        sample, enc = decode_smart(raw_sample)
        first_line = sample.splitlines()[0] if sample else ''
        sep = ';' if first_line.count(';') >= first_line.count(',') else ','
        print(f"  Leyendo CSV: {path} (enc={enc}, sep={repr(sep)})")
        df = pd.read_csv(path, sep=sep, encoding=enc, low_memory=False)
    else:
        return None
    df.columns = [str(c).replace('\ufeff', '').strip() for c in df.columns]
    df = df.loc[:, ~df.columns.str.startswith('Unnamed')]
    return df


def parse_num(series):
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors='coerce').fillna(0.0)
    s = series.astype(str).str.strip().str.replace('$', '', regex=False).str.replace(' ', '', regex=False)
    # Detecta formato decimal chileno (ej: 1.234,56 o 309665,49) vs punto decimal (309665.49)
    has_comma = s.str.contains(',', regex=False).mean() > 0.05
    if has_comma:
        s = s.str.replace('.', '', regex=False).str.replace(',', '.', regex=False)
    return pd.to_numeric(s, errors='coerce').fillna(0.0)


def parse_scalar_num(val):
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return 0.0
    if isinstance(val, (int, float, np.number)):
        return float(val)
    s = str(val).strip().replace('$', '').replace(' ', '')
    if not s or s.lower() == 'nan':
        return 0.0
    if ',' in s:
        # Si tiene punto y coma, asumimos miles=. y decimal=,
        if '.' in s:
            if s.rfind(',') > s.rfind('.'):
                s = s.replace('.', '').replace(',', '.')
            else:
                s = s.replace(',', '')
        else:
            s = s.replace(',', '.')
    try:
        return float(s)
    except ValueError:
        return 0.0


def parse_dates(series):
    if pd.api.types.is_datetime64_any_dtype(series):
        return pd.to_datetime(series, errors='coerce')
    s = series.astype(str).str.strip()
    dt = pd.to_datetime(s, format='%d-%m-%Y', errors='coerce')
    for fmt in ('%d/%m/%Y', '%Y-%m-%d', '%Y-%m-%d %H:%M:%S'):
        mask = dt.isna()
        if not mask.any():
            break
        dt.loc[mask] = pd.to_datetime(s.loc[mask], format=fmt, errors='coerce')
    mask = dt.isna()
    if mask.any():
        dt.loc[mask] = pd.to_datetime(s.loc[mask], dayfirst=True, errors='coerce')
    return dt


def clean_sku_code(val):
    s = str(val).strip()
    if s in ('nan', 'None', ''):
        return 'SIN DATO'
    # Excel suele anteponer apóstrofe (') a códigos numéricos para guardarlos como texto
    return s.lstrip("'").strip() or 'SIN DATO'


def normalize_df(df, source_priority=0):
    missing = [c for c in REQUIRED_COLS if c not in df.columns]
    if missing:
        raise ValueError(f"Faltan columnas requeridas del ERP: {missing}")
    out = df[REQUIRED_COLS].copy()
    out['Fecha_dt'] = parse_dates(df['Fecha'])

    # AÑO y MES son opcionales (Defontana crudo no los trae)
    if 'AÑO' in df.columns:
        ano_fallback = parse_num(df['AÑO'])
    else:
        ano_fallback = pd.Series(0, index=df.index, dtype=float)

    if 'MES' in df.columns:
        mes_fallback = df['MES'].astype(str).str.strip().str.upper().map(MES_MAP).fillna(0)
    else:
        mes_fallback = pd.Series(0, index=df.index, dtype=float)

    out['Total Detalle'] = parse_num(out['Total Detalle'])
    out['Cantidad'] = parse_num(out['Cantidad'])
    out['Precio Unitario'] = parse_num(out['Precio Unitario'])
    out['Descuento'] = parse_num(out['Descuento'])
    out['Línea'] = parse_num(out['Línea']).round().astype(int)
    out['Número del Documento'] = parse_num(out['Número del Documento']).round().astype(int)
    out['AÑO'] = np.where(out['Fecha_dt'].notna(), out['Fecha_dt'].dt.year, ano_fallback).astype(int)
    out['MES_NUM'] = np.where(out['Fecha_dt'].notna(), out['Fecha_dt'].dt.month, mes_fallback).astype(int)

    for col in ['Código del Cliente', 'Nombre del Cliente', 'Nombre Doc', 'Nombre del Vendedor',
                'Cond. Pago', 'Desc. Producto']:
        out[col] = out[col].astype(str).str.strip().replace({'nan': 'SIN DATO', 'None': 'SIN DATO', '': 'SIN DATO'})

    out['Cod. Producto'] = out['Cod. Producto'].map(clean_sku_code)

    # Filtra filas vacías o de totales sin documento/fecha
    valid = (
        out['Fecha_dt'].notna()
        & (out['AÑO'] > 2000)
        & out['MES_NUM'].between(1, 12)
        & (out['Nombre Doc'] != 'SIN DATO')
        & (out['Número del Documento'] > 0)
    )
    dropped = int((~valid).sum())
    if dropped:
        print(f"  Aviso: {dropped} fila(s) vacía(s) o sin fecha/documento descartada(s).")
    out = out[valid].copy()
    out['_prio'] = source_priority
    return out


def extract_end_date_key(path):
    """Extrae la última fecha presente en el nombre de archivo (ej: VGM_1_2026-1-1_2026-12-9.xlsx -> (2026,12,9))."""
    name = os.path.basename(path)
    matches_ymd = re.findall(r'(\d{4})[-_.](\d{1,2})[-_.](\d{1,2})', name)
    if matches_ymd:
        y, m, d = (int(x) for x in matches_ymd[-1])
        if 2000 <= y <= 2100 and 1 <= m <= 12 and 1 <= d <= 31:
            return (1, y, m, d, name.lower())
    matches_dmy = re.findall(r'(\d{1,2})[-_.](\d{1,2})[-_.](\d{2,4})', name)
    if matches_dmy:
        d, m, y = (int(x) for x in matches_dmy[-1])
        if y < 100:
            y += 2000
        if 2000 <= y <= 2100 and 1 <= m <= 12 and 1 <= d <= 31:
            return (1, y, m, d, name.lower())
    return (0, 0, 0, 0, name.lower())


def list_data_files(folder):
    if not os.path.isdir(folder):
        return []
    exts = ('.csv', '.xlsx', '.xls')
    files = []
    for name in os.listdir(folder):
        full = os.path.join(folder, name)
        if os.path.isfile(full) and os.path.splitext(name)[1].lower() in exts:
            files.append(full)
    return sorted(files, key=extract_end_date_key)


def classify_dataframe(df):
    cols = set(df.columns)
    if 'Costo Unitario (PMP)' in cols or ('Código' in cols and 'Cant. Saldo' in cols and 'Val. Saldo' in cols):
        return 'mayor'
    if 'Código Artículo' in cols and 'Saldo' in cols:
        return 'inventario'
    if all(c in cols for c in ('Nombre Doc', 'Fecha', 'Total Detalle')):
        return 'ventas'
    return 'desconocido'


def check_truncate_guard(df, out_path, has_base_files):
    if has_base_files or not os.path.isfile(out_path) or os.environ.get('ALLOW_TRUNCATE') == '1':
        return
    try:
        with open(out_path, 'r', encoding='utf-8') as f:
            old_meta = json.load(f).get('meta', {})
    except Exception:
        return
    old_rows = int(old_meta.get('rows', 0) or 0)
    old_years = old_meta.get('years', [])
    if old_years and old_rows > 0:
        old_min_y = min(int(y) for y in old_years)
        new_min_y = int(df['AÑO'].min())
        if new_min_y > old_min_y and len(df) < old_rows * 0.5:
            raise SystemExit(
                f"ERROR DE SEGURIDAD: datos_base/ está vacío y el nuevo lote solo parte en {new_min_y} "
                f"({len(df):,} filas vs {old_rows:,} actuales desde {old_min_y}). "
                f"Sube primero tu archivo histórico (ej: historial de ventas 30.11.26.csv) a datos_base/ "
                f"para no borrar los años anteriores."
            )


def dedup_sales(df):
    return df.sort_values('_prio').drop_duplicates(
        subset=['Nombre Doc', 'Número del Documento', 'Línea'],
        keep='last'
    ).reset_index(drop=True)


def build_dashboard_json(df, out_path):
    vendors = sorted(df['Nombre del Vendedor'].unique().tolist())
    doc_types = sorted(df['Nombre Doc'].unique().tolist())
    cond_pagos = sorted(df['Cond. Pago'].unique().tolist())
    years = sorted(df['AÑO'].unique().tolist())

    v_idx = {v: i for i, v in enumerate(vendors)}
    d_idx = {d: i for i, d in enumerate(doc_types)}
    cp_idx = {c: i for i, c in enumerate(cond_pagos)}

    df = df.copy()
    df['doc_key'] = df['Nombre Doc'] + '|' + df['Número del Documento'].astype(str)
    df['_is_nc'] = df['Nombre Doc'].str.upper().str.contains('N.C.', regex=False)
    df['_inv_dt'] = df['Fecha_dt'].where(~df['_is_nc'], pd.NaT)

    # 1. Fact mensual
    m_grp = df.groupby(['AÑO', 'MES_NUM', 'Nombre del Vendedor', 'Nombre Doc'], as_index=False).agg(
        total=('Total Detalle', 'sum'),
        qty=('Cantidad', 'sum'),
        docs=('doc_key', 'nunique'),
        rows=('Total Detalle', 'count')
    )
    monthly = [
        [int(r['AÑO']), int(r['MES_NUM']), v_idx[r['Nombre del Vendedor']], d_idx[r['Nombre Doc']],
         round(float(r['total']), 0), round(float(r['qty']), 2), int(r['docs']), int(r['rows'])]
        for _, r in m_grp.iterrows()
    ]

    # 2. Condiciones de pago mensual
    cp_grp = df.groupby(['AÑO', 'MES_NUM', 'Nombre del Vendedor', 'Cond. Pago'], as_index=False)['Total Detalle'].sum()
    monthly_cond = [
        [int(r['AÑO']), int(r['MES_NUM']), v_idx[r['Nombre del Vendedor']], cp_idx[r['Cond. Pago']],
         round(float(r['Total Detalle']), 0)]
        for _, r in cp_grp.iterrows()
    ]

    # 3. Clientes por Año y Vendedor
    latest_cname = df.sort_values('Fecha_dt').groupby('Código del Cliente')['Nombre del Cliente'].last().to_dict()
    c_grp = df.groupby(['AÑO', 'Nombre del Vendedor', 'Código del Cliente'], as_index=False).agg(
        total=('Total Detalle', 'sum'),
        qty=('Cantidad', 'sum'),
        docs=('doc_key', 'nunique')
    )
    clients = [
        [int(r['AÑO']), v_idx[r['Nombre del Vendedor']], r['Código del Cliente'],
         latest_cname.get(r['Código del Cliente'], r['Código del Cliente']),
         round(float(r['total']), 0), round(float(r['qty']), 2), int(r['docs'])]
        for _, r in c_grp.iterrows()
    ]

    # 4. Clientes por Mes y Vendedor (Radar de Clientes)
    cm_grp = df.groupby(['AÑO', 'MES_NUM', 'Nombre del Vendedor', 'Código del Cliente'], as_index=False).agg(
        total=('Total Detalle', 'sum'),
        qty=('Cantidad', 'sum'),
        docs=('doc_key', 'nunique'),
        last_inv_dt=('_inv_dt', 'max'),
        last_dt=('Fecha_dt', 'max')
    )
    clients_monthly = [
        [int(r['AÑO']), int(r['MES_NUM']), v_idx[r['Nombre del Vendedor']], r['Código del Cliente'],
         latest_cname.get(r['Código del Cliente'], r['Código del Cliente']),
         round(float(r['total']), 0), round(float(r['qty']), 2), int(r['docs']),
         r['last_inv_dt'].strftime('%Y-%m-%d') if pd.notna(r['last_inv_dt']) else (
             r['last_dt'].strftime('%Y-%m-%d') if pd.notna(r['last_dt']) else ''
         )]
        for _, r in cm_grp.iterrows()
    ]

    yr_active_clients = {
        str(int(y)): int(sub['Código del Cliente'].nunique())
        for y, sub in df.groupby('AÑO')
    }
    yr_docs = {
        str(int(y)): int(sub['doc_key'].nunique())
        for y, sub in df.groupby('AÑO')
    }

    # 5. Productos (SKUs)
    latest_pdesc = df.sort_values('Fecha_dt').groupby('Cod. Producto')['Desc. Producto'].last().to_dict()
    keep_skus = {'YT58540'}
    keep_skus.update(df.groupby('Cod. Producto')['Total Detalle'].sum().nlargest(250).index)
    keep_skus.update(df.groupby('Cod. Producto')['Cantidad'].sum().nlargest(80).index)
    for _, sub in df.groupby('AÑO'):
        keep_skus.update(sub.groupby('Cod. Producto')['Total Detalle'].sum().nlargest(100).index)
        keep_skus.update(sub.groupby('Cod. Producto')['Cantidad'].sum().nlargest(30).index)

    p_df = df[df['Cod. Producto'].isin(keep_skus)]
    p_grp = p_df.groupby(['AÑO', 'Nombre del Vendedor', 'Cod. Producto'], as_index=False).agg(
        total=('Total Detalle', 'sum'),
        qty=('Cantidad', 'sum'),
        docs=('doc_key', 'nunique')
    )
    sku_list = sorted(keep_skus)
    sku_idx = {s: i for i, s in enumerate(sku_list)}
    sku_meta = [[s, latest_pdesc.get(s, s)] for s in sku_list]
    products = [
        [int(r['AÑO']), v_idx[r['Nombre del Vendedor']], sku_idx[r['Cod. Producto']],
         round(float(r['total']), 0), round(float(r['qty']), 2), int(r['docs'])]
        for _, r in p_grp.iterrows()
    ]

    # 6. Serie mensual Top SKUs
    top_sku_trend = list(df.groupby('Cod. Producto')['Total Detalle'].sum().nlargest(25).index)
    if 'YT58540' not in top_sku_trend:
        top_sku_trend.append('YT58540')
    sm_grp = df[df['Cod. Producto'].isin(top_sku_trend)].groupby(['Cod. Producto', 'AÑO', 'MES_NUM'], as_index=False).agg(
        total=('Total Detalle', 'sum'),
        qty=('Cantidad', 'sum')
    )
    sku_monthly = {}
    for s, sub in sm_grp.groupby('Cod. Producto'):
        sku_monthly[s] = [
            [int(r['AÑO']), int(r['MES_NUM']), round(float(r['total']), 0), round(float(r['qty']), 2)]
            for _, r in sub.iterrows()
        ]

    payload = {
        'meta': {
            'generated_at': datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M UTC'),
            'rows': int(len(df)),
            'date_min': df['Fecha_dt'].min().strftime('%Y-%m-%d'),
            'date_max': df['Fecha_dt'].max().strftime('%Y-%m-%d'),
            'total_net': round(float(df['Total Detalle'].sum()), 0),
            'total_qty': round(float(df['Cantidad'].sum()), 2),
            'total_unique_docs': int(df['doc_key'].nunique()),
            'total_unique_clients': int(df['Código del Cliente'].nunique()),
            'total_unique_skus': int(df['Cod. Producto'].nunique()),
            'skus_indexed': len(sku_list),
            'yr_active_clients': yr_active_clients,
            'yr_docs': yr_docs,
            'years': [int(y) for y in years],
            'max_month_by_year': {
                str(int(y)): int(sub['MES_NUM'].max())
                for y, sub in df.groupby('AÑO')
            }
        },
        'vendors': vendors,
        'doc_types': doc_types,
        'cond_pagos': cond_pagos,
        'monthly': monthly,
        'monthly_cond': monthly_cond,
        'clients': clients,
        'clients_monthly': clients_monthly,
        'sku_meta': sku_meta,
        'products': products,
        'sku_monthly': sku_monthly
    }

    os.makedirs(os.path.dirname(out_path) or '.', exist_ok=True)
    with open(out_path, 'w', encoding='utf-8') as f:
        json.dump(payload, f, ensure_ascii=False, separators=(',', ':'))
    print(
        f"OK -> {out_path} ({os.path.getsize(out_path):,} bytes) | "
        f"{len(df):,} filas | {len(clients_monthly):,} reg. cliente×mes | "
        f"${df['Total Detalle'].sum():,.0f}"
    )


def build_sales_detail_json(df, detail_out_path):
    """Genera JSON compacto con TODAS las líneas históricas para la pestaña Buscador Histórico."""
    df_s = df.sort_values(
        ['Fecha_dt', 'Número del Documento', 'Línea'],
        ascending=[False, False, True]
    ).reset_index(drop=True)

    vendors = sorted(df_s['Nombre del Vendedor'].unique().tolist())
    doc_types = sorted(df_s['Nombre Doc'].unique().tolist())
    conds = sorted(df_s['Cond. Pago'].unique().tolist())

    clients_u = sorted(df_s['Código del Cliente'].unique().tolist())
    latest_cname = df_s.sort_values('Fecha_dt').groupby('Código del Cliente')['Nombre del Cliente'].last().to_dict()
    client_meta = [[c, latest_cname.get(c, c)] for c in clients_u]

    skus_u = sorted(df_s['Cod. Producto'].unique().tolist())
    latest_pdesc = df_s.sort_values('Fecha_dt').groupby('Cod. Producto')['Desc. Producto'].last().to_dict()
    sku_meta = [[s, latest_pdesc.get(s, s)] for s in skus_u]

    v_i = {x: i for i, x in enumerate(vendors)}
    d_i = {x: i for i, x in enumerate(doc_types)}
    cp_i = {x: i for i, x in enumerate(conds)}
    c_i = {x: i for i, x in enumerate(clients_u)}
    s_i = {x: i for i, x in enumerate(skus_u)}

    def _compact_num(x, dec=2):
        xf = float(x)
        if abs(xf - round(xf)) < 1e-6:
            return int(round(xf))
        return round(xf, dec)

    # Tupla compacta:
    # [YYYYMMDD, docIdx, folio, linea, clientIdx, vendorIdx, condIdx, skuIdx, qty, pu_lista, desc_pct, total_neto]
    rows = [
        [
            int(dt.strftime('%Y%m%d')),
            d_i[doc],
            int(fol),
            int(lin),
            c_i[cl],
            v_i[ven],
            cp_i[cp],
            s_i[sk],
            _compact_num(qty, 2),
            _compact_num(pu, 2),
            _compact_num(dsc, 2),
            int(round(float(tot)))
        ]
        for dt, doc, fol, lin, cl, ven, cp, sk, qty, pu, dsc, tot in zip(
            df_s['Fecha_dt'], df_s['Nombre Doc'], df_s['Número del Documento'], df_s['Línea'],
            df_s['Código del Cliente'], df_s['Nombre del Vendedor'], df_s['Cond. Pago'], df_s['Cod. Producto'],
            df_s['Cantidad'], df_s['Precio Unitario'], df_s['Descuento'], df_s['Total Detalle']
        )
    ]

    payload = {
        'meta': {
            'generated_at': datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M UTC'),
            'rows': len(rows),
            'date_min': df_s['Fecha_dt'].min().strftime('%Y-%m-%d'),
            'date_max': df_s['Fecha_dt'].max().strftime('%Y-%m-%d')
        },
        'v': vendors,
        'd': doc_types,
        'cp': conds,
        'c': client_meta,
        's': sku_meta,
        'r': rows
    }

    os.makedirs(os.path.dirname(detail_out_path) or '.', exist_ok=True)
    with open(detail_out_path, 'w', encoding='utf-8') as f:
        json.dump(payload, f, ensure_ascii=False, separators=(',', ':'))
    print(
        f"OK -> {detail_out_path} ({os.path.getsize(detail_out_path):,} bytes) | "
        f"{len(rows):,} líneas históricas | {len(sku_meta):,} SKUs | {len(client_meta):,} clientes"
    )


def build_stock_costos_json(mayor_entries, inv_entries, stock_out_path):
    """
    Construye data/stock_costos.json combinando:
      - Informe_MayorAuxiliar*.csv  (Cant. Saldo, Val. Saldo, Costo Unitario (PMP))
      - Informe_Inventario*.csv     (opcional: enriquece Categoría, Unidad y Bodega; respaldo si falta Mayor Auxiliar)
    """
    if not mayor_entries and not inv_entries:
        print("Info: no se encontraron archivos de Mayor Auxiliar ni Inventario en datos_stock/; se conserva stock_costos.json actual.")
        return

    # Toma el archivo más reciente de cada tipo
    inv_meta = {}
    inv_stock_fallback = {}
    source_inv = ''
    inv_date = ''
    if inv_entries:
        inv_path, df_inv = inv_entries[-1]
        source_inv = os.path.basename(inv_path)
        m_dt = re.search(r'(\d{4})[-_.](\d{1,2})[-_.](\d{1,2})', source_inv)
        if m_dt:
            y, m, d = (int(x) for x in m_dt.groups())
            inv_date = f"{y:04d}-{m:02d}-{d:02d}"

        for _, row in df_inv.iterrows():
            cod_raw = str(row.get('Código Artículo', '')).strip()
            if not cod_raw or cod_raw.lower() in ('nan', 'none') or cod_raw.lower().startswith('total'):
                continue
            key = clean_sku_code(cod_raw).upper()
            saldo = parse_scalar_num(row.get('Saldo', 0))
            cat = str(row.get('Categoría', '')).strip()
            uni = str(row.get('Unidad', '')).strip()
            bod = str(row.get('Bodega', '')).strip()
            desc = str(row.get('Descripción', '')).strip()
            for v in ('nan', 'None'):
                if cat == v:
                    cat = ''
                if uni == v:
                    uni = ''
                if bod == v:
                    bod = ''
                if desc == v:
                    desc = ''
            if key in inv_meta:
                prev_cat, prev_uni, prev_bods = inv_meta[key]
                bods = prev_bods if (not bod or bod in prev_bods.split(' + ')) else f"{prev_bods} + {bod}"
                inv_meta[key] = [prev_cat or cat, prev_uni or uni, bods]
                inv_stock_fallback[key]['stock'] += saldo
            else:
                inv_meta[key] = [cat, uni, bod]
                inv_stock_fallback[key] = {'stock': saldo, 'desc': desc}

    items = {}
    source_mayor = ''
    if mayor_entries:
        may_path, df_may = mayor_entries[-1]
        source_mayor = os.path.basename(may_path)
        if not inv_date:
            m_dt = re.search(r'(\d{4})[-_.](\d{1,2})[-_.](\d{1,2})', source_mayor)
            if m_dt:
                y, m, d = (int(x) for x in m_dt.groups())
                inv_date = f"{y:04d}-{m:02d}-{d:02d}"

        for _, row in df_may.iterrows():
            cod_raw = str(row.get('Código', '')).strip()
            if not cod_raw or cod_raw.lower() in ('nan', 'none') or cod_raw.lower().startswith('total'):
                continue
            key = clean_sku_code(cod_raw).upper()
            stock = parse_scalar_num(row.get('Cant. Saldo', 0))
            pmp = parse_scalar_num(row.get('Costo Unitario (PMP)', 0))
            val = parse_scalar_num(row.get('Val. Saldo', 0))
            desc = str(row.get('Descripción', '')).strip()
            if desc in ('nan', 'None'):
                desc = ''
            cat, uni, bod = inv_meta.get(key, ['', '', ''])
            stock_out = int(round(stock)) if abs(stock - round(stock)) < 1e-6 else round(stock, 2)
            # [stock, pmp, val_saldo, categoria, unidad, bodega, desc]
            items[key] = [stock_out, round(pmp, 2), int(round(val)), cat, uni, bod, desc]

        # Agrega SKUs que solo estuvieran en Inventario
        for key, info in inv_stock_fallback.items():
            if key not in items:
                cat, uni, bod = inv_meta.get(key, ['', '', ''])
                s_val = info['stock']
                stock_out = int(round(s_val)) if abs(s_val - round(s_val)) < 1e-6 else round(s_val, 2)
                items[key] = [stock_out, 0, 0, cat, uni, bod, info['desc']]
    else:
        for key, info in inv_stock_fallback.items():
            cat, uni, bod = inv_meta.get(key, ['', '', ''])
            s_val = info['stock']
            stock_out = int(round(s_val)) if abs(s_val - round(s_val)) < 1e-6 else round(s_val, 2)
            items[key] = [stock_out, 0, 0, cat, uni, bod, info['desc']]

    skus_con_stock = sum(1 for v in items.values() if v[0] > 0)
    total_units = round(sum(v[0] for v in items.values() if v[0] > 0), 2)
    total_val = int(round(sum(v[2] for v in items.values())))

    payload = {
        'meta': {
            'generated_at': datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M UTC'),
            'inv_date': inv_date or datetime.now(timezone.utc).strftime('%Y-%m-%d'),
            'source_mayor': source_mayor,
            'source_inv': source_inv,
            'total_skus': len(items),
            'skus_con_stock': skus_con_stock,
            'total_units': int(round(total_units)) if abs(total_units - round(total_units)) < 1e-6 else total_units,
            'total_val_saldo': total_val
        },
        'items': items
    }

    os.makedirs(os.path.dirname(stock_out_path) or '.', exist_ok=True)
    with open(stock_out_path, 'w', encoding='utf-8') as f:
        json.dump(payload, f, ensure_ascii=False, separators=(',', ':'))
    print(
        f"OK -> {stock_out_path} ({os.path.getsize(stock_out_path):,} bytes) | "
        f"{len(items):,} SKUs | {skus_con_stock:,} con stock ({total_units:,.0f} un.) | "
        f"Val. Saldo: ${total_val:,.0f}"
    )


def main():
    base_dir = sys.argv[1] if len(sys.argv) > 1 else 'datos_base'
    monthly_dir = sys.argv[2] if len(sys.argv) > 2 else 'datos_mensuales'
    out_path = sys.argv[3] if len(sys.argv) > 3 else 'data/dashboard_data.json'
    stock_dir = sys.argv[4] if len(sys.argv) > 4 else 'datos_stock'
    detail_out_path = sys.argv[5] if len(sys.argv) > 5 else 'data/sales_detail.json'
    stock_out_path = sys.argv[6] if len(sys.argv) > 6 else 'data/stock_costos.json'

    sales_frames = []
    mayor_entries = []
    inv_entries = []

    base_files = list_data_files(base_dir)
    for idx, p in enumerate(base_files):
        raw = read_tabular(p)
        if raw is None or len(raw) == 0:
            continue
        kind = classify_dataframe(raw)
        if kind == 'ventas':
            sales_frames.append(normalize_df(raw, source_priority=idx))
        elif kind == 'mayor':
            print(f"  Info: {p} detectado como Mayor Auxiliar (enrutado a stock_costos.json).")
            mayor_entries.append((p, raw))
        elif kind == 'inventario':
            print(f"  Info: {p} detectado como Inventario (enrutado a stock_costos.json).")
            inv_entries.append((p, raw))
        else:
            print(f"  Aviso: formato no reconocido en {p}; se omite.")

    monthly_files = list_data_files(monthly_dir)
    for idx, p in enumerate(monthly_files):
        raw = read_tabular(p)
        if raw is None or len(raw) == 0:
            continue
        kind = classify_dataframe(raw)
        if kind == 'ventas':
            sales_frames.append(normalize_df(raw, source_priority=1000 + idx))
        elif kind == 'mayor':
            print(f"  Info: {p} detectado como Mayor Auxiliar (enrutado a stock_costos.json).")
            mayor_entries.append((p, raw))
        elif kind == 'inventario':
            print(f"  Info: {p} detectado como Inventario (enrutado a stock_costos.json).")
            inv_entries.append((p, raw))
        else:
            print(f"  Aviso: formato no reconocido en {p}; se omite.")

    stock_files = list_data_files(stock_dir)
    for p in stock_files:
        raw = read_tabular(p)
        if raw is None or len(raw) == 0:
            continue
        kind = classify_dataframe(raw)
        if kind == 'mayor':
            mayor_entries.append((p, raw))
        elif kind == 'inventario':
            inv_entries.append((p, raw))
        else:
            print(f"  Aviso: {p} en {stock_dir}/ no parece Mayor Auxiliar ni Inventario; se omite.")

    # 1) Ventas -> dashboard_data.json + sales_detail.json
    if sales_frames:
        full_df = dedup_sales(pd.concat(sales_frames, ignore_index=True))
        check_truncate_guard(full_df, out_path, has_base_files=bool(base_files))
        build_dashboard_json(full_df, out_path)
        build_sales_detail_json(full_df, detail_out_path)
    else:
        print("Info: no se encontraron archivos de ventas en datos_base/ ni datos_mensuales/.")

    # 2) Stock y Costos -> stock_costos.json
    mayor_entries.sort(key=lambda pair: extract_end_date_key(pair[0]))
    inv_entries.sort(key=lambda pair: extract_end_date_key(pair[0]))
    build_stock_costos_json(mayor_entries, inv_entries, stock_out_path)


if __name__ == '__main__':
    main()
