#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ETL automático para Dashboard de Ventas VGM (GitHub Actions -> data/dashboard_data.json)
Soporta .csv, .xlsx y .xls (incluyendo el .xls HTML cp1252 crudo de Defontana).
- AÑO y MES son opcionales (se calculan desde Fecha).
- Deduplica por (Nombre Doc, Número del Documento, Línea), ganando el archivo más reciente.
- Genera clients_monthly para activar el Radar de Clientes en todos los meses.
- Protege el histórico si datos_base/ está vacío.
"""
from datetime import datetime, timezone
from html.parser import HTMLParser
import json
import os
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
    has_comma = s.str.contains(',', regex=False).mean() > 0.1
    if has_comma:
        s = s.str.replace('.', '', regex=False).str.replace(',', '.', regex=False)
    return pd.to_numeric(s, errors='coerce').fillna(0.0)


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
                'Cond. Pago', 'Cod. Producto', 'Desc. Producto']:
        out[col] = out[col].astype(str).str.strip().replace({'nan': 'SIN DATO', 'None': 'SIN DATO', '': 'SIN DATO'})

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


def list_data_files(folder):
    if not os.path.isdir(folder):
        return []
    exts = ('.csv', '.xlsx', '.xls')
    files = []
    for name in sorted(os.listdir(folder)):
        full = os.path.join(folder, name)
        if os.path.isfile(full) and os.path.splitext(name)[1].lower() in exts:
            files.append(full)
    return files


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


def build_json(df, out_path, has_base_files=True):
    df = df.sort_values('_prio').drop_duplicates(
        subset=['Nombre Doc', 'Número del Documento', 'Línea'],
        keep='last'
    ).reset_index(drop=True)

    check_truncate_guard(df, out_path, has_base_files)

    vendors = sorted(df['Nombre del Vendedor'].unique().tolist())
    doc_types = sorted(df['Nombre Doc'].unique().tolist())
    cond_pagos = sorted(df['Cond. Pago'].unique().tolist())
    years = sorted(df['AÑO'].unique().tolist())

    v_idx = {v: i for i, v in enumerate(vendors)}
    d_idx = {d: i for i, d in enumerate(doc_types)}
    cp_idx = {c: i for i, c in enumerate(cond_pagos)}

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

    # 4. Clientes por Mes y Vendedor (habilita Radar de Clientes y evolución mensual sin avisos)
    # Usa la última fecha de factura (no N.C.) para consistencia con la interfaz web.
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


def main():
    base_dir = sys.argv[1] if len(sys.argv) > 1 else 'datos_base'
    monthly_dir = sys.argv[2] if len(sys.argv) > 2 else 'datos_mensuales'
    out_path = sys.argv[3] if len(sys.argv) > 3 else 'data/dashboard_data.json'

    frames = []
    base_files = list_data_files(base_dir)
    for idx, p in enumerate(base_files):
        raw = read_tabular(p)
        if raw is not None and len(raw) > 0:
            frames.append(normalize_df(raw, source_priority=idx))

    monthly_files = list_data_files(monthly_dir)
    for idx, p in enumerate(monthly_files):
        raw = read_tabular(p)
        if raw is not None and len(raw) > 0:
            frames.append(normalize_df(raw, source_priority=1000 + idx))

    if not frames:
        print("No se encontraron archivos CSV/XLSX/XLS en datos_base/ ni datos_mensuales/.")
        return

    full_df = pd.concat(frames, ignore_index=True)
    build_json(full_df, out_path, has_base_files=bool(base_files))


if __name__ == '__main__':
    main()
