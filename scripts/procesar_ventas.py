#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ETL automático para Dashboard de Ventas (GitHub Actions -> data/dashboard_data.json)
Lee cualquier CSV/XLSX en datos_base/ y datos_mensuales/, limpia signos de Notas de Crédito,
deduplica por (Nombre Doc, Número del Documento, Línea) y genera agregados compactos para la web.
"""
import glob
import json
import os
import sys
from datetime import datetime, timezone
import pandas as pd
import numpy as np

MES_MAP = {
    'ENE': 1, 'FEB': 2, 'MAR': 3, 'ABR': 4, 'MAY': 5, 'JUN': 6,
    'JUL': 7, 'AGO': 8, 'SEP': 9, 'OCT': 10, 'NOV': 11, 'DIC': 12
}
EXPECTED_COLS = [
    'AÑO', 'MES', 'Código del Cliente', 'Nombre del Cliente', 'Nombre Doc',
    'Número del Documento', 'Fecha', 'Nombre del Vendedor', 'Cond. Pago',
    'Línea', 'Cod. Producto', 'Desc. Producto', 'Cantidad', 'Precio Unitario',
    'Descuento', 'Total Detalle'
]

def read_tabular(path):
    ext = os.path.splitext(path)[1].lower()
    if ext in ('.xlsx', '.xls'):
        xls = pd.ExcelFile(path)
        sheet = 'BBDD VENTA' if 'BBDD VENTA' in xls.sheet_names else xls.sheet_names[0]
        print(f"  Leyendo Excel: {path} (hoja: {sheet})")
        df = pd.read_excel(path, sheet_name=sheet)
    elif ext == '.csv':
        # Detectar separador y codificacion
        with open(path, 'rb') as f:
            raw = f.read(4096)
        enc = 'utf-8-sig'
        for candidate in ('utf-8-sig', 'utf-8', 'cp1252', 'latin1'):
            try:
                sample = raw.decode(candidate)
                enc = candidate
                break
            except UnicodeDecodeError:
                continue
        first_line = sample.splitlines()[0] if sample else ''
        sep = ';' if first_line.count(';') >= first_line.count(',') else ','
        print(f"  Leyendo CSV: {path} (enc={enc}, sep={repr(sep)})")
        df = pd.read_csv(path, sep=sep, encoding=enc, low_memory=False)
    else:
        return None
    df.columns = [str(c).strip() for c in df.columns]
    df = df.loc[:, ~df.columns.str.startswith('Unnamed')]
    return df

def parse_num(series):
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors='coerce').fillna(0.0)
    s = series.astype(str).str.strip().str.replace('$', '', regex=False)
    # Si usa formato chileno 1.234,56
    has_comma = s.str.contains(',', regex=False).mean() > 0.1
    if has_comma:
        s = s.str.replace('.', '', regex=False).str.replace(',', '.', regex=False)
    return pd.to_numeric(s, errors='coerce').fillna(0.0)

def normalize_df(df, source_priority=0):
    missing = [c for c in EXPECTED_COLS if c not in df.columns]
    if missing:
        raise ValueError(f"Faltan columnas requeridas: {missing}")
    out = df[EXPECTED_COLS].copy()
    # Fechas
    if pd.api.types.is_datetime64_any_dtype(out['Fecha']):
        out['Fecha_dt'] = pd.to_datetime(out['Fecha'], errors='coerce')
    else:
        out['Fecha_dt'] = pd.to_datetime(out['Fecha'], format='%d-%m-%Y', errors='coerce')
        mask = out['Fecha_dt'].isna()
        if mask.any():
            out.loc[mask, 'Fecha_dt'] = pd.to_datetime(out.loc[mask, 'Fecha'], dayfirst=True, errors='coerce')
    # Numeros (IMPORTANTE: Total Detalle ya trae signo correcto en N.C.)
    out['Total Detalle'] = parse_num(out['Total Detalle'])
    out['Cantidad'] = parse_num(out['Cantidad'])
    out['Precio Unitario'] = parse_num(out['Precio Unitario'])
    out['Descuento'] = parse_num(out['Descuento'])
    out['Línea'] = parse_num(out['Línea']).astype(int)
    out['Número del Documento'] = parse_num(out['Número del Documento']).astype(int)
    out['AÑO'] = np.where(out['Fecha_dt'].notna(), out['Fecha_dt'].dt.year, parse_num(out['AÑO'])).astype(int)
    out['MES_NUM'] = np.where(
        out['Fecha_dt'].notna(),
        out['Fecha_dt'].dt.month,
        out['MES'].astype(str).str.strip().str.upper().map(MES_MAP).fillna(0)
    ).astype(int)
    for col in ['Código del Cliente', 'Nombre del Cliente', 'Nombre Doc', 'Nombre del Vendedor',
                'Cond. Pago', 'Cod. Producto', 'Desc. Producto']:
        out[col] = out[col].astype(str).str.strip().replace('nan', 'SIN DATO')
    out['_prio'] = source_priority
    return out

def build_json(df, out_path):
    # Llave unica segura: Nombre Doc + Número del Documento + Línea
    # Si se carga un archivo mensual posterior con la misma llave, gana el de mayor prioridad
    df = df.sort_values('_prio').drop_duplicates(
        subset=['Nombre Doc', 'Número del Documento', 'Línea'],
        keep='last'
    ).reset_index(drop=True)

    # Catalogos para compresion compacta (arrays indexados -> archivo minimo!)
    vendors = sorted(df['Nombre del Vendedor'].unique().tolist())
    doc_types = sorted(df['Nombre Doc'].unique().tolist())
    cond_pagos = sorted(df['Cond. Pago'].unique().tolist())
    years = sorted(df['AÑO'].unique().tolist())

    v_idx = {v: i for i, v in enumerate(vendors)}
    d_idx = {d: i for i, d in enumerate(doc_types)}
    cp_idx = {c: i for i, c in enumerate(cond_pagos)}

    # 1. Fact mensual: [year, month, vendor_i, doc_type_i, total, qty, unique_docs, rows]
    df['doc_key'] = df['Nombre Doc'] + '|' + df['Número del Documento'].astype(str)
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

    # 2. Condiciones de pago mensual: [year, month, vendor_i, cond_i, total]
    cp_grp = df.groupby(['AÑO', 'MES_NUM', 'Nombre del Vendedor', 'Cond. Pago'], as_index=False)['Total Detalle'].sum()
    monthly_cond = [
        [int(r['AÑO']), int(r['MES_NUM']), v_idx[r['Nombre del Vendedor']], cp_idx[r['Cond. Pago']], round(float(r['Total Detalle']), 0)]
        for _, r in cp_grp.iterrows()
    ]

    # 3. Clientes por Año y Vendedor (completo!): [year, vendor_i, cod, nombre, total, qty, docs]
    # Unificar nombre mas reciente por codigo cliente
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

    # 4. Clientes unicos por año/mes (para KPI exacto de clientes activos con filtro año)
    yr_active_clients = {
        str(int(y)): int(sub['Código del Cliente'].nunique())
        for y, sub in df.groupby('AÑO')
    }
    yr_docs = {
        str(int(y)): int(sub['doc_key'].nunique())
        for y, sub in df.groupby('AÑO')
    }
    total_unique_clients = int(df['Código del Cliente'].nunique())
    total_unique_skus = int(df['Cod. Producto'].nunique())
    total_unique_docs = int(df['doc_key'].nunique())

    # 5. Productos (SKUs) por Año y Vendedor: guardamos Top 250 historicos + Top 120 por año por valor + Top 30 por unidades
    latest_pdesc = df.sort_values('Fecha_dt').groupby('Cod. Producto')['Desc. Producto'].last().to_dict()
    keep_skus = set(['YT58540'])
    top_global_val = df.groupby('Cod. Producto')['Total Detalle'].sum().nlargest(250).index
    keep_skus.update(top_global_val)
    top_global_qty = df.groupby('Cod. Producto')['Cantidad'].sum().nlargest(80).index
    keep_skus.update(top_global_qty)
    for _, sub in df.groupby('AÑO'):
        keep_skus.update(sub.groupby('Cod. Producto')['Total Detalle'].sum().nlargest(100).index)
        keep_skus.update(sub.groupby('Cod. Producto')['Cantidad'].sum().nlargest(30).index)

    p_df = df[df['Cod. Producto'].isin(keep_skus)]
    p_grp = p_df.groupby(['AÑO', 'Nombre del Vendedor', 'Cod. Producto'], as_index=False).agg(
        total=('Total Detalle', 'sum'),
        qty=('Cantidad', 'sum'),
        docs=('doc_key', 'nunique')
    )
    # Catalogo compacto de productos
    sku_list = sorted(list(keep_skus))
    sku_idx = {s: i for i, s in enumerate(sku_list)}
    sku_meta = [[s, latest_pdesc.get(s, s)] for s in sku_list]
    products = [
        [int(r['AÑO']), v_idx[r['Nombre del Vendedor']], sku_idx[r['Cod. Producto']],
         round(float(r['total']), 0), round(float(r['qty']), 2), int(r['docs'])]
        for _, r in p_grp.iterrows()
    ]

    # 6. Serie mensual de los Top 20 productos historicos + YT58540 para grafico SKU
    top_sku_trend = list(df.groupby('Cod. Producto')['Total Detalle'].sum().nlargest(25).index)
    if 'YT58540' not in top_sku_trend:
        top_sku_trend.append('YT58540')
    sku_m_df = df[df['Cod. Producto'].isin(top_sku_trend)]
    sm_grp = sku_m_df.groupby(['Cod. Producto', 'AÑO', 'MES_NUM'], as_index=False).agg(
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
            'total_unique_docs': total_unique_docs,
            'total_unique_clients': total_unique_clients,
            'total_unique_skus': total_unique_skus,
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
        'sku_meta': sku_meta,
        'products': products,
        'sku_monthly': sku_monthly
    }

    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    with open(out_path, 'w', encoding='utf-8') as f:
        json.dump(payload, f, ensure_ascii=False, separators=(',', ':'))
    print(f"OK -> {out_path} ({os.path.getsize(out_path):,} bytes) | {len(df):,} filas | ${df['Total Detalle'].sum():,.0f}")

def main():
    base_dir = sys.argv[1] if len(sys.argv) > 1 else 'datos_base'
    monthly_dir = sys.argv[2] if len(sys.argv) > 2 else 'datos_mensuales'
    out_path = sys.argv[3] if len(sys.argv) > 3 else 'data/dashboard_data.json'

    frames = []
    # Cargar base primero (prioridad 0)
    base_files = sorted(glob.glob(os.path.join(base_dir, '*.csv')) + glob.glob(os.path.join(base_dir, '*.xlsx')))
    for idx, p in enumerate(base_files):
        raw = read_tabular(p)
        if raw is not None and len(raw) > 0:
            frames.append(normalize_df(raw, source_priority=idx))
    # Cargar archivos mensuales (prioridad 1000+ en orden alfabetico/cronologico)
    monthly_files = sorted(glob.glob(os.path.join(monthly_dir, '*.csv')) + glob.glob(os.path.join(monthly_dir, '*.xlsx')))
    for idx, p in enumerate(monthly_files):
        raw = read_tabular(p)
        if raw is not None and len(raw) > 0:
            frames.append(normalize_df(raw, source_priority=1000 + idx))

    if not frames:
        print("No se encontraron archivos CSV/XLSX en datos_base/ ni datos_mensuales/. Nada que actualizar.")
        return

    full_df = pd.concat(frames, ignore_index=True)
    build_json(full_df, out_path)

if __name__ == '__main__':
    main()
