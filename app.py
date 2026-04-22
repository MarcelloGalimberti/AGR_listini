import streamlit as st
import pandas as pd
import numpy as np
from scipy import stats
import plotly.graph_objects as go
import plotly.express as px
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import FormulaRule
import io
import warnings
warnings.filterwarnings('ignore')

# ─────────────────────────────────────────────────────────────────────────────
# CONSTANTS
# ─────────────────────────────────────────────────────────────────────────────
# Config di default Ferrero (usata se non viene caricato un file di config)
_DEFAULT_FERRERO = {134,543,546,3003,3004,3008,3010,3015,3022,3107}
TODAY = pd.Timestamp.today().normalize()
D12M  = TODAY - pd.DateOffset(months=12)

BLUE  = "#1F4E79"
LBLUE = "#2E75B6"
GREEN = "#375623"

LOGO_B64 = "iVBORw0KGgoAAAANSUhEUgAAARIAAABZCAYAAADy36s4AAAAGXRFWHRTb2Z0d2FyZQBBZG9iZSBJbWFnZVJlYWR5ccllPAAAA4NpVFh0WE1MOmNvbS5hZG9iZS54bXAAAAAAADw/eHBhY2tldCBiZWdpbj0i77u/IiBpZD0iVzVNME1wQ2VoaUh6cmVTek5UY3prYzlkIj8+IDx4OnhtcG1ldGEgeG1sbnM6eD0iYWRvYmU6bnM6bWV0YS8iIHg6eG1wdGs9IkFkb2JlIFhNUCBDb3JlIDUuNi1jMTQ1IDc5LjE2MzQ5OSwgMjAxOC8wOC8xMy0xNjo0MDoyMiAgICAgICAgIj4gPHJkZjpSREYgeG1sbnM6cmRmPSJodHRwOi8vd3d3LnczLm9yZy8xOTk5LzAyLzIyLXJkZi1zeW50YXgtbnMjIj4gPHJkZjpEZXNjcmlwdGlvbiByZGY6YWJvdXQ9IiIgeG1sbnM6eG1wTU09Imh0dHA6Ly9ucy5hZG9iZS5jb20veGFwLzEuMC9tbS8iIHhtbG5zOnN0UmVmPSJodHRwOi8vbnMuYWRvYmUuY29tL3hhcC8xLjAvc1R5cGUvUmVzb3VyY2VSZWYjIiB4bWxuczp4bXA9Imh0dHA6Ly9ucy5hZG9iZS5jb20veGFwLzEuMC8iIHhtcE1NOk9yaWdpbmFsRG9jdW1lbnRJRD0ieG1wLmRpZDo0MjU4ZmVkZC03ZjM1LTQyNDEtODM5My03MzZmMDMwZjNkNjUiIHhtcE1NOkRvY3VtZW50SUQ9InhtcC5kaWQ6QzlBQzQ0ODk1RkI3MTFFQkEyNjZCODhDMTlDMDMzMDQiIHhtcE1NOkluc3RhbmNlSUQ9InhtcC5paWQ6QzlBQzQ0ODg1RkI3MTFFQkEyNjZCODhDMTlDMDMzMDQiIHhtcDpDcmVhdG9yVG9vbD0iQWRvYmUgUGhvdG9zaG9wIDIxLjAgKE1hY2ludG9zaCkiPiA8eG1wTU06RGVyaXZlZEZyb20gc3RSZWY6aW5zdGFuY2VJRD0ieG1wLmlpZDo0MzEzN2VhMS05NTlkLTEyNDItYTI1ZC02NjE5ZTIzNzMxMGQiIHN0UmVmOmRvY3VtZW50SUQ9ImFkb2JlOmRvY2lkOnBob3Rvc2hvcDplNTA5Y2Q0MS0xZjE0LWI2NDgtOTYwZi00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"

# ─────────────────────────────────────────────────────────────────────────────
# CONFIG HELPERS
# ─────────────────────────────────────────────────────────────────────────────
def _annuale_cutoffs(ref_date: pd.Timestamp, month: int, day: int):
    """Restituisce (cutoff_corrente, cutoff_precedente) per cut-off annuale MM/GG."""
    curr = pd.Timestamp(ref_date.year if (ref_date.month, ref_date.day) >= (month, day) else ref_date.year-1, month, day)
    prev = pd.Timestamp(curr.year-1, month, day)
    return curr, prev

def _parse_cutoff(val: str):
    """Interpreta il valore della colonna Data Cut-Off.
    Ritorna: ('annuale', month, day) | ('data_fissa', pd.Timestamp) | None
    """
    if not val or str(val).strip() == '':
        return None
    v = str(val).strip()
    # Formato annuale: 'GG/MM (annuale)' oppure 'DD/MM (annuale)'
    if 'annuale' in v.lower():
        parts = v.replace('(annuale)','').strip().split('/')
        if len(parts) == 2:
            try:
                d, m = int(parts[0]), int(parts[1])
                return ('annuale', m, d)
            except: pass
    # Formato data fissa: GG/MM/AAAA
    try:
        return ('data_fissa', pd.to_datetime(v, dayfirst=True))
    except: pass
    return None

def parse_config(config_bytes: bytes) -> dict:
    """Legge il foglio config_clienti dall'Excel e restituisce un dict
    {cod_cliente_int: {'date_col': 'DDT'|'Ordine', 'cutoff': parsed, 'nome': str}}.
    """
    try:
        cfg_df = pd.read_excel(io.BytesIO(config_bytes), sheet_name='config_clienti',
                               dtype={'Codice Cliente': str})
        # Normalizza nomi colonne (case-insensitive, strip)
        cfg_df.columns = [c.strip() for c in cfg_df.columns]
        config = {}
        for _, row in cfg_df.iterrows():
            try:
                cod = int(float(str(row['Codice Cliente']).strip()))
            except: continue
            date_col_raw = str(row.get('Colonna Data Riferimento','')).strip()
            date_col = 'DDT' if 'DDT' in date_col_raw.upper() or 'ULT' in date_col_raw.upper() else 'Ordine'
            cutoff_raw = str(row.get('Data Cut-Off', '')).strip()
            cutoff = _parse_cutoff(cutoff_raw) if cutoff_raw not in ('','nan') else None
            config[cod] = {
                'date_col': date_col,
                'cutoff':   cutoff,
                'nome':     str(row.get('Ragione Sociale',''))
            }
        return config
    except Exception as e:
        return {}

def default_config() -> dict:
    """Config di default: solo clienti Ferrero con DDT + cut-off 01/05 annuale."""
    return {cod: {'date_col':'DDT', 'cutoff':('annuale',5,1), 'nome':'Ferrero'}
            for cod in _DEFAULT_FERRERO}

def build_config_df(analisi: pd.DataFrame, config: dict) -> pd.DataFrame:
    """Genera il DataFrame config_clienti da includere nell'Excel scaricabile."""
    clienti = analisi[['Codice Cliente','Ragione Sociale']].drop_duplicates().copy()
    rows = []
    for _, r in clienti.iterrows():
        try: cod = int(float(r['Codice Cliente']))
        except: cod = -1
        cfg = config.get(cod, {'date_col':'Ordine','cutoff':None,'nome':''})
        if cfg['cutoff'] is None:
            cutoff_str = ''
        elif cfg['cutoff'][0] == 'annuale':
            cutoff_str = f"{cfg['cutoff'][2]:02d}/{cfg['cutoff'][1]:02d} (annuale)"
        else:
            cutoff_str = cfg['cutoff'][1].strftime('%d/%m/%Y')
        col_rif = 'Data Ultimo DDT' if cfg['date_col']=='DDT' else 'Data Ordine'
        note = ''
        if cfg['date_col']=='DDT': note = 'Usare Data Ultimo DDT come riferimento prezzo'
        if cfg['cutoff']:          note += (' | ' if note else '') + f"Cut-off: {cutoff_str}"
        rows.append({'Codice Cliente': r['Codice Cliente'], 'Ragione Sociale': r['Ragione Sociale'],
                     'Colonna Data Riferimento': col_rif, 'Data Cut-Off': cutoff_str, 'Note': note.strip(' |')})
    return pd.DataFrame(rows).sort_values('Ragione Sociale')

# ─────────────────────────────────────────────────────────────────────────────
# PIPELINE FUNCTIONS
# ─────────────────────────────────────────────────────────────────────────────
def iqr_filter(series, k=2.5):
    if len(series) < 4:
        return pd.Series(True, index=series.index)
    q1, q3 = series.quantile(0.25), series.quantile(0.75)
    iqr = q3 - q1
    if iqr == 0:
        med = series.median()
        if med == 0:
            return pd.Series(True, index=series.index)
        return (series >= med/10) & (series <= med*10)
    return (series >= q1 - k*iqr) & (series <= q3 + k*iqr)

@st.cache_data(show_spinner=False)
def run_pipeline(csv_bytes, config_bytes=None):
    """Processa il CSV e restituisce tutti i dataframe necessari.
    config_bytes: bytes del file Excel con foglio config_clienti (opzionale).
    """
    # Carica config
    if config_bytes is not None:
        config = parse_config(config_bytes)
    else:
        config = default_config()

    df = pd.read_csv(io.BytesIO(csv_bytes), sep=';', encoding='latin-1', low_memory=False)

    qta_ord_col  = [c for c in df.columns if 'rdinata' in c][0]
    qta_cons_col = [c for c in df.columns if 'nsegnata' in c][0]

    df['Prezzo_num'] = pd.to_numeric(df['Prezzo'].astype(str).str.replace(',','.').str.strip(), errors='coerce')
    df['Qta_num']    = pd.to_numeric(df[qta_ord_col].astype(str).str.replace('.','').str.replace(',','.').str.strip(), errors='coerce')
    df['capoconto']  = df['Codice Articolo'].astype(str).str[:5]
    df['Data Ordine_dt'] = pd.to_datetime(df['Data Ordine'],   format='%d/%m/%Y', errors='coerce')
    df['Data Ult_dt']    = pd.to_datetime(df['Data Ult. DDt'], format='%d/%m/%Y', errors='coerce')
    df['anno_mese']      = df['Data Ordine_dt'].dt.to_period('M').astype(str)

    df['cod_int'] = pd.to_numeric(df['Codice Cliente'], errors='coerce')

    # Data riferimento per riga: DDT se il cliente è in config con date_col='DDT', altrimenti Ordine
    ddt_clients = {cod for cod, cfg in config.items() if cfg['date_col'] == 'DDT'}
    is_ddt = df['cod_int'].isin(ddt_clients)
    df['data_rif'] = pd.to_datetime(np.where(is_ddt, df['Data Ult_dt'], df['Data Ordine_dt']))
    df['anomalo']      = df['Prezzo_num'] < 0.001
    df['flag_cutoff']  = df['cod_int'].apply(lambda c: int(c) in config if pd.notna(c) else False)
    df['flag_ferrero'] = df['cod_int'].isin(_DEFAULT_FERRERO)  # mantenuto per backward compat.

    df_clean = df[~df['anomalo'] & df['Prezzo_num'].notna() & (df['Prezzo_num'] > 0)].copy()

    # Qtà totale capoconto per ordine
    qta_cap = (df_clean.groupby(['cod_int','capoconto','Numero Ordine'])['Qta_num']
               .sum().reset_index().rename(columns={'Qta_num':'Qta_cap_ordine'}))
    df_clean = df_clean.merge(qta_cap, on=['cod_int','capoconto','Numero Ordine'], how='left')

    # IQR outlier per prezzo — due livelli:
    # 1) articolo-livello (>= 3 osservazioni): IQR k=2.5
    # 2) capoconto-livello (< 3 osservazioni): bounds capoconto k=3.0 come fallback
    #    → cattura prezzi anomali anche per articoli con pochi ordini (es. prezzo 500)
    df_clean['outlier_prezzo'] = False

    # Pre-calcolo bounds capoconto per il fallback
    cap_bounds = {}
    for (cod, cap), grp_cap in df_clean.groupby(['cod_int', 'capoconto']):
        prices = grp_cap['Prezzo_num'].dropna()
        if len(prices) >= 4:
            q1, q3 = prices.quantile(0.25), prices.quantile(0.75)
            iqr = q3 - q1
            if iqr > 0:
                cap_bounds[(cod, cap)] = (q1 - 3.0 * iqr, q3 + 3.0 * iqr)
            else:
                med = prices.median()
                if med > 0:
                    cap_bounds[(cod, cap)] = (med / 10.0, med * 10.0)

    for (cod, cap, art), grp in df_clean.groupby(['cod_int', 'capoconto', 'Codice Articolo']):
        if len(grp) >= 3:
            # Controllo articolo-livello
            mask = iqr_filter(grp['Prezzo_num'], k=2.5)
            df_clean.loc[grp.index[~mask], 'outlier_prezzo'] = True
        elif (cod, cap) in cap_bounds:
            # Fallback capoconto-livello per articoli con < 3 ordini
            lo, hi = cap_bounds[(cod, cap)]
            mask = (grp['Prezzo_num'] >= lo) & (grp['Prezzo_num'] <= hi)
            df_clean.loc[grp.index[~mask], 'outlier_prezzo'] = True

    # ── STORICO ──────────────────────────────────────────────────────────────
    storico = df_clean[['Ragione Sociale','cod_int','capoconto','Codice Articolo',
                         'Desc Articolo 1','Numero Ordine','data_rif',
                         'Prezzo_num','Qta_num','Qta_cap_ordine','outlier_prezzo','flag_ferrero']].copy()
    storico.columns = ['Ragione Sociale','Codice Cliente','capoconto','Codice Articolo',
                       'Descrizione','Numero Ordine','Data Riferimento',
                       'Prezzo','Qta Art.','Qta Cap./Ordine','Outlier','Ferrero']
    storico['Codice Cliente'] = storico['Codice Cliente'].apply(lambda x: str(int(x)) if pd.notna(x) else '')
    storico['Data Riferimento'] = pd.to_datetime(storico['Data Riferimento'])
    storico = storico.sort_values(['Ragione Sociale','capoconto','Codice Articolo','Data Riferimento'])

    # ── ANALISI PER (CLIENTE + CAPOCONTO + ARTICOLO) ──────────────────────────
    KEY = ['Ragione Sociale','cod_int','capoconto','Codice Articolo']
    records = []
    for key, grp_all in df_clean.groupby(KEY, sort=False):
        rs, cc, cap, art = key
        grp_stat = grp_all[~grp_all['outlier_prezzo']].copy()
        if len(grp_stat) == 0:
            grp_stat = grp_all.copy()

        grp_all  = grp_all.sort_values('data_rif')
        grp_stat = grp_stat.sort_values('data_rif')
        cod_int_val = int(cc) if pd.notna(cc) else -1
        cli_cfg     = config.get(cod_int_val, None)
        is_ferr     = cc in _DEFAULT_FERRERO

        desc1 = grp_all['Desc Articolo 1'].dropna().iloc[-1] if grp_all['Desc Articolo 1'].notna().any() else ''
        n_ordini = grp_all['Numero Ordine'].nunique()
        n_outlier_grp = int(grp_all['outlier_prezzo'].sum())
        last_row = grp_all.iloc[-1]
        ultimo_prezzo = last_row['Prezzo_num']
        data_ultimo   = last_row['data_rif']
        data_primo    = grp_all.iloc[0]['data_rif']

        # YoY: si calcola per qualsiasi cliente con cut-off configurato
        p_curr = p_prev = var_yoy = np.nan
        if cli_cfg and cli_cfg.get('cutoff'):
            cutoff_cfg = cli_cfg['cutoff']
            if cutoff_cfg[0] == 'annuale':
                co_curr, co_prev = _annuale_cutoffs(TODAY, cutoff_cfg[1], cutoff_cfg[2])
            else:  # data_fissa
                co_curr = cutoff_cfg[1]
                co_prev = pd.Timestamp(co_curr.year-1, co_curr.month, co_curr.day)
            gc = grp_stat[grp_stat['data_rif'] >= co_curr]
            gp = grp_stat[(grp_stat['data_rif'] >= co_prev) & (grp_stat['data_rif'] < co_curr)]
            p_curr = gc['Prezzo_num'].mean() if len(gc) else np.nan
            p_prev = gp['Prezzo_num'].mean() if len(gp) else np.nan
            var_yoy = ((p_curr-p_prev)/p_prev*100) if pd.notna(p_prev) and p_prev!=0 else np.nan

        grp_12m  = grp_stat[grp_stat['data_rif'] >= D12M]
        media_12m = grp_12m['Prezzo_num'].mean() if len(grp_12m) else np.nan
        media_3   = grp_stat.tail(3)['Prezzo_num'].mean() if len(grp_stat) else np.nan
        prezzi_s  = grp_stat['Prezzo_num'].values
        p_min = prezzi_s.min() if len(prezzi_s) else np.nan
        p_max = prezzi_s.max() if len(prezzi_s) else np.nan
        var_pct = (p_max-p_min)/p_min*100 if (p_min and p_min>0) else np.nan

        corr_pq = p_val = np.nan
        flag_corr = ''
        grp_ord = (grp_stat.groupby('Numero Ordine')
                   .agg(prezzo_medio=('Prezzo_num','mean'), qta_cap=('Qta_cap_ordine','first'))
                   .reset_index())
        if len(grp_ord) >= 4 and grp_ord['qta_cap'].std() > 0:
            try:
                corr_pq, p_val = stats.pearsonr(grp_ord['qta_cap'], grp_ord['prezzo_medio'])
                if pd.notna(corr_pq):
                    if   corr_pq <= -0.4 and p_val <= 0.1: flag_corr = 'NEGATIVA'
                    elif corr_pq >=  0.4 and p_val <= 0.1: flag_corr = 'POSITIVA'
            except: pass

        records.append({
            'Ragione Sociale': rs, 'Codice Cliente': str(int(cc)) if pd.notna(cc) else '',
            'capoconto': cap, 'Codice Articolo': art, 'Descrizione': desc1,
            'N. Ordini': n_ordini, 'N. Outlier': n_outlier_grp,
            'Data Primo Rif.': data_primo, 'Data Ultimo Rif.': data_ultimo,
            'Ultimo Prezzo': round(ultimo_prezzo,6),
            'Media 12 Mesi': round(media_12m,6) if pd.notna(media_12m) else np.nan,
            'Media 3 Ordini': round(media_3,6) if pd.notna(media_3) else np.nan,
            'Prezzo Min': round(p_min,6) if pd.notna(p_min) else np.nan,
            'Prezzo Max': round(p_max,6) if pd.notna(p_max) else np.nan,
            'Var% Min-Max': round(var_pct,2) if pd.notna(var_pct) else np.nan,
            'Qta Media Cap./Ord': round(grp_stat['Qta_cap_ordine'].mean(),0) if len(grp_stat) else np.nan,
            'Qta Totale': round(grp_all['Qta_num'].sum(),0),
            'Corr. P/Q': round(corr_pq,3) if pd.notna(corr_pq) else np.nan,
            'P-value': round(p_val,3) if pd.notna(p_val) else np.nan,
            'Flag Corr.': flag_corr,
            'P. Periodo Corrente': round(p_curr,6) if pd.notna(p_curr) else np.nan,
            'P. Periodo Prec.': round(p_prev,6) if pd.notna(p_prev) else np.nan,
            'Var% YoY': round(var_yoy,2) if pd.notna(var_yoy) else np.nan,
            'Flag Cutoff': 'SI' if cli_cfg and cli_cfg.get('cutoff') else '',
            'Flag Ferrero': 'SI' if is_ferr else '',
        })

    analisi = pd.DataFrame(records).sort_values(['Ragione Sociale','capoconto','Codice Articolo'])

    # ── CAPOCONTO MULTI-CLIENTE ───────────────────────────────────────────────
    cap_cli = (analisi[analisi['Ultimo Prezzo'].notna() & (analisi['Ultimo Prezzo']>0)]
               .groupby('capoconto')
               .agg(n_clienti=('Ragione Sociale','nunique'),
                    n_articoli=('Codice Articolo','nunique'),
                    clienti=('Ragione Sociale', lambda x: ' | '.join(sorted(x.unique()[:8]))),
                    prezzo_min=('Ultimo Prezzo','min'),
                    prezzo_max=('Ultimo Prezzo','max'))
               .reset_index())
    cap_cli = cap_cli[cap_cli['prezzo_min']>0].copy()
    cap_cli['Spread %'] = ((cap_cli['prezzo_max']-cap_cli['prezzo_min'])/cap_cli['prezzo_min']*100).round(2)
    cap_cli = cap_cli[cap_cli['n_clienti']>1].sort_values('n_clienti', ascending=False)

    # Stats di riepilogo
    stats_dict = {
        'righe': len(df), 'clienti': df['Ragione Sociale'].nunique(),
        'articoli': df['Codice Articolo'].nunique(), 'capoconto': df['capoconto'].nunique(),
        'ordini': df['Numero Ordine'].nunique(), 'anomali': int(df['anomalo'].sum()),
        'outlier_iqr': int(df_clean['outlier_prezzo'].sum()),
        'data_estrazione': str(df['Data Estrazione'].iloc[0]) if 'Data Estrazione' in df.columns else '',
    }

    return storico, analisi, cap_cli, stats_dict, config

# ─────────────────────────────────────────────────────────────────────────────
# EXCEL EXPORT HELPERS
# ─────────────────────────────────────────────────────────────────────────────
def df_to_excel_bytes(dfs_sheets: dict) -> bytes:
    """Converte dict {sheet_name: df} in bytes Excel con formattazione base."""
    buf = io.BytesIO()
    H_BLU = PatternFill('solid', fgColor='1F4E79')
    H_GRN = PatternFill('solid', fgColor='375623')
    HFONT = Font(name='Arial', bold=True, color='FFFFFF', size=10)
    BFONT = Font(name='Arial', size=9)
    th  = Side(style='thin', color='BFBFBF')
    BRD = Border(left=th, right=th, top=th, bottom=th)

    with pd.ExcelWriter(buf, engine='openpyxl') as writer:
        for sname, df in dfs_sheets.items():
            df.to_excel(writer, sheet_name=sname[:31], index=False)

    buf.seek(0)
    from openpyxl import load_workbook
    wb = load_workbook(buf)
    fills = [H_BLU, H_GRN] + [H_BLU]*(len(dfs_sheets)-2)
    for ws, fill in zip(wb.worksheets, fills):
        for cell in ws[1]:
            cell.font=HFONT; cell.fill=fill
            cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
            cell.border=BRD
        ws.row_dimensions[1].height = 28
        ws.freeze_panes = 'A2'
        ws.auto_filter.ref = ws.dimensions
        for i in range(1, ws.max_column+1):
            ws.column_dimensions[get_column_letter(i)].width = 16
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()

def build_fasce_volume(storico: pd.DataFrame, clienti_sel: list) -> pd.DataFrame:
    """Per ogni (cliente, capoconto, articolo) calcola prezzi medi per fascia di volume (bassa/media/alta)."""
    df_s = storico[storico['Ragione Sociale'].isin(clienti_sel) & ~storico['Outlier']].copy()
    df_ord = (df_s.groupby(['Ragione Sociale','capoconto','Codice Articolo','Numero Ordine'])
              .agg(prezzo_medio=('Prezzo','mean'), qta_cap=('Qta Cap./Ordine','first'))
              .reset_index())
    rows = []
    for (rs, cap, art), grp in df_ord.groupby(['Ragione Sociale','capoconto','Codice Articolo']):
        if len(grp) < 3:
            rows.append({'Ragione Sociale': rs, 'capoconto': cap, 'Codice Articolo': art,
                         'P. Fascia Bassa': np.nan, 'P. Fascia Media': np.nan, 'P. Fascia Alta': np.nan,
                         'Qta Fascia Bassa (<=)': np.nan, 'Qta Fascia Alta (>)': np.nan})
            continue
        q1 = grp['qta_cap'].quantile(0.33)
        q3 = grp['qta_cap'].quantile(0.67)
        low  = grp[grp['qta_cap'] <= q1]['prezzo_medio']
        mid  = grp[(grp['qta_cap'] > q1) & (grp['qta_cap'] <= q3)]['prezzo_medio']
        high = grp[grp['qta_cap'] > q3]['prezzo_medio']
        rows.append({
            'Ragione Sociale': rs, 'capoconto': cap, 'Codice Articolo': art,
            'P. Fascia Bassa': round(low.mean(), 6)  if len(low)  else np.nan,
            'P. Fascia Media': round(mid.mean(), 6)  if len(mid)  else np.nan,
            'P. Fascia Alta':  round(high.mean(), 6) if len(high) else np.nan,
            'Qta Fascia Bassa (<=)': round(q1, 0),
            'Qta Fascia Alta (>)':   round(q3, 0),
        })
    return pd.DataFrame(rows)

def build_listino_excel(analisi: pd.DataFrame, storico: pd.DataFrame, clienti_sel: list) -> bytes:
    """Genera il listino Excel per i clienti selezionati con fasce di volume."""
    df_sel = analisi[analisi['Ragione Sociale'].isin(clienti_sel)].copy()
    df_sel = df_sel[[
        'Ragione Sociale','capoconto','Codice Articolo','Descrizione',
        'N. Ordini','Ultimo Prezzo','Media 12 Mesi','Media 3 Ordini',
        'Prezzo Min','Prezzo Max','Var% Min-Max',
        'Qta Media Cap./Ord','Data Primo Rif.','Data Ultimo Rif.',
        'Flag Ferrero','Var% YoY','Flag Corr.'
    ]].copy()
    for dc in ['Data Primo Rif.','Data Ultimo Rif.']:
        df_sel[dc] = pd.to_datetime(df_sel[dc], errors='coerce').dt.strftime('%d/%m/%Y').fillna('')

    fasce = build_fasce_volume(storico, clienti_sel)
    df_sel = df_sel.merge(fasce, on=['Ragione Sociale','capoconto','Codice Articolo'], how='left')

    sheets = {}
    sheets['listino_completo'] = df_sel
    for cli in clienti_sel:
        sname = cli[:28].strip()
        sheets[sname] = df_sel[df_sel['Ragione Sociale']==cli].drop(columns=['Ragione Sociale'])

    return df_to_excel_bytes(sheets)

# ─────────────────────────────────────────────────────────────────────────────
# CHART HELPERS
# ─────────────────────────────────────────────────────────────────────────────
def chart_storico(df_s: pd.DataFrame, toggle: str, title: str) -> go.Figure:
    """Grafico storico prezzi per ordine o mensile."""
    df_s = df_s.copy()
    df_s['Data Riferimento'] = pd.to_datetime(df_s['Data Riferimento'])
    df_ok  = df_s[~df_s['Outlier']]
    df_out = df_s[df_s['Outlier']]

    if toggle == 'Mensile':
        df_ok['mese'] = df_ok['Data Riferimento'].dt.to_period('M').dt.to_timestamp()
        agg = df_ok.groupby('mese').agg(Prezzo=('Prezzo','mean'), Qta=('Qta Cap./Ordine','sum')).reset_index()
        fig = go.Figure()
        fig.add_trace(go.Bar(x=agg['mese'], y=agg['Qta'], name='Qtà Cap./Ordine',
                             yaxis='y2', marker_color='#BDD7EE', opacity=0.6))
        fig.add_trace(go.Scatter(x=agg['mese'], y=agg['Prezzo'], name='Prezzo medio mensile',
                                 mode='lines+markers', line=dict(color=LBLUE, width=2.5),
                                 marker=dict(size=7)))
    else:
        fig = go.Figure()
        fig.add_trace(go.Bar(x=df_ok['Data Riferimento'], y=df_ok['Qta Cap./Ordine'],
                             name='Qtà Cap./Ordine', yaxis='y2', marker_color='#BDD7EE', opacity=0.6))
        fig.add_trace(go.Scatter(x=df_ok['Data Riferimento'], y=df_ok['Prezzo'],
                                 name='Prezzo', mode='lines+markers',
                                 line=dict(color=LBLUE, width=2), marker=dict(size=6),
                                 text=df_ok['Numero Ordine'], hovertemplate='%{x|%d/%m/%Y}<br>Prezzo: €%{y:.4f}<br>Ordine: %{text}<extra></extra>'))
        if len(df_out):
            fig.add_trace(go.Scatter(x=df_out['Data Riferimento'], y=df_out['Prezzo'],
                                     name='Outlier (escluso da stat.)', mode='markers',
                                     marker=dict(color='#FF6B6B', size=9, symbol='x')))

    # Ultima riga = prezzo di riferimento
    if len(df_ok):
        last = df_ok.sort_values('Data Riferimento').iloc[-1]
        fig.add_hline(y=last['Prezzo'], line_dash='dash', line_color='#C00000', line_width=1.5,
                      annotation_text=f"Ultimo: €{last['Prezzo']:.4f}", annotation_position='top right')
    d12 = TODAY - pd.DateOffset(months=12)
    media_12m = df_ok[df_ok['Data Riferimento'] >= d12]['Prezzo'].mean()
    if pd.notna(media_12m):
        fig.add_hline(y=media_12m, line_dash='dot', line_color='#7030A0', line_width=1.5,
                      annotation_text=f"Media 12m: €{media_12m:.4f}", annotation_position='bottom right')

    fig.update_layout(
        title=title, height=420, hovermode='x unified',
        legend=dict(orientation='h', yanchor='bottom', y=1.02),
        yaxis=dict(title='Prezzo (€)', tickformat='.4f'),
        yaxis2=dict(title='Qtà', overlaying='y', side='right', showgrid=False),
        xaxis=dict(title=''), margin=dict(l=60,r=80,t=60,b=40),
        plot_bgcolor='#F8F9FA', paper_bgcolor='white'
    )
    return fig

def chart_cross_cliente(df_a: pd.DataFrame, cap: str) -> go.Figure:
    """Bar chart prezzi per cliente per un dato capoconto."""
    df_c = df_a[df_a['capoconto']==cap].copy()
    df_c = df_c.sort_values('Ultimo Prezzo', ascending=True)
    colors = ['#FFEB9C' if f=='SI' else LBLUE for f in df_c['Flag Ferrero']]
    fig = go.Figure(go.Bar(
        x=df_c['Ragione Sociale'], y=df_c['Ultimo Prezzo'],
        marker_color=colors, text=df_c['Ultimo Prezzo'].apply(lambda v: f'€{v:.4f}'),
        textposition='outside', hovertemplate='%{x}<br>Prezzo: €%{y:.4f}<extra></extra>'
    ))
    fig.update_layout(height=380, title=f'Prezzi per cliente — capoconto {cap}',
                      yaxis=dict(title='Ultimo Prezzo (€)', tickformat='.4f'),
                      xaxis=dict(tickangle=-30), plot_bgcolor='#F8F9FA',
                      paper_bgcolor='white', margin=dict(l=60,r=40,t=50,b=100))
    return fig

def chart_scatter_vp(df_s: pd.DataFrame, cap: str, cliente: str | None) -> go.Figure:
    """Scatter prezzo vs qtà capoconto/ordine per un dato capoconto."""
    mask = df_s['capoconto']==cap
    if cliente:
        mask &= df_s['Ragione Sociale']==cliente
    df_c = df_s[mask & ~df_s['Outlier']].copy()
    df_c = df_c.groupby(['Ragione Sociale','Numero Ordine']).agg(
        Prezzo=('Prezzo','mean'), Qta=('Qta Cap./Ordine','first'),
        Data=('Data Riferimento','max')).reset_index()

    colors = px.colors.qualitative.Set2
    clienti = df_c['Ragione Sociale'].unique()
    fig = go.Figure()
    for i, cli in enumerate(clienti):
        d = df_c[df_c['Ragione Sociale']==cli]
        fig.add_trace(go.Scatter(
            x=d['Qta'], y=d['Prezzo'], mode='markers', name=cli,
            marker=dict(size=9, color=colors[i % len(colors)]),
            hovertemplate='%{customdata}<br>Qtà: %{x:,.0f}<br>Prezzo: €%{y:.4f}<extra></extra>',
            customdata=d['Numero Ordine']))
        # Trendline se >= 4 punti
        if len(d) >= 4:
            try:
                m, b, r, p, _ = stats.linregress(d['Qta'], d['Prezzo'])
                xr = np.linspace(d['Qta'].min(), d['Qta'].max(), 50)
                fig.add_trace(go.Scatter(x=xr, y=m*xr+b, mode='lines', showlegend=False,
                                         line=dict(color=colors[i%len(colors)], dash='dash', width=1.5)))
            except: pass

    fig.update_layout(height=420, title=f'Prezzo vs Qtà capoconto — {cap}',
                      xaxis=dict(title='Qtà totale capoconto nell\'ordine', tickformat=',.0f'),
                      yaxis=dict(title='Prezzo medio (€)', tickformat='.4f'),
                      hovermode='closest', plot_bgcolor='#F8F9FA', paper_bgcolor='white',
                      margin=dict(l=60,r=40,t=50,b=40))
    return fig

# ─────────────────────────────────────────────────────────────────────────────
# APP LAYOUT
# ─────────────────────────────────────────────────────────────────────────────
st.set_page_config(page_title='Listino Prezzi', layout='wide')

st.markdown(f"""
<style>
  .block-container {{padding-top: 2.5rem; padding-bottom: 2rem;}}
  .metric-card {{background:#F0F4F8;border-radius:8px;padding:14px 18px;text-align:center;margin-bottom:4px;}}
  .metric-val  {{font-size:1.6rem;font-weight:700;color:{BLUE};line-height:1.2;}}
  .metric-lbl  {{font-size:.8rem;color:#555;margin-top:4px;}}
  div[data-testid="stTabs"] button {{font-size:0.95rem;font-weight:600;}}
  div[data-testid="stTabs"] {{margin-top: 0.5rem;}}
  section[data-testid="stSidebar"] .block-container {{padding-top: 2rem;}}
  img {{border-radius: 0 !important;}}
</style>
""", unsafe_allow_html=True)

_col_title, _col_logo = st.columns([5, 1])
with _col_title:
    st.title('Listino Prezzi — Analisi Cartotecnica')
with _col_logo:
    st.markdown('<div style="padding-top:0.6rem;">', unsafe_allow_html=True)
    st.image('LOGO-Artigrafiche_Italia.png', use_container_width=True)
    st.markdown('</div>', unsafe_allow_html=True)

# ── SIDEBAR ───────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown(f'<h2 style="color:{BLUE};margin-bottom:0">Listino Prezzi</h2>', unsafe_allow_html=True)
    st.caption('Analisi prezzi cartotecnica')
    st.divider()

    # ── 1. CSV ────────────────────────────────────────────────────────────────
    st.subheader('1. File CSV (dati)')
    uploaded = st.file_uploader('Carica file CSV', type='csv', key='csv_upload')
    if uploaded:
        if 'csv_bytes' not in st.session_state or st.session_state.get('csv_name') != uploaded.name:
            st.session_state['csv_bytes'] = uploaded.read()
            st.session_state['csv_name']  = uploaded.name
            for k in ['storico','analisi','cap_cli','stats','config']:
                st.session_state.pop(k, None)
        st.success(f'{uploaded.name} caricato')

    # ── 2. CONFIG (opzionale) ─────────────────────────────────────────────────
    st.subheader('2. Config clienti (opzionale)')
    st.caption('Carica il `listino_master.xlsx` dopo aver modificato il foglio `config_clienti`.')
    uploaded_cfg = st.file_uploader('Carica Excel config', type=['xlsx','xls'], key='cfg_upload')
    if uploaded_cfg:
        if 'cfg_bytes' not in st.session_state or st.session_state.get('cfg_name') != uploaded_cfg.name:
            st.session_state['cfg_bytes'] = uploaded_cfg.read()
            st.session_state['cfg_name']  = uploaded_cfg.name
            for k in ['storico','analisi','cap_cli','stats','config']:
                st.session_state.pop(k, None)
        cfg_preview = parse_config(st.session_state['cfg_bytes'])
        n_special = len(cfg_preview)
        st.success(f'{uploaded_cfg.name} — {n_special} clienti con logica speciale')
    else:
        st.info('Non caricato — logica di default (solo Ferrero)')

    # ── ESEGUI PIPELINE ───────────────────────────────────────────────────────
    if 'csv_bytes' in st.session_state and 'storico' not in st.session_state:
        cfg_bytes = st.session_state.get('cfg_bytes', None)
        with st.spinner('Elaborazione pipeline…'):
            st.session_state['storico'], st.session_state['analisi'], \
            st.session_state['cap_cli'], st.session_state['stats'], \
            st.session_state['config'] = run_pipeline(st.session_state['csv_bytes'], cfg_bytes)
        st.success('Pipeline completata')

    if 'stats' in st.session_state:
        s = st.session_state['stats']
        cfg = st.session_state.get('config', {})
        st.divider()
        st.caption(f"Estrazione: {s['data_estrazione']}")
        st.caption(f"{s['righe']:,} righe · {s['clienti']} clienti · {s['articoli']:,} articoli")
        st.caption(f"{s['capoconto']:,} capoconto · {s['ordini']:,} ordini")
        st.caption(f"{s['anomali']} prezzi anomali · {s['outlier_iqr']} outlier IQR")
        n_cutoff = sum(1 for v in cfg.values() if v.get('cutoff'))
        n_ddt    = sum(1 for v in cfg.values() if v.get('date_col')=='DDT')
        if cfg:
            st.caption(f"Config: {n_ddt} clienti con DDT · {n_cutoff} con cut-off")

# ── MAIN AREA ─────────────────────────────────────────────────────────────────
if 'storico' not in st.session_state:
    st.info('Carica il file CSV dalla barra laterale per iniziare.')
    st.stop()

storico = st.session_state['storico']
analisi = st.session_state['analisi']
cap_cli = st.session_state['cap_cli']
config  = st.session_state.get('config', default_config())

tab_pipe, tab_rice, tab_cross, tab_vp, tab_exp = st.tabs([
    'Pipeline', 'Ricerca Prezzi', 'Cross-Cliente', 'Volume / Prezzo', 'Export Listino'
])

# ══════════════════════════════════════════════════════════════════════════════
# TAB 1 — PIPELINE
# ══════════════════════════════════════════════════════════════════════════════
with tab_pipe:
    st.subheader('Pipeline — da CSV a Excel')
    s = st.session_state['stats']
    c1,c2,c3,c4 = st.columns(4)
    for col, val, lbl in [
        (c1, f"{s['righe']:,}",    'Righe totali'),
        (c2, str(s['clienti']),    'Clienti'),
        (c3, f"{s['articoli']:,}", 'Codici articolo'),
        (c4, f"{s['capoconto']:,}",'Capoconto'),
    ]:
        col.markdown(f'<div class="metric-card"><div class="metric-val">{val}</div>'
                     f'<div class="metric-lbl">{lbl}</div></div>', unsafe_allow_html=True)

    st.markdown('---')
    c_l, c_r = st.columns(2)

    with c_l:
        st.markdown('**Scarica listino_master.xlsx**')
        st.caption('Dataset pulito con capoconto, Data Riferimento calcolata, flag anomali e config clienti.')
        master_out = analisi.copy()
        for dc in ['Data Primo Rif.','Data Ultimo Rif.']:
            master_out[dc] = pd.to_datetime(master_out[dc], errors='coerce').dt.strftime('%d/%m/%Y').fillna('')
        cfg_df = build_config_df(analisi, config)
        bytes_master = df_to_excel_bytes({'analisi_prezzi': master_out, 'config_clienti': cfg_df})
        st.download_button('Download listino_master.xlsx', bytes_master,
                           file_name='listino_master.xlsx', mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

    with c_r:
        st.markdown('**Scarica analisi_prezzi.xlsx**')
        st.caption('Analisi completa per cliente/capoconto/articolo con statistiche, correlazioni e storico.')
        stor_out = storico.copy()
        stor_out['Data Riferimento'] = pd.to_datetime(stor_out['Data Riferimento']).dt.strftime('%d/%m/%Y')
        stor_out['Outlier'] = stor_out['Outlier'].map({True:'SI',False:''})
        stor_out['Ferrero'] = stor_out['Ferrero'].map({True:'SI',False:''})
        bytes_analisi = df_to_excel_bytes({'analisi_prezzi': master_out, 'storico_prezzi': stor_out})
        st.download_button('Download analisi_prezzi.xlsx', bytes_analisi,
                           file_name='analisi_prezzi.xlsx', mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

# ══════════════════════════════════════════════════════════════════════════════
# TAB 2 — RICERCA PREZZI
# ══════════════════════════════════════════════════════════════════════════════
with tab_rice:
    st.subheader('Ricerca Prezzi')
    f1, f2, f3 = st.columns([2,2,1])

    with f1:
        search_mode = st.radio('Cerca per', ['Cliente','Capoconto'], horizontal=True, key='search_mode')
    with f2:
        if search_mode == 'Cliente':
            clienti_list = sorted(analisi['Ragione Sociale'].unique())
            cliente_sel = st.selectbox('Cliente', clienti_list, key='rice_cliente')
            caps = sorted(analisi[analisi['Ragione Sociale']==cliente_sel]['capoconto'].unique())
            cap_sel = st.selectbox('Capoconto', ['(tutti)'] + caps, key='rice_cap')
        else:
            caps_all = sorted(analisi['capoconto'].unique())
            cap_sel_direct = st.selectbox('Capoconto', caps_all, key='rice_cap_direct')
            clienti_for_cap = sorted(analisi[analisi['capoconto']==cap_sel_direct]['Ragione Sociale'].unique())
            cliente_sel = st.selectbox('Cliente', ['(tutti)'] + clienti_for_cap, key='rice_cli_direct')
            cap_sel = cap_sel_direct
    with f3:
        toggle = st.radio('Granularità', ['Per ordine','Mensile'], key='toggle_gran')

    # Filtro articoli
    if search_mode == 'Cliente':
        df_filter = analisi[analisi['Ragione Sociale']==cliente_sel]
        if cap_sel != '(tutti)':
            df_filter = df_filter[df_filter['capoconto']==cap_sel]
    else:
        df_filter = analisi[analisi['capoconto']==cap_sel_direct]
        if cliente_sel != '(tutti)':
            df_filter = df_filter[df_filter['Ragione Sociale']==cliente_sel]

    arts = sorted(df_filter['Codice Articolo'].unique())
    art_sel = st.selectbox('Codice Articolo', ['(tutti)'] + arts, key='rice_art')

    # Storico per i filtri selezionati
    s_mask = pd.Series(True, index=storico.index)
    if search_mode == 'Cliente':
        s_mask &= storico['Ragione Sociale']==cliente_sel
        if cap_sel != '(tutti)': s_mask &= storico['capoconto']==cap_sel
    else:
        s_mask &= storico['capoconto']==cap_sel_direct
        if cliente_sel != '(tutti)': s_mask &= storico['Ragione Sociale']==cliente_sel
    if art_sel != '(tutti)': s_mask &= storico['Codice Articolo']==art_sel
    df_stor_sel = storico[s_mask].copy()

    if len(df_stor_sel) == 0:
        st.warning('Nessun dato per i filtri selezionati.')
    else:
        # KPI cards
        df_kpi = df_stor_sel[~df_stor_sel['Outlier']].sort_values('Data Riferimento')
        k1,k2,k3,k4,k5 = st.columns(5)
        ultimo_p = df_kpi.iloc[-1]['Prezzo'] if len(df_kpi) else np.nan
        d12 = TODAY - pd.DateOffset(months=12)
        med12 = df_kpi[df_kpi['Data Riferimento']>=d12]['Prezzo'].mean()
        med3  = df_kpi.tail(3)['Prezzo'].mean()
        n_ord = df_kpi['Numero Ordine'].nunique()
        data_ult = df_kpi.iloc[-1]['Data Riferimento'].strftime('%d/%m/%Y') if len(df_kpi) else '-'
        for col, val, lbl in [
            (k1, f"€{ultimo_p:.4f}" if pd.notna(ultimo_p) else '-', f'Ultimo prezzo\n{data_ult}'),
            (k2, f"€{med12:.4f}"    if pd.notna(med12)    else '-', 'Media 12 mesi'),
            (k3, f"€{med3:.4f}"     if pd.notna(med3)     else '-', 'Media 3 ordini'),
            (k4, str(n_ord), 'N. ordini'),
            (k5, str(df_stor_sel['Outlier'].sum()), 'Outlier esclusi'),
        ]:
            col.markdown(f'<div class="metric-card"><div class="metric-val">{val}</div>'
                         f'<div class="metric-lbl">{lbl}</div></div>', unsafe_allow_html=True)

        st.plotly_chart(chart_storico(df_stor_sel, toggle, ''), use_container_width=True)

        with st.expander('Dettaglio ordini'):
            show = df_stor_sel[['Ragione Sociale','Numero Ordine','Data Riferimento',
                                 'Codice Articolo','Descrizione','Prezzo',
                                 'Qta Art.','Qta Cap./Ordine','Outlier']].copy()
            show['Data Riferimento'] = show['Data Riferimento'].dt.strftime('%d/%m/%Y')
            show['Outlier'] = show['Outlier'].map({True:'SI',False:''})
            st.dataframe(show, hide_index=True, use_container_width=True)

# ══════════════════════════════════════════════════════════════════════════════
# TAB 3 — CROSS-CLIENTE
# ══════════════════════════════════════════════════════════════════════════════
with tab_cross:
    st.subheader('Confronto Cross-Cliente')
    c_sx, c_dx = st.columns([1,3])

    with c_sx:
        st.markdown('**Capoconto**')
        # Solo capoconto con piu clienti
        caps_multi = sorted(cap_cli['capoconto'].tolist())
        cap_cross = st.selectbox('Capoconto', caps_multi,
                                  index=0 if caps_multi else 0,
                                  key='cross_cap')
        n_cli_cap = analisi[analisi['capoconto']==cap_cross]['Ragione Sociale'].nunique()
        st.metric('Clienti con questo capoconto', n_cli_cap)

        if cap_cross in caps_multi:
            row = cap_cli[cap_cli['capoconto']==cap_cross].iloc[0]
            st.metric('Spread prezzi', f"{row['Spread %']:.1f}%")

    with c_dx:
        df_cross = analisi[analisi['capoconto']==cap_cross].copy()
        df_cross = df_cross.sort_values('Ultimo Prezzo', ascending=False)

        if len(df_cross):
            st.plotly_chart(chart_cross_cliente(df_cross, cap_cross), use_container_width=True)
            show_cross = df_cross[['Ragione Sociale','Codice Articolo','Descrizione',
                                    'N. Ordini','Ultimo Prezzo','Media 12 Mesi',
                                    'Media 3 Ordini','Var% Min-Max','Flag Ferrero','Var% YoY']].copy()
            show_cross['Ultimo Prezzo']  = show_cross['Ultimo Prezzo'].apply(lambda v: f'€{v:.4f}' if pd.notna(v) else '-')
            show_cross['Media 12 Mesi'] = show_cross['Media 12 Mesi'].apply(lambda v: f'€{v:.4f}' if pd.notna(v) else '-')
            show_cross['Media 3 Ordini']= show_cross['Media 3 Ordini'].apply(lambda v: f'€{v:.4f}' if pd.notna(v) else '-')
            st.dataframe(show_cross, hide_index=True, use_container_width=True)
        else:
            st.info('Nessun dato per questo capoconto.')

    st.divider()
    st.markdown('**Capoconto con più clienti** (spread prezzi più significativi)')
    cap_show = cap_cli[cap_cli['Spread %'] < 5000].sort_values('Spread %', ascending=False).head(20)
    cap_show = cap_show[['capoconto','n_clienti','n_articoli','prezzo_min','prezzo_max','Spread %','clienti']].copy()
    cap_show['prezzo_min'] = cap_show['prezzo_min'].apply(lambda v: f'€{v:.4f}')
    cap_show['prezzo_max'] = cap_show['prezzo_max'].apply(lambda v: f'€{v:.4f}')
    st.dataframe(cap_show, hide_index=True, use_container_width=True)

# ══════════════════════════════════════════════════════════════════════════════
# TAB 4 — VOLUME / PREZZO
# ══════════════════════════════════════════════════════════════════════════════
with tab_vp:
    st.subheader('Analisi Volume / Prezzo')
    vp1, vp2, vp3 = st.columns([2,2,2])

    with vp1:
        cap_vp = st.selectbox('Capoconto', sorted(analisi['capoconto'].unique()), key='vp_cap')
    with vp2:
        cli_vp_list = ['(tutti)'] + sorted(analisi[analisi['capoconto']==cap_vp]['Ragione Sociale'].unique())
        cli_vp = st.selectbox('Cliente', cli_vp_list, key='vp_cli')
    with vp3:
        st.markdown('<br>', unsafe_allow_html=True)
        solo_corr = st.checkbox('Solo capoconto con correlazione significativa', key='vp_only_corr')

    if solo_corr:
        caps_corr = analisi[analisi['Flag Corr.']=='NEGATIVA']['capoconto'].unique()
        cap_vp_list = sorted(caps_corr)
        if cap_vp_list:
            cap_vp = st.selectbox('Capoconto (correlazione negativa)', cap_vp_list, key='vp_cap_corr')
            cli_vp_list2 = ['(tutti)'] + sorted(analisi[analisi['capoconto']==cap_vp]['Ragione Sociale'].unique())
            cli_vp = st.selectbox('Cliente', cli_vp_list2, key='vp_cli_corr')

    st.plotly_chart(chart_scatter_vp(storico, cap_vp, None if cli_vp=='(tutti)' else cli_vp),
                    use_container_width=True)

    # Info correlazione
    mask_corr = analisi['capoconto']==cap_vp
    if cli_vp != '(tutti)':
        mask_corr &= analisi['Ragione Sociale']==cli_vp
    df_corr_info = analisi[mask_corr][['Ragione Sociale','Codice Articolo','N. Ordini',
                                        'Corr. P/Q','P-value','Flag Corr.',
                                        'Qta Media Cap./Ord','Ultimo Prezzo']].copy()
    if len(df_corr_info):
        st.markdown('**Coefficienti di correlazione Pearson** (prezzo vs qtà capoconto/ordine)')
        df_corr_info['Correlazione'] = df_corr_info.apply(
            lambda r: f"{r['Corr. P/Q']:.3f} (p={r['P-value']:.3f})" if pd.notna(r['Corr. P/Q']) else '-', axis=1)
        df_corr_info['Ultimo Prezzo'] = df_corr_info['Ultimo Prezzo'].apply(lambda v: f'€{v:.4f}' if pd.notna(v) else '-')
        st.dataframe(df_corr_info[['Ragione Sociale','Codice Articolo','N. Ordini',
                                    'Correlazione','Flag Corr.','Qta Media Cap./Ord','Ultimo Prezzo']],
                     hide_index=True, use_container_width=True)

    st.divider()
    st.markdown('**Top 20 correlazioni negative più forti** (capoconto con prezzo che scende significativamente con i volumi)')
    top_neg = (analisi[analisi['Flag Corr.']=='NEGATIVA']
               .sort_values('Corr. P/Q')
               .head(20)[['Ragione Sociale','capoconto','Codice Articolo',
                           'N. Ordini','Corr. P/Q','P-value',
                           'Qta Media Cap./Ord','Ultimo Prezzo']]
               .copy())
    top_neg['Ultimo Prezzo'] = top_neg['Ultimo Prezzo'].apply(lambda v: f'€{v:.4f}' if pd.notna(v) else '-')
    st.dataframe(top_neg, hide_index=True, use_container_width=True)

# ══════════════════════════════════════════════════════════════════════════════
# TAB 5 — EXPORT LISTINO
# ══════════════════════════════════════════════════════════════════════════════
with tab_exp:
    st.subheader('Export Listino per Cliente')
    clienti_all = sorted(analisi['Ragione Sociale'].unique())

    ex1, ex2 = st.columns([2,2])
    with ex1:
        clienti_sel = st.multiselect('Seleziona clienti', clienti_all,
                                      default=clienti_all[:3] if len(clienti_all)>=3 else clienti_all,
                                      key='exp_clienti')
        incl_ferrero_note = st.checkbox('Includi colonna Var% YoY (Ferrero)', value=True, key='exp_ferrero')
        incl_corr = st.checkbox('Includi flag correlazione volume/prezzo', value=True, key='exp_corr')

    with ex2:
        if clienti_sel:
            n_art = analisi[analisi['Ragione Sociale'].isin(clienti_sel)]['Codice Articolo'].nunique()
            n_cap = analisi[analisi['Ragione Sociale'].isin(clienti_sel)]['capoconto'].nunique()
            st.metric('Articoli nel listino', n_art)
            st.metric('Capoconto coperti', n_cap)
            st.caption(f'{len(clienti_sel)} cliente/i selezionato/i')

    if clienti_sel:
        # Preview
        df_prev = analisi[analisi['Ragione Sociale'].isin(clienti_sel)].copy()
        cols_show = ['Ragione Sociale','capoconto','Codice Articolo','Descrizione',
                     'N. Ordini','Ultimo Prezzo','Media 12 Mesi','Var% Min-Max']
        if incl_ferrero_note: cols_show += ['Var% YoY','Flag Ferrero']
        if incl_corr:         cols_show += ['Flag Corr.']
        df_prev2 = df_prev[cols_show].copy()
        df_prev2['Ultimo Prezzo']  = df_prev2['Ultimo Prezzo'].apply(lambda v: f'€{v:.4f}' if pd.notna(v) else '-')
        df_prev2['Media 12 Mesi'] = df_prev2['Media 12 Mesi'].apply(lambda v: f'€{v:.4f}' if pd.notna(v) else '-')
        st.dataframe(df_prev2.head(50), hide_index=True, use_container_width=True)
        if len(df_prev) > 50:
            st.caption(f'Anteprima: prime 50 righe di {len(df_prev)}')

        with st.expander('Fasce di volume (proposta prezzo per quantità)'):
            fasce_prev = build_fasce_volume(storico, clienti_sel)
            df_fasce = df_prev[['Ragione Sociale','capoconto','Codice Articolo','Descrizione','Ultimo Prezzo']].merge(
                fasce_prev, on=['Ragione Sociale','capoconto','Codice Articolo'], how='left')
            for col in ['Ultimo Prezzo','P. Fascia Bassa','P. Fascia Media','P. Fascia Alta']:
                df_fasce[col] = pd.to_numeric(df_fasce[col], errors='coerce').apply(
                    lambda v: f'€{v:.4f}' if pd.notna(v) else '-')
            for col in ['Qta Fascia Bassa (<=)','Qta Fascia Alta (>)']:
                df_fasce[col] = pd.to_numeric(df_fasce[col], errors='coerce').apply(
                    lambda v: f'{v:,.0f}' if pd.notna(v) else '-')
            st.caption('Fascia Bassa = ordini con qtà capoconto ≤ P33 · Fascia Media = P33–P67 · Fascia Alta = > P67. Minimo 3 ordini per calcolare.')
            st.dataframe(df_fasce[['Ragione Sociale','capoconto','Codice Articolo','Descrizione',
                                    'Qta Fascia Bassa (<=)','P. Fascia Bassa',
                                    'P. Fascia Media',
                                    'Qta Fascia Alta (>)','P. Fascia Alta',
                                    'Ultimo Prezzo']].head(50),
                         hide_index=True, use_container_width=True)
            if len(df_fasce) > 50:
                st.caption(f'Prime 50 righe di {len(df_fasce)}')

        st.markdown('---')
        bytes_listino = build_listino_excel(analisi, storico, clienti_sel)
        fname = 'listino_' + '_'.join([c[:10].replace(' ','_') for c in clienti_sel[:3]])
        if len(clienti_sel) > 3: fname += f'_+{len(clienti_sel)-3}'
        fname += '.xlsx'
        st.download_button('Download Listino Excel', bytes_listino,
                           file_name=fname,
                           mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                           type='primary')
    else:
        st.info('Seleziona almeno un cliente per generare il listino.')
