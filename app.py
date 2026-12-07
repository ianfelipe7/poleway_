"""
PoleWay - ANALISADOR DE ROTAS (OSRM) v3.7
Versão Sprint Dezembro - Manutenções de visualização de mapas.
Mapas: Filtro por dia da semana + setas de sentido de visita (app e relatório HTML).
"""

import pandas as pd
import numpy as np
import streamlit as st
import folium
import requests
from scipy.spatial.distance import euclidean #type: ignore
from streamlit_folium import st_folium       #type: ignore
import os
import json
from datetime import datetime
import polyline                              #type: ignore
from folium.plugins import PolyLineTextPath  #type: ignore
from branca.element import MacroElement      #type: ignore
from jinja2 import Template                  #type: ignore

# ── Configs
st.set_page_config(
    page_title="PoleWay · Rotas",
    page_icon="🚚",
    layout="wide",
    initial_sidebar_state="expanded"
)

_DIR = os.path.dirname(os.path.abspath(__file__))
ARQUIVO_CLIENTES          = os.path.join(_DIR, "rotas_processadas_318.xlsx")
ARQUIVO_TEMPO_ATENDIMENTO = os.path.join(_DIR, "segmento.xlsx")
ARQUIVO_VENDEDORES        = os.path.join(_DIR, "vendedores.xlsx")
ARQUIVO_FATURAMENTO       = os.path.join(_DIR, "faturamento.xlsx")
ARQUIVO_PERNOITES         = os.path.join(_DIR, "pernoites.xlsx")
COLUNA_ROTA               = "Rota"
OSRM_BASE_URL             = "https://router.project-osrm.org"
CARTO_API_KEY             = os.environ.get("CARTO_API_KEY", "cb1_2qvu_1_d6c5a6575386efc4aeecbc1d")
CARTO_ESTILO              = "light_all"
NOME_ARQUIVO_CLIENTES     = os.path.splitext(os.path.basename(ARQUIVO_CLIENTES))[0]
ARQUIVOS_COM_VISITA_POLE  = {
    "rotas_processadas_308", "rotas_processadas_309",
    "rotas_processadas_323", "rotas_processadas_328",
}
ROTAS_SEM_VISITA_POLE     = {203, 200, 210, 211}
INSERIR_VISITA_POLE       = NOME_ARQUIVO_CLIENTES in ARQUIVOS_COM_VISITA_POLE
VISITA_POLE_ALIMENTOS = {
    '_fixo':            True,
    'cod_cliente':       '1000000',
    'razao_social':      'Pole Alimentos',
    'nome_cliente':      'Pole Alimentos',
    'Cidade':            'Maracanaú',
    'cidade_display':    None,
    'EnderecoCompleto':  '',
    'endereco_cliente':  '',
    'latitude':          -3.8748,
    'longitude':         -38.6000,
    'TempoVisita':       120,
    'Visita':            np.nan,
    'DiaSemana':         'Sex',
}
ORDEM_DIA_SEMANA = {1:'Seg', 2:'Ter', 3:'Qua', 4:'Qui', 5:'Sex', 6:'Sáb', 7:'Dom'}
ORDEM_INVERSA    = {v: k for k, v in ORDEM_DIA_SEMANA.items()}
CITY_COLORS = [
    '#e74c3c','#3498db','#2ecc71','#f39c12','#9b59b6',
    '#1abc9c','#e67e22','#e91e63','#00bcd4','#8bc34a',
    '#ff5722','#607d8b','#ffeb3b','#795548','#03a9f4',
]

# ── Design
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@300;400;500;600&family=DM+Mono:wght@400;500&display=swap');

*, *::before, *::after { box-sizing: border-box; }

html, body, .stApp {
    font-family: 'DM Sans', sans-serif !important;
    background: #0f1117 !important;
    color: #e8eaf0 !important;
}

[data-testid="stSidebar"] {
    background: #161b27 !important;
    border-right: 1px solid #1e2535 !important;
}
[data-testid="stSidebar"] * { color: #c8ccd8 !important; }
[data-testid="stSidebar"] h1,
[data-testid="stSidebar"] h2,
[data-testid="stSidebar"] h3 { color: #ffffff !important; }

[data-testid="stSidebar"] .stButton > button {
    background: linear-gradient(135deg, #c0392b, #e55a1f) !important;
    color: #fff !important;
    border: none !important;
    border-radius: 6px !important;
    font-family: 'DM Sans', sans-serif !important;
    font-weight: 600 !important;
    letter-spacing: 0.03em !important;
    transition: opacity .2s !important;
}
[data-testid="stSidebar"] .stButton > button:hover { opacity: 0.85 !important; }

[data-testid="stMetric"] {
    background: #161b27 !important;
    border: 1px solid #1e2535 !important;
    border-radius: 8px !important;
    padding: 14px 18px !important;
}
[data-testid="stMetricValue"] { color: #ffffff !important; font-size: 1.35rem !important; font-weight: 600 !important; }
[data-testid="stMetricLabel"] { color: #8892a4 !important; font-size: 0.72rem !important; text-transform: uppercase; letter-spacing: .06em; }

.rota-card {
    background: linear-gradient(100deg, #1a0a0e 0%, #1a140c 100%);
    border: 1px solid #2e1a1a;
    border-left: 3px solid #c0392b;
    border-radius: 8px;
    padding: 13px 20px;
    margin: 22px 0 8px 0;
    display: flex;
    align-items: center;
    gap: 14px;
}
.rota-card-num  { font-family: 'DM Mono', monospace; font-size: 0.68rem; color: #c0392b; text-transform: uppercase; letter-spacing: .14em; }
.rota-card-title{ font-size: .98rem; font-weight: 600; color: #f0f2f8; margin-top: 2px; }
.rota-card-meta { font-size: .78rem; color: #8892a4; margin-left: auto; }

[data-testid="stDataFrame"] { border-radius: 8px !important; overflow: hidden !important; }

.legenda-row { display: flex; flex-wrap: wrap; gap: 10px; margin-top: 8px; align-items: center; }
.legenda-dot { display: inline-flex; align-items: center; gap: 5px; font-size: .74rem; color: #8892a4; }
.legenda-dot span { width: 9px; height: 9px; border-radius: 50%; display: inline-block; flex-shrink: 0; }

.page-title { font-size: 1.5rem; font-weight: 600; color: #f0f2f8; margin-bottom: 1px; }
.page-sub   { font-size: .8rem; color: #8892a4; margin-bottom: 18px; }

.stDownloadButton > button {
    background: #1e2535 !important;
    color: #c8ccd8 !important;
    border: 1px solid #2a3347 !important;
    border-radius: 6px !important;
    font-size: .82rem !important;
    transition: border-color .2s !important;
}
.stDownloadButton > button:hover { border-color: #c0392b !important; color: #fff !important; }

hr { border-color: #1e2535 !important; margin: 18px 0 !important; }
[data-testid="stProgressBar"] > div > div { background: #c0392b !important; }

/* Comparação inline */
.comp-box {
    background: #161b27;
    border: 1px solid #1e2535;
    border-radius: 8px;
    padding: 14px 18px;
    margin-bottom: 10px;
}
.comp-label { font-size: .7rem; color: #8892a4; text-transform: uppercase; letter-spacing: .08em; margin-bottom: 6px; }
.comp-gain  { font-size: .95rem; font-weight: 600; color: #2ecc71; }
.comp-loss  { font-size: .95rem; font-weight: 600; color: #e74c3c; }
.comp-neutral { font-size: .95rem; font-weight: 600; color: #f0f2f8; }
</style>
""", unsafe_allow_html=True)

# ── API
def testar_osrm_api():
    try:
        r = requests.get(
            f"{OSRM_BASE_URL}/route/v1/driving/-39.3153,-7.2131;-39.3253,-7.2231",
            params={'overview': 'false'}, timeout=5
        )
        return r.status_code == 200 and r.json().get('code') == 'Ok'
    except:
        return False

def calcular_distancia_osrm(origem, destino):
    try:
        url = f"{OSRM_BASE_URL}/route/v1/driving/{origem[1]},{origem[0]};{destino[1]},{destino[0]}"
        r = requests.get(url, params={'overview':'false','steps':'false'}, timeout=10)
        if r.status_code == 200:
            data = r.json()
            if data.get('code') == 'Ok' and data.get('routes'):
                rt = data['routes'][0]
                return rt['distance']/1000, rt['duration']/60
    except:
        pass
    return calcular_distancia_euclidiana(origem, destino)

def calcular_distancia_euclidiana(origem, destino):
    try:
        d = euclidean(origem, destino) * 111 * 1.3
        return d, (d/50)*60
    except:
        return 0, 0

def obter_rota_osrm(origem, destino):
    try:
        url = f"{OSRM_BASE_URL}/route/v1/driving/{origem[1]},{origem[0]};{destino[1]},{destino[0]}"
        r = requests.get(url, params={'overview':'full','geometries':'polyline'}, timeout=10)
        if r.status_code == 200:
            data = r.json()
            if data.get('code') == 'Ok' and data.get('routes'):
                geo = data['routes'][0].get('geometry')
                if geo:
                    return [[c[0], c[1]] for c in polyline.decode(geo)]
    except:
        pass
    return None

# ── Funções auxiliares
def normalizar_cidade(nome):
    if pd.isna(nome):
        return 'DESCONHECIDA'
    nome = str(nome).upper().strip()
    for o, n in {'Á':'A','À':'A','Ã':'A','Â':'A','É':'E','Ê':'E','Í':'I',
                 'Ó':'O','Õ':'O','Ô':'O','Ú':'U','Ç':'C'}.items():
        nome = nome.replace(o, n)
    return nome

def detectar_coluna(df, nomes):
    for n in nomes:
        if n in df.columns:
            return n
    for col in df.columns:
        for n in nomes:
            if n.lower() in col.lower():
                return col
    return None

def _json_default(o):
    if isinstance(o, (np.integer,)):
        return int(o)
    if isinstance(o, (np.floating,)):
        return float(o)
    if isinstance(o, np.ndarray):
        return o.tolist()
    return str(o)

def formatar_moeda(valor):
    if pd.isna(valor) or valor == 0:
        return "R$ 0"
    return f"R$ {valor:,.0f}".replace(',','X').replace('.',',').replace('X','.')

def minutos_para_hhmm(m):
    if pd.isna(m) or m == 0:
        return "00:00"
    return f"{int(m//60):02d}:{int(m%60):02d}"

def order_nearest_neighbor(clientes, start):
    if not clientes:
        return []
    unvisited, ordered, current = clientes.copy(), [], start
    while unvisited:
        nearest = min(unvisited, key=lambda c: euclidean(current, (c['latitude'], c['longitude'])))
        ordered.append(nearest)
        unvisited.remove(nearest)
        current = (nearest['latitude'], nearest['longitude'])
    return ordered

def order_predefined(clientes):
    com_visita    = [c for c in clientes if not pd.isna(c.get('Visita')) and c.get('Visita') is not None]
    sem_visita    = [c for c in clientes if pd.isna(c.get('Visita'))  or  c.get('Visita') is None]
    com_ordenado  = sorted(com_visita, key=lambda c: float(c['Visita']))
    return com_ordenado + sem_visita

# ── Carga de dados
@st.cache_data
def _load_pernoites_raw():
    if not os.path.exists(ARQUIVO_PERNOITES):
        return {}, None
    try:
        df = pd.read_excel(ARQUIVO_PERNOITES, engine='openpyxl')
        df.columns = [c.strip().lower() for c in df.columns]
        df['rota'] = pd.to_numeric(df['rota'], errors='coerce')
        df['dia']  = pd.to_numeric(df['dia'],  errors='coerce')
        df['latitude']  = pd.to_numeric(
            df['latitude'].astype(str).str.replace('"','',regex=False).str.strip(), errors='coerce')
        df['longitude'] = pd.to_numeric(
            df['longitude'].astype(str).str.replace('"','',regex=False).str.strip(), errors='coerce')
        df = df.dropna(subset=['rota','dia','latitude','longitude'])

        resultado = {}
        for rota_num, grp in df.groupby('rota'):
            grp = grp.sort_values('dia')
            rota_info = {}
            ini_row = grp[grp['ponto'].str.lower() == 'inicio']
            inicio_coords = None
            if not ini_row.empty:
                r = ini_row.iloc[0]
                desc = str(r.get('cidade','')) + (f" - {r.get('hotel','')}" if r.get('hotel') else '')
                inicio_coords = (float(r['latitude']), float(r['longitude']), desc.strip(' -'))

            pern = grp[grp['ponto'].str.lower() == 'pernoite'].sort_values('dia')
            dias = sorted(pern['dia'].unique())
            for i, dia in enumerate(dias):
                p = pern[pern['dia'] == dia].iloc[0]
                desc_p = str(p.get('cidade','')) + (f" - {p.get('hotel','')}" if p.get('hotel') else '')
                termino = (float(p['latitude']), float(p['longitude']), desc_p.strip(' -'))
                ini = inicio_coords if i == 0 else rota_info[dias[i-1]]['termino']
                rota_info[dia] = {'inicio': ini if ini else termino, 'termino': termino}
            resultado[rota_num] = rota_info
        return resultado, None
    except Exception as e:
        return {}, str(e)

def load_pernoites():
    dados, erro = _load_pernoites_raw()
    if erro:
        st.error(f"Erro ao carregar pernoites: {erro}")
    return dados

@st.cache_data
def load_faturamento():
    if not os.path.exists(ARQUIVO_FATURAMENTO):
        return pd.DataFrame(), pd.DataFrame()
    try:
        df_r = pd.read_excel(ARQUIVO_FATURAMENTO, sheet_name='Rotas',   engine='openpyxl')
        df_c = pd.read_excel(ARQUIVO_FATURAMENTO, sheet_name='Cidades', engine='openpyxl')
        for df in [df_r, df_c]:
            if 'Rota'        in df.columns: df['Rota']        = pd.to_numeric(df['Rota'],        errors='coerce')
            if 'Faturamento' in df.columns: df['Faturamento'] = pd.to_numeric(df['Faturamento'], errors='coerce')
        if 'Cidade' in df_c.columns:
            df_c['Cidade'] = df_c['Cidade'].apply(normalizar_cidade)
        for col in ['Dia','dia','DIA','Ordem','ordem']:
            if col in df_c.columns:
                df_c['DiaNum'] = pd.to_numeric(df_c[col], errors='coerce')
                break
        for col in ['cdCliente','Cliente','cliente','Codigo','codigo']:
            if col in df_c.columns:
                df_c['CdCliente'] = df_c[col].astype(str)
                break
        return df_r, df_c
    except:
        return pd.DataFrame(), pd.DataFrame()

@st.cache_data
def load_vendedores():
    if not os.path.exists(ARQUIVO_VENDEDORES):
        return pd.DataFrame()
    try:
        df = pd.read_excel(ARQUIVO_VENDEDORES, engine='openpyxl')
        col_rota  = detectar_coluna(df, ['rota','Rota','ROTA'])
        col_vend  = detectar_coluna(df, ['vendedor','Vendedor','VENDEDOR','nome','Nome'])
        if not col_rota or not col_vend:
            return pd.DataFrame()
        df = df.rename(columns={col_rota: 'Rota', col_vend: 'Vendedor'})
        df['Rota'] = pd.to_numeric(df['Rota'], errors='coerce')
        # Manter colunas de coordenadas caso existam (uso opcional no vendor_home)
        col_lat = detectar_coluna(df, ['latitude','Latitude','lat'])
        col_lon = detectar_coluna(df, ['longitude','Longitude','lon','lng'])
        if col_lat:
            df = df.rename(columns={col_lat: 'latitude'})
        if col_lon:
            df = df.rename(columns={col_lon: 'longitude'})
        return df[df['Rota'].notna()].copy()
    except:
        return pd.DataFrame()

@st.cache_data
def load_clientes():
    if not os.path.exists(ARQUIVO_CLIENTES):
        return pd.DataFrame()
    try:
        df = pd.read_excel(ARQUIVO_CLIENTES, engine='openpyxl')
        if 'latitude' not in df.columns or 'longitude' not in df.columns:
            return pd.DataFrame()
        df = df[df['latitude'].notna() & df['longitude'].notna()].copy()
        col_rota = detectar_coluna(df, [COLUNA_ROTA,'rota','Rota','ROTA'])
        if not col_rota:
            return pd.DataFrame()
        df['ROTA'] = df[col_rota]

        col_ordem = detectar_coluna(df, ['Ordem','ordem','ORDEM'])
        if col_ordem:
            df['DiaSemana'] = pd.to_numeric(df[col_ordem], errors='coerce').map(ORDEM_DIA_SEMANA).fillna('INDEFINIDO')
            df['DiaNum']    = pd.to_numeric(df[col_ordem], errors='coerce')
        else:
            df['DiaSemana'] = 'INDEFINIDO'
            df['DiaNum']    = np.nan

        col_visita = detectar_coluna(df, ['Visita','visita','VISITA','ordem_visita','OrdemVisita'])
        if col_visita:
            df['Visita'] = pd.to_numeric(df[col_visita], errors='coerce')
        else:
            df['Visita'] = np.nan

        col_cidade = detectar_coluna(df, ['cidade','Cidade','dsCidadeComercial','nmCidade','municipio'])
        df['Cidade'] = df[col_cidade].apply(normalizar_cidade) if col_cidade else 'DESCONHECIDA'

        col_endereco = detectar_coluna(df, [
            'Endereço Completo','endereco completo','Endereço','endereco',
            'Logradouro','logradouro','dsEndereco','Endereco Comercial'
        ])
        df['EnderecoCompleto'] = df[col_endereco].astype(str).fillna('') if col_endereco else ''

        col_atendimento = detectar_coluna(df, ['Atendimento','atendimento','ATENDIMENTO'])
        df['Atendimento'] = df[col_atendimento] if col_atendimento else np.nan

        return _carregar_tempo_atendimento(df)
    except:
        return pd.DataFrame()

def _carregar_tempo_atendimento(df):
    if not os.path.exists(ARQUIVO_TEMPO_ATENDIMENTO):
        df['TempoVisita'] = 30
        return df
    try:
        dt = pd.read_excel(ARQUIVO_TEMPO_ATENDIMENTO, engine='openpyxl')
        col_seg  = next((c for c in dt.columns if 'segmento' in c.lower()), None)
        col_tmp  = next((c for c in dt.columns if 'tempo' in c.lower() and 'visita' in c.lower()), None)
        col_scli = next((c for c in df.columns  if 'segmento' in c.lower()), None)
        if col_seg and col_tmp and col_scli:
            mapa = dict(zip(
                dt[col_seg].astype(str).str.strip().str.upper(),
                pd.to_numeric(dt[col_tmp], errors='coerce').fillna(30)
            ))
            df['TempoVisita'] = df[col_scli].astype(str).str.strip().str.upper().map(mapa).fillna(30)
        else:
            df['TempoVisita'] = 30
    except:
        df['TempoVisita'] = 30
    return df

def calcular_metricas_sequencia(clientes_ord, inicio_latlon, termino_latlon, calcular_fn):
    km_total = tempo_desloc = tempo_atend = 0.0
    for cli in clientes_ord:
        tv = cli.get('TempoVisita', 30)
        tempo_atend += float(tv) if not pd.isna(tv) and tv > 0 else 30

    if clientes_ord:
        d, t = calcular_fn(inicio_latlon, (clientes_ord[0]['latitude'], clientes_ord[0]['longitude']))
        km_total += d; tempo_desloc += t
    for i in range(len(clientes_ord)-1):
        d, t = calcular_fn(
            (clientes_ord[i]['latitude'],   clientes_ord[i]['longitude']),
            (clientes_ord[i+1]['latitude'], clientes_ord[i+1]['longitude'])
        )
        km_total += d; tempo_desloc += t
    if clientes_ord:
        d, t = calcular_fn((clientes_ord[-1]['latitude'], clientes_ord[-1]['longitude']), termino_latlon)
        km_total += d; tempo_desloc += t
    return km_total, tempo_desloc, tempo_atend

def analisar_rota(df_rota, rota_num, vendor_home, df_fat_cidades, pernoites_data, usar_osrm=True):
    if df_rota.empty:
        return None, None, None, None, None

    dias_da_rota = sorted(
        df_rota['DiaSemana'].dropna().unique().tolist(),
        key=lambda d: ORDEM_INVERSA.get(d, 99)
    )
    col_cli   = detectar_coluna(df_rota, ['cdCliente','codigo','Codigo','Cliente','id'])
    col_razao = detectar_coluna(df_rota, ['RazãoSocial','Razão Social','razao_social','razao social','RazaoSocial','dsRazaoSocial','nmRazaoSocial','RAZAO_SOCIAL'])
    col_nome  = detectar_coluna(df_rota, ['nmFantasia','nome_fantasia','Nome Fantasia','NomeFantasia','nome','Nome'])
    pernoites_rota = pernoites_data.get(rota_num, {})
    calcular = calcular_distancia_osrm if usar_osrm else calcular_distancia_euclidiana
    tem_visita = df_rota['Visita'].notna().any()

    try:
        rota_num_int = int(rota_num)
    except (TypeError, ValueError):
        rota_num_int = None

    resultados_otim, todos_clientes_otim = [], []
    resultados_pred, todos_clientes_pred = [], []
    clientes_sem_atendimento = []

    for idx, dia in enumerate(dias_da_rota):
        dia_num = ORDEM_INVERSA.get(dia)
        df_dia  = df_rota[df_rota['DiaSemana'] == dia].copy()
        if df_dia.empty:
            continue

        if 'Atendimento' in df_dia.columns:
            atendimento_norm = df_dia['Atendimento'].astype(str).str.strip().str.lower()
            mask_sem   = atendimento_norm == 'sem atendimento'
            mask_quinz = atendimento_norm == 'quinzenal 1'
        else:
            mask_sem   = pd.Series(False, index=df_dia.index)
            mask_quinz = pd.Series(False, index=df_dia.index)
        df_dia_sem      = df_dia[mask_sem]
        df_dia_quinz    = df_dia[mask_quinz]
        df_dia_atendido = df_dia[~(mask_sem | mask_quinz)]

        for _, row in df_dia_sem.iterrows():
            _nome_sem  = row.get(col_nome, '')  if col_nome  else ''
            _razao_sem = row.get(col_razao, '') if col_razao else ''
            clientes_sem_atendimento.append({
                'cod':    str(row.get(col_cli, '')) if col_cli else '',
                'nome':   str(_nome_sem if _nome_sem else _razao_sem),
                'cidade': str(row.get('Cidade', '')),
                'motivo': 'Sem Atendimento',
            })
        for _, row in df_dia_quinz.iterrows():
            _nome_qz  = row.get(col_nome, '')  if col_nome  else ''
            _razao_qz = row.get(col_razao, '') if col_razao else ''
            clientes_sem_atendimento.append({
                'cod':    str(row.get(col_cli, '')) if col_cli else '',
                'nome':   str(_nome_qz if _nome_qz else _razao_qz),
                'cidade': str(row.get('Cidade', '')),
                'motivo': 'Quinzenal',
            })

        registros_quinz = df_dia_quinz.to_dict('records')
        registros_sem   = df_dia_sem.to_dict('records')

        if df_dia_atendido.empty and not registros_quinz and not registros_sem:
            continue

        cor = CITY_COLORS[idx % len(CITY_COLORS)]

        info_dia       = pernoites_rota.get(dia_num, {})
        inicio_coords  = info_dia.get('inicio',  (vendor_home[0], vendor_home[1], 'Base'))
        termino_coords = info_dia.get('termino', (vendor_home[0], vendor_home[1], 'Base'))
        inicio_latlon  = (inicio_coords[0],  inicio_coords[1])
        termino_latlon = (termino_coords[0], termino_coords[1])
        inicio_desc    = inicio_coords[2]  if len(inicio_coords)  > 2 else ''
        termino_desc   = termino_coords[2] if len(termino_coords) > 2 else ''

        registros = df_dia_atendido.to_dict('records')

        inserir_pole_aqui = (
            INSERIR_VISITA_POLE and dia == 'Sex' and
            rota_num_int not in ROTAS_SEM_VISITA_POLE
        )

        # ── Otimização Cenário (ML)
        clientes_otim = order_nearest_neighbor(registros, inicio_latlon)
        if inserir_pole_aqui:
            clientes_otim = clientes_otim + [dict(VISITA_POLE_ALIMENTOS)]
        km_otim, desloc_otim, atend_otim = calcular_metricas_sequencia(
            clientes_otim, inicio_latlon, termino_latlon, calcular)

        for i, cli in enumerate(clientes_otim):
            cli_copy = dict(cli)
            if cli_copy.get('_fixo'):
                cli_copy.update({
                    'cor': cor, 'cidade_display': dia, 'ordem': i+1,
                    'inicio_dia': inicio_coords, 'termino_dia': termino_coords,
                })
            else:
                _razao = cli_copy.get(col_razao, '') if col_razao else ''
                _nome  = cli_copy.get(col_nome,  '') if col_nome  else ''
                cli_copy.update({
                    'cor': cor, 'cidade_display': dia, 'ordem': i+1,
                    'cod_cliente':   cli_copy.get(col_cli,  '') if col_cli  else '',
                    'razao_social':  _razao if _razao else _nome,
                    'nome_cliente':  _nome if _nome else _razao,
                    'endereco_cliente': cli_copy.get('EnderecoCompleto', ''),
                    'inicio_dia':   inicio_coords,
                    'termino_dia':  termino_coords,
                })
            todos_clientes_otim.append(cli_copy)

        # Sinalização Quinzenal
        ordem_base_otim = len(clientes_otim)
        for i, cli in enumerate(registros_quinz):
            cli_copy = dict(cli)
            _razao = cli_copy.get(col_razao, '') if col_razao else ''
            _nome  = cli_copy.get(col_nome,  '') if col_nome  else ''
            cli_copy.update({
                'cor': cor, 'cidade_display': dia, 'ordem': ordem_base_otim + i + 1,
                'cod_cliente':   cli_copy.get(col_cli,  '') if col_cli  else '',
                'razao_social':  _razao if _razao else _nome,
                'nome_cliente':  _nome if _nome else _razao,
                'endereco_cliente': cli_copy.get('EnderecoCompleto', ''),
                'inicio_dia':   inicio_coords,
                'termino_dia':  termino_coords,
                'Quinzenal':    True,
            })
            todos_clientes_otim.append(cli_copy)

        # Sinalização Sem Atendimento (não contabilizados em km/tempo)
        ordem_base_otim_sem = len(clientes_otim) + len(registros_quinz)
        for i, cli in enumerate(registros_sem):
            cli_copy = dict(cli)
            _razao = cli_copy.get(col_razao, '') if col_razao else ''
            _nome  = cli_copy.get(col_nome,  '') if col_nome  else ''
            cli_copy.update({
                'cor': cor, 'cidade_display': dia, 'ordem': ordem_base_otim_sem + i + 1,
                'cod_cliente':   cli_copy.get(col_cli,  '') if col_cli  else '',
                'razao_social':  _razao if _razao else _nome,
                'nome_cliente':  _nome if _nome else _razao,
                'endereco_cliente': cli_copy.get('EnderecoCompleto', ''),
                'inicio_dia':   inicio_coords,
                'termino_dia':  termino_coords,
                'SemAtendimento': True,
            })
            todos_clientes_otim.append(cli_copy)

        # Cenário Atual
        if tem_visita:
            clientes_pred = order_predefined(registros)
        else:
            clientes_pred = list(registros)
        if inserir_pole_aqui:
            clientes_pred = clientes_pred + [dict(VISITA_POLE_ALIMENTOS)]

        km_pred, desloc_pred, atend_pred = calcular_metricas_sequencia(
            clientes_pred, inicio_latlon, termino_latlon, calcular)

        for i, cli in enumerate(clientes_pred):
            cli_copy = dict(cli)
            if cli_copy.get('_fixo'):
                cli_copy.update({
                    'cor': cor, 'cidade_display': dia, 'ordem': i+1,
                    'inicio_dia': inicio_coords, 'termino_dia': termino_coords,
                })
            else:
                _razao = cli_copy.get(col_razao, '') if col_razao else ''
                _nome  = cli_copy.get(col_nome,  '') if col_nome  else ''
                cli_copy.update({
                    'cor': cor, 'cidade_display': dia, 'ordem': i+1,
                    'cod_cliente':   cli_copy.get(col_cli,  '') if col_cli  else '',
                    'razao_social':  _razao if _razao else _nome,
                    'nome_cliente':  _nome if _nome else _razao,
                    'endereco_cliente': cli_copy.get('EnderecoCompleto', ''),
                    'inicio_dia':   inicio_coords,
                    'termino_dia':  termino_coords,
                })
            todos_clientes_pred.append(cli_copy)

        ordem_base_pred = len(clientes_pred)
        for i, cli in enumerate(registros_quinz):
            cli_copy = dict(cli)
            _razao = cli_copy.get(col_razao, '') if col_razao else ''
            _nome  = cli_copy.get(col_nome,  '') if col_nome  else ''
            cli_copy.update({
                'cor': cor, 'cidade_display': dia, 'ordem': ordem_base_pred + i + 1,
                'cod_cliente':   cli_copy.get(col_cli,  '') if col_cli  else '',
                'razao_social':  _razao if _razao else _nome,
                'nome_cliente':  _nome if _nome else _razao,
                'endereco_cliente': cli_copy.get('EnderecoCompleto', ''),
                'inicio_dia':   inicio_coords,
                'termino_dia':  termino_coords,
                'Quinzenal':    True,
            })
            todos_clientes_pred.append(cli_copy)

        # Sinalização Sem Atendimento (não contabilizados em km/tempo)
        ordem_base_pred_sem = len(clientes_pred) + len(registros_quinz)
        for i, cli in enumerate(registros_sem):
            cli_copy = dict(cli)
            _razao = cli_copy.get(col_razao, '') if col_razao else ''
            _nome  = cli_copy.get(col_nome,  '') if col_nome  else ''
            cli_copy.update({
                'cor': cor, 'cidade_display': dia, 'ordem': ordem_base_pred_sem + i + 1,
                'cod_cliente':   cli_copy.get(col_cli,  '') if col_cli  else '',
                'razao_social':  _razao if _razao else _nome,
                'nome_cliente':  _nome if _nome else _razao,
                'endereco_cliente': cli_copy.get('EnderecoCompleto', ''),
                'inicio_dia':   inicio_coords,
                'termino_dia':  termino_coords,
                'SemAtendimento': True,
            })
            todos_clientes_pred.append(cli_copy)

        faturamento_dia = 0
        if not df_fat_cidades.empty:
            tem_cli = 'CdCliente' in df_fat_cidades.columns and col_cli
            tem_dia = 'DiaNum'    in df_fat_cidades.columns
            if tem_cli and tem_dia:
                cods = {str(c.get(col_cli,'')) for c in clientes_otim}
                mask = (
                    (df_fat_cidades['Rota']      == rota_num) &
                    (df_fat_cidades['DiaNum']    == dia_num) &
                    (df_fat_cidades['CdCliente'].isin(cods))
                )
            else:
                cidades_dia = df_dia_atendido['Cidade'].dropna().unique().tolist()
                mask = (
                    (df_fat_cidades['Rota']   == rota_num) &
                    (df_fat_cidades['Cidade'].isin(cidades_dia))
                )
            fat_f = df_fat_cidades[mask]
            if not fat_f.empty:
                faturamento_dia = fat_f['Faturamento'].sum()

        resultados_otim.append({
            'Dia': dia, 'Início': inicio_desc, 'Término': termino_desc,
            'Clientes': len(clientes_otim), 'KM': round(km_otim, 1),
            'Atend.': int(round(atend_otim)), 'Desloc.': int(round(desloc_otim)),
            'Total': int(round(atend_otim + desloc_otim)),
            'Faturamento': faturamento_dia, 'cor': cor,
        })
        resultados_pred.append({
            'Dia': dia, 'Início': inicio_desc, 'Término': termino_desc,
            'Clientes': len(clientes_pred), 'KM': round(km_pred, 1),
            'Atend.': int(round(atend_pred)), 'Desloc.': int(round(desloc_pred)),
            'Total': int(round(atend_pred + desloc_pred)),
            'Faturamento': faturamento_dia, 'cor': cor,
        })

    df_otim = pd.DataFrame(resultados_otim)
    df_pred = pd.DataFrame(resultados_pred)
    return df_otim, todos_clientes_otim, df_pred, todos_clientes_pred, clientes_sem_atendimento

# ── Mapa
def _novo_mapa(location, zoom_start):
    """Cria o mapa com o basemap do CARTO usando a API key."""
    m = folium.Map(location=location, zoom_start=zoom_start, tiles=None)
    folium.TileLayer(
        tiles=f"https://basemaps.cartocdn.com/rastertiles/{CARTO_ESTILO}/{{z}}/{{x}}/{{y}}.png?key={CARTO_API_KEY}",
        attr='&copy; <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a> contributors &copy; <a href="https://carto.com/attributions">CARTO</a>',
        name="CARTO",
        max_zoom=20,
    ).add_to(m)
    return m

class FiltroDiaControl(MacroElement):
    _template = Template("""
        {% macro script(this, kwargs) %}
        (function() {
            var mapa   = {{ this._parent.get_name() }};
            var grupos = {{ this.grupos_js }};
            var cores  = {{ this.cores_js }};
            var dias   = Object.keys(grupos);

            var st = document.createElement('style');
            st.innerHTML =
              '.pw-filtro{background:#fff;padding:8px 10px;border-radius:8px;' +
              'box-shadow:0 1px 6px rgba(0,0,0,.3);font-family:sans-serif;max-width:230px}' +
              '.pw-filtro .pw-t{font-size:11px;font-weight:700;color:#444;margin-bottom:6px;' +
              'text-transform:uppercase;letter-spacing:.05em}' +
              '.pw-filtro .pw-b{display:flex;flex-wrap:wrap;gap:4px}' +
              '.pw-filtro button{border:1px solid #ccc;background:#f5f5f5;color:#333;' +
              'border-radius:12px;padding:2px 9px;font-size:12px;cursor:pointer;' +
              'display:inline-flex;align-items:center;gap:4px}' +
              '.pw-filtro button:hover{background:#e8e8e8}' +
              '.pw-filtro button.pw-on{background:#222;color:#fff;border-color:#222}' +
              '.pw-filtro .pw-d{width:8px;height:8px;border-radius:50%;display:inline-block}' +
              '.pw-filtro .pw-n{font-size:10px;color:#777;margin-top:6px}';
            document.head.appendChild(st);

            var ctl = L.control({position: 'topright'});
            ctl.onAdd = function() {
                var div = L.DomUtil.create('div', 'pw-filtro');
                L.DomEvent.disableClickPropagation(div);
                L.DomEvent.disableScrollPropagation(div);
                div.innerHTML = '<div class="pw-t">Filtrar por dia</div><div class="pw-b"></div>' +
                                '<div class="pw-n">&#9658; setas = sentido da visita</div>';
                var barra  = div.querySelector('.pw-b');
                var botoes = {};

                function atualizar(sel) {
                    var limites = null;
                    dias.forEach(function(d) {
                        var ligado = (sel === null || sel === d);
                        if (ligado && !mapa.hasLayer(grupos[d])) { mapa.addLayer(grupos[d]); }
                        if (!ligado && mapa.hasLayer(grupos[d])) { mapa.removeLayer(grupos[d]); }
                        if (ligado) {
                            var gb = grupos[d].getBounds();
                            if (gb && gb.isValid()) {
                                limites = limites ? limites.extend(gb) : L.latLngBounds(gb.getSouthWest(), gb.getNorthEast());
                            }
                        }
                    });
                    if (limites && limites.isValid()) { mapa.fitBounds(limites, {padding: [30, 30]}); }
                    Object.keys(botoes).forEach(function(k) {
                        var ativo = (k === '__todos__') ? (sel === null) : (k === sel);
                        botoes[k].className = ativo ? 'pw-on' : '';
                    });
                }

                function criar(rotulo, chave, cor) {
                    var b = document.createElement('button');
                    b.type = 'button';
                    b.innerHTML = (cor ? '<span class="pw-d" style="background:' + cor + '"></span>' : '') + rotulo;
                    b.onclick = function() { atualizar(chave === '__todos__' ? null : chave); };
                    botoes[chave] = b;
                    barra.appendChild(b);
                }

                criar('Todos', '__todos__', null);
                dias.forEach(function(d) { criar(d, d, cores[d]); });
                botoes['__todos__'].className = 'pw-on';
                return div;
            };
            ctl.addTo(mapa);
        })();
        {% endmacro %}
    """)

    def __init__(self, grupos, cores):
        super().__init__()
        self._name = 'FiltroDiaControl'
        self.grupos_js = "{" + ", ".join(
            f"{json.dumps(d)}: {g.get_name()}" for d, g in grupos.items()) + "}"
        self.cores_js = json.dumps(cores)

_SETA_TEXTO = "\u00a0" * 8 + "\u25ba" + "\u00a0" * 8

def _add_setas(linha, cor, grupo):
    PolyLineTextPath(
        linha, _SETA_TEXTO, repeat=True, offset=0,
        attributes={'fill': '#ffffff', 'stroke': cor, 'stroke-width': '1.2',
                    'paint-order': 'stroke', 'font-size': '15', 'font-weight': 'bold',
                    'dy': '5'},
    ).add_to(grupo)

def criar_mapa(clientes, vendor_home, usar_osrm=True):
    clientes = [c for c in clientes if not c.get('Quinzenal') and not c.get('SemAtendimento')]
    if not clientes:
        return _novo_mapa([-7.2, -39.3], 9)

    lats = [c['latitude'] for c in clientes]
    lons = [c['longitude'] for c in clientes]
    m = _novo_mapa([np.mean(lats), np.mean(lons)], 10)

    por_dia = {}
    for c in clientes:
        por_dia.setdefault(c.get('cidade_display','?'), []).append(c)

    # Dias na ordem da semana (Seg, Ter, ...) para os botões do filtro
    dias_ordenados = sorted(por_dia.keys(), key=lambda d: ORDEM_INVERSA.get(d, 99))

    marcados_ini, marcados_ter = set(), set()
    grupos_dia, cores_dia = {}, {}

    for dia in dias_ordenados:
        lista = sorted(por_dia[dia], key=lambda x: x.get('ordem', 0))
        cor   = lista[0].get('cor', '#999')
        ini   = lista[0].get('inicio_dia')
        ter   = lista[0].get('termino_dia')

        grupo = folium.FeatureGroup(name=dia, show=True)
        grupo.add_to(m)
        grupos_dia[dia] = grupo
        cores_dia[dia]  = cor

        def add_linha(a, b, dash=None, cor=cor, grupo=grupo, usar=usar_osrm):
            coords = obter_rota_osrm(a, b) if usar else None
            if coords and len(coords) > 1:
                linha = folium.PolyLine(coords, color=cor, weight=4 if dash else 5,
                                        opacity=0.85, dash_array=dash).add_to(grupo)
            else:
                linha = folium.PolyLine([list(a), list(b)], color=cor,
                                        weight=3, opacity=0.5, dash_array='6 8').add_to(grupo)
            _add_setas(linha, cor, grupo)   # sentido: origem -> destino

        if ini:
            add_linha((ini[0], ini[1]), (lista[0]['latitude'], lista[0]['longitude']), dash='8 5')
        for i in range(len(lista)-1):
            add_linha((lista[i]['latitude'],   lista[i]['longitude']),
                      (lista[i+1]['latitude'], lista[i+1]['longitude']))
        if ter:
            add_linha((lista[-1]['latitude'], lista[-1]['longitude']), (ter[0], ter[1]), dash='8 5')

        if ini and dia not in marcados_ini:
            folium.Marker([ini[0], ini[1]],
                popup=folium.Popup(f"<b>Início · {dia}</b><br>{ini[2] if len(ini)>2 else ''}", max_width=220),
                tooltip=f"▶ Início {dia}",
                icon=folium.Icon(color='green', icon='play', prefix='fa')
            ).add_to(grupo)
            marcados_ini.add(dia)

        for cli in lista:
            folium.CircleMarker(
                [cli['latitude'], cli['longitude']],
                radius=7, color=cor, fill=True, fill_color=cor, fill_opacity=0.9,
                popup=folium.Popup(
                    f"<div style='font-family:sans-serif;min-width:170px'>"
                    f"<b>{cli.get('cod_cliente','')}</b><br>"
                    f"{cli.get('nome_cliente','')}<br>"
                    f"<small style='color:#888'>{dia} · visita {cli.get('ordem','')}</small></div>",
                    max_width=250
                ),
                tooltip=f"{cli.get('ordem','')}. {cli.get('cod_cliente','')} — {dia}"
            ).add_to(grupo)

        if ter and dia not in marcados_ter:
            folium.Marker([ter[0], ter[1]],
                popup=folium.Popup(f"<b>Término · {dia}</b><br>{ter[2] if len(ter)>2 else ''}", max_width=220),
                tooltip=f"⏹ Término {dia}",
                icon=folium.Icon(color='red', icon='stop', prefix='fa')
            ).add_to(grupo)
            marcados_ter.add(dia)

    # Controle de filtro por dia
    FiltroDiaControl(grupos_dia, cores_dia).add_to(m)
    return m

def _montar_tabela_display(df_resultado):
    df_tab = df_resultado[['Dia','Início','Término','Clientes','KM',
                            'Atend.','Desloc.','Total','Faturamento']].copy()
    tot_cli = df_tab['Clientes'].sum()
    tot_km  = df_tab['KM'].sum()
    tot_at  = df_tab['Atend.'].sum()
    tot_dl  = df_tab['Desloc.'].sum()
    tot_tt  = df_tab['Total'].sum()
    tot_fat = df_tab['Faturamento'].sum()

    df_tab['KM']      = df_tab['KM'].apply(lambda x: f"{x:.1f}")
    df_tab['Atend.']  = df_tab['Atend.'].apply(minutos_para_hhmm)
    df_tab['Desloc.'] = df_tab['Desloc.'].apply(minutos_para_hhmm)
    df_tab['Total']   = df_tab['Total'].apply(minutos_para_hhmm)

    df_tab = df_tab.drop(columns=['Faturamento'])

    total_row = {
        'Dia':'TOTAL','Início':'—','Término':'—',
        'Clientes': tot_cli, 'KM': f"{tot_km:.1f}",
        'Atend.': minutos_para_hhmm(tot_at), 'Desloc.': minutos_para_hhmm(tot_dl),
        'Total': minutos_para_hhmm(tot_tt),
    }
    df_tab = pd.concat([df_tab, pd.DataFrame([total_row])], ignore_index=True)
    return df_tab, tot_cli, tot_km, tot_at, tot_dl, tot_tt, tot_fat

# ── Relatório HTML
def gerar_html_relatorio(dados_rotas, incluir_mapas=True):
    data_geracao = datetime.now().strftime("%d/%m/%Y %H:%M")
    n = len(dados_rotas)

    # Totais
    med_cli     = sum(r['total_clientes']    for r in dados_rotas) / n if n else 0
    med_km_otim = sum(r['total_km_otim']     for r in dados_rotas) / n if n else 0
    med_km_pred = sum(r['total_km_pred']     for r in dados_rotas) / n if n else 0
    med_tmp     = sum(r['total_tempo_otim']  for r in dados_rotas) / n if n else 0
    med_fat     = sum(r.get('fat_rota',0) for r in dados_rotas) / n if n else 0

    total_km_otim_g = sum(r['total_km_otim']    for r in dados_rotas)
    total_km_pred_g = sum(r['total_km_pred']    for r in dados_rotas)
    total_dl_otim_g = sum(r['total_desloc_otim'] for r in dados_rotas)
    total_dl_pred_g = sum(r['total_desloc_pred'] for r in dados_rotas)

    ganho_km_g  = total_km_pred_g  - total_km_otim_g
    ganho_dl_g  = total_dl_pred_g  - total_dl_otim_g
    pct_km_g    = (ganho_km_g  / total_km_pred_g  * 100) if total_km_pred_g  > 0 else 0
    pct_dl_g    = (ganho_dl_g  / total_dl_pred_g  * 100) if total_dl_pred_g  > 0 else 0

    # Página 1: Rotas
    rows_p1 = ''
    for rota in dados_rotas:
        mapa_html_otim = ''
        mapa_html_pred = ''
        if incluir_mapas:
            if rota.get('mapa_otim'):
                try: mapa_html_otim = f"<div class='mapa-wrap'>{rota['mapa_otim']._repr_html_()}</div>"
                except: pass
            if rota.get('mapa_pred'):
                try: mapa_html_pred = f"<div class='mapa-wrap' id='mapa-atual-{rota['numero']}'>{rota['mapa_pred']._repr_html_()}</div>"
                except: pass

        # Dados do Cenário Atual
        clientes_pred_rota = rota.get('clientes_pred', [])
        por_dia_pred = {}
        for c in clientes_pred_rota:
            por_dia_pred.setdefault(c.get('cidade_display', '?'), []).append(c)

        ordem_visita_atual = []
        for dia, lista in por_dia_pred.items():
            lista = sorted(lista, key=lambda x: x.get('ordem', 0))
            ordem_visita_atual.append({
                'dia': dia,
                'clientes': [{
                    'ordem':    c.get('ordem', ''),
                    'cod':      str(c.get('cod_cliente', '')),
                    'nome':     str(c.get('nome_cliente', '')),
                    'endereco': str(c.get('endereco_cliente', '')),
                    'cidade':   str(c.get('Cidade', c.get('cidade_display', ''))),
                    'tempo':    f"{float(c.get('TempoVisita', 30) or 30):.0f} min",
                    'status':   'Quinzenal' if c.get('Quinzenal') else ('Sem Atendimento' if c.get('SemAtendimento') else ''),
                } for c in lista]
            })

        pdf_data_rota = {
            'numero':          rota['numero'],
            'vendedor':        rota['vendedor'],
            'km_atual':        f"{rota['total_km_pred']:.1f}",
            'desloc_atual':    minutos_para_hhmm(rota['total_desloc_pred']),
            'total_clientes':  rota['total_clientes'],
            'tem_mapa':        bool(mapa_html_pred),
            'tabela_atual':    rota['tabela_pred'][['Dia','Início','Término','Clientes','KM','Atend.','Desloc.','Total']].to_dict('records'),
            'ordem_visita':    ordem_visita_atual,
        }
        pdf_data_json = json.dumps(pdf_data_rota, ensure_ascii=False, default=_json_default)

        lista_sem_atendimento = rota.get('sem_atendimento', []) or []
        sem_atendimento_json  = json.dumps(lista_sem_atendimento, ensure_ascii=False, default=_json_default)

        def _linhas_tab(tabela):
            out = ''
            for _, row in tabela.iterrows():
                is_tot = row.get('Dia','') == 'TOTAL'
                cls    = ' class="tot"' if is_tot else ''
                out += (
                    f"<tr{cls}><td>{row.get('Dia','')}</td>"
                    f"<td>{row.get('Início','')}</td><td>{row.get('Término','')}</td>"
                    f"<td>{row['Clientes']}</td><td>{row['KM']}</td>"
                    f"<td>{row['Atend.']}</td><td>{row['Desloc.']}</td>"
                    f"<td>{row['Total']}</td></tr>"
                )
            return out

        legenda_html = ''.join(
            f'<span class="ldot"><span style="background:{r["cor"]};width:10px;height:10px;'
            f'border-radius:50%;display:inline-block;margin-right:5px"></span>{r["Dia"]}</span>'
            for _, r in rota['resultado_otim'].iterrows() if r['Clientes'] > 0
        )

        rows_p1 += f"""
        <div class="rota-sec">
          <script type="application/json" id="pdf-data-{rota['numero']}">{pdf_data_json}</script>
          <script type="application/json" id="sem-atendimento-{rota['numero']}">{sem_atendimento_json}</script>
          <div class="rota-hdr">Rota {rota['numero']} — {rota['vendedor']}
            <span class="rota-meta">{formatar_moeda(rota.get('fat_rota',0))}</span>
          </div>
          <div class="rota-body">
            <div style="display:flex;justify-content:flex-end;gap:10px;margin-bottom:12px">
              <button class="sem-atend-btn" onclick="abrirModalSemAtendimento({rota['numero']})">
                🚫 Sem Atendimento ({len(lista_sem_atendimento)})
              </button>
              <button class="detalhar-btn" onclick="abrirModalDetalharRota({rota['numero']})">
                🎯 Detalhar Rota
              </button>
              <button class="pdf-btn" onclick="exportarPDFRotaAtual({rota['numero']})">
                Exportar PDF - Cenario Atual
              </button>
            </div>
            <div class="kpis">
              <div class="kpi"><div class="v">{rota['total_clientes']}</div><div class="l">Clientes</div></div>
              <div class="kpi"><div class="v">{rota['total_km_otim']:.1f} km</div><div class="l">KM Otimizado</div></div>
              <div class="kpi"><div class="v">{rota['total_km_pred']:.1f} km</div><div class="l">KM Atual</div></div>
              <div class="kpi"><div class="v">{minutos_para_hhmm(rota['total_desloc_otim'])}</div><div class="l">Desloc. Otimizado</div></div>
              <div class="kpi"><div class="v">{minutos_para_hhmm(rota['total_desloc_pred'])}</div><div class="l">Desloc. Atual</div></div>
              <div class="kpi"><div class="v">{formatar_moeda(rota.get('fat_rota',0))}</div><div class="l">Faturamento</div></div>
            </div>
            <h4 style="color:#F45C08;margin:12px 0 6px">🟠 Cenário Otimizado </h4>
            <div class="tbl-wrap"><table>
              <thead><tr><th>Dia</th><th>Início</th><th>Término</th>
                <th>Cli.</th><th>KM</th><th>Atend.</th><th>Desloc.</th><th>Total</th>
              </tr></thead>
              <tbody>{_linhas_tab(rota['tabela_otim'])}</tbody>
            </table></div>
            {f'<details class="mapa-details"><summary>🗺️ Ver mapa — Cenário Otimizado</summary>{mapa_html_otim}</details>' if mapa_html_otim else ''}
            <h4 style="color:#f39c12;margin:14px 0 6px">🟡 Cenário Atual </h4>
            <div class="tbl-wrap"><table>
              <thead><tr><th>Dia</th><th>Início</th><th>Término</th>
                <th>Cli.</th><th>KM</th><th>Atend.</th><th>Desloc.</th><th>Total</th>
              </tr></thead>
              <tbody>{_linhas_tab(rota['tabela_pred'])}</tbody>
            </table></div>
            {f'<details class="mapa-details"><summary>🗺️ Ver mapa — Cenário Atual</summary>{mapa_html_pred}</details>' if mapa_html_pred else ''}
            <div class="leg">{legenda_html}
              <span class="ldot">🟢 Início &nbsp;🔴 Término</span>
            </div>
          </div>
        </div>"""

    # Página 2: Comparativo de Cenários
    def _bar_pair(label, val_pred, val_otim, unit='km'):
        max_v  = max(val_pred, val_otim, 0.001)
        pct_p  = val_pred / max_v * 100
        pct_o  = val_otim / max_v * 100
        ganho  = val_pred - val_otim
        sinal  = f"+{ganho:.1f}" if ganho >= 0 else f"{ganho:.1f}"
        cor_g  = '#2ecc71' if ganho >= 0 else '#e74c3c'
        if unit == 'min':
            lp = minutos_para_hhmm(val_pred)
            lo = minutos_para_hhmm(val_otim)
            lg = minutos_para_hhmm(abs(ganho))
            lg = f"+{lg}" if ganho >= 0 else f"-{lg}"
        else:
            lp = f"{val_pred:.1f} {unit}"
            lo = f"{val_otim:.1f} {unit}"
            lg = f"{sinal} {unit}"
        return f"""
        <div class="bar-group">
          <div class="bar-label">{label}</div>
          <div class="bar-row">
            <span class="bar-tag pred">Atual</span>
            <div class="bar-track"><div class="bar-fill pred-fill" style="width:{pct_p:.1f}%"></div></div>
            <span class="bar-val">{lp}</span>
          </div>
          <div class="bar-row">
            <span class="bar-tag otim">Otimiz.</span>
            <div class="bar-track"><div class="bar-fill otim-fill" style="width:{pct_o:.1f}%"></div></div>
            <span class="bar-val">{lo}</span>
          </div>
          <div class="bar-delta" style="color:{cor_g}">Redução: {lg}</div>
        </div>"""

    bars_km = ''
    bars_dl = ''
    rows_p2_detail = ''

    for rota in dados_rotas:
        bars_km += _bar_pair(f"Rota {rota['numero']} · {rota['vendedor']}", rota['total_km_pred'], rota['total_km_otim'], 'km')
        bars_dl += _bar_pair(f"Rota {rota['numero']} · {rota['vendedor']}", rota['total_desloc_pred'], rota['total_desloc_otim'], 'min')

        ganho_km = rota['total_km_pred']    - rota['total_km_otim']
        ganho_dl = rota['total_desloc_pred'] - rota['total_desloc_otim']
        pct_km   = (ganho_km / rota['total_km_pred']    * 100) if rota['total_km_pred']    > 0 else 0
        pct_dl   = (ganho_dl / rota['total_desloc_pred'] * 100) if rota['total_desloc_pred'] > 0 else 0
        cor_km   = '#2ecc71' if ganho_km >= 0 else '#e74c3c'
        cor_dl   = '#2ecc71' if ganho_dl >= 0 else '#e74c3c'

        rows_p2_detail += f"""
        <tr>
          <td>Rota {rota['numero']}</td>
          <td>{rota['vendedor']}</td>
          <td>{rota['total_km_pred']:.1f}</td>
          <td>{rota['total_km_otim']:.1f}</td>
          <td style="color:{cor_km};font-weight:600">{ganho_km:+.1f} ({pct_km:.1f}%)</td>
          <td>{minutos_para_hhmm(rota['total_desloc_pred'])}</td>
          <td>{minutos_para_hhmm(rota['total_desloc_otim'])}</td>
          <td style="color:{cor_dl};font-weight:600">{minutos_para_hhmm(abs(ganho_dl))} ({pct_dl:.1f}%)</td>
        </tr>"""

    # Página 3: Ordem de Visitas
    def _montar_tabelas_dia_ov(clientes_lista, rota):
        """Monta o HTML das tabelas de ordem de visita agrupadas por dia,
        sinalizando clientes 'Quinzenal' e 'Sem Atendimento' (não contabilizados em km/tempo)."""
        por_dia = {}
        for c in clientes_lista:
            dia = c.get('cidade_display', '?')
            por_dia.setdefault(dia, []).append(c)

        tabelas_dia = ''
        for dia, lista in por_dia.items():
            lista = sorted(lista, key=lambda x: x.get('ordem', 0))
            cor = lista[0].get('cor', '#999')
            linhas = ''
            for c in lista:
                is_quinz   = bool(c.get('Quinzenal'))
                is_sem     = bool(c.get('SemAtendimento'))
                if is_quinz:
                    tag_status = '<span class="badge-quinzenal">Quinzenal</span>'
                    row_cls    = ' class="row-quinzenal"'
                elif is_sem:
                    tag_status = '<span class="badge-sematend">Sem Atendimento</span>'
                    row_cls    = ' class="row-sematend"'
                else:
                    tag_status = ''
                    row_cls    = ''
                linhas += (
                    f"<tr{row_cls}>"
                    f"<td>{rota['numero']}</td>"
                    f"<td>{ORDEM_INVERSA.get(dia, dia)}</td>"
                    f"<td>{c.get('cod_cliente','')}</td>"
                    f"<td style='text-align:center;font-weight:700;color:{cor}'>{c.get('ordem','')}</td>"
                    f"<td>{c.get('razao_social','')}</td>"
                    f"<td>{c.get('nome_cliente','')}</td>"
                    f"<td>{c.get('Cidade', c.get('cidade_display',''))}</td>"
                    f"<td>{rota['vendedor']}</td>"
                    f"<td>{tag_status}</td>"
                    f"</tr>"
                )
            tabelas_dia += f"""
            <div style="margin-bottom:20px">
              <div style="display:flex;align-items:center;gap:10px;margin-bottom:8px">
                <span style="width:12px;height:12px;border-radius:50%;background:{cor};display:inline-block;flex-shrink:0"></span>
                <span style="font-weight:600;color:#f0f2f8;font-size:.9rem">{dia}</span>
                <span style="font-size:.75rem;color:#8892a4">{len(lista)} clientes</span>
              </div>
              <div class="tbl-wrap"><table>
                <thead><tr>
                  <th>Rota</th><th>Dia</th><th>Cód. Cliente</th>
                  <th style="text-align:center">Ordem</th>
                  <th>Razão Social</th><th>Nome</th>
                  <th>Cidade</th><th>Vendedor</th><th>Status</th>
                </tr></thead>
                <tbody>{linhas}</tbody>
              </table></div>
            </div>"""
        return tabelas_dia

    rows_p3 = ''
    for rota in dados_rotas:
        clientes_otim = rota.get('clientes_otim', [])
        clientes_pred = rota.get('clientes_pred', [])
        if not clientes_otim and not clientes_pred:
            continue

        tabelas_dia_otim  = _montar_tabelas_dia_ov(clientes_otim, rota)
        tabelas_dia_atual = _montar_tabelas_dia_ov(clientes_pred, rota)

        rows_p3 += f"""
        <div class="rota-sec">
          <div class="rota-hdr">Rota {rota['numero']} — {rota['vendedor']}
            <span class="rota-meta">{rota['total_clientes']} clientes</span>
          </div>
          <div class="rota-body">
            <div style="display:flex;justify-content:flex-end;margin-bottom:14px">
              <button class="xlsx-btn" onclick="exportarExcel('tbl-rota-{rota['numero']}',
                'Rota_{rota['numero']}_{rota['vendedor'].replace(' ','_')}')">
                ⬇️ Exportar Excel
              </button>
            </div>
            <div id="tbl-rota-{rota['numero']}">
              <div class="cenario-view cenario-otim">{tabelas_dia_otim}</div>
              <div class="cenario-view cenario-atual" style="display:none">{tabelas_dia_atual}</div>
            </div>
          </div>
        </div>"""

    html = f"""<!DOCTYPE html>
<html lang="pt-BR"><head><meta charset="UTF-8">
<title>PoleWay · Relatório Comparativo</title>
<style>
*{{margin:0;padding:0;box-sizing:border-box}}
body{{font-family:'Segoe UI',sans-serif;background:#0f1117;color:#e8eaf0}}

/* ── NAV ── */
.nav{{display:flex;align-items:center;background:#161b27;border-bottom:2px solid #1e2535;position:sticky;top:0;z-index:99}}
.nav-logo{{display:flex;align-items:center;padding:0 20px;flex-shrink:0;border-right:1px solid #1e2535;height:52px}}
.nav-logo img{{height:24px;width:auto;display:block}}
.nav-btn{{flex:1;padding:14px 20px;text-align:center;cursor:pointer;font-weight:600;
  font-size:.85rem;color:#8892a4;border:none;background:none;letter-spacing:.06em;
  text-transform:uppercase;transition:all .2s;border-bottom:3px solid transparent}}
.nav-btn.active{{color:#fff;border-bottom-color:#c0392b}}
.nav-btn:hover{{color:#fff}}
.page{{display:none;padding:24px}}
.page.active{{display:block}}

/* ── COMMON ── */
.hdr{{background:linear-gradient(120deg,#c0392b,#e55a1f);padding:24px 32px;border-radius:10px;margin-bottom:24px}}
.hdr h1{{font-size:1.5rem;font-weight:700}} .hdr small{{opacity:.8;font-size:.85rem}}
.kpis-g{{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:12px;margin-bottom:24px}}
.kpi{{background:#161b27;border:1px solid #1e2535;border-radius:8px;padding:14px;text-align:center}}
.kpi .v{{font-size:1.4rem;font-weight:700;color:#fff}}
.kpi .l{{font-size:.7rem;color:#8892a4;text-transform:uppercase;letter-spacing:.06em;margin-top:2px}}
.kpi.green .v{{color:#2ecc71}} .kpi.blue .v{{color:#F45C08}} .kpi.amber .v{{color:#f39c12}}
.section-title{{font-size:1.05rem;font-weight:600;color:#f0f2f8;margin:24px 0 12px;
  padding-bottom:8px;border-bottom:1px solid #1e2535}}

/* ── ROTA CARDS ── */
.rota-sec{{background:#161b27;border:1px solid #1e2535;border-radius:10px;margin-bottom:20px;overflow:hidden}}
.rota-hdr{{background:linear-gradient(100deg,#1e0a0a,#1e1208);border-left:3px solid #c0392b;
  padding:12px 20px;font-weight:600;font-size:.95rem}}
.rota-meta{{float:right;font-weight:400;font-size:.8rem;color:#8892a4}}
.rota-body{{padding:18px}}
.kpis{{display:grid;grid-template-columns:repeat(auto-fit,minmax(110px,1fr));gap:10px;margin-bottom:16px}}
.layout{{display:grid;grid-template-columns:1fr 1fr;gap:16px}}
.mapa-wrap{{height:380px;border-radius:8px;overflow:hidden;border:1px solid #1e2535}}
.mapa-wrap iframe{{width:100%;height:100%;border:none}}
.tbl-wrap{{overflow-x:auto}}
.leg{{display:flex;flex-wrap:wrap;gap:10px;align-items:center;margin-top:14px;
  padding-top:12px;border-top:1px solid #1e2535;font-size:.76rem;color:#8892a4}}
.ldot{{display:inline-flex;align-items:center;gap:5px}}
table{{width:100%;border-collapse:collapse;font-size:.77rem}}
th{{background:#1e2535;color:#8892a4;padding:8px 10px;text-align:left;
  font-size:.69rem;text-transform:uppercase;letter-spacing:.05em}}
td{{padding:8px 10px;border-bottom:1px solid #1e2535;color:#c8ccd8}}
tr.tot td{{background:#2a1e0a;color:#f5c842;font-weight:600;border:none}}
tr:hover td{{background:#1a2030}}
tr.row-quinzenal td{{background:rgba(52,152,219,.07)}}
tr.row-quinzenal:hover td{{background:rgba(52,152,219,.14)}}
tr.row-sematend td{{background:rgba(107,114,128,.08)}}
tr.row-sematend:hover td{{background:rgba(107,114,128,.16)}}

/* ── COMPARAÇÃO ── */
.comp-grid{{display:grid;grid-template-columns:1fr 1fr;gap:24px;margin-bottom:24px}}
.comp-panel{{background:#161b27;border:1px solid #1e2535;border-radius:10px;padding:20px}}
.comp-panel-title{{font-size:.8rem;color:#8892a4;text-transform:uppercase;letter-spacing:.1em;margin-bottom:16px}}
.bar-group{{margin-bottom:20px}}
.bar-label{{font-size:.82rem;color:#c8ccd8;margin-bottom:6px;font-weight:500}}
.bar-row{{display:flex;align-items:center;gap:8px;margin-bottom:4px}}
.bar-tag{{font-size:.65rem;font-weight:700;letter-spacing:.06em;text-transform:uppercase;
  width:56px;flex-shrink:0;text-align:right;padding-right:4px}}
.bar-tag.pred{{color:#f39c12}} .bar-tag.otim{{color:#F45C08}}
.bar-track{{flex:1;height:14px;background:#1e2535;border-radius:4px;overflow:hidden}}
.bar-fill{{height:100%;border-radius:4px;transition:width .6s ease}}
.bar-fill.pred-fill{{background:linear-gradient(90deg,#f39c12,#e67e22)}}
.bar-fill.otim-fill{{background:linear-gradient(90deg,#F45C08,#C24606)}}
.bar-val{{font-size:.75rem;color:#8892a4;width:62px;flex-shrink:0}}
.bar-delta{{font-size:.74rem;margin-top:2px;margin-left:64px;font-weight:600}}
.scatter-wrap{{background:#161b27;border:1px solid #1e2535;border-radius:10px;
  padding:20px;margin-bottom:24px}}
.summary-table{{width:100%;border-collapse:collapse;font-size:.77rem}}
.summary-table th{{background:#1e2535;color:#8892a4;padding:9px 12px;text-align:left;
  font-size:.68rem;text-transform:uppercase;letter-spacing:.05em}}
.summary-table td{{padding:9px 12px;border-bottom:1px solid #1e2535;color:#c8ccd8}}
.summary-table tr:hover td{{background:#1a2030}}
.summary-table tr.footer td{{background:#1e2a1e;color:#2ecc71;font-weight:700}}

@media(max-width:860px){{.layout,.comp-grid{{grid-template-columns:1fr}}}}
@media print{{body{{background:#fff;color:#000}}
  .rota-hdr,.hdr{{-webkit-print-color-adjust:exact;print-color-adjust:exact}}}}

/* ── MAPA EXPANDER ── */
.mapa-details{{margin-top:12px;border:1px solid #1e2535;border-radius:8px;overflow:hidden}}
.mapa-details summary{{
  padding:10px 16px;cursor:pointer;font-size:.82rem;font-weight:600;
  color:#8892a4;background:#1a2030;list-style:none;
  display:flex;align-items:center;gap:8px;
  transition:background .2s,color .2s;
}}
.mapa-details summary:hover{{background:#1e2535;color:#e8eaf0}}
.mapa-details[open] summary{{color:#e8eaf0;background:#1e2535;border-bottom:1px solid #1e2535}}
.mapa-details summary::after{{content:"▼";margin-left:auto;font-size:.65rem;transition:transform .2s}}
.mapa-details[open] summary::after{{transform:rotate(180deg)}}
.mapa-details .mapa-wrap{{height:420px;border-radius:0;border:none}}

/* ── XLSX BUTTON ── */
.xlsx-btn{{
  background:linear-gradient(135deg,#1a6b35,#27ae60);
  color:#fff;border:none;border-radius:6px;padding:8px 18px;
  font-size:.8rem;font-weight:600;cursor:pointer;
  letter-spacing:.04em;transition:opacity .2s;
}}
.xlsx-btn:hover{{opacity:.85}}

/* ── PDF BUTTON ── */
.pdf-btn{{
  background:linear-gradient(135deg,#a52a1f,#c0392b);
  color:#fff;border:none;border-radius:6px;padding:8px 18px;
  font-size:.8rem;font-weight:600;cursor:pointer;
  letter-spacing:.04em;transition:opacity .2s;
}}
.pdf-btn:hover{{opacity:.85}}
.pdf-btn:disabled{{opacity:.5;cursor:wait}}

/* ── SEM ATENDIMENTO BUTTON + MODAL ── */
.sem-atend-btn{{
  background:linear-gradient(135deg,#4a4f5e,#6b7280);
  color:#fff;border:none;border-radius:6px;padding:8px 18px;
  font-size:.8rem;font-weight:600;cursor:pointer;
  letter-spacing:.04em;transition:opacity .2s;
}}
.sem-atend-btn:hover{{opacity:.85}}
.modal-overlay{{
  display:none;position:fixed;inset:0;background:rgba(6,8,14,.72);
  z-index:1000;align-items:center;justify-content:center;padding:20px;
}}
.modal-overlay.open{{display:flex}}
.modal-box{{
  background:#161b27;border:1px solid #1e2535;border-radius:10px;
  max-width:640px;width:100%;max-height:80vh;overflow:auto;
  padding:22px 24px;box-shadow:0 10px 40px rgba(0,0,0,.5);
}}
.modal-box h3{{margin:0 0 4px;color:#f0f2f8;font-size:1.02rem}}
.modal-box .modal-sub{{color:#8892a4;font-size:.78rem;margin-bottom:14px}}
.modal-close-btn{{
  float:right;background:none;border:none;color:#8892a4;font-size:1.1rem;
  cursor:pointer;line-height:1;
}}
.modal-close-btn:hover{{color:#e8eaf0}}
.modal-box table{{width:100%;border-collapse:collapse;font-size:.8rem}}
.modal-box th{{background:#1e2535;color:#8892a4;padding:8px 10px;text-align:left;
  font-size:.68rem;text-transform:uppercase;letter-spacing:.05em}}
.modal-box td{{padding:8px 10px;border-bottom:1px solid #1e2535;color:#c8ccd8}}
.modal-empty{{color:#8892a4;font-size:.85rem;padding:8px 0}}
.modal-box.modal-wide{{max-width:1400px;width:96vw;max-height:92vh}}

/* ── BADGES ── */
.badge-quinzenal{{
  display:inline-block;background:rgba(52,152,219,.15);color:#3498db;
  border:1px solid rgba(52,152,219,.4);border-radius:20px;padding:2px 10px;
  font-size:.68rem;font-weight:700;letter-spacing:.03em;white-space:nowrap;
}}
.badge-sematend{{
  display:inline-block;background:rgba(107,114,128,.18);color:#9aa0ac;
  border:1px solid rgba(107,114,128,.4);border-radius:20px;padding:2px 10px;
  font-size:.68rem;font-weight:700;letter-spacing:.03em;white-space:nowrap;
}}

/* ── DETALHAR ROTA BUTTON ── */
.detalhar-btn{{
  background:linear-gradient(135deg,#1a5276,#2e86c1);
  color:#fff;border:none;border-radius:6px;padding:8px 18px;
  font-size:.8rem;font-weight:600;cursor:pointer;
  letter-spacing:.04em;transition:opacity .2s;
}}
.detalhar-btn:hover{{opacity:.85}}

/* ── FILTRO DE CENÁRIO (Ordem de Visitas) ── */
.ov-filtro{{display:flex;gap:10px;align-items:center;margin-bottom:18px;flex-wrap:wrap}}
.ov-filtro-label{{color:#8892a4;font-size:.8rem;text-transform:uppercase;letter-spacing:.06em}}
.filtro-btn{{
  background:#1e2535;color:#8892a4;border:1px solid #2a3244;border-radius:20px;
  padding:7px 16px;font-size:.78rem;font-weight:600;cursor:pointer;transition:all .2s;
}}
.filtro-btn:hover{{color:#e8eaf0;border-color:#3a4258}}
.filtro-btn.active{{background:linear-gradient(135deg,#c0392b,#e55a1f);color:#fff;border-color:transparent}}
.modal-cenario-toggle{{display:flex;gap:8px;margin-bottom:14px}}

</style></head><body>

<div id="modal-sem-atendimento" class="modal-overlay" onclick="fecharModalSemAtendimento(event)">
  <div class="modal-box" onclick="event.stopPropagation()">
    <button class="modal-close-btn" onclick="fecharModalSemAtendimento()">✕</button>
    <h3 id="modal-sem-atendimento-titulo">Clientes Sem Atendimento</h3>
    <div class="modal-sub">Não roteirizados — não entram na plotagem do mapa nem na contabilização de km/tempo.</div>
    <div id="modal-sem-atendimento-body"></div>
  </div>
</div>

<div id="modal-detalhar-rota" class="modal-overlay" onclick="fecharModalDetalharRota(event)">
  <div class="modal-box modal-wide" onclick="event.stopPropagation()">
    <button class="modal-close-btn" onclick="fecharModalDetalharRota()">✕</button>
    <h3 id="modal-detalhar-titulo">Ordem de Visitas — Rota</h3>
    <div class="modal-sub">Visitas da rota selecionada, conforme a página Ordem de Visitas.</div>
    <div class="modal-cenario-toggle">
      <button class="filtro-btn active" onclick="filtrarCenarioModal('otim', this)">🟠 Otimizado</button>
      <button class="filtro-btn" onclick="filtrarCenarioModal('atual', this)">🟡 Atual</button>
    </div>
    <div id="modal-detalhar-body"></div>
  </div>
</div>

<nav class="nav">
  <button class="nav-btn active" onclick="showPage('p1',this)">🚚 Análise de Rotas ({n})</button>
  <button class="nav-btn"       onclick="showPage('p2',this)">📊 Comparativo de Cenários</button>
  <button class="nav-btn"       onclick="showPage('p3',this)">📋 Ordem de Visitas</button>
</nav>

<!--  PÁGINA 1  -->
<div id="p1" class="page active">
<div class="hdr" style="text-align:center">
  <h1 style="text-align:center">🚚 PoleWay · Análise de Rotas</h1>
  <small>Equipe 318 em análise… &nbsp;·&nbsp; Gerado em {data_geracao} · OSRM · Visualização de Cenários por Rota</small>
</div>
<div class="kpis-g">
  <div class="kpi"><div class="v">{n}</div><div class="l">Rotas</div></div>
  <div class="kpi"><div class="v">{med_cli:.0f}</div><div class="l">Média Clientes</div></div>
  <div class="kpi blue"><div class="v">{med_km_otim:.1f} km</div><div class="l">KM Médio Otimizado</div></div>
  <div class="kpi amber"><div class="v">{med_km_pred:.1f} km</div><div class="l">KM Médio Atual</div></div>
  <div class="kpi"><div class="v">{minutos_para_hhmm(med_tmp)}</div><div class="l">Tempo Médio Otim.</div></div>
  <div class="kpi"><div class="v">{formatar_moeda(med_fat)}</div><div class="l">Fat. Médio</div></div>
</div>
{rows_p1}
</div>

<!--  PÁGINA 2  -->
<div id="p2" class="page">
<div class="hdr">
  <h1>📊 Comparativo: Atual vs Otimizado</h1>
  <small>Gerado em {data_geracao} · Comparativo de Cenários e ganhos por Otimização.</small>
</div>

<div class="kpis-g">
  <div class="kpi"><div class="v">{n}</div><div class="l">Rotas analisadas</div></div>
  <div class="kpi green"><div class="v">{ganho_km_g:.1f} km</div><div class="l">Redução total KM ({pct_km_g:.1f}%)</div></div>
  <div class="kpi green"><div class="v">{minutos_para_hhmm(ganho_dl_g)}</div><div class="l">Redução total Desloc. ({pct_dl_g:.1f}%)</div></div>
  <div class="kpi blue"><div class="v">{total_km_otim_g:.1f} km</div><div class="l">KM Total Otimizado</div></div>
  <div class="kpi amber"><div class="v">{total_km_pred_g:.1f} km</div><div class="l">KM Total Atual</div></div>
</div>

<div class="comp-grid">
  <div class="comp-panel">
    <div class="comp-panel-title">Distância por rota (km)</div>
    {bars_km}
  </div>
  <div class="comp-panel">
    <div class="comp-panel-title">Tempo de deslocamento por rota</div>
    {bars_dl}
  </div>
</div>

<div class="section-title">Detalhamento por Rota</div>
<div style="overflow-x:auto">
<table class="summary-table">
  <thead><tr>
    <th>Rota</th><th>Vendedor</th>
    <th>KM Atual</th><th>KM Otimiz.</th><th>Ganho KM</th>
    <th>Desloc. Atual</th><th>Desloc. Otimiz.</th><th>Ganho Desloc.</th>
  </tr></thead>
  <tbody>{rows_p2_detail}</tbody>
  <tfoot><tr class="footer">
    <td colspan="2">TOTAL</td>
    <td>{total_km_pred_g:.1f}</td>
    <td>{total_km_otim_g:.1f}</td>
    <td style="color:#2ecc71">{ganho_km_g:+.1f} km ({pct_km_g:.1f}%)</td>
    <td>{minutos_para_hhmm(total_dl_pred_g)}</td>
    <td>{minutos_para_hhmm(total_dl_otim_g)}</td>
    <td style="color:#2ecc71">{minutos_para_hhmm(ganho_dl_g)} ({pct_dl_g:.1f}%)</td>
  </tr></tfoot>
</table>
</div>

<p style="text-align:center;color:#3d4f6e;font-size:.75rem;margin-top:28px">
  PoleWay · OSRM · {data_geracao}
</p>
</div>

<!--  PÁGINA 3  -->
<div id="p3" class="page">
<div class="hdr">
  <h1 id="p3-titulo">📋 Ordem de Visitas — Cenário Otimizado</h1>
  <small>Sequência otimizada por Nearest Neighbor · Gerado em {data_geracao}</small>
</div>
<div class="ov-filtro">
  <span class="ov-filtro-label">Cenário:</span>
  <button class="filtro-btn active" onclick="filtrarCenarioOV('otim', this)">🟠 Otimizado</button>
  <button class="filtro-btn" onclick="filtrarCenarioOV('atual', this)">🟡 Atual</button>
</div>
{rows_p3}
<p style="text-align:center;color:#3d4f6e;font-size:.75rem;margin-top:28px">
  PoleWay · OSRM · {data_geracao}
</p>
</div>

<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.8.2/jspdf.plugin.autotable.min.js"></script>
<script>
async function exportarPDFRotaAtual(numero) {{
  var btn = event ? event.target.closest('button') : null;
  var dataEl = document.getElementById('pdf-data-' + numero);
  if (!dataEl) {{ alert('Dados da rota nao encontrados.'); return; }}
  var d = JSON.parse(dataEl.textContent);

  if (btn) {{ btn.disabled = true; btn.textContent = 'Gerando PDF...'; }}

  try {{
    var {{ jsPDF }} = window.jspdf;
    var doc = new jsPDF({{ orientation: 'portrait', unit: 'mm', format: 'a4' }});
    var pageW = doc.internal.pageSize.getWidth();
    var pageH = doc.internal.pageSize.getHeight();
    var margin = 15;
    var contentW = pageW - margin * 2;
    var y = margin;

    // Paleta profissional (tons de laranja institucionais, base #F45C08)
    var corPrimaria   = [194, 70, 6];    // laranja escuro #C24606 (titulos, cabecalhos de tabela)
    var corAccent     = [244, 92, 8];    // laranja vibrante #F45C08 (linha e destaques)
    var corTexto      = [45, 45, 50];    // texto padrao
    var corTextoSuave = [110, 116, 128]; // texto secundario
    var corLinha      = [225, 227, 232]; // linhas divisorias
    var corFundoAlt   = [250, 240, 232]; // fundo linhas alternadas (tom quente suave)

    function novaPagina() {{
      doc.addPage();
      y = margin;
      desenharCabecalhoPagina();
    }}

    function garantirEspaco(alturaNecessaria) {{
      if (y + alturaNecessaria > pageH - 18) {{
        novaPagina();
      }}
    }}

    function desenharCabecalhoPagina() {{
      doc.setDrawColor(corAccent[0], corAccent[1], corAccent[2]);
      doc.setLineWidth(0.6);
      doc.line(margin, 10, pageW - margin, 10);
      doc.setFontSize(8);
      doc.setFont('helvetica', 'normal');
      doc.setTextColor(corTextoSuave[0], corTextoSuave[1], corTextoSuave[2]);
      doc.text('PoleWay - Relatorio de Rota', margin, 7);
      doc.text('Rota ' + d.numero, pageW - margin, 7, {{ align: 'right' }});
    }}

    function tituloSecao(texto) {{
      garantirEspaco(14);
      doc.setFontSize(11);
      doc.setFont('helvetica', 'bold');
      doc.setTextColor(corPrimaria[0], corPrimaria[1], corPrimaria[2]);
      doc.text(texto, margin, y);
      y += 1.5;
      doc.setDrawColor(corLinha[0], corLinha[1], corLinha[2]);
      doc.setLineWidth(0.3);
      doc.line(margin, y, pageW - margin, y);
      y += 6;
    }}

    // -- Capa / cabecalho do documento
    doc.setFillColor(corPrimaria[0], corPrimaria[1], corPrimaria[2]);
    doc.rect(0, 0, pageW, 30, 'F');
    doc.setDrawColor(corAccent[0], corAccent[1], corAccent[2]);
    doc.setLineWidth(1.2);
    doc.line(0, 30, pageW, 30);

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(16);
    doc.setTextColor(255, 255, 255);
    doc.text('Relatorio de Rota - Cenario Atual', margin, 14);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(10.5);
    doc.setTextColor(220, 222, 228);
    doc.text('Rota ' + d.numero + ' - ' + d.vendedor, margin, 22);

    doc.setFontSize(8);
    doc.setTextColor(190, 194, 204);
    doc.text('Gerado em ' + new Date().toLocaleString('pt-BR'), pageW - margin, 22, {{ align: 'right' }});

    y = 40;

    // -- Indicadores principais
    tituloSecao('Indicadores Principais');
    var kpis = [
      ['Distancia Total (Atual)', d.km_atual + ' km'],
      ['Tempo de Deslocamento (Atual)', d.desloc_atual],
      ['Quantidade de Clientes', String(d.total_clientes)],
    ];
    doc.autoTable({{
      startY: y, margin: {{ left: margin, right: margin }}, theme: 'plain',
      body: kpis,
      styles: {{ fontSize: 9.5, cellPadding: {{ top: 2, bottom: 2, left: 0, right: 4 }}, textColor: corTexto }},
      columnStyles: {{
        0: {{ fontStyle: 'normal', textColor: corTextoSuave, cellWidth: 70 }},
        1: {{ fontStyle: 'bold', textColor: corPrimaria }}
      }}
    }});
    y = doc.lastAutoTable.finalY + 8;

    // -- Resumo por dia
    tituloSecao('Cenario Atual - Resumo por Dia');
    doc.autoTable({{
      startY: y, margin: {{ left: margin, right: margin }},
      head: [['Dia','Inicio','Termino','Clientes','KM','Atendimento','Deslocamento','Total']],
      body: d.tabela_atual.map(function(r) {{
        return [r['Dia'], r['Início'], r['Término'], r['Clientes'], r['KM'], r['Atend.'], r['Desloc.'], r['Total']];
      }}),
      styles: {{ fontSize: 8, cellPadding: 3, textColor: corTexto, lineColor: corLinha, lineWidth: 0.2 }},
      headStyles: {{ fillColor: corPrimaria, textColor: [255,255,255], fontStyle: 'bold', halign: 'center' }},
      alternateRowStyles: {{ fillColor: corFundoAlt }},
      columnStyles: {{ 3: {{ halign: 'center' }}, 4: {{ halign: 'center' }}, 5: {{ halign: 'center' }}, 6: {{ halign: 'center' }}, 7: {{ halign: 'center' }} }},
      didParseCell: function(data) {{
        if (data.row.raw && data.row.raw[0] === 'TOTAL') {{
          data.cell.styles.fillColor = [235, 238, 243];
          data.cell.styles.textColor = corPrimaria;
          data.cell.styles.fontStyle = 'bold';
        }}
      }},
      didDrawPage: function() {{ desenharCabecalhoPagina(); }}
    }});
    y = doc.lastAutoTable.finalY + 8;

    // -- Ordem de visita por dia
    d.ordem_visita.forEach(function(grupo) {{
      garantirEspaco(20);
      tituloSecao('Ordem de Visita - ' + grupo.dia);
      doc.autoTable({{
        startY: y, margin: {{ left: margin, right: margin }},
        head: [['Ordem','Cod. Cliente','Nome / Razao Social','Endereco Completo','Cidade','T. Visita','Status']],
        body: grupo.clientes.map(function(c) {{
          return [c.ordem, c.cod, c.nome, c.endereco, c.cidade, c.tempo, c.status];
        }}),
        styles: {{ fontSize: 7.5, cellPadding: 2.5, textColor: corTexto, lineColor: corLinha, lineWidth: 0.2 }},
        headStyles: {{ fillColor: corPrimaria, textColor: [255,255,255], fontStyle: 'bold' }},
        alternateRowStyles: {{ fillColor: corFundoAlt }},
        columnStyles: {{ 0: {{ halign: 'center', cellWidth: 14 }}, 3: {{ cellWidth: 40 }}, 5: {{ halign: 'center', cellWidth: 16 }}, 6: {{ halign: 'center', cellWidth: 18 }} }},
        didDrawPage: function() {{ desenharCabecalhoPagina(); }}
      }});
      y = doc.lastAutoTable.finalY + 8;
    }});

    // -- Rodape com numeracao de paginas
    var totalPaginas = doc.internal.getNumberOfPages();
    for (var p = 1; p <= totalPaginas; p++) {{
      doc.setPage(p);
      doc.setDrawColor(corLinha[0], corLinha[1], corLinha[2]);
      doc.setLineWidth(0.2);
      doc.line(margin, pageH - 14, pageW - margin, pageH - 14);
      doc.setFontSize(7.5);
      doc.setFont('helvetica', 'normal');
      doc.setTextColor(corTextoSuave[0], corTextoSuave[1], corTextoSuave[2]);
      doc.text('PoleWay - Sistema de Otimizacao de Rotas', margin, pageH - 9);
      doc.text('Pagina ' + p + ' de ' + totalPaginas, pageW - margin, pageH - 9, {{ align: 'right' }});
    }}

    doc.save('Rota_' + d.numero + '_' + d.vendedor.replace(/\\s+/g,'_') + '_Atual.pdf');
  }} catch (err) {{
    console.error(err);
    alert('Erro ao gerar PDF: ' + err.message);
  }} finally {{
    if (btn) {{ btn.disabled = false; btn.textContent = 'Exportar PDF - Cenario Atual'; }}
  }}
}}

function showPage(id, btn) {{
  document.querySelectorAll('.page').forEach(p => p.classList.remove('active'));
  document.querySelectorAll('.nav-btn').forEach(b => b.classList.remove('active'));
  document.getElementById(id).classList.add('active');
  btn.classList.add('active');
}}

// ── Filtro de Cenário na página "Ordem de Visitas" (Otimizado / Atual)
function filtrarCenarioOV(tipo, btn) {{
  document.querySelectorAll('#p3 .cenario-otim').forEach(el => el.style.display = tipo === 'otim' ? '' : 'none');
  document.querySelectorAll('#p3 .cenario-atual').forEach(el => el.style.display = tipo === 'atual' ? '' : 'none');
  document.querySelectorAll('#p3 .ov-filtro .filtro-btn').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  var titulo = document.getElementById('p3-titulo');
  if (titulo) {{
    titulo.textContent = tipo === 'otim'
      ? '📋 Ordem de Visitas — Cenário Otimizado'
      : '📋 Ordem de Visitas — Cenário Atual';
  }}
}}

// ── Botão "Detalhar Rota" (Análise de Rotas) — pop-up só com as visitas da rota
function abrirModalDetalharRota(numero) {{
  var origem = document.getElementById('tbl-rota-' + numero);
  var body   = document.getElementById('modal-detalhar-body');
  if (!origem) {{
    body.innerHTML = '<div class="modal-empty">Nenhuma visita encontrada para esta rota.</div>';
  }} else {{
    body.innerHTML = origem.innerHTML;
    body.querySelectorAll('.cenario-otim').forEach(el => el.style.display = '');
    body.querySelectorAll('.cenario-atual').forEach(el => el.style.display = 'none');
  }}
  document.getElementById('modal-detalhar-titulo').textContent = 'Ordem de Visitas — Rota ' + numero;
  var toggleBtns = document.querySelectorAll('#modal-detalhar-rota .modal-cenario-toggle .filtro-btn');
  toggleBtns.forEach((b, i) => b.classList.toggle('active', i === 0));
  document.getElementById('modal-detalhar-rota').classList.add('open');
}}

function fecharModalDetalharRota(e) {{
  document.getElementById('modal-detalhar-rota').classList.remove('open');
}}

function filtrarCenarioModal(tipo, btn) {{
  document.querySelectorAll('#modal-detalhar-body .cenario-otim').forEach(el => el.style.display = tipo === 'otim' ? '' : 'none');
  document.querySelectorAll('#modal-detalhar-body .cenario-atual').forEach(el => el.style.display = tipo === 'atual' ? '' : 'none');
  document.querySelectorAll('#modal-detalhar-rota .modal-cenario-toggle .filtro-btn').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
}}

function abrirModalSemAtendimento(numero) {{
  var dataEl = document.getElementById('sem-atendimento-' + numero);
  var lista  = [];
  try {{ lista = dataEl ? JSON.parse(dataEl.textContent) : []; }} catch (e) {{ lista = []; }}

  document.getElementById('modal-sem-atendimento-titulo').textContent =
    'Clientes Sem Atendimento — Rota ' + numero;

  var body = document.getElementById('modal-sem-atendimento-body');
  if (!lista.length) {{
    body.innerHTML = '<div class="modal-empty">Nenhum cliente sem atendimento nesta rota.</div>';
  }} else {{
    var linhas = lista.map(function(c) {{
      var motivo = c.motivo || 'Sem Atendimento';
      var tag = motivo === 'Quinzenal'
        ? '<span class="badge-quinzenal">Quinzenal</span>'
        : '<span class="badge-sematend">Sem Atendimento</span>';
      return '<tr><td>' + (c.cod || '') + '</td><td>' + (c.nome || '') + '</td><td>' + (c.cidade || '') + '</td><td>' + tag + '</td></tr>';
    }}).join('');
    body.innerHTML =
      '<table><thead><tr><th>Cód Cliente</th><th>Nome Fantasia</th><th>Cidade</th><th>Motivo</th></tr></thead>' +
      '<tbody>' + linhas + '</tbody></table>';
  }}
  document.getElementById('modal-sem-atendimento').classList.add('open');
}}

function fecharModalSemAtendimento(e) {{
  document.getElementById('modal-sem-atendimento').classList.remove('open');
}}

function exportarExcel(containerId, nomeArquivo) {{
  var container = document.getElementById(containerId);
  if (!container) {{ alert('Dados nao encontrados.'); return; }}

  // Exporta apenas o cenário atualmente visível (Otimizado ou Atual)
  var escopo = container.querySelector('.cenario-otim') &&
               container.querySelector('.cenario-otim').style.display !== 'none'
    ? container.querySelector('.cenario-otim')
    : (container.querySelector('.cenario-atual') || container);

  var tables = escopo.querySelectorAll('table');
  if (!tables.length) {{ alert('Nenhuma tabela encontrada.'); return; }}

  var wb = XLSX.utils.book_new();

  tables.forEach(function(tbl, idx) {{
    // Pega o nome do dia do título anterior
    var tituloEl = tbl.closest('div[style*="margin-bottom"]');
    var diaLabel = 'Dia_' + (idx + 1);
    if (tituloEl) {{
      var spans = tituloEl.querySelectorAll('span');
      if (spans.length >= 2) diaLabel = spans[1].textContent.trim().replace(/[^a-zA-Z0-9 ]/g,'').trim();
    }}
    var ws = XLSX.utils.table_to_sheet(tbl);
    // Ajustar largura das colunas: Rota, Dia, Cód. Cliente, Ordem, Razão Social, Nome, Cidade, Vendedor, Status
    ws['!cols'] = [{{wch:8}},{{wch:14}},{{wch:14}},{{wch:8}},{{wch:32}},{{wch:32}},{{wch:20}},{{wch:20}},{{wch:12}}];
    XLSX.utils.book_append_sheet(wb, ws, diaLabel.substring(0, 31));
  }});

  XLSX.writeFile(wb, nomeArquivo + '.xlsx');
}}
</script>
</body></html>"""
    return html

# ── Exportação Excel
def gerar_excel_ordem_visitas(dados_rotas):
    import io
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        for rota in dados_rotas:
            clientes = rota.get('clientes_otim', [])
            if not clientes:
                continue
            rows = []
            for c in sorted(clientes, key=lambda x: (
                    ORDEM_INVERSA.get(x.get('cidade_display', ''), 99),
                    x.get('ordem', 0))):
                rows.append({
                    'Rota':          rota['numero'],
                    'Dia':           ORDEM_INVERSA.get(c.get('cidade_display', ''), c.get('cidade_display', '')),
                    'Cód. Cliente':  c.get('cod_cliente', ''),
                    'Ordem':         c.get('ordem', ''),
                    'Razão Social':  c.get('razao_social', ''),
                    'Nome':          c.get('nome_cliente', ''),
                    'Cidade':        c.get('Cidade', ''),
                    'Vendedor':      rota['vendedor'],
                    'Status':        'Quinzenal' if c.get('Quinzenal') else ('Sem Atendimento' if c.get('SemAtendimento') else ''),
                })
            if not rows:
                continue
            df_sheet = pd.DataFrame(rows)
            sheet_name = f"Rota {rota['numero']}"[:31]
            df_sheet.to_excel(writer, sheet_name=sheet_name, index=False)
            # Ajustar larguras
            ws = writer.sheets[sheet_name]
            col_widths = [8, 8, 14, 8, 32, 32, 20, 20, 12]
            for i, w in enumerate(col_widths, 1):
                ws.column_dimensions[ws.cell(1, i).column_letter].width = w
    output.seek(0)
    return output.read()


# ── Interface
def main():
    df_clientes              = load_clientes()
    df_vendedores            = load_vendedores()
    df_fat_rotas, df_fat_cidades = load_faturamento()
    pernoites_data           = load_pernoites()
    osrm_ok                  = testar_osrm_api()

    if df_clientes.empty:
        st.error("Arquivo de clientes não encontrado ou inválido.")
        st.stop()

    rotas_disponiveis = sorted(df_clientes['ROTA'].dropna().unique().tolist())
    tem_visita_global = df_clientes['Visita'].notna().any()

    with st.sidebar:
        st.markdown("## Configurações")
        ca, cb = st.columns(2)
        ca.success("OSRM ✓"      if osrm_ok         else "OSRM ✗")
        cb.success("Pernoites ✓" if pernoites_data   else "Pernoites ✗")
        if tem_visita_global:
            st.success("Coluna 'Visita' detectada ✓")
        else:
            st.warning("Coluna 'Visita' não encontrada — Atual usará ordem do arquivo")
        if not df_fat_rotas.empty:
            st.success(f"Faturamento · {len(df_fat_rotas)} rotas")

        usar_osrm = st.checkbox("Usar OSRM API", value=osrm_ok,
                                help="Desmarque para cálculo aproximado (mais rápido)")
        st.markdown("### Rotas")
        rotas_selecionadas = st.multiselect(
            "Selecionar rotas:",
            options=rotas_disponiveis,
            default=rotas_disponiveis[:3] if len(rotas_disponiveis) > 3 else rotas_disponiveis,
            format_func=lambda x: f"Rota {int(x)}" if pd.notna(x) else "—"
        )
        st.markdown("---")
        analisar = st.button("Analisar Rotas", use_container_width=True, type="primary")

    if 'dados_exportar' not in st.session_state:
        st.session_state.dados_exportar = []

    aba_rotas, aba_comp = st.tabs(["🚚 Rotas", "📊 Comparação"])

    with aba_rotas:
        st.markdown('<div style="text-align:center"><div class="page-title">🚚 PoleWay · Análise de Rotas</div></div>', unsafe_allow_html=True)
        st.markdown('<div style="text-align:center"><div class="page-sub">Equipe 318 em análise… &nbsp;·&nbsp; Roteamento via OSRM · Cenário Otimizado vs Atual</div></div>', unsafe_allow_html=True)

    if analisar:
        st.session_state.dados_exportar = []

        med_fat_g = 0
        if not df_fat_rotas.empty:
            fat_sel = df_fat_rotas[df_fat_rotas['Rota'].isin(rotas_selecionadas)]
            if not fat_sel.empty:
                med_fat_g = fat_sel['Faturamento'].sum() / len(rotas_selecionadas)

        with aba_rotas:
            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Clientes",     len(df_clientes))
            c2.metric("Rotas totais", len(rotas_disponiveis))
            c3.metric("Vendedores",   len(df_vendedores))
            c4.metric("Fat. médio",   formatar_moeda(med_fat_g))
            st.markdown("---")

        prog = st.progress(0)
        stat = st.empty()

        for i, rota_num in enumerate(sorted(rotas_selecionadas)):
            prog.progress((i+1) / len(rotas_selecionadas))
            stat.caption(f"Processando rota {int(rota_num)}…")

            df_rota = df_clientes[df_clientes['ROTA'] == rota_num].copy()
            if df_rota.empty:
                continue

            vendor_home   = (-7.2131, -39.3153)
            nome_vendedor = "—"
            if not df_vendedores.empty and 'Rota' in df_vendedores.columns:
                vend = df_vendedores[df_vendedores['Rota'] == rota_num]
                if not vend.empty:
                    row_v = vend.iloc[0]
                    if 'latitude' in row_v and 'longitude' in row_v and pd.notna(row_v['latitude']) and pd.notna(row_v['longitude']):
                        vendor_home = (float(row_v['latitude']), float(row_v['longitude']))
                    if 'Vendedor' in row_v and pd.notna(row_v['Vendedor']):
                        nome_vendedor = str(row_v['Vendedor'])

            fat_rota = 0
            if not df_fat_rotas.empty:
                fr = df_fat_rotas[df_fat_rotas['Rota'] == rota_num]
                if not fr.empty:
                    fat_rota = fr['Faturamento'].iloc[0]

            df_otim, clientes_otim, df_pred, clientes_pred, clientes_sem_atendimento = analisar_rota(
                df_rota, rota_num, vendor_home, df_fat_cidades, pernoites_data, usar_osrm
            )
            if df_otim is None or df_otim.empty:
                continue

            total_cli = df_otim['Clientes'].sum()
            if total_cli == 0:
                continue

            tab_otim, tot_cli, tot_km_o, tot_at_o, tot_dl_o, tot_tt_o, tot_fat_o = _montar_tabela_display(df_otim)
            tab_pred, _,       tot_km_p, tot_at_p, tot_dl_p, tot_tt_p, tot_fat_p = _montar_tabela_display(df_pred)

            ganho_km = tot_km_p  - tot_km_o
            ganho_dl = tot_dl_p  - tot_dl_o
            pct_km   = (ganho_km / tot_km_p  * 100) if tot_km_p  > 0 else 0
            pct_dl   = (ganho_dl / tot_dl_p * 100) if tot_dl_p > 0 else 0

            mapa_otim = criar_mapa(clientes_otim, vendor_home, usar_osrm)
            mapa_pred = criar_mapa(clientes_pred, vendor_home, usar_osrm)

            with aba_rotas:
                st.markdown(f"""
                <div class="rota-card">
                  <div>
                    <div class="rota-card-num">Rota {int(rota_num)}</div>
                    <div class="rota-card-title">{nome_vendedor} · {total_cli} clientes</div>
                  </div>
                  <div class="rota-card-meta">{formatar_moeda(fat_rota)}</div>
                </div>""", unsafe_allow_html=True)

                col_g1, col_g2, col_g3 = st.columns(3)
                col_g1.metric("KM Otimizado",    f"{tot_km_o:.1f} km", delta=f"-{ganho_km:.1f} km vs Atual" if ganho_km>0 else f"+{abs(ganho_km):.1f} km vs Atual")
                col_g2.metric("KM Atual", f"{tot_km_p:.1f} km")
                col_g3.metric("Redução KM",      f"{ganho_km:.1f} km", delta=f"{pct_km:.1f}%")

                st.markdown("**🔵 Rota Otimizada**")
                def style_row(row):
                    if row['Dia'] == 'TOTAL':
                        return ['background-color:#2a1e0a;color:#f5c842;font-weight:700'] * len(row)
                    return [''] * len(row)
                st.dataframe(tab_otim.style.apply(style_row, axis=1),
                             use_container_width=True, hide_index=True, height=300)
                with st.expander("🗺️ Visualizar Mapa — Otimizado"):
                    st_folium(mapa_otim, width=None, height=420, key=f"map_otim_{rota_num}", returned_objects=[])

                st.markdown("**🟡 Rota Atual**")
                st.dataframe(tab_pred.style.apply(style_row, axis=1),
                             use_container_width=True, hide_index=True, height=300)
                with st.expander("🗺️ Visualizar Mapa — Atual"):
                    st_folium(mapa_pred, width=None, height=420, key=f"map_pred_{rota_num}", returned_objects=[])

                legenda = ''.join(
                    f'<span class="legenda-dot"><span style="background:{r["cor"]}"></span>{r["Dia"]}</span>'
                    for _, r in df_otim.iterrows() if r['Clientes'] > 0
                )
                st.markdown(
                    f'<div class="legenda-row">{legenda}'
                    f'<span class="legenda-dot">🟢 Início &nbsp;🔴 Término</span></div>',
                    unsafe_allow_html=True
                )

                if clientes_sem_atendimento:
                    with st.expander(f"🚫 Sem Atendimento / Quinzenal ({len(clientes_sem_atendimento)}) — não roteirizados"):
                        st.dataframe(
                            pd.DataFrame(clientes_sem_atendimento).rename(
                                columns={'cod':'Cód Cliente','nome':'Nome Fantasia','cidade':'Cidade','motivo':'Motivo'}
                            ),
                            use_container_width=True, hide_index=True
                        )

                st.markdown("---")

            st.session_state.dados_exportar.append({
                'numero': int(rota_num), 'vendedor': nome_vendedor,
                'total_clientes': tot_cli,
                'total_km_otim':  tot_km_o, 'total_km_pred':    tot_km_p,
                'total_atend_otim': tot_at_o, 'total_atend_pred': tot_at_p,
                'total_desloc_otim': tot_dl_o, 'total_desloc_pred': tot_dl_p,
                'total_tempo_otim':  tot_tt_o, 'total_tempo_pred':  tot_tt_p,
                'fat_rota': fat_rota,
                'tabela_otim': tab_otim, 'tabela_pred': tab_pred,
                'resultado_otim': df_otim, 'resultado_pred': df_pred,
                'mapa_otim': mapa_otim,   'mapa_pred':   mapa_pred,
                'clientes_otim': clientes_otim,
                'clientes_pred': clientes_pred,
                'sem_atendimento': clientes_sem_atendimento,
            })

        prog.empty(); stat.empty()

        with aba_comp:
            if st.session_state.dados_exportar:
                dados = st.session_state.dados_exportar
                n_rotas = len(dados)

                tot_km_o_g  = sum(r['total_km_otim']     for r in dados)
                tot_km_p_g  = sum(r['total_km_pred']     for r in dados)
                tot_dl_o_g  = sum(r['total_desloc_otim'] for r in dados)
                tot_dl_p_g  = sum(r['total_desloc_pred'] for r in dados)
                ganho_km_g  = tot_km_p_g  - tot_km_o_g
                ganho_dl_g  = tot_dl_p_g  - tot_dl_o_g
                pct_km_gg   = (ganho_km_g / tot_km_p_g  * 100) if tot_km_p_g  > 0 else 0
                pct_dl_gg   = (ganho_dl_g / tot_dl_p_g * 100) if tot_dl_p_g > 0 else 0

                st.markdown('<div class="page-title">📊 Atual vs Otimizado</div>', unsafe_allow_html=True)
                st.markdown('<div class="page-sub">Potencial de ganho aplicando Nearest Neighbor sobre Cenário oodem Atual</div>', unsafe_allow_html=True)

                m1, m2, m3, m4 = st.columns(4)
                m1.metric("KM Total Atual",  f"{tot_km_p_g:.1f} km")
                m2.metric("KM Total Otimizado", f"{tot_km_o_g:.1f} km",
                          delta=f"-{ganho_km_g:.1f} km ({pct_km_gg:.1f}%)")
                m3.metric("Desloc. Atual",   minutos_para_hhmm(tot_dl_p_g))
                m4.metric("Desloc. Otimizado",  minutos_para_hhmm(tot_dl_o_g),
                          delta=f"-{minutos_para_hhmm(ganho_dl_g)} ({pct_dl_gg:.1f}%)")

                st.markdown("---")

                # Barras comparativas por rota
                st.markdown("#### Distância por Rota")
                col_bk, col_bd = st.columns(2)

                with col_bk:
                    st.caption("KM rodado")
                    for r in dados:
                        max_v = max(r['total_km_pred'], r['total_km_otim'], 0.001)
                        pct_p = r['total_km_pred'] / max_v * 100
                        pct_o = r['total_km_otim'] / max_v * 100
                        ganho = r['total_km_pred'] - r['total_km_otim']
                        cor   = '#2ecc71' if ganho >= 0 else '#e74c3c'
                        st.markdown(f"""
                        <div class="comp-box">
                          <div class="comp-label">Rota {r['numero']} · {r['vendedor']}</div>
                          <div style="display:flex;align-items:center;gap:8px;margin-bottom:4px">
                            <span style="font-size:.65rem;color:#f39c12;width:56px;text-align:right">Atual</span>
                            <div style="flex:1;height:12px;background:#1e2535;border-radius:3px">
                              <div style="width:{pct_p:.1f}%;height:100%;background:linear-gradient(90deg,#f39c12,#e67e22);border-radius:3px"></div>
                            </div>
                            <span style="font-size:.75rem;color:#8892a4;width:60px">{r['total_km_pred']:.1f} km</span>
                          </div>
                          <div style="display:flex;align-items:center;gap:8px">
                            <span style="font-size:.65rem;color:#3498db;width:56px;text-align:right">Otimiz.</span>
                            <div style="flex:1;height:12px;background:#1e2535;border-radius:3px">
                              <div style="width:{pct_o:.1f}%;height:100%;background:linear-gradient(90deg,#3498db,#2980b9);border-radius:3px"></div>
                            </div>
                            <span style="font-size:.75rem;color:#8892a4;width:60px">{r['total_km_otim']:.1f} km</span>
                          </div>
                          <div style="font-size:.73rem;margin-top:5px;margin-left:64px;color:{cor};font-weight:600">
                            Redução: {ganho:+.1f} km</div>
                        </div>""", unsafe_allow_html=True)

                with col_bd:
                    st.caption("Tempo de deslocamento")
                    for r in dados:
                        max_v = max(r['total_desloc_pred'], r['total_desloc_otim'], 0.001)
                        pct_p = r['total_desloc_pred'] / max_v * 100
                        pct_o = r['total_desloc_otim'] / max_v * 100
                        ganho = r['total_desloc_pred'] - r['total_desloc_otim']
                        cor   = '#2ecc71' if ganho >= 0 else '#e74c3c'
                        st.markdown(f"""
                        <div class="comp-box">
                          <div class="comp-label">Rota {r['numero']} · {r['vendedor']}</div>
                          <div style="display:flex;align-items:center;gap:8px;margin-bottom:4px">
                            <span style="font-size:.65rem;color:#f39c12;width:56px;text-align:right">Atual</span>
                            <div style="flex:1;height:12px;background:#1e2535;border-radius:3px">
                              <div style="width:{pct_p:.1f}%;height:100%;background:linear-gradient(90deg,#f39c12,#e67e22);border-radius:3px"></div>
                            </div>
                            <span style="font-size:.75rem;color:#8892a4;width:70px">{minutos_para_hhmm(r['total_desloc_pred'])}</span>
                          </div>
                          <div style="display:flex;align-items:center;gap:8px">
                            <span style="font-size:.65rem;color:#3498db;width:56px;text-align:right">Otimiz.</span>
                            <div style="flex:1;height:12px;background:#1e2535;border-radius:3px">
                              <div style="width:{pct_o:.1f}%;height:100%;background:linear-gradient(90deg,#3498db,#2980b9);border-radius:3px"></div>
                            </div>
                            <span style="font-size:.75rem;color:#8892a4;width:70px">{minutos_para_hhmm(r['total_desloc_otim'])}</span>
                          </div>
                          <div style="font-size:.73rem;margin-top:5px;margin-left:64px;color:{cor};font-weight:600">
                            Redução: {minutos_para_hhmm(abs(ganho))}</div>
                        </div>""", unsafe_allow_html=True)

                st.markdown("---")
                st.markdown("#### Resumo por Rota")

                rows_comp = []
                for r in dados:
                    gkm = r['total_km_pred']     - r['total_km_otim']
                    gdl = r['total_desloc_pred'] - r['total_desloc_otim']
                    pkm = (gkm / r['total_km_pred']     * 100) if r['total_km_pred']     > 0 else 0
                    pdl = (gdl / r['total_desloc_pred'] * 100) if r['total_desloc_pred'] > 0 else 0
                    rows_comp.append({
                        'Rota':            f"Rota {r['numero']}",
                        'Vendedor':        r['vendedor'],
                        'KM Atual':     f"{r['total_km_pred']:.1f}",
                        'KM Otimiz.':      f"{r['total_km_otim']:.1f}",
                        'Ganho KM':        f"{gkm:+.1f} ({pkm:.1f}%)",
                        'Desloc. Atual':minutos_para_hhmm(r['total_desloc_pred']),
                        'Desloc. Otimiz.': minutos_para_hhmm(r['total_desloc_otim']),
                        'Ganho Desloc.':   f"{minutos_para_hhmm(abs(gdl))} ({pdl:.1f}%)",
                    })

                df_comp = pd.DataFrame(rows_comp)
                st.dataframe(df_comp, use_container_width=True, hide_index=True)

        st.success("Análise concluída.")

    # Exportar
    if st.session_state.dados_exportar:
        st.markdown("### Exportar Relatório")
        c1, c2, c3 = st.columns(3)
        ts = datetime.now().strftime('%Y%m%d_%H%M')
        with c1:
            st.download_button("🗺️ HTML com Mapas (2 páginas)",
                gerar_html_relatorio(st.session_state.dados_exportar, True),
                f"poleway_comparativo_{ts}.html", "text/html",
                use_container_width=True, type="primary")
        with c2:
            st.download_button("📄 HTML sem Mapas",
                gerar_html_relatorio(st.session_state.dados_exportar, False),
                f"poleway_{ts}.html", "text/html", use_container_width=True)
        with c3:
            st.info("Ctrl+P no navegador para exportar PDF")

        st.markdown("#### 📋 Ordem de Visitas (Excel)")
        excel_bytes = gerar_excel_ordem_visitas(st.session_state.dados_exportar)
        st.download_button(
            "⬇️ Exportar Ordem de Visitas (.xlsx)",
            excel_bytes,
            f"ordem_visitas_otimizado_{ts}.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    elif not analisar:
        with aba_rotas:
            st.markdown("### Dados Carregados")
            ca, cb = st.columns(2)
            with ca:
                st.markdown(f"**Clientes:** `{ARQUIVO_CLIENTES}`")
                st.markdown(f"**Total:** {len(df_clientes)} registros")
                st.markdown(f"**Rotas:** {rotas_disponiveis}")
                st.markdown(f"**Coluna Visita:** {'✅ Detectada' if tem_visita_global else '⚠️ Não encontrada'}")
            with cb:
                st.markdown(f"**Vendedores:** {len(df_vendedores)}")
                st.markdown(f"**Faturamento:** {len(df_fat_rotas)} rotas" if not df_fat_rotas.empty else "**Faturamento:** não carregado")
                st.markdown(f"**Pernoites:** {len(pernoites_data)} rotas" if pernoites_data else "**Pernoites:** não carregado")

if __name__ == "__main__":
    main()