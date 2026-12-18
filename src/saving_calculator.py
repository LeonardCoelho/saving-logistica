"""Cálculo do saving logístico de cargas antecipadas.

Uso:
    python src/saving_calculator.py [planilha_de_cargas.xlsx] [saida.xlsx] [--aba ANTECIPADAS] [--parametros data/parametros.xlsx]

Custos, nomes de transportadoras, origens e perfis de veículo ficam em data/parametros.xlsx
(veja a aba LEIA-ME desse arquivo).
"""
import truststore
truststore.inject_into_ssl()  # usa os certificados do Windows (inclui o da rede da empresa)

import argparse
import json
import os
import re
import sys
import time
import unicodedata
from datetime import datetime, timedelta, time as dt_time
from math import atan2, ceil, cos, radians, sin, sqrt

import pandas as pd
from geopy.exc import GeocoderServiceError, GeocoderTimedOut
from geopy.geocoders import Nominatim

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from formatacao_excel import FORMATOS, escrever_tabela, subtitulo, titulo  # noqa: E402

# ----------------------------------------------------------------------------------------------
# Normalização de textos
# ----------------------------------------------------------------------------------------------

def normalize_city(texto):
    if not isinstance(texto, str):
        return ""
    texto = texto.replace('\xa0', ' ')
    return ''.join(c for c in unicodedata.normalize('NFD', texto) if unicodedata.category(c) != 'Mn').upper().strip()


def chave_nome(nome):
    """Sem acento, sem pontuação, espaços simples: 'Alfa & Cia.' -> 'ALFA CIA'."""
    return ' '.join(re.sub(r'[^A-Z0-9 ]', ' ', normalize_city(str(nome))).split())


PALAVRAS_GENERICAS = set(
    'TRANSPORTES TRANSPORTE TRANSP TRANSPORT TRANS TRANSPORTADORA LTDA SA S A ME EPP EIRELI LOGISTICA LOGISTICAS '
    'LOG E DE DO DA CIA COM COMERCIO RODOVIARIO RODOVIARIOS ROD SERV SERVICOS INTER OPERACOES FILIAL TR TRA RODOV SH '
    'MG MS PR SP SC'.split())


def nucleo_nome(nome):
    """Só as palavras que identificam a empresa: 'TRANSP ALFA LTDA' -> 'ALFA'."""
    return ' '.join(w for w in chave_nome(nome).split() if w not in PALAVRAS_GENERICAS)


def chave_perfil(perfil):
    p = '_'.join(chave_nome(perfil).split())
    return p.replace('REFRIGERADA', 'REFRIGERADO').replace('SECA', 'SECO')


def tipo_do_perfil(perfil):
    """Deduz o tipo de veículo do código do perfil: CARRETA_DE_28_PLT_SECA_BRA -> 'CARRETA SECO'."""
    p = '_'.join(normalize_city(str(perfil)).replace('-', '_').replace('/', '_').split())
    temp = 'REFRIGERADO' if re.search(r'REFR|REEF', p) else 'SECO'
    for prefixo, tipo in (('CARRETA', 'CARRETA'), ('RODO_TREM', 'CARRETA'), ('BI_TREM', 'CARRETA'), ('TRUCK', 'TRUCK'),
                          ('TOCO', 'TOCO'), ('VUC', 'VUC'), ('VAN', 'VAN'), ('3_4', '3/4')):
        if p.startswith(prefixo):
            return f'{tipo} {temp}'
    return None


def paletes_do_perfil(perfil):
    m = re.search(r'(\d+)_PLTS?', '_'.join(normalize_city(str(perfil)).split()))
    return int(m.group(1)) if m else None


def limpar_uf(uf):
    """'BSP' -> 'SP', ' sp ' -> 'SP'."""
    uf = normalize_city(uf if isinstance(uf, str) else '')
    if len(uf) == 3 and uf.startswith('B'):
        uf = uf[1:]
    return uf or None


MESES_EN_PT = {'FEV': 'FEB', 'ABR': 'APR', 'MAI': 'MAY', 'AGO': 'AUG', 'SET': 'SEP', 'OUT': 'OCT', 'DEZ': 'DEC'}


def converter_data(valor):
    """Aceita datetime, '22/01/2026', '2026-01-22', '22-JAN-26 08:27:00', '22-FEV-26', número do Excel."""
    if valor is None or (not isinstance(valor, str) and pd.isna(valor)) or valor == '':
        return pd.NaT
    if isinstance(valor, (pd.Timestamp, datetime)):
        return pd.Timestamp(valor)
    if isinstance(valor, dt_time):  # só hora, sem data (ex.: PROCV que não achou nada)
        return pd.NaT
    if isinstance(valor, (int, float)):
        return pd.Timestamp('1899-12-30') + pd.to_timedelta(valor, unit='D')
    texto = str(valor).strip().upper()
    for pt, en in MESES_EN_PT.items():
        texto = texto.replace(f'-{pt}-', f'-{en}-')
    for fmt in ('%d-%b-%y %H:%M:%S', '%d-%b-%y %H:%M', '%d-%b-%y', '%d-%b-%Y %H:%M:%S', '%d-%b-%Y'):
        try:
            return pd.Timestamp(datetime.strptime(texto, fmt))
        except ValueError:
            pass
    return pd.to_datetime(texto, dayfirst=True, errors='coerce')


# ----------------------------------------------------------------------------------------------
# Distância (geocodificação com cache)
# ----------------------------------------------------------------------------------------------

coordenadas_fixas = {
    "SAO PAULO, SP": (-23.5505, -46.6333),
    "CAMPINAS, SP": (-22.9056, -47.0608),
    "CURITIBA, PR": (-25.4284, -49.2733),
    "RIO DE JANEIRO, RJ": (-22.9068, -43.1729),
}

geolocator = Nominatim(user_agent="saving_calculator", timeout=10)

cache_file = 'coord_cache.json'
if os.path.exists(cache_file):
    with open(cache_file, 'r') as f:
        coord_cache = json.load(f)
else:
    coord_cache = {}


def save_cache():
    with open(cache_file, 'w') as f:
        json.dump(coord_cache, f)


def get_coordinates(city_name, uf=None, retries=3):
    city_name = normalize_city(city_name)
    uf = normalize_city(uf) if isinstance(uf, str) else ""
    query = f"{city_name}, {uf}" if uf else city_name

    if query in coordenadas_fixas:
        return coordenadas_fixas[query]
    if query in coord_cache:
        return coord_cache[query]

    for _ in range(retries):
        try:
            location = geolocator.geocode(f"{query}, Brazil")
            if location:
                coord = (location.latitude, location.longitude)
                coord_cache[query] = coord
                save_cache()
                time.sleep(1)
                return coord
            break
        except GeocoderTimedOut:
            time.sleep(1)
        except GeocoderServiceError as e:
            print(f"⚠️  Erro ao geocodificar '{query}': {e}")
            return None  # falha de rede: não grava no cache

    try:
        location = geolocator.geocode(f"{city_name}, Brazil")
        if location:
            coord = (location.latitude, location.longitude)
            coord_cache[query] = coord
            save_cache()
            return coord
    except (GeocoderTimedOut, GeocoderServiceError):
        return None

    coord_cache[query] = None
    save_cache()
    return None


def haversine(coord1, coord2):
    R = 6371
    lat1, lon1 = coord1
    lat2, lon2 = coord2
    dlat = radians(lat2 - lat1)
    dlon = radians(lon2 - lon1)
    a = sin(dlat / 2) ** 2 + cos(radians(lat1)) * cos(radians(lat2)) * sin(dlon / 2) ** 2
    return R * (2 * atan2(sqrt(a), sqrt(1 - a)))


# ----------------------------------------------------------------------------------------------
# Parâmetros (data/parametros.xlsx)
# ----------------------------------------------------------------------------------------------

class Parametros:
    def __init__(self, arquivo):
        if not os.path.exists(arquivo):
            raise SystemExit(f"❌ Arquivo de parâmetros não encontrado: {arquivo}")
        print(f"⚙️  Parâmetros: '{arquivo}'")
        x = pd.ExcelFile(arquivo)
        abas = {normalize_city(a): a for a in x.sheet_names}

        def ler(nome):
            if nome not in abas:
                raise SystemExit(f"❌ Aba '{nome}' não encontrada em {arquivo}")
            df = pd.read_excel(x, abas[nome])
            df.columns = ['_'.join(chave_nome(c).split()) for c in df.columns]
            return df.dropna(how='all')

        p = ler('PARAMETROS')
        valores = dict(zip(p['PARAMETRO'].map(chave_nome).str.replace(' ', '_'), p['VALOR']))
        self.km_por_dia = float(valores.get('KM_POR_DIA', 650))
        self.fator_rota = float(valores.get('FATOR_ROTA', 1.15))
        self.paletes_padrao = int(valores.get('PALETES_PADRAO', 30))

        t = ler('TRANSPORTADORAS')
        self.transp_exato, self.transp_nucleo = {}, {}
        for padrao, nome in zip(t['TRANSPORTADORA'], t['NOME_NO_SISTEMA']):
            padrao = ' '.join(str(padrao).split()).upper()
            for n in (nome, padrao):
                if isinstance(n, str) and n.strip():
                    self.transp_exato[chave_nome(n)] = padrao
                    self.transp_nucleo.setdefault(nucleo_nome(n), padrao)

        o = ler('ORIGENS')
        self.origens = {chave_nome(c): (limpar_uf(u), chave_nome(cd) if isinstance(cd, str) else '')
                        for c, u, cd in zip(o['CIDADE_ORIGEM'], o['UF_ORIGEM'], o['CD_ORIGEM'])}

        pf = ler('PERFIS')
        self.perfis = {chave_perfil(pr): (normalize_city(tp) if isinstance(tp, str) and tp.strip() else None,
                                          int(q) if pd.notna(q) else None)
                       for pr, tp, q in zip(pf['PERFIL_VEICULO'], pf['TIPO_VEICULO'], pf['QTD_PALETES'])}

        a = ler('ARMAZENAGEM')
        a['_T'] = a['TRANSPORTADORA'].map(self.transportadora)
        a['_CD'] = a['CD_ORIGEM'].map(chave_nome)
        a['_P'] = a['PERFIL_VEICULO'].map(chave_perfil)
        tipo_col = a['TIPO_VEICULO'] if 'TIPO_VEICULO' in a.columns else pd.Series(None, index=a.index)
        a['_TIPO'] = [normalize_city(tc) if isinstance(tc, str) and tc.strip() else self.perfil(pv)[0]
                      for tc, pv in zip(tipo_col, a['PERFIL_VEICULO'])]
        for c in ('VALOR_TRANSBORDO', 'VALOR_POR_PALETE'):
            a[c] = pd.to_numeric(a[c], errors='coerce')
        self.armazenagem = a

        d = ler('DIARIA')
        if 'UF_BASE' not in d.columns and 'UF_ORIGEM' in d.columns:  # nome antigo da coluna
            d = d.rename(columns={'UF_ORIGEM': 'UF_BASE'})
        d['_T'] = d['TRANSPORTADORA'].map(self.transportadora)
        d['_UF'] = d['UF_BASE'].map(limpar_uf)
        d['_TIPO'] = d['TIPO_VEICULO'].map(lambda s: normalize_city(s) if isinstance(s, str) else None)
        d['VALOR_DIARIA'] = pd.to_numeric(d['VALOR_DIARIA'], errors='coerce')
        self.diaria = d
        self.validar()

    def validar(self):
        """Avisa sobre problemas de cadastro que distorcem o cálculo."""
        avisos = []
        for aba, df in (('ARMAZENAGEM', self.armazenagem), ('DIARIA', self.diaria)):
            sem = sorted(set(df.loc[df['_T'].isna(), 'TRANSPORTADORA'].astype(str)))
            if sem:
                avisos.append(f"{aba}: transportadora(s) fora da aba TRANSPORTADORAS: {sem}")
        a = self.armazenagem
        chave = ['_T', '_CD', a.get('CD_DESTINO', pd.Series('', index=a.index)).map(chave_nome).rename('_DEST'), '_P']
        conf = a.assign(_DEST=chave[2]).groupby(['_T', '_CD', '_DEST', '_P'])[['VALOR_TRANSBORDO', 'VALOR_POR_PALETE']] \
            .nunique().max(axis=1)
        for (t, cd, dest, p) in conf[conf > 1].index:
            avisos.append(f"ARMAZENAGEM: valores diferentes para {t} / {cd} / {dest} / {p} (usada a média)")
        conf = self.diaria.groupby(['_T', '_UF', '_TIPO'])['VALOR_DIARIA'].nunique()
        for (t, uf, tp) in conf[conf > 1].index:
            avisos.append(f"DIARIA: valores diferentes para {t} / {uf} / {tp} (usada a média)")
        sem_tipo = sorted(set(self.diaria.loc[self.diaria['_TIPO'].isna(), 'TRANSPORTADORA'].astype(str)))
        if sem_tipo:
            avisos.append(f"DIARIA: linhas sem TIPO_VEICULO: {sem_tipo}")
        for aviso in avisos:
            print(f"⚠️  Parâmetros — {aviso}")

    def transportadora(self, nome):
        """Nome padrão da transportadora (aba TRANSPORTADORAS) ou None se não cadastrada."""
        if not isinstance(nome, str) or not nome.strip():
            return None
        return self.transp_exato.get(chave_nome(nome)) or self.transp_nucleo.get(nucleo_nome(nome))

    def perfil(self, perfil):
        """(tipo de veículo, qtd paletes) do perfil — da aba PERFIS ou deduzido do código."""
        if not isinstance(perfil, str) or not perfil.strip():
            return None, None
        tipo, qtd = self.perfis.get(chave_perfil(perfil), (None, None))
        return tipo or tipo_do_perfil(perfil), qtd or paletes_do_perfil(perfil)

    def custo_armazenagem(self, transp, cd, perfil, tipo):
        t = self.armazenagem[self.armazenagem['_T'] == transp]
        if t.empty:
            return None
        p = chave_perfil(perfil) if isinstance(perfil, str) else None
        tentativas = (
            ('transportadora + CD + perfil', (t['_CD'] == cd) & (t['_P'] == p)),
            ('transportadora + CD + tipo', (t['_CD'] == cd) & (t['_TIPO'] == tipo)),
            ('transportadora + perfil (outro CD)', t['_P'] == p),
            ('transportadora + tipo (outro CD)', t['_TIPO'] == tipo),
            ('transportadora + CD (outro veículo)', t['_CD'] == cd),
        )
        for nivel, mask in tentativas:
            sel = t[mask]
            if len(sel) and (sel['VALOR_TRANSBORDO'].notna().any() or sel['VALOR_POR_PALETE'].notna().any()):
                return (float(sel['VALOR_TRANSBORDO'].mean()) if sel['VALOR_TRANSBORDO'].notna().any() else 0.0,
                        float(sel['VALOR_POR_PALETE'].mean()) if sel['VALOR_POR_PALETE'].notna().any() else 0.0,
                        nivel)
        return None

    def custo_diaria(self, transp, uf, tipo):
        t = self.diaria[(self.diaria['_T'] == transp) & self.diaria['VALOR_DIARIA'].notna()]
        if t.empty:
            return None
        # UF_BASE é a base da transportadora (não a origem da carga). Se ela tem base na UF de
        # origem da carga, usa essa base; senão, a diária dela (média, se as bases tiverem valores diferentes).
        sel = t[(t['_UF'] == uf) & (t['_TIPO'] == tipo)]
        if len(sel):
            return float(sel['VALOR_DIARIA'].mean()), 'transportadora + tipo (base na UF da carga)'
        sel = t[t['_TIPO'] == tipo]
        if len(sel):
            nivel = 'transportadora + tipo' if sel['VALOR_DIARIA'].nunique() == 1 else 'transportadora + tipo (média das bases)'
            return float(sel['VALOR_DIARIA'].mean()), nivel
        return None


# ----------------------------------------------------------------------------------------------
# Leitura da planilha de cargas
# ----------------------------------------------------------------------------------------------

ALIASES_COLUNAS = {
    'UF': 'UF DESTINO', 'UF DEST': 'UF DESTINO', 'UF ORIG': 'UF ORIGEM',
    'ORIGEM': 'CIDADE ORIGEM', 'DESTINO': 'CIDADE DESTINO',
    'DATA DE COLETA': 'DATA COLETA', 'DATA DA AGENDA': 'DATA AGENDA',
    'NOME DA TRANSPORTADORA': 'TRANSPORTADORA',
    'PERFIL': 'PERFIL VEICULO', 'TIPO DE VEICULO': 'PERFIL VEICULO', 'TIPO DE VEICULO LIBERADO': 'PERFIL VEICULO',
}
COLUNAS_OBRIGATORIAS = ['CIDADE ORIGEM', 'CIDADE DESTINO', 'TRANSPORTADORA', 'DATA COLETA', 'DATA AGENDA']


def ler_cargas(arquivo, aba_desejada):
    abas = pd.ExcelFile(arquivo).sheet_names
    aba = next((a for a in abas if normalize_city(a) == normalize_city(aba_desejada)), abas[0])
    print(f"📄 Cargas: '{arquivo}' — aba '{aba}'")
    df = pd.read_excel(arquivo, sheet_name=aba).dropna(how='all').dropna(axis=1, how='all')
    df.columns = [normalize_city(str(c)) for c in df.columns]
    df = df.rename(columns={k: v for k, v in ALIASES_COLUNAS.items() if k in df.columns and v not in df.columns})
    faltando = [c for c in COLUNAS_OBRIGATORIAS if c not in df.columns]
    if faltando:
        raise SystemExit(f"❌ Colunas obrigatórias não encontradas: {faltando}\n   Colunas na planilha: {list(df.columns)}")

    col_oc = next((c for c in df.columns if re.search(r'\bOC\b', c)), None)
    if col_oc and col_oc != 'N OC':
        df = df.rename(columns={col_oc: 'N OC'})

    if 'PERFIL VEICULO' not in df.columns:
        df['PERFIL VEICULO'] = buscar_perfis(arquivo, abas, df)
    return df.reset_index(drop=True)


def buscar_perfis(arquivo, abas, df):
    """Perfil do veículo vindo da aba PÁTIO (Carregamento -> TIPO DE VEÍCULO LIBERADO) pelo Nº da OC."""
    aba_patio = next((a for a in abas if normalize_city(a) == 'PATIO'), None)
    if 'N OC' not in df.columns or aba_patio is None:
        print("⚠️  Sem coluna de perfil do veículo e sem aba PÁTIO: perfil ficará vazio")
        return None
    print(f"🚚 Buscando o perfil do veículo na aba '{aba_patio}'...")
    p = pd.read_excel(arquivo, sheet_name=aba_patio,
                      usecols=lambda c: normalize_city(str(c)) in ('CARREGAMENTO', 'TIPO DE VEICULO LIBERADO'))
    p.columns = [normalize_city(c) for c in p.columns]
    p = p.dropna(subset=['CARREGAMENTO']).drop_duplicates('CARREGAMENTO')
    mapa = dict(zip(pd.to_numeric(p['CARREGAMENTO'], errors='coerce'),
                    p['TIPO DE VEICULO LIBERADO'].map(lambda s: ' '.join(str(s).split()) if pd.notna(s) else None)))
    return pd.to_numeric(df['N OC'], errors='coerce').map(mapa)


# ----------------------------------------------------------------------------------------------
# Cálculo
# ----------------------------------------------------------------------------------------------

def calcular_linha(row, prm):
    r = {}
    pend = []

    transp = prm.transportadora(row['TRANSPORTADORA'])
    r['TRANSPORTADORA'] = transp or row['TRANSPORTADORA']
    if not transp:
        pend.append('Transportadora não cadastrada (aba TRANSPORTADORAS)')

    cidade_origem = chave_nome(row['CIDADE ORIGEM'])
    uf_orig_cad, cd = prm.origens.get(cidade_origem, (None, None))
    uf_origem = limpar_uf(row.get('UF ORIGEM')) or uf_orig_cad
    if cidade_origem not in prm.origens:
        pend.append('Cidade de origem não cadastrada (aba ORIGENS)')
    r['UF ORIGEM'] = uf_origem

    perfil = row.get('PERFIL VEICULO')
    perfil = perfil if isinstance(perfil, str) and perfil.strip() else None
    tipo, paletes = prm.perfil(perfil)
    r['PERFIL VEICULO'] = perfil
    r['TIPO VEICULO'] = tipo
    if not perfil:
        pend.append('Perfil do veículo não encontrado (OC fora do PÁTIO)')
    elif not tipo:
        pend.append('Perfil sem tipo de veículo (aba PERFIS)')
    r['PALETES'] = paletes or prm.paletes_padrao

    # Datas e distância
    coleta, agenda = row['DATA COLETA'], row['DATA AGENDA']
    dias_antecipados = None
    if pd.isna(coleta) or pd.isna(agenda):
        pend.append('Data de coleta ou agenda inválida/vazia')
    else:
        c1 = get_coordinates(row['CIDADE ORIGEM'], uf_origem)
        c2 = get_coordinates(row['CIDADE DESTINO'], row.get('UF DESTINO'))
        if not c1 or not c2:
            pend.append('Cidade de origem/destino não localizada no mapa')
        else:
            dist = haversine(c1, c2) * prm.fator_rota
            dias_transito = ceil(dist / prm.km_por_dia)
            limite = agenda - timedelta(days=dias_transito)
            dias_antecipados = max(0, ceil((limite - coleta).total_seconds() / 86400))
            r['DISTANCIA KM'] = round(dist, 1)
            r['DIAS TRANSITO'] = dias_transito
            r['DATA LIMITE COLETA'] = limite
            r['DIAS ANTECIPADOS'] = dias_antecipados

    # Custos
    arm = prm.custo_armazenagem(transp, cd, perfil, tipo) if transp else None
    if arm:
        transbordo, por_palete, nivel = arm
        r['TRANSBORDO'] = transbordo
        r['VALOR POR PALETE'] = por_palete
        r['CUSTO ARMAZENAGEM'] = transbordo + r['PALETES'] * por_palete
        r['BASE ARMAZENAGEM'] = nivel
        if perfil and not paletes and por_palete:
            pend.append(f'Perfil sem QTD_PALETES (aba PERFIS) — usado o padrão de {prm.paletes_padrao}')

    dia = prm.custo_diaria(transp, uf_origem, tipo) if transp else None
    if dia:
        r['DIARIA POR DIA'], r['BASE DIARIA'] = dia
        if dias_antecipados is not None:
            r['CUSTO DIARIAS'] = dia[0] * dias_antecipados

    # Regra: havendo armazenagem, o saving é a armazenagem; senão, as diárias
    if dias_antecipados is None:
        r['REGRA'] = 'Não calculado'
    elif arm:
        r['REGRA'] = 'Armazenagem'
        r['SAVING'] = r['CUSTO ARMAZENAGEM']
    elif dia:
        r['REGRA'] = 'Diária'
        r['SAVING'] = r['CUSTO DIARIAS']
    else:
        r['REGRA'] = 'Sem custo cadastrado'
        r['SAVING'] = 0.0
        if transp:
            pend.append('Transportadora sem custo de armazenagem nem diária (abas ARMAZENAGEM/DIARIA)')

    r['PENDENCIA'] = '; '.join(pend) if pend else None
    return r


# ----------------------------------------------------------------------------------------------
# Relatório
# ----------------------------------------------------------------------------------------------

COLUNAS_SAIDA = [
    # (coluna interna, título no Excel, formato)
    ('N OC', 'Nº OC', None),
    ('TRANSPORTADORA', 'TRANSPORTADORA', None),
    ('TRANSPORTADORA SISTEMA', 'TRANSPORTADORA (NOME NO SISTEMA)', None),
    ('CIDADE ORIGEM', 'CIDADE ORIGEM', None),
    ('UF ORIGEM', 'UF ORIGEM', None),
    ('CIDADE DESTINO', 'CIDADE DESTINO', None),
    ('UF DESTINO', 'UF DESTINO', None),
    ('PERFIL VEICULO', 'PERFIL VEÍCULO', None),
    ('TIPO VEICULO', 'TIPO VEÍCULO', None),
    ('PALETES', 'PALETES', 'inteiro'),
    ('DATA COLETA', 'DATA COLETA', 'datahora'),
    ('DATA AGENDA', 'DATA AGENDA', 'datahora'),
    ('DISTANCIA KM', 'DISTÂNCIA ESTIMADA (KM)', 'km'),
    ('DIAS TRANSITO', 'DIAS DE TRÂNSITO', 'inteiro'),
    ('DATA LIMITE COLETA', 'DATA LIMITE DE COLETA', 'datahora'),
    ('DIAS ANTECIPADOS', 'DIAS ANTECIPADOS', 'inteiro'),
    ('TRANSBORDO', 'TRANSBORDO (R$)', 'moeda'),
    ('VALOR POR PALETE', 'VALOR POR PALETE (R$)', 'moeda'),
    ('CUSTO ARMAZENAGEM', 'CUSTO ARMAZENAGEM (R$)', 'moeda'),
    ('BASE ARMAZENAGEM', 'ARMAZENAGEM ENCONTRADA POR', None),
    ('DIARIA POR DIA', 'DIÁRIA (R$/DIA)', 'moeda'),
    ('CUSTO DIARIAS', 'CUSTO DIÁRIAS (R$)', 'moeda'),
    ('BASE DIARIA', 'DIÁRIA ENCONTRADA POR', None),
    ('REGRA', 'REGRA APLICADA', None),
    ('SAVING', 'SAVING (R$)', 'moeda'),
    ('PENDENCIA', 'PENDÊNCIA', None),
]


def gerar_relatorio(df, saida, entrada, parametros):
    internas = [c for c, _, _ in COLUNAS_SAIDA]
    extras = [c for c in df.columns if c not in internas and not c.startswith('_')]
    cargas = df.reindex(columns=internas + extras)
    titulos = {c: t for c, t, _ in COLUNAS_SAIDA}
    formatos = {t: f for _, t, f in COLUNAS_SAIDA if f}
    for c in extras:
        if pd.api.types.is_numeric_dtype(cargas[c]):
            formatos[c] = 'moeda' if 'VALOR' in c else '#,##0.00'
    cargas = cargas.rename(columns=titulos)

    calc = df[df['REGRA'] != 'Não calculado']
    kpis = pd.DataFrame([
        ('Cargas na planilha', len(df), 'inteiro'),
        ('Cargas calculadas', len(calc), 'inteiro'),
        ('Cargas com pendência', int(df['PENDENCIA'].notna().sum()), 'inteiro'),
        ('Saving total (R$)', df['SAVING'].sum(), 'moeda'),
        ('  por armazenagem (R$)', df.loc[df['REGRA'] == 'Armazenagem', 'SAVING'].sum(), 'moeda'),
        ('  por diárias (R$)', df.loc[df['REGRA'] == 'Diária', 'SAVING'].sum(), 'moeda'),
        ('Média de dias antecipados', calc['DIAS ANTECIPADOS'].mean(), '0.0'),
    ], columns=['INDICADOR', 'VALOR', '_fmt'])

    por_transp = (df.groupby('TRANSPORTADORA', dropna=False)
                  .agg(CARGAS=('SAVING', 'size'), ARMAZENAGEM=('REGRA', lambda s: (s == 'Armazenagem').sum()),
                       DIARIA=('REGRA', lambda s: (s == 'Diária').sum()),
                       SEM_CUSTO=('REGRA', lambda s: (s == 'Sem custo cadastrado').sum()),
                       DIAS_ANTECIPADOS_MEDIO=('DIAS ANTECIPADOS', 'mean'), SAVING=('SAVING', 'sum'))
                  .reset_index().sort_values('SAVING', ascending=False))
    por_transp.columns = ['TRANSPORTADORA', 'CARGAS', 'PELA ARMAZENAGEM', 'PELA DIÁRIA', 'SEM CUSTO',
                          'DIAS ANTECIPADOS (MÉDIA)', 'SAVING (R$)']

    mes = df['DATA COLETA'].dt.to_period('M').astype(str).replace('NaT', 'Sem data')
    por_mes = (df.assign(MES=mes).groupby('MES').agg(CARGAS=('SAVING', 'size'), SAVING=('SAVING', 'sum'))
               .reset_index())
    por_mes.columns = ['MÊS DA COLETA', 'CARGAS', 'SAVING (R$)']

    pend = cargas[cargas['PENDÊNCIA'].notna()][
        ['Nº OC', 'TRANSPORTADORA', 'TRANSPORTADORA (NOME NO SISTEMA)', 'CIDADE ORIGEM', 'CIDADE DESTINO',
         'PERFIL VEÍCULO', 'DATA COLETA', 'PENDÊNCIA']]
    pend.insert(0, 'LINHA NA PLANILHA', pend.index + 2)

    with pd.ExcelWriter(saida, engine='openpyxl') as w:
        # RESUMO
        linha = 4
        kpi_view = kpis[['INDICADOR', 'VALOR']]
        escrever_tabela(w, kpi_view, 'RESUMO', linha_inicial=linha - 1, larguras={'INDICADOR': 34, 'VALOR': 20})
        ws = w.book['RESUMO']
        for i, fmt in enumerate(kpis['_fmt']):
            ws.cell(row=linha + 1 + i, column=2).number_format = FORMATOS.get(fmt, fmt)
        linha += len(kpis) + 3
        subtitulo(ws, linha - 1, 'Saving por transportadora')
        escrever_tabela(w, por_transp, 'RESUMO', linha_inicial=linha - 1, estilo='TableStyleMedium9',
                        formatos={'SAVING (R$)': 'moeda', 'DIAS ANTECIPADOS (MÉDIA)': '0.0'})
        linha += len(por_transp) + 3
        subtitulo(ws, linha - 1, 'Saving por mês da coleta')
        escrever_tabela(w, por_mes, 'RESUMO', linha_inicial=linha - 1, estilo='TableStyleMedium9',
                        formatos={'SAVING (R$)': 'moeda'})
        titulo(ws, 'Saving logístico — cargas antecipadas',
               f'Gerado em {datetime.now():%d/%m/%Y %H:%M} · cargas: {os.path.basename(entrada)} · '
               f'parâmetros: {os.path.basename(parametros)}')
        ws.freeze_panes = None
        ws.column_dimensions['A'].width = 40
        ws.sheet_view.showGridLines = False

        escrever_tabela(w, cargas, 'CARGAS', formatos=formatos,
                        larguras={'PENDÊNCIA': 60, 'TRANSPORTADORA (NOME NO SISTEMA)': 40})
        escrever_tabela(w, pend, 'PENDENCIAS', formatos={'DATA COLETA': 'datahora'},
                        larguras={'PENDÊNCIA': 90}, estilo='TableStyleMedium3')
        for aba in ('RESUMO', 'CARGAS', 'PENDENCIAS'):
            w.book[aba].sheet_properties.tabColor = {'RESUMO': '1F4E78', 'CARGAS': '2E75B6', 'PENDENCIAS': 'C00000'}[aba]


# ----------------------------------------------------------------------------------------------

def main():
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    parser = argparse.ArgumentParser(description='Calcula o saving de cargas antecipadas.')
    # Sem os dados reais (ex.: repositório recém-clonado), usa os dados fictícios de data/exemplo/
    usa_exemplo = not os.path.exists('data/cargas_antecipadas.xlsx')
    pasta = 'data/exemplo/' if usa_exemplo else 'data/'
    parser.add_argument('entrada', nargs='?',
                        default=pasta + ('cargas_exemplo.xlsx' if usa_exemplo else 'cargas_antecipadas.xlsx'),
                        help='Planilha de cargas')
    parser.add_argument('saida', nargs='?',
                        default=pasta + ('saving_exemplo.xlsx' if usa_exemplo else 'saving_gerado.xlsx'),
                        help='Planilha de resultado')
    parser.add_argument('--aba', default='ANTECIPADAS', help='Aba das cargas (padrão: ANTECIPADAS)')
    parser.add_argument('--parametros',
                        default=pasta + ('parametros_exemplo.xlsx' if usa_exemplo else 'parametros.xlsx'),
                        help='Arquivo de custos/parâmetros')
    args = parser.parse_args()
    if usa_exemplo:
        print("ℹ️  Usando os dados FICTÍCIOS de data/exemplo/")

    prm = Parametros(args.parametros)
    df = ler_cargas(args.entrada, args.aba)
    for col in ('UF ORIGEM', 'UF DESTINO'):
        if col in df.columns:
            df[col] = df[col].map(limpar_uf)
    df['DATA COLETA'] = df['DATA COLETA'].map(converter_data)
    df['DATA AGENDA'] = df['DATA AGENDA'].map(converter_data)
    df['TRANSPORTADORA SISTEMA'] = df['TRANSPORTADORA']

    print(f"🧮 Calculando {len(df)} cargas...")
    res = pd.DataFrame([calcular_linha(row, prm) for _, row in df.iterrows()], index=df.index)
    df = df.drop(columns=[c for c in res.columns if c in df.columns]).join(res)
    if 'SAVING' not in df.columns:
        df['SAVING'] = None

    gerar_relatorio(df, args.saida, args.entrada, args.parametros)

    print("\n📊 Regra aplicada:")
    for regra, n in df['REGRA'].value_counts().items():
        print(f"     {n:4d}  {regra}")
    n_pend = df['PENDENCIA'].notna().sum()
    if n_pend:
        print(f"⚠️  {n_pend} carga(s) com pendência — veja a aba PENDENCIAS do resultado")
    print(f"💰 Saving total: R$ {df['SAVING'].sum():,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.'))
    print(f"✅ Planilha gerada: {args.saida}")


if __name__ == '__main__':
    main()
