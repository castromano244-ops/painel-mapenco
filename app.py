from datetime import datetime, timedelta
from docx.shared import Pt, Inches
import io
import re
from datetime import date, datetime
import pandas as pd
import requests
import streamlit as st
from PIL import Image
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from fpdf import FPDF

st.set_page_config(page_title="Painel MAPENCO", page_icon="🌧️", layout="wide", initial_sidebar_state="collapsed")
SHEET_ID = "1eqCKTADwZkB5XybhgbC2l_uw45tt42zp_RQiHxpL4Z8"

@st.cache_data(ttl=30)
def load_sheet_tab(tab_name: str) -> pd.DataFrame:
    url = f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/gviz/tq?tqx=out:csv&sheet={tab_name}"
    try:
        return pd.read_csv(url).dropna(how="all")
    except Exception:
        return pd.DataFrame()

def extrair_id_drive(url_str: str):
    if not isinstance(url_str, str):
        return None
    m = re.search(r"(?:id=|/d/)([a-zA-Z0-9_-]{25,})", url_str)
    return m.group(1) if m else None

def baixar_imagem_drive(url_str: str):
    file_id = extrair_id_drive(url_str)
    if not file_id:
        return None
    try:
        resp = requests.get(f"https://drive.google.com/uc?export=download&id={file_id}", timeout=10)
        if resp.status_code == 200 and resp.headers.get("Content-Type", "").startswith("image"):
            img = Image.open(io.BytesIO(resp.content)).convert("RGB")
            buf = io.BytesIO()
            img.save(buf, format="JPEG", quality=85)
            buf.seek(0)
            return buf
    except Exception:
        return None
    return None

st.markdown("""
<style>
.stApp { background-color: #081226; color: #F1F5F9; }
header[data-testid="stHeader"] { background-color: #081226; }
label, .stSelectbox label, .stDateInput label, .stRadio label { color: #E2E8F0 !important; font-weight: 600 !important; font-size: 14px !important; }
div[data-testid="stDownloadButton"] > button { background-color: #1D4ED8 !important; color: #FFFFFF !important; border: 1px solid #60A5FA !important; font-weight: 700 !important; border-radius: 8px !important; padding: 0.55rem 1rem !important; }
div[data-testid="stDownloadButton"] > button:hover { background-color: #2563EB !important; color: #FFFFFF !important; }
.header-box { background: linear-gradient(90deg, #0D1F42 0%, #102A5C 100%); border: 1px solid #1E3A8A; border-radius: 10px; padding: 18px 24px; margin-bottom: 18px; }
.header-title { font-size: 24px; font-weight: 800; color: #FFFFFF; margin: 0; }
.header-sub { font-size: 14px; color: #38BDF8; margin: 4px 0 0 0; }
.section-card { background-color: #0D1B36; border: 1px solid #1E3A8A; border-radius: 10px; padding: 16px; margin-bottom: 16px; }
.section-title { font-size: 17px; font-weight: 700; color: #38BDF8; margin-bottom: 10px; }
.chamado-card { background-color: #112244; border-left: 5px solid #EF4444; border-radius: 8px; padding: 12px 16px; margin-bottom: 10px; }
</style>
""", unsafe_allow_html=True)

ESPEC_ESTACOES = {
    "EP01": {
        "nome": "EP01 - UFES",
        "modelo": "Squitter / S1000",
        "precisao": "0.25 mm",
        "local": "Campus Goiabeiras - UFES",
        "instalacao": "2012-09-13",
        "inicio_op": "2012-09-13",
        "hora_op": "09:00:00-03",
        "estado": "EM OPERAÇÃO",
        "bairros": ["GOIABEIRAS", "MARIA ORTIZ", "SOLON BORGES", "BOA VISTA", "MATA DA PRAIA", "MORADA DE CAMBURI", "JARDIM DA PENHA"],
    },
    "EP02": {
        "nome": "EP02 - FAESA",
        "modelo": "Squitter / S1000",
        "precisao": "0.25 mm",
        "local": "Prédio A - FAESA - São Pedro",
        "instalacao": "2009-01-06",
        "inicio_op": "2009-01-06",
        "hora_op": "09:35:00-03",
        "estado": "EM OPERAÇÃO",
        "bairros": ["COMDUSA", "ESTRELINHA", "GRANDE VITÓRIA", "ILHA DAS CAIEIRAS", "SANTOS REIS", "SÃO JOSÉ", "SÃO PEDRO", "UNIVERSITÁRIO"],
    },
    "EP03": {
        "nome": "EP03 - PMV",
        "modelo": "Squitter / S1000",
        "precisao": "0.25 mm",
        "local": "Prefeitura Municipal de Vitória - Bento Ferreira",
        "instalacao": "2012-09-13",
        "inicio_op": "2012-09-13",
        "hora_op": "09:00:00-03",
        "estado": "EM OPERAÇÃO",
        "bairros": ["BENTO FERREIRA", "JESUS DE NAZARETH", "MONTE BELO", "ILHA DE SANTA MARIA", "ENSEADA DO SUÁ", "PRAIA DO SUÁ"],
    },
    "EP04": {
        "nome": "EP04 - DEFESA CIVIL",
        "modelo": "Squitter / S1000",
        "precisao": "0.25 mm",
        "local": "Defesa Civil de Vitória - Ilha de Santa Maria",
        "instalacao": "2012-09-13",
        "inicio_op": "2012-09-13",
        "hora_op": "09:00:00-03",
        "estado": "EM OPERAÇÃO",
        "bairros": ["ILHA DE SANTA MARIA", "ROMÃO", "FORTE SÃO JOÃO", "CRUZAMENTO", "JUCUTUQUARA", "FRADINHOS"],
    },
    "EP05": {
        "nome": "EP05 - HUCAM",
        "modelo": "Squitter / S1000",
        "precisao": "0.25 mm",
        "local": "Hospital Universitário Cassiano Antonio Moraes - Maruípe",
        "instalacao": "2012-09-13",
        "inicio_op": "2012-09-13",
        "hora_op": "09:00:00-03",
        "estado": "EM OPERAÇÃO",
        "bairros": ["MARUÍPE", "SANTA CECÍLIA", "TABUAZEIRO", "SÃO CRISTÓVÃO", "BONFIM", "DA PENHA", "ITARARÉ"],
    },
    "EP06": {
        "nome": "EP06 - EMESCAM",
        "modelo": "Squitter / S1000",
        "precisao": "0.25 mm",
        "local": "EMESCAM - Santa Luíza",
        "instalacao": "2012-09-13",
        "inicio_op": "2012-09-13",
        "hora_op": "09:00:00-03",
        "estado": "EM OPERAÇÃO",
        "bairros": ["SANTA LUÍZA", "BARRO VERMELHO", "SANTA LÚCIA", "PRAIA DO CANTO", "SANTA HELENA", "ANDORINHAS"],
    },
    "EP07": {
        "nome": "EP07 - CMEIEP",
        "modelo": "MAPENCO / V1",
        "precisao": "0.25 mm",
        "local": "CMEI Ernestina Pessoa - Moscoso",
        "instalacao": "2024-07-19",
        "inicio_op": "2024-07-19",
        "hora_op": "12:45:04-03",
        "estado": "EM OPERAÇÃO",
        "bairros": ["CARATOÍRA", "CENTRO", "DO CABRAL", "DO MOSCOSO", "FONTE GRANDE", "ILHA DO PRÍNCIPE", "PIEDADE", "SANTA CLARA"],
    },
    "EP08": {
        "nome": "EP08 - UMEF",
        "modelo": "MAPENCO / V1",
        "precisao": "0.25 mm",
        "local": "EMEF Álvaro de Castro Mattos - Jardim da Penha",
        "instalacao": "2024-07-19",
        "inicio_op": "2024-07-19",
        "hora_op": "10:00:00-03",
        "estado": "EM OPERAÇÃO",
        "bairros": ["JARDIM DA PENHA", "MATA DA PRAIA", "REPÚBLICA", "PONTAL DE CAMBURI"],
    },
    "EP09": {
        "nome": "EP09 - JARDIM CAMBURI",
        "modelo": "MAPENCO / V1",
        "precisao": "0.25 mm",
        "local": "Jardim Camburi - Vitória",
        "instalacao": "2024-07-19",
        "inicio_op": "2024-07-19",
        "hora_op": "10:00:00-03",
        "estado": "EM OPERAÇÃO",
        "bairros": ["JARDIM CAMBURI", "PARQUE INDUSTRIAL", "AEROPORTO"],
    },
    "EP10": {
        "nome": "EP10 - CMEIJAF",
        "modelo": "MAPENCO / V1",
        "precisao": "0.25 mm",
        "local": "CMEI Jacyntha Ferreira de Souza Simões - Goiabeiras",
        "instalacao": "2024-07-19",
        "inicio_op": "2024-07-19",
        "hora_op": "10:00:00-03",
        "estado": "EM OPERAÇÃO",
        "bairros": ["GOIABEIRAS", "ANTÔNIO HONÓRIO", "SEGURANÇA DO LAR", "JABOUR"],
    },
}

ITENS_PADRAO = [
    ("Pluviômetro", "Limpeza do Funil, Filtros e da Báscula"),
    ("Pluviômetro", "Aferição"),
    ("Pluviômetro", "Recalibração"),
    ("Sílica-Gel", "Regeneração ou Substituição"),
    ("Bateria", "Substituição"),
    ("Datalogger", "Aferição e/ou Recalibração"),
    ("Datalogger", "Reset"),
    ("Estrutura e Ferragens", "Verificação de Corrosão"),
    ("Painel Solar", "Limpeza da Superfície"),
    ("Painel Solar", "Substituição"),
    ("Relógio", "Ajuste"),
    ("Gabinete", "Limpeza"),
    ("Gabinete", "Substituição"),
]

def _agora_br() -> datetime:
    return datetime.utcnow() - timedelta(hours=3)

def _col_estacao(df: pd.DataFrame) -> str:
    return next((c for c in df.columns if "estac" in c.lower() or "estaç" in c.lower()), df.columns[0])

def _parse_data_flex(serie) -> pd.Series:
    if isinstance(serie, pd.DataFrame):
        serie = serie.iloc[:, 0]
    vals = [str(x).strip().split()[0] if str(x).strip() and str(x).lower() not in ("nan", "none", "nat") else "" for x in serie.tolist()]
    s_clean = pd.Series(vals, index=serie.index)
    dt_iso = pd.to_datetime(s_clean, format="%Y-%m-%d", errors="coerce")
    dt_br = pd.to_datetime(s_clean, format="%d/%m/%Y", errors="coerce")
    dt_gen = pd.to_datetime(s_clean, dayfirst=True, errors="coerce")
    return dt_iso.fillna(dt_br).fillna(dt_gen)

def filtrar_por_data(df: pd.DataFrame, dt_ini, dt_fim) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame() if df is None else df
    # Varre todas as colunas que tenham "data" ou "carimbo" no nome, ou as 4 primeiras colunas
    cols_cand = [c for c in df.columns if "data" in c.lower() or "carimbo" in c.lower()]
    if not cols_cand:
        cols_cand = list(df.columns[:4])
    # Prioriza colunas que NAO sejam "Carimbo", mas preenche falhas com "Carimbo"
    cols_ord = [c for c in cols_cand if "carimbo" not in c.lower()] + [c for c in cols_cand if "carimbo" in c.lower()]
    dt_final = pd.Series(pd.NaT, index=df.index)
    for col in cols_ord:
        dt_ser = _parse_data_flex(df[col])
        dt_final = dt_final.fillna(dt_ser)
    if dt_final.notna().sum() > 0:
        mask = (dt_final.dt.date >= dt_ini) & (dt_final.dt.date <= dt_fim)
        return df[mask].copy()
    return df

def filtrar_por_estacao(df: pd.DataFrame, est_sel: str) -> pd.DataFrame:
    if df is None or df.empty or est_sel == "Todos":
        return pd.DataFrame() if df is None else df
    cod = est_sel.split("-")[0].strip().upper()
    # Aceita tanto "EP05" quanto "EP5" em qualquer coluna de identificacao
    cod_alt = cod.replace("EP0", "EP") if cod.startswith("EP0") else cod
    padrao = rf"\b(?:{cod}|{cod_alt})\b"
    mask = pd.Series(False, index=df.index)
    for c in df.columns[:5]:
        mask = mask | df[c].astype(str).str.upper().str.contains(padrao, regex=True, na=False)
    return df[mask].copy()

def contar_ocorrencias(df: pd.DataFrame, cod_est: str, dt_ini, dt_fim) -> int:
    return len(filtrar_por_estacao(filtrar_por_data(df, dt_ini, dt_fim), cod_est))

def _ordenar_cronologico(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return df
    cols_cand = [c for c in df.columns if "data" in c.lower() and "carimbo" not in c.lower()]
    if not cols_cand:
        cols_cand = [c for c in df.columns if "data" in c.lower() or "carimbo" in c.lower()]
    if not cols_cand:
        return df
    dt_aux = _parse_data_flex(df[cols_cand[0]])
    return df.assign(_dt_ord=dt_aux).sort_values("_dt_ord", na_position="last").drop(columns=["_dt_ord"])

def _obter_espec_dinamica(cod: str) -> dict:
    base = dict(ESPEC_ESTACOES.get(cod, {}))
    try:
        df_ctrl = load_sheet_tab("Controle_Estacoes")
        if df_ctrl is not None and not df_ctrl.empty:
            col_e = _col_estacao(df_ctrl)
            sub = df_ctrl[df_ctrl[col_e].astype(str).str.upper().str.contains(cod, na=False)]
            if not sub.empty:
                r = sub.iloc[0]
                for c in df_ctrl.columns:
                    cl = c.lower()
                    val = str(r[c]).strip()
                    if not val or val.lower() in ("nan", "none", "-", "sem registro"):
                        continue
                    if "marca" in cl or "modelo" in cl:
                        base["modelo"] = val
                    elif "precis" in cl:
                        base["precisao"] = val
                    elif "local" in cl or "endere" in cl:
                        base["local"] = val
                    elif "instala" in cl:
                        base["instalacao"] = val
                    elif "data" in cl and ("início" in cl or "inicio" in cl or "opera" in cl):
                        base["inicio_op"] = val
                    elif "hora" in cl and ("início" in cl or "inicio" in cl or "opera" in cl):
                        base["hora_op"] = val
                    elif "estado" in cl or "status" in cl:
                        base["estado"] = val
                    elif "bairro" in cl:
                        b_list = [b.strip().upper() for b in re.split(r"[,;\n]+", val) if b.strip()]
                        if b_list:
                            base["bairros"] = b_list
    except Exception:
        pass
    return base

def _extrair_drive_bytes(url: str):
    if not url or "http" not in str(url):
        return None
    m = re.search(r"(?:id=|/d/)([a-zA-Z0-9_-]{20,})", str(url))
    if not m:
        return None
    fid = m.group(1)
    dl_url = f"https://drive.google.com/uc?export=download&id={fid}"
    try:
        resp = requests.get(dl_url, timeout=12)
        if resp.status_code == 200 and resp.headers.get("Content-Type", "").startswith("image"):
            return io.BytesIO(resp.content)
    except Exception:
        pass
    return None

def _coletar_fotos_df(df_f: pd.DataFrame, cod: str, dt_ini, dt_fim) -> list:
    res = []
    if df_f is None or df_f.empty:
        return res
    df_sub = _ordenar_cronologico(filtrar_por_estacao(filtrar_por_data(df_f, dt_ini, dt_fim), cod))
    for _, r in df_sub.iterrows():
        dt_obs = ""
        for c in df_sub.columns:
            if "data" in c.lower() or "carimbo" in c.lower():
                v = str(r[c]).strip()
                if v and v.lower() not in ("nan", "none"):
                    dt_obs = v
                    break
        for c in df_sub.columns:
            val = str(r[c]).strip()
            if "http" in val:
                for u in re.split(r"[,;\s]+", val):
                    if "http" in u:
                        res.append((dt_obs, u.strip()))
    return res

def _coletar_dados_estacao(df_r_per: pd.DataFrame):
    datas_itens = {it: [] for it in ITENS_PADRAO}
    observacoes = []
    fotos = []
    if df_r_per is None or df_r_per.empty:
        return datas_itens, observacoes, fotos

    df_ord = _ordenar_cronologico(df_r_per)
    for _, r in df_ord.iterrows():
        dt_str = ""
        for c in df_ord.columns:
            if "data" in c.lower() or "carimbo" in c.lower():
                v = str(r[c]).strip()
                if v and v.lower() not in ("nan", "none"):
                    dt_str = v.replace(" ", "\t")
                    break
        dt_obs = dt_str.replace("\t", "    ")

        row_txt = " | ".join(str(v) for v in r.values if str(v).lower() not in ("nan", "none"))
        row_low = row_txt.lower()

        # Mapeia cada um dos 13 itens padrão a partir das colunas ou texto da linha
        for item_grp, sub_acao in ITENS_PADRAO:
            matched = False
            for c in df_ord.columns:
                cl = c.lower()
                val_c = str(r[c]).lower()
                if not val_c or val_c in ("nan", "none", "não", "nao", "-"):
                    continue
                if item_grp.lower().split()[0] in cl or item_grp.lower().split()[0] in val_c:
                    if sub_acao == "Limpeza do Funil, Filtros e da Báscula" and ("limpeza" in val_c or "funil" in val_c or "báscula" in val_c or "bascula" in val_c):
                        matched = True
                    elif sub_acao == "Aferição" and "aferi" in val_c and "datalogger" not in cl:
                        matched = True
                    elif sub_acao == "Recalibração" and "recalibra" in val_c and "datalogger" not in cl:
                        matched = True
                    elif sub_acao == "Regeneração ou Substituição" and ("sílica" in cl or "silica" in cl or "sílica" in val_c or "silica" in val_c):
                        matched = True
                    elif sub_acao == "Substituição" and item_grp == "Bateria" and ("bateria" in cl or "bateria" in val_c) and ("substitui" in val_c or "troca" in val_c or val_c in ("sim", "ok", "x")):
                        matched = True
                    elif sub_acao == "Aferição e/ou Recalibração" and item_grp == "Datalogger" and ("aferi" in val_c or "recalibra" in val_c):
                        matched = True
                    elif sub_acao == "Reset" and item_grp == "Datalogger" and ("reset" in val_c or "reinic" in val_c):
                        matched = True
                    elif sub_acao == "Verificação de Corrosão" and ("estrutura" in cl or "ferrag" in cl or "corros" in val_c):
                        matched = True
                    elif sub_acao == "Limpeza da Superfície" and item_grp == "Painel Solar" and ("painel" in cl or "solar" in cl or "placa" in val_c) and "limpeza" in val_c:
                        matched = True
                    elif sub_acao == "Substituição" and item_grp == "Painel Solar" and ("painel" in cl or "solar" in cl or "placa" in val_c) and ("substitui" in val_c or "troca" in val_c or "instala" in val_c):
                        matched = True
                    elif sub_acao == "Ajuste" and item_grp == "Relógio" and ("relógio" in cl or "relogio" in cl or "ajuste" in val_c):
                        matched = True
                    elif sub_acao == "Limpeza" and item_grp == "Gabinete" and ("gabinete" in cl or "caixa" in cl) and "limpeza" in val_c:
                        matched = True
                    elif sub_acao == "Substituição" and item_grp == "Gabinete" and ("gabinete" in cl or "caixa" in cl or "gabinete" in val_c or "caixa" in val_c) and ("substitui" in val_c or "troca" in val_c):
                        matched = True
            if matched and dt_str and dt_str not in datas_itens[(item_grp, sub_acao)]:
                datas_itens[(item_grp, sub_acao)].append(dt_str)

        # Coleta Observações e Links de Fotos
        for c in df_ord.columns:
            cl = c.lower()
            val = str(r[c]).strip()
            if not val or val.lower() in ("nan", "none", "-", "sem registro"):
                continue
            if "observa" in cl or "descri" in cl or "relato" in cl or "servi" in cl:
                if len(val) > 8 and "http" not in val:
                    observacoes.append((dt_obs, val))
            if "http" in val and ("drive.google" in val or "foto" in cl or "imagem" in cl or "arquivo" in cl):
                for u in re.split(r"[,;\s]+", val):
                    if "http" in u:
                        fotos.append((dt_obs, u.strip()))

    return datas_itens, observacoes, fotos

def gerar_docx_geral(est_sel, df_resp, df_fotos, df_par, df_atr, dt_ini, dt_fim, incluir_sem_ativ):
    doc = Document()
    codigos = list(ESPEC_ESTACOES.keys()) if est_sel == "Todos" else [est_sel.split("-")[0].strip()]
    primeiro = True

    for cod in codigos:
        info = _obter_espec_dinamica(cod)
        df_r_per = filtrar_por_estacao(filtrar_por_data(df_resp, dt_ini, dt_fim), cod)
        qp = contar_ocorrencias(df_par, cod, dt_ini, dt_fim)
        qa = contar_ocorrencias(df_atr, cod, dt_ini, dt_fim)
        if df_r_per.empty and qp == 0 and qa == 0 and not incluir_sem_ativ:
            continue

        if not primeiro:
            doc.add_page_break()
        primeiro = False

        h = doc.add_heading(f"Estação {info.get('nome', cod)}", level=1)
        p_sub = doc.add_paragraph()
        p_sub.add_run("Especificação:").bold = True

        # Tabela de Especificação Técnica (2 colunas)
        espec_rows = [
            ("Marca / Modelo", info.get("modelo", "-")),
            ("Precisão", info.get("precisao", "0.25 mm")),
            ("Localização", info.get("local", "-")),
            ("Data de Instalação", info.get("instalacao", "-")),
            ("Data de Início da Operação", info.get("inicio_op", "-")),
            ("Hora de Início da Operação", info.get("hora_op", "-")),
            ("Estado", info.get("estado", "EM OPERAÇÃO")),
        ]
        t_esp = doc.add_table(rows=len(espec_rows), cols=2)
        t_esp.style = "Table Grid"
        for idx, (k, v) in enumerate(espec_rows):
            t_esp.rows[idx].cells[0].text = k
            t_esp.rows[idx].cells[1].text = str(v)

        p_b = doc.add_paragraph()
        p_b.add_run("\nBairros monitorados:").bold = True
        for b in info.get("bairros", []):
            pb_item = doc.add_paragraph(b)
            pb_item.paragraph_format.space_after = Pt(1)

        p_m = doc.add_paragraph()
        p_m.add_run("\nManutenções").bold = True

        datas_itens, observacoes, _ = _coletar_dados_estacao(df_r_per)
        fotos = _coletar_fotos_df(df_fotos, cod, dt_ini, dt_fim)

        # Tabela única: Cabeçalho + 13 itens + Observações + Fotos
        t_man = doc.add_table(rows=1, cols=3)
        t_man.style = "Table Grid"
        hdr = t_man.rows[0].cells
        hdr[0].text = "Item"
        hdr[1].text = "Manutenção"
        hdr[2].text = "Data"

        for item_grp, sub_acao in ITENS_PADRAO:
            row_c = t_man.add_row().cells
            row_c[0].text = item_grp
            row_c[1].text = sub_acao
            dts = datas_itens.get((item_grp, sub_acao), [])
            row_c[2].text = "".join(dts) if dts else "-"

        # Mescla verticalmente células repetidas na coluna 0 (linhas 1 a 13)
        i_start = 1
        while i_start <= len(ITENS_PADRAO):
            grp_atual = ITENS_PADRAO[i_start - 1][0]
            i_end = i_start
            while i_end + 1 <= len(ITENS_PADRAO) and ITENS_PADRAO[i_end][0] == grp_atual:
                i_end += 1
            if i_end > i_start:
                cell_top = t_man.rows[i_start].cells[0]
                for k in range(i_start + 1, i_end + 1):
                    t_man.rows[k].cells[0].text = ""
                    cell_top.merge(t_man.rows[k].cells[0])
                cell_top.text = grp_atual
            i_start = i_end + 1

        # Linha de Observações (colunas 1 e 2 mescladas)
        obs_cells = t_man.add_row().cells
        obs_cells[0].text = "Observações"
        obs_cells[1].merge(obs_cells[2])
        if observacoes:
            blocos_obs = [f"{dt}\n{txt}" if dt else txt for dt, txt in observacoes]
            obs_cells[1].text = "\n".join(blocos_obs)
        else:
            obs_cells[1].text = "Sem observações registradas no período."

        # Linhas de Fotos (se existirem)
        if fotos:
            p_fotos_row = t_man.add_row().cells
            p_fotos_row[0].text = "Registro Fotográfico"
            p_fotos_row[1].merge(p_fotos_row[2])
            p_run = p_fotos_row[1].paragraphs[0]
            inseriu_img = False
            for dt_f, url_f in fotos:
                img_io = _extrair_drive_bytes(url_f)
                if img_io:
                    if dt_f:
                        p_run.add_run(f"{dt_f}\n")
                    p_run.add_run().add_picture(img_io, width=Inches(3.2))
                    p_run.add_run("\n")
                    inseriu_img = True
            if not inseriu_img:
                p_fotos_row[1].text = "\n".join(u for _, u in fotos)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf

def _extrair_linha_evento(r: pd.Series, tipo: str) -> list:
    if tipo == "parada":
        est = str(r.get("Estação", r.get("Estacao", "-")))
        d_ini = str(r.get("Data de Parada", r.iloc[2] if len(r) > 2 else "-"))
        h_ini = str(r.get("Horário de Parada", r.get("Horario de Parada", r.iloc[3] if len(r) > 3 else "-")))
        d_ret = str(r.get("Data de Retorno", r.iloc[4] if len(r) > 4 else "-"))
        h_ret = str(r.get("Horário de Retorno", r.get("Horario de Retorno", r.iloc[5] if len(r) > 5 else "-")))
        dur = str(r.get("Duracao_Minutos", r.get("Duração_Minutos", r.iloc[6] if len(r) > 6 else "-")))
        if dur not in ("-", "", "nan", "None"):
            dur = f"{dur} min"
        return [est, d_ini, h_ini, d_ret, h_ret, dur]
    else:
        est = str(r.get("Estacao", r.get("Estação", r.iloc[0] if len(r) > 0 else "-")))
        dt = str(r.get("Data", r.iloc[1] if len(r) > 1 else "-"))
        h_ult = str(r.get("Hora_Ultima_Lei", r.iloc[2] if len(r) > 2 else "-"))
        h_ret = str(r.get("Hora_Retorno", r.iloc[3] if len(r) > 3 else "-"))
        mins = str(r.get("Minutos_Atraso", r.iloc[4] if len(r) > 4 else "-"))
        if mins not in ("-", "", "nan", "None"):
            mins = f"{mins} min"
        sem = str(r.get("Semana_Mes", r.iloc[5] if len(r) > 5 else "-"))
        return [est, dt, h_ult, h_ret, mins, sem]

def gerar_docx_lista(titulo, est_sel, df_alvo, df_outro, dt_ini, dt_fim, tipo):
    doc = Document()
    df_f = _ordenar_cronologico(filtrar_por_estacao(filtrar_por_data(df_alvo, dt_ini, dt_fim), est_sel))
    tot_outro = len(filtrar_por_estacao(filtrar_por_data(df_outro, dt_ini, dt_fim), est_sel))
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run("UNIVERSIDADE FEDERAL DO ESPÍRITO SANTO (UFES) | FEST | DEFESA CIVIL DE VITÓRIA\nPROJETO MAPENCO — MONITORAMENTO DE ESTAÇÕES PLUVIOMÉTRICAS\n\n").bold = True
    p.add_run(f"{titulo}\n").bold = True
    p.add_run(f"PERÍODO: {dt_ini.strftime('%d/%m/%Y')} A {dt_fim.strftime('%d/%m/%Y')}\n")
    lbl = f"Total de Paradas: {len(df_f)} | Total de Atrasos: {tot_outro}" if tipo == "parada" else f"Total de Atrasos: {len(df_f)} | Total de Paradas: {tot_outro}"
    p.add_run(lbl).bold = True
    if df_f.empty:
        doc.add_paragraph("\nSem registros no período selecionado.")
    else:
        col_e = _col_estacao(df_f)
        for est, grupo in df_f.groupby(col_e, sort=True):
            doc.add_heading(f"{est} — Total: {len(grupo)}", level=2)
            t = doc.add_table(rows=1, cols=6)
            t.style = "Table Grid"
            hs = ["Nº", "Data Parada", "Hora Parada", "Data Retorno", "Hora Retorno", "Duração"] if tipo == "parada" else ["Nº", "Data", "Última Leitura", "Retorno", "Atraso", "Semana"]
            for i, h in enumerate(hs):
                t.rows[0].cells[i].text = h
            for idx, (_, r) in enumerate(grupo.iterrows(), start=1):
                c = t.add_row().cells
                vals = _extrair_linha_evento(r, tipo)
                c[0].text = str(idx)
                for j in range(1, 6):
                    c[j].text = vals[j]
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf

def limpar_latin1(txt: str) -> str:
    s_txt = str(txt).replace("—", "-").replace("–", "-").replace("•", "-").replace("\t", " ")
    return s_txt.encode("latin-1", "replace").decode("latin-1")

class PDFOficial(FPDF):
    def header(self):
        self.set_fill_color(13, 31, 66)
        self.rect(10, 10, 190, 22, "F")
        self.set_xy(12, 13)
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 11)
        self.cell(0, 6, limpar_latin1("UFES | FEST | DEFESA CIVIL DE VITÓRIA"), new_x="LMARGIN", new_y="NEXT", align="C")
        self.set_font("Helvetica", "", 9)
        self.cell(0, 5, limpar_latin1("PROJETO MAPENCO - MONITORAMENTO DE ESTAÇÕES PLUVIOMÉTRICAS"), new_x="LMARGIN", new_y="NEXT", align="C")
        self.set_text_color(15, 23, 42)
        self.ln(8)

    def footer(self):
        self.set_y(-15)
        self.set_draw_color(203, 213, 225)
        self.line(10, self.get_y(), 200, self.get_y())
        self.set_font("Helvetica", "I", 8)
        self.set_text_color(100, 116, 139)
        emissao = _agora_br().strftime("%d/%m/%Y às %H:%M")
        self.cell(120, 8, limpar_latin1(f"Documento gerado oficialmente pelo Sistema MAPENCO em {emissao}"), align="L")
        self.cell(70, 8, limpar_latin1(f"Página {self.page_no()}/{{nb}}"), align="R")

def gerar_pdf_simples(tipo_rel, est_sel, df_resp, df_par, df_atr, dt_ini, dt_fim, incluir_sem_ativ, df_fotos=None):
    pdf = PDFOficial(orientation="P", unit="mm", format="A4")
    pdf.alias_nb_pages()
    pdf.set_auto_page_break(auto=True, margin=20)
    pdf.add_page()

    per_txt = f"{dt_ini.strftime('%d/%m/%Y')} a {dt_fim.strftime('%d/%m/%Y')}"
    escopo_txt = "Todas as Estações (EP01 a EP10)" if est_sel == "Todos" else _obter_espec_dinamica(est_sel.split("-")[0].strip()).get("nome", est_sel)
    tot_p = len(filtrar_por_estacao(filtrar_por_data(df_par, dt_ini, dt_fim), est_sel))
    tot_a = len(filtrar_por_estacao(filtrar_por_data(df_atr, dt_ini, dt_fim), est_sel))

    pdf.set_font("Helvetica", "B", 13)
    pdf.set_text_color(13, 31, 66)
    pdf.cell(0, 8, limpar_latin1(tipo_rel.upper()), new_x="LMARGIN", new_y="NEXT", align="C")

    pdf.set_fill_color(241, 245, 249)
    pdf.set_draw_color(203, 213, 225)
    pdf.set_font("Helvetica", "", 9.5)
    pdf.set_text_color(30, 41, 59)
    pdf.cell(0, 7, limpar_latin1(f"  Período de Referência: {per_txt}   |   Escopo: {escopo_txt}"), border=1, new_x="LMARGIN", new_y="NEXT", fill=True)
    pdf.set_font("Helvetica", "B", 9.5)
    pdf.cell(0, 7, limpar_latin1(f"  Indicadores Consolidados: {tot_p} Parada(s) Registrada(s)   |   {tot_a} Atraso(s) de Transmissão"), border=1, new_x="LMARGIN", new_y="NEXT", fill=True)
    pdf.ln(5)

    if tipo_rel == "Relatório Geral":
        codigos = list(ESPEC_ESTACOES.keys()) if est_sel == "Todos" else [est_sel.split("-")[0].strip()]
        exibiu = False
        for cod in codigos:
            info = _obter_espec_dinamica(cod)
            df_r_per = filtrar_por_estacao(filtrar_por_data(df_resp, dt_ini, dt_fim), cod)
            qp = contar_ocorrencias(df_par, cod, dt_ini, dt_fim)
            qa = contar_ocorrencias(df_atr, cod, dt_ini, dt_fim)
            if df_r_per.empty and qp == 0 and qa == 0 and not incluir_sem_ativ:
                continue
            if exibiu:
                pdf.add_page()
            exibiu = True

            # Título da Estação
            pdf.set_fill_color(30, 58, 138)
            pdf.set_text_color(255, 255, 255)
            pdf.set_font("Helvetica", "B", 11)
            pdf.cell(0, 8, limpar_latin1(f"  Estação {info.get('nome', cod)}   (Paradas: {qp} | Atrasos: {qa} | Visitas: {len(df_r_per)})"), border=1, new_x="LMARGIN", new_y="NEXT", fill=True)

            # Bloco Especificação Técnica
            pdf.set_text_color(13, 31, 66)
            pdf.set_font("Helvetica", "B", 9.5)
            pdf.cell(0, 6.5, limpar_latin1("Especificação Técnica:"), new_x="LMARGIN", new_y="NEXT")

            espec_rows = [
                ("Marca / Modelo", info.get("modelo", "-")),
                ("Precisão", info.get("precisao", "0.25 mm")),
                ("Localização", info.get("local", "-")),
                ("Data de Instalação", info.get("instalacao", "-")),
                ("Data de Início da Operação", info.get("inicio_op", "-")),
                ("Hora de Início da Operação", info.get("hora_op", "-")),
                ("Estado", info.get("estado", "EM OPERAÇÃO")),
                ("Bairros monitorados", ", ".join(info.get("bairros", [])) or "-"),
            ]
            for k, v in espec_rows:
                pdf.set_font("Helvetica", "B", 8.5)
                pdf.set_fill_color(248, 250, 252)
                pdf.set_text_color(30, 41, 59)
                pdf.cell(58, 6, limpar_latin1(f" {k}"), border=1, fill=True)
                pdf.set_font("Helvetica", "", 8.5)
                pdf.set_fill_color(255, 255, 255)
                pdf.cell(132, 6, limpar_latin1(f" {v}"), border=1, new_x="LMARGIN", new_y="NEXT", fill=True)

            pdf.ln(3)
            pdf.set_font("Helvetica", "B", 9.5)
            pdf.set_text_color(13, 31, 66)
            pdf.cell(0, 6.5, limpar_latin1("Checklist de Manutenções Preventivas e Corretivas:"), new_x="LMARGIN", new_y="NEXT")

            # Cabeçalho Checklist (13 itens)
            pdf.set_fill_color(30, 58, 138)
            pdf.set_text_color(255, 255, 255)
            pdf.set_font("Helvetica", "B", 8.5)
            pdf.cell(48, 6.5, limpar_latin1("Item"), border=1, align="C", fill=True)
            pdf.cell(77, 6.5, limpar_latin1("Manutenção"), border=1, align="C", fill=True)
            pdf.cell(65, 6.5, limpar_latin1("Data / Hora"), border=1, align="C", new_x="LMARGIN", new_y="NEXT", fill=True)

            datas_itens, observacoes, _ = _coletar_dados_estacao(df_r_per)
            pdf.set_text_color(15, 23, 42)
            fill = False
            for item_grp, sub_acao in ITENS_PADRAO:
                pdf.set_fill_color(*(248, 250, 252) if fill else (255, 255, 255))
                dts = datas_itens.get((item_grp, sub_acao), [])
                dt_txt = " | ".join(d.replace("\t", " ") for d in dts) if dts else "-"
                pdf.set_font("Helvetica", "B", 8)
                pdf.cell(48, 5.8, limpar_latin1(f" {item_grp}"), border=1, fill=True)
                pdf.set_font("Helvetica", "", 8)
                pdf.cell(77, 5.8, limpar_latin1(f" {sub_acao}"), border=1, fill=True)
                pdf.cell(65, 5.8, limpar_latin1(dt_txt), border=1, align="C", new_x="LMARGIN", new_y="NEXT", fill=True)
                fill = not fill

            # Observações
            pdf.ln(3)
            pdf.set_fill_color(226, 232, 240)
            pdf.set_text_color(13, 31, 66)
            pdf.set_font("Helvetica", "B", 9)
            pdf.cell(0, 6.5, limpar_latin1(" Observações Técnicas da Visita"), border=1, new_x="LMARGIN", new_y="NEXT", fill=True)
            pdf.set_font("Helvetica", "", 8.5)
            pdf.set_text_color(15, 23, 42)
            if observacoes:
                txt_obs = "\n".join(f"[{dt}] {txt}" if dt else txt for dt, txt in observacoes)
            else:
                txt_obs = "Sem observações técnicas registradas no período."
            pdf.multi_cell(190, 5.2, limpar_latin1(txt_obs), border=1)

            fotos_pdf = _coletar_fotos_df(df_fotos, cod, dt_ini, dt_fim)
            if fotos_pdf:
                pdf.ln(3)
                pdf.set_fill_color(226, 232, 240)
                pdf.set_text_color(13, 31, 66)
                pdf.set_font("Helvetica", "B", 9)
                pdf.cell(0, 6.5, limpar_latin1(" Registro Fotográfico (Banco de Imagens)"), border=1, new_x="LMARGIN", new_y="NEXT", fill=True)
                for dt_f, url_f in fotos_pdf:
                    img_io = _extrair_drive_bytes(url_f)
                    if img_io:
                        if pdf.get_y() > 215:
                            pdf.add_page()
                        if dt_f:
                            pdf.set_font("Helvetica", "I", 8)
                            pdf.set_text_color(71, 85, 105)
                            pdf.cell(0, 5, limpar_latin1(f"Data/Hora: {dt_f}"), new_x="LMARGIN", new_y="NEXT")
                        pdf.image(img_io, w=85)
                        pdf.ln(2)

        if not exibiu:
            pdf.cell(0, 8, limpar_latin1("Nenhuma estação apresentou atividade no período selecionado."), border=1, new_x="LMARGIN", new_y="NEXT", align="C")
    else:
        eh_parada = "Paradas" in tipo_rel
        tipo_ev = "parada" if eh_parada else "atraso"
        df_base = df_par if eh_parada else df_atr
        df_f = _ordenar_cronologico(filtrar_por_estacao(filtrar_por_data(df_base, dt_ini, dt_fim), est_sel))

        if df_f.empty:
            pdf.set_font("Helvetica", "", 10)
            pdf.cell(0, 10, limpar_latin1("Nenhuma ocorrência registrada para os filtros selecionados."), border=1, new_x="LMARGIN", new_y="NEXT", align="C")
        else:
            col_e = _col_estacao(df_f)
            widths = [14, 34, 34, 34, 34, 40]
            headers = ["Nº", "Data Parada", "Hora Parada", "Data Retorno", "Hora Retorno", "Duração Total"] if eh_parada else ["Nº", "Data", "Última Leitura", "Hora Retorno", "Atraso (min)", "Semana/Mês"]

            for est, grupo in df_f.groupby(col_e, sort=True):
                pdf.set_fill_color(226, 232, 240)
                pdf.set_text_color(13, 31, 66)
                pdf.set_font("Helvetica", "B", 10)
                pdf.cell(0, 7.5, limpar_latin1(f"  {est}   -   Total de Ocorrências: {len(grupo)}"), border=1, new_x="LMARGIN", new_y="NEXT", fill=True)

                pdf.set_fill_color(30, 58, 138)
                pdf.set_text_color(255, 255, 255)
                pdf.set_font("Helvetica", "B", 8.5)
                for w, h in zip(widths, headers):
                    pdf.cell(w, 7, limpar_latin1(h), border=1, align="C", fill=True)
                pdf.ln()

                pdf.set_font("Helvetica", "", 8.5)
                pdf.set_text_color(15, 23, 42)
                fill = False
                for idx, (_, r) in enumerate(grupo.iterrows(), start=1):
                    pdf.set_fill_color(*(248, 250, 252) if fill else (255, 255, 255))
                    vals_ev = _extrair_linha_evento(r, tipo_ev)
                    row_cells = [str(idx)] + vals_ev[1:6]
                    for w, v in zip(widths, row_cells):
                        pdf.cell(w, 6.5, limpar_latin1(v), border=1, align="C", fill=True)
                    pdf.ln()
                    fill = not fill
                pdf.ln(5)

    pdf.ln(8)
    pdf.set_font("Helvetica", "", 9)
    pdf.set_text_color(71, 85, 105)
    pdf.cell(0, 5, limpar_latin1("___________________________________________________________"), new_x="LMARGIN", new_y="NEXT", align="C")
    pdf.cell(0, 5, limpar_latin1("Coordenação Técnica / Monitoramento Operacional - Projeto MAPENCO"), new_x="LMARGIN", new_y="NEXT", align="C")

    return bytes(pdf.output())

df_agenda = load_sheet_tab("Agenda")
df_controle = load_sheet_tab("Controle_Estacoes")
df_respostas = load_sheet_tab("Respostas%20ao%20formul%C3%A1rio%201")
df_paradas = load_sheet_tab("Registro_Paradas")
df_atrasos = load_sheet_tab("Registro_Atrasos")
df_chamados = load_sheet_tab("Chamados")
df_fotos = load_sheet_tab("Banco_Fotos")

st.markdown(f'<div class="header-box"><p class="header-title">UFES | FEST — PAINEL MAPENCO (VISÃO DO PROFESSOR)</p><p class="header-sub">Acompanhamento Operacional e Impressão de Relatórios • Atualizado em {datetime.now().strftime("%d/%m/%Y %H:%M")}</p></div>', unsafe_allow_html=True)

opcoes_estacao = ["Todos"] + list(ESPEC_ESTACOES.keys())
c_top1, c_top2 = st.columns([1.2, 1.2])
with c_top1:
    estacao_sel = st.selectbox("Selecionar Estação:", opcoes_estacao, format_func=lambda k: "Todos (Todas as Estações)" if k == "Todos" else ESPEC_ESTACOES[k]["nome"])
with c_top2:
    hoje = date.today()
    periodo_cal = st.date_input("Período do Relatório:", value=(hoje.replace(day=1), hoje), format="DD/MM/YYYY")

dt_ini, dt_fim = (periodo_cal[0], periodo_cal[1]) if isinstance(periodo_cal, tuple) and len(periodo_cal) == 2 else (periodo_cal[0] if isinstance(periodo_cal, tuple) else periodo_cal, periodo_cal[0] if isinstance(periodo_cal, tuple) else periodo_cal)

st.markdown('''
<style>
.section-title-center { font-size: 20px; font-weight: 800; color: #38BDF8; text-align: center; margin-bottom: 14px; }
.kpi-box { background-color: #112244; border: 1px solid #3B82F6; border-radius: 8px; padding: 12px; text-align: center; margin-bottom: 14px; }
div[data-testid="stExpander"] summary p { font-size: 19px !important; font-weight: 800 !important; color: #38BDF8 !important; }
</style>
''', unsafe_allow_html=True)

_, col_mid, _ = st.columns([0.4, 4.2, 0.4])
with col_mid:
    st.markdown('<div class="section-card"><div class="section-title-center">Impressão de Relatório</div>', unsafe_allow_html=True)
    c_rel1, c_rel2, c_rel3, c_rel4 = st.columns([2.0, 2.0, 1.3, 1.3])
    with c_rel1:
        tipo_rel = st.selectbox("Modelo de Relatório:", ["Relatório Geral", "Relatório de Estações Paradas", "Relatório de Estações Atrasadas"])
    with c_rel2:
        if tipo_rel == "Relatório Geral":
            incluir_sem_ativ = st.radio("Estações no Relatório Geral:", ["Apenas as que tiveram atividade", "Todas as estações"], horizontal=True) == "Todas as estações"
        else:
            incluir_sem_ativ = False
            st.write("")
            st.caption(f"Filtro ativo: **{estacao_sel}** no período selecionado.")
    with c_rel3:
        st.write("")
        if tipo_rel == "Relatório Geral":
            docx_bytes, nome_arq = gerar_docx_geral(estacao_sel, df_respostas, df_fotos, df_paradas, df_atrasos, dt_ini, dt_fim, incluir_sem_ativ), f"Relatorio_Geral_{estacao_sel}"
        elif tipo_rel == "Relatório de Estações Paradas":
            docx_bytes, nome_arq = gerar_docx_lista("RELATÓRIO DE INTERRUPÇÕES OPERACIONAIS (PARADAS)", estacao_sel, df_paradas, df_atrasos, dt_ini, dt_fim, "parada"), f"Relatorio_Paradas_{estacao_sel}"
        else:
            docx_bytes, nome_arq = gerar_docx_lista("RELATÓRIO TÉCNICO DE ATRASOS DE TRANSMISSÃO", estacao_sel, df_atrasos, df_paradas, dt_ini, dt_fim, "atraso"), f"Relatorio_Atrasos_{estacao_sel}"
        st.download_button("📄 Baixar Word (.DOCX)", data=docx_bytes, file_name=f"{nome_arq}.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)
    with c_rel4:
        st.write("")
        pdf_bytes = gerar_pdf_simples(tipo_rel, estacao_sel, df_respostas, df_paradas, df_atrasos, dt_ini, dt_fim, incluir_sem_ativ, df_fotos)
        st.download_button("📕 Baixar PDF (.PDF)", data=pdf_bytes, file_name=f"{nome_arq}.pdf", mime="application/pdf", use_container_width=True)
    st.markdown("</div>", unsafe_allow_html=True)

st.markdown('<div class="section-card"><div class="section-title-center">Chamados em Aberto</div>', unsafe_allow_html=True)
df_abertos = filtrar_por_estacao(df_chamados[df_chamados.apply(lambda r: "aberto" in " ".join(str(x) for x in r.values).lower(), axis=1)], estacao_sel) if not df_chamados.empty else pd.DataFrame()
qtd_abertos = len(df_abertos)
_, c_kpi, _ = st.columns([1.5, 1.0, 1.5])
with c_kpi:
    cor_num = "#EF4444" if qtd_abertos > 0 else "#10B981"
    st.markdown(f'<div class="kpi-box"><span style="font-size:13px; color:#94A3B8; font-weight:600;">TOTAL DE CHAMADOS EM ABERTO</span><br><span style="font-size:28px; font-weight:800; color:{cor_num};">{qtd_abertos}</span></div>', unsafe_allow_html=True)

if df_abertos.empty:
    st.success("Nenhum chamado em aberto no momento.")
else:
    cols_ch = st.columns(min(qtd_abertos, 3))
    for idx_c, (_, r) in enumerate(df_abertos.iterrows()):
        est_c = r.get("Estacao", r.get("Estação", r.iloc[0] if len(r) > 0 else "-"))
        dt_c = r.get("Data", r.get("Data_Abertura", r.iloc[1] if len(r) > 1 else "-"))
        hr_c = r.get("Hora", r.get("Horario", r.iloc[2] if len(r) > 2 else ""))
        st_c = r.get("Status", "Em aberto")
        with cols_ch[idx_c % 3]:
            st.markdown(f'<div class="chamado-card"><strong>Estação: {est_c}</strong><br>Aberto em: {dt_c} {hr_c}<br>Status: <strong>{st_c}</strong></div>', unsafe_allow_html=True)
st.markdown("</div>", unsafe_allow_html=True)

st.divider()
with st.expander("Manutenções Programadas (Clique para abrir)"):
    df_base = df_agenda if not df_agenda.empty else df_controle
    if not df_base.empty:
        col_est = next((c for c in df_base.columns if "estac" in c.lower() or "estaç" in c.lower()), df_base.columns[0])
        col_dt = next((c for c in df_base.columns if "proxima" in c.lower() or "próxima" in c.lower() or "data" in c.lower()), df_base.columns[-1])
        df_enxuto = df_base[[col_est, col_dt]].drop_duplicates().rename(columns={col_est: "Estação", col_dt: "Dia da Manutenção"})
        st.dataframe(df_enxuto, use_container_width=True, hide_index=True)
    else:
        st.info("Nenhuma manutenção programada cadastrada.")
