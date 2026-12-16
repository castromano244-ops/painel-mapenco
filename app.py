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
    "EP01": {"nome": "EP01 - UFES", "modelo": "MAPENCO / Splinter", "local": "Campus Goiabeiras – UFES, Vitória/ES", "instalacao": "2012-09-13", "bairros": "GOIABEIRAS, MATA DA PRAIA"},
    "EP02": {"nome": "EP02 - FAESA", "modelo": "MAPENCO / Splinter", "local": "Campus FAESA – Monte Belo, Vitória/ES", "instalacao": "2012-09-13", "bairros": "MONTE BELO, BENTO FERREIRA"},
    "EP03": {"nome": "EP03 - UIPC", "modelo": "MAPENCO / ESP32", "local": "Unidade Integrada de Proteção Cidadã – Vitória/ES", "instalacao": "2012-09-13", "bairros": "CENTRO, PARQUE MOSCOSO"},
    "EP04": {"nome": "EP04 - SEMOB", "modelo": "MAPENCO / Splinter", "local": "Sede SEMOB – Vitória/ES", "instalacao": "2012-09-13", "bairros": "ITARARÉ, MARUÍPE"},
    "EP05": {"nome": "EP05 - HUCAM", "modelo": "MAPENCO / ESP32", "local": "Hospital Universitário Cassiano Antônio Moraes – Vitória/ES", "instalacao": "2012-09-13", "bairros": "MARUÍPE, SANTOS DUMONT"},
    "EP06": {"nome": "EP06 - PNMVS", "modelo": "MAPENCO / WSLS 1", "local": "Parque Natural Municipal Von Schilgen – Praia do Canto, Vitória/ES", "instalacao": "2012-09-13", "bairros": "ENSEADA DO SUÁ, SANTA LÚCIA"},
    "EP07": {"nome": "EP07 - CMEIEP", "modelo": "MAPENCO / ESP32", "local": "CMEI Ernestina Pessoa – Vitória/ES", "instalacao": "2012-09-13", "bairros": "SANTO ANTÔNIO, MÁRIO CYPRESTE"},
    "EP08": {"nome": "EP08 - PNMVM", "modelo": "MAPENCO / ESP32", "local": "Parque Natural Municipal Vale do Mulembá – Vitória/ES", "instalacao": "2012-09-13", "bairros": "JOANA D'ARC, RESISTÊNCIA"},
    "EP09": {"nome": "EP09 - EMEFMMOD", "modelo": "MAPENCO / ESP32", "local": "EMEF Mauro Braga / Maria Ortiz – Vitória/ES", "instalacao": "2012-09-13", "bairros": "MARIA ORTIZ, JABOUR"},
    "EP10": {"nome": "EP10 - CMEIJAF", "modelo": "MAPENCO / ESP32", "local": "CMEI Jacyntha Ferreira de Souza Simões – Fradinho, Vitória/ES", "instalacao": "2012-09-13", "bairros": "FRADINHOS, JUCUTUQUARA"},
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
    ("Relógio", "Ajuste"),
    ("Gabinete", "Limpeza"),
]

def filtrar_por_data(df: pd.DataFrame, dt_ini: date, dt_fim: date) -> pd.DataFrame:
    if df.empty:
        return df
    col_data = next((c for c in df.columns if "data" in c.lower() or "carimbo" in c.lower()), None)
    if not col_data:
        return df
    datas_parse = pd.to_datetime(df[col_data].astype(str).str.split().str[0], dayfirst=True, errors="coerce").dt.date
    return df[(datas_parse >= dt_ini) & (datas_parse <= dt_fim)]

def filtrar_por_estacao(df: pd.DataFrame, est_sel: str) -> pd.DataFrame:
    if df.empty or est_sel == "Todos":
        return df
    return df[df.apply(lambda r: est_sel.lower() in " ".join(str(x) for x in r.values).lower(), axis=1)]

def contar_ocorrencias(df: pd.DataFrame, est_cod: str, dt_ini: date, dt_fim: date) -> int:
    return len(filtrar_por_estacao(filtrar_por_data(df, dt_ini, dt_fim), est_cod))

def gerar_docx_geral(est_sel, df_resp, df_fotos, df_par, df_atr, dt_ini, dt_fim, incluir_sem_ativ):
    doc = Document()
    p_tit = doc.add_paragraph()
    p_tit.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_tit.add_run("RELATÓRIO GERAL DE MANUTENÇÃO E OPERAÇÃO — MAPENCO\n").bold = True
    p_tit.add_run(f"PERÍODO: {dt_ini.strftime('%d/%m/%Y')} A {dt_fim.strftime('%d/%m/%Y')}\n")
    tot_par = len(filtrar_por_estacao(filtrar_por_data(df_par, dt_ini, dt_fim), est_sel))
    tot_atr = len(filtrar_por_estacao(filtrar_por_data(df_atr, dt_ini, dt_fim), est_sel))
    p_tit.add_run(f"Total Geral no Período: {tot_par} parada(s) | {tot_atr} atraso(s)").bold = True

    codigos = list(ESPEC_ESTACOES.keys()) if est_sel == "Todos" else [est_sel]
    alguma = False
    for cod in codigos:
        info = ESPEC_ESTACOES[cod]
        df_r_per = filtrar_por_estacao(filtrar_por_data(df_resp, dt_ini, dt_fim), cod)
        q_p = contar_ocorrencias(df_par, cod, dt_ini, dt_fim)
        q_a = contar_ocorrencias(df_atr, cod, dt_ini, dt_fim)
        tem_at = (not df_r_per.empty) or (q_p > 0) or (q_a > 0)
        if not tem_at and not incluir_sem_ativ:
            continue
        alguma = True
        doc.add_heading(f"Estação {info['nome']}", level=1)
        specs = [("Marca / Modelo", info["modelo"]), ("Precisão", "0.25 mm"), ("Localização", info["local"]), ("Data de Instalação", info["instalacao"]), ("Estado", "EM OPERAÇÃO")]
        t_spec = doc.add_table(rows=len(specs), cols=2)
        t_spec.style = "Table Grid"
        for i, (k, v) in enumerate(specs):
            t_spec.rows[i].cells[0].text = k
            t_spec.rows[i].cells[1].text = v
        doc.add_paragraph(f"\nBairros monitorados: {info['bairros']}")
        doc.add_paragraph(f"Resumo no Período: {q_p} parada(s) | {q_a} atraso(s)").runs[0].bold = True
        if not tem_at:
            doc.add_paragraph("Sem atividade registrada no período.").runs[0].italic = True
            doc.add_page_break()
            continue
        t_man = doc.add_table(rows=1, cols=3)
        t_man.style = "Table Grid"
        t_man.rows[0].cells[0].text, t_man.rows[0].cells[1].text, t_man.rows[0].cells[2].text = "Item", "Manutenção", "Data"
        for item, acao in ITENS_PADRAO:
            datas_enc = [f"{r.get('Data', '')} {r.get('Hora', '')}".strip() for _, r in df_r_per.iterrows() if acao.lower() in " ".join(str(x) for x in r.values).lower()]
            rc = t_man.add_row().cells
            rc[0].text, rc[1].text, rc[2].text = item, acao, ("\n".join(datas_enc) if datas_enc else "-")
        if not df_r_per.empty:
            doc.add_paragraph("\nObservações").runs[0].bold = True
            for _, r in df_r_per.iterrows():
                p = doc.add_paragraph()
                p.add_run(f"{r.get('Data', '')} {r.get('Hora', '')}\n".strip()).bold = True
                p.add_run(str(r.get("Observações", r.get("Observacoes", "-"))))
                links = [u.strip() for val in r.values if isinstance(val, str) and "drive.google.com" in val for u in val.split(",") if "drive.google.com" in u]
                for link in dict.fromkeys(links):
                    img_buf = baixar_imagem_drive(link)
                    if img_buf:
                        doc.add_paragraph().add_run().add_picture(img_buf, width=Inches(3.2))
        doc.add_page_break()
    if not alguma:
        doc.add_paragraph("Nenhuma estação apresentou atividade no período selecionado.")
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf

def gerar_docx_lista(titulo, est_sel, df_alvo, df_outro, dt_ini, dt_fim, tipo):
    doc = Document()
    df_f = filtrar_por_estacao(filtrar_por_data(df_alvo, dt_ini, dt_fim), est_sel)
    tot_outro = len(filtrar_por_estacao(filtrar_por_data(df_outro, dt_ini, dt_fim), est_sel))
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run(f"{titulo}\n").bold = True
    p.add_run(f"PERÍODO: {dt_ini.strftime('%d/%m/%Y')} A {dt_fim.strftime('%d/%m/%Y')}\n")
    lbl = f"Total de Paradas: {len(df_f)} | Total de Atrasos: {tot_outro}" if tipo == "parada" else f"Total de Atrasos: {len(df_f)} | Total de Paradas: {tot_outro}"
    p.add_run(lbl).bold = True
    if df_f.empty:
        doc.add_paragraph("\nSem registros no período selecionado.")
    else:
        for est, grupo in df_f.groupby(df_f.columns[0]):
            doc.add_heading(f"{est} — Total: {len(grupo)}", level=2)
            t = doc.add_table(rows=1, cols=5)
            t.style = "Table Grid"
            hs = ["Nº", "Data Parada", "Hora Parada", "Data Retorno", "Hora Retorno"] if tipo == "parada" else ["Nº", "Data", "Última Leitura", "Retorno", "Atraso (min)"]
            for i, h in enumerate(hs):
                t.rows[0].cells[i].text = h
            for idx, (_, r) in enumerate(grupo.iterrows(), start=1):
                c = t.add_row().cells
                vals = list(r.values)
                c[0].text = str(idx)
                for j in range(1, 5):
                    c[j].text = str(vals[j]) if len(vals) > j else "-"
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf

def limpar_latin1(txt: str) -> str:
    return str(txt).encode("latin-1", "replace").decode("latin-1")

def gerar_pdf_simples(tipo_rel, est_sel, df_resp, df_par, df_atr, dt_ini, dt_fim, incluir_sem_ativ):
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 12)
    per_txt = f"{dt_ini.strftime('%d/%m/%Y')} A {dt_fim.strftime('%d/%m/%Y')}"
    tot_p = len(filtrar_por_estacao(filtrar_por_data(df_par, dt_ini, dt_fim), est_sel))
    tot_a = len(filtrar_por_estacao(filtrar_por_data(df_atr, dt_ini, dt_fim), est_sel))
    pdf.cell(0, 8, limpar_latin1(f"{tipo_rel.upper()} — MAPENCO"), ln=True, align="C")
    pdf.set_font("Helvetica", "", 10)
    pdf.cell(0, 6, limpar_latin1(f"PERÍODO: {per_txt} | Paradas: {tot_p} | Atrasos: {tot_a}"), ln=True, align="C")
    pdf.ln(4)
    if tipo_rel == "Relatório Geral":
        codigos = list(ESPEC_ESTACOES.keys()) if est_sel == "Todos" else [est_sel]
        for cod in codigos:
            info = ESPEC_ESTACOES[cod]
            df_r_per = filtrar_por_estacao(filtrar_por_data(df_resp, dt_ini, dt_fim), cod)
            qp = contar_ocorrencias(df_par, cod, dt_ini, dt_fim)
            qa = contar_ocorrencias(df_atr, cod, dt_ini, dt_fim)
            if df_r_per.empty and qp == 0 and qa == 0 and not incluir_sem_ativ:
                continue
            pdf.set_font("Helvetica", "B", 10)
            pdf.cell(0, 6, limpar_latin1(f"{info['nome']} — Paradas: {qp} | Atrasos: {qa}"), ln=True)
            pdf.set_font("Helvetica", "", 9)
            if df_r_per.empty and qp == 0 and qa == 0:
                pdf.cell(0, 5, limpar_latin1("Sem atividade registrada no período."), ln=True)
            else:
                pdf.cell(0, 5, limpar_latin1(f"Registros de manutenção: {len(df_r_per)}"), ln=True)
            pdf.ln(2)
    else:
        df_f = filtrar_por_estacao(filtrar_por_data(df_par if "Paradas" in tipo_rel else df_atr, dt_ini, dt_fim), est_sel)
        if df_f.empty:
            pdf.cell(0, 6, limpar_latin1("Sem ocorrências no período."), ln=True)
        else:
            for est, grupo in df_f.groupby(df_f.columns[0]):
                pdf.set_font("Helvetica", "B", 10)
                pdf.cell(0, 6, limpar_latin1(f"{est} — Total: {len(grupo)}"), ln=True)
                pdf.set_font("Helvetica", "", 9)
                for _, r in grupo.iterrows():
                    pdf.cell(0, 5, limpar_latin1(" | ".join(str(x) for x in list(r.values)[:5])), ln=True)
                pdf.ln(2)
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
        pdf_bytes = gerar_pdf_simples(tipo_rel, estacao_sel, df_respostas, df_paradas, df_atrasos, dt_ini, dt_fim, incluir_sem_ativ)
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
