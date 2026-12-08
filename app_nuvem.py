# -*- coding: utf-8 -*-
import io
import os
import json
import math
from datetime import datetime
import streamlit as st
import pandas as pd
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.drawing.image import Image as ExcelImage
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image as PdfImage
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib import colors

st.set_page_config(page_title="Relatório UPS - Vertiv & Samarco", page_icon="⚡", layout="centered")

st.title("⚡ Relatório de Manutenção UPS")
st.caption("Vertiv & Samarco — Preenchimento Mobile com Envio Direto ao Google Drive")


# ==============================================================================
# INTEGRAÇÃO GOOGLE DRIVE API
# ==============================================================================
def conectar_google_drive():
    creds_info = dict(st.secrets["gcp_service_account"])
    creds = service_account.Credentials.from_service_account_info(
        creds_info,
        scopes=["https://www.googleapis.com/auth/drive"]
    )
    return build("drive", "v3", credentials=creds)


def obter_ou_criar_pasta(service, nome_pasta: str, parent_id: str) -> str:
    nome_limpo = nome_pasta.replace("'", "\\'").strip()
    query = (
        f"name = '{nome_limpo}' and "
        f"'{parent_id}' in parents and "
        f"mimeType = 'application/vnd.google-apps.folder' and trashed = false"
    )
    res = service.files().list(q=query, fields="files(id, name)").execute()
    arquivos = res.get("files", [])
    if arquivos:
        return arquivos[0]["id"]

    metadata = {
        "name": nome_pasta.strip(),
        "mimeType": "application/vnd.google-apps.folder",
        "parents": [parent_id]
    }
    pasta = service.files().create(body=metadata, fields="id").execute()
    return pasta["id"]


def enviar_para_google_drive(root_folder_id: str, subpastas: list, filename: str, file_bytes: bytes, mimetype: str) -> str:
    service = conectar_google_drive()
    pasta_atual_id = root_folder_id.strip()
    for nivel in subpastas:
        if nivel.strip():
            pasta_atual_id = obter_ou_criar_pasta(service, nivel.strip(), pasta_atual_id)

    metadata = {"name": filename, "parents": [pasta_atual_id]}
    media = MediaIoBaseUpload(io.BytesIO(file_bytes), mimetype=mimetype, resumable=True)
    arquivo = service.files().create(body=metadata, media_body=media, fields="id, webViewLink").execute()
    return arquivo.get("webViewLink", "")


# ==============================================================================
# BANCO DE DADOS DE EQUIPAMENTOS (OPCIONAL NO REPOSITÓRIO)
# ==============================================================================
DB_FILE = "bco_de_dados.xlsx"
df_db = None
if os.path.exists(DB_FILE):
    try:
        df_db = pd.read_excel(DB_FILE)
        df_db.columns = [str(c).strip() for c in df_db.columns]
    except Exception:
        pass


# ==============================================================================
# INTERFACE MOBILE
# ==============================================================================
with st.expander("1. Identificação Geral", expanded=True):
    col1, col2 = st.columns(2)
    os_num = col1.text_input("Número da O.S *")
    data_atend = col2.text_input("Data", value=datetime.now().strftime("%d/%m/%Y"))

    tag = col1.text_input("Tag do Equipamento *")
    defaults = {}
    if df_db is not None and tag.strip():
        tag_col = next((c for c in df_db.columns if c.lower() in ['tag', 'equipamento', 'codigo', 'tag do equipamento', 'id']), None)
        if tag_col:
            match = df_db[df_db[tag_col].astype(str).str.strip().str.lower() == tag.strip().lower()]
            if not match.empty:
                defaults = match.iloc[0].to_dict()
                st.success(f"Dados da Tag {tag} carregados automaticamente!")

    def get_def(keys, fallback=""):
        for k in keys:
            if k in defaults and pd.notna(defaults[k]):
                return str(defaults[k])
        return fallback

    cliente = col2.text_input("Cliente", value=get_def(['Cliente', 'CLIENTE'], "SAMARCO"))
    site = col1.text_input("Site", value=get_def(['Site', 'SITE'], "GERMANO"))

    gerencias = ["MGER", "MOUP", "EB2", "MUNIZ FREIRE", "PUBU"]
    ger_def = get_def(['Gerência', 'Gerencia'], "MGER").upper()
    idx_ger = gerencias.index(ger_def) if ger_def in gerencias else 0
    gerencia = col2.selectbox("Gerência", gerencias, index=idx_ger)

    grupo = col1.text_input("Grupo", value=get_def(['Grupo', 'GRUPO'], "A"))
    sala = col2.text_input("Sala", value=get_def(['Sala', 'SALA']))
    num_serie = col1.text_input("N° de Série", value=get_def(['N°de Série', 'N° Série', 'Série']))
    fabricante = col2.text_input("Fabricante", value=get_def(['Fabricante', 'FABRICANTE'], "Vertiv"))
    potencia = col1.text_input("Potência (kVA)", value=get_def(['Potência', 'Potencia', 'kVA']))
    modelo = col2.text_input("Modelo", value=get_def(['Modelo', 'MODELO']))
    firmware = col1.text_input("Firmware", value=get_def(['Firmware', 'FIRMWARE']))
    tecnico = col2.text_input("Técnico Responsável")

    c_p1, c_p2, c_p3 = st.columns(3)
    sistema = c_p1.selectbox("Sistema", ["Singelo", "Paralelo"])
    contrato = c_p2.selectbox("Contrato/Avulso", ["Contrato", "Avulso"])
    topologia = c_p3.selectbox("Topologia UPS", ["Trifásico", "Bifásico", "Monofásico"], index=0)

    tipo_manutencao = st.selectbox(
        "Tipo de Manutenção",
        ["Preventiva sem Parada", "Preventiva com Parada", "Corretiva"]
    )

    ci1, ci2, ci3 = st.columns(3)
    inst_multi = ci1.text_input("N° Multímetro")
    inst_amp = ci2.text_input("N° Amperímetro")
    inst_term = ci3.text_input("N° Termômetro")


with st.expander("2. Medições Elétricas", expanded=False):
    st.info(f"Campos configurados para topologia **{topologia}**")

    def render_medicoes_setor(titulo, prefixo, tem_corrente=True, tem_freq=True):
        st.markdown(f"**{titulo}**")
        m = {"rs": "", "st": "", "tr": "", "rn": "", "sn": "", "tn": "", "irn": "", "isn": "", "itn": "", "freq": ""}
        if topologia == "Monofásico":
            c1, c2 = st.columns(2)
            m["rn"] = c1.text_input("F/N - RN (V)", key=f"{prefixo}_rn")
            if tem_corrente:
                m["irn"] = c2.text_input("Corrente RN (A)", key=f"{prefixo}_irn")
        elif topologia == "Bifásico":
            c1, c2, c3 = st.columns(3)
            m["rs"] = c1.text_input("F/F - RS (V)", key=f"{prefixo}_rs")
            m["rn"] = c2.text_input("F/N - RN (V)", key=f"{prefixo}_rn")
            m["sn"] = c3.text_input("F/N - SN (V)", key=f"{prefixo}_sn")
            if tem_corrente:
                ci1, ci2 = st.columns(2)
                m["irn"] = ci1.text_input("Corrente RN (A)", key=f"{prefixo}_irn")
                m["isn"] = ci2.text_input("Corrente SN (A)", key=f"{prefixo}_isn")
        else:
            c1, c2, c3 = st.columns(3)
            m["rs"] = c1.text_input("F/F - RS (V)", key=f"{prefixo}_rs")
            m["st"] = c2.text_input("F/F - ST (V)", key=f"{prefixo}_st")
            m["tr"] = c3.text_input("F/F - TR (V)", key=f"{prefixo}_tr")

            fn1, fn2, fn3 = st.columns(3)
            m["rn"] = fn1.text_input("F/N - RN (V)", key=f"{prefixo}_rn")
            m["sn"] = fn2.text_input("F/N - SN (V)", key=f"{prefixo}_sn")
            m["tn"] = fn3.text_input("F/N - TN (V)", key=f"{prefixo}_tn")

            if tem_corrente:
                ci1, ci2, ci3 = st.columns(3)
                m["irn"] = ci1.text_input("Corrente RN (A)", key=f"{prefixo}_irn")
                m["isn"] = ci2.text_input("Corrente SN (A)", key=f"{prefixo}_isn")
                m["itn"] = ci3.text_input("Corrente TN (A)", key=f"{prefixo}_itn")

        if tem_freq:
            m["freq"] = st.text_input("Frequência (Hz)", key=f"{prefixo}_freq")
        return m

    m_ent = render_medicoes_setor("Tensão e Corrente de Entrada", "ent", True, True)
    st.divider()
    m_by = render_medicoes_setor("Tensão Bypass", "by", False, True)
    st.divider()
    m_out = render_medicoes_setor("Tensão e Corrente de Saída", "out", True, True)

    st.markdown("**Carga % por Fase**")
    if topologia == "Monofásico":
        p1 = st.text_input("Carga Fase 1 (%)")
        p2, p3 = "", ""
    elif topologia == "Bifásico":
        cp1, cp2 = st.columns(2)
        p1 = cp1.text_input("Carga Fase 1 (%)")
        p2 = cp2.text_input("Carga Fase 2 (%)")
        p3 = ""
    else:
        cp1, cp2, cp3 = st.columns(3)
        p1 = cp1.text_input("Carga Fase 1 (%)")
        p2 = cp2.text_input("Carga Fase 2 (%)")
        p3 = cp3.text_input("Carga Fase 3 (%)")

    chg_vcc = st.text_input("Tensão Carregador (Vcc)")


with st.expander("3. Testes, Temperatura e Baterias", expanded=False):
    temp_amb = st.text_input("Temperatura Ambiente (°C)")
    bat_data = st.text_input("Data de Fabricação das Baterias (DD/MM/AAAA)")
    bat_marca = st.text_input("Marca / Modelo das Baterias")

    t_inv_by = st.selectbox("Transferência Inversor -> Bypass", ["OK", "NOK", "Não Aplicável"])
    t_by_inv = st.selectbox("Transferência Bypass -> Inversor", ["OK", "NOK", "Não Aplicável"])
    t_manual = st.selectbox("Operação Bypass Manual", ["OK", "NOK", "Não Aplicável"])
    t_falta = st.selectbox("Operação em Falta de Energia", ["OK", "NOK", "Não Aplicável"])
    t_ger = st.selectbox("Operação com Grupo Gerador", ["OK", "NOK", "Não Aplicável"])

    v_cap = st.selectbox("Verificação dos Capacitores", ["OK", "NOK", "Necessita Intervenção"])
    v_com = st.selectbox("Comunicação com a UPS", ["OK", "NOK", "Necessita Intervenção"])
    v_disp = st.selectbox("Verificação do Display/LCD", ["OK", "NOK", "Necessita Intervenção"])
    v_filt = st.selectbox("Verificação dos Filtros", ["OK", "NOK", "Necessita Intervenção"])


with st.expander("4. Observações, Destino Google Drive e Envio", expanded=True):
    comentario_user = st.text_area("Observações e Comentários do Técnico", height=120)
    fotos = st.file_uploader("Anexar Fotos (Galeria ou Câmera)", type=["jpg", "jpeg", "png"], accept_multiple_files=True)
    assinatura_cli = st.text_input("Responsável pelo Acompanhamento (Cliente)", value="Denis Gomes / Rodolfo Arcanjo")

    root_id_default = st.secrets.get("drive", {}).get("root_folder_id", "")
    root_folder_id = st.text_input(
        "ID da Pasta Raiz no Google Drive (opcional alterar caso envie para outra pasta compartilhada)",
        value=root_id_default
    )

    if st.button("ENVIAR RELATÓRIOS PARA O GOOGLE DRIVE", type="primary", use_container_width=True):
        if not os_num.strip() or not tag.strip():
            st.error("Preencha os campos obrigatórios: Número da O.S e Tag do Equipamento.")
        elif not root_folder_id.strip():
            st.error("Informe o ID da Pasta Raiz do Google Drive.")
        else:
            with st.spinner("Gerando Excel + PDF e enviando para o Google Drive..."):
                # 1. Análise automática de Temperatura x Baterias (2 anos > 25°C | 4 anos <= 25°C)
                auto_notes = []
                try:
                    t_val = float(temp_amb.replace(",", "."))
                    idade = None
                    if bat_data.strip():
                        dt_b = datetime.strptime(bat_data.strip(), "%d/%m/%Y")
                        idade = (datetime.now() - dt_b).days / 365.25

                    if t_val > 25.0:
                        if t_val > 28.0:
                            auto_notes.append(f"[ALERTA CRÍTICO] Temperatura ambiente elevada ({t_val:.1f} °C) - Risco iminente às baterias.")
                        else:
                            auto_notes.append(f"[ALERTA] Temperatura ambiente acima de 25 °C ({t_val:.1f} °C).")

                        if idade is not None and idade >= 2.0:
                            auto_notes.append(
                                f"[RECOMENDAÇÃO DE TROCA - BATERIAS] Ambiente acima de 25 °C ({t_val:.1f} °C) e banco com {idade:.1f} anos: "
                                "considerar troca imediata das baterias (ciclo máximo de 2 anos nesta condição térmica)."
                            )
                        else:
                            auto_notes.append(
                                f"[VIDA ÚTIL BATERIAS] Temperatura acima de 25 °C ({t_val:.1f} °C): caso persista por muitos meses, "
                                "considerar a troca do banco de baterias após 2 anos."
                            )
                    else:
                        if idade is not None and idade >= 4.0:
                            auto_notes.append(
                                f"[RECOMENDAÇÃO DE TROCA - BATERIAS] Temperatura controlada até 25 °C ({t_val:.1f} °C) e banco com {idade:.1f} anos: "
                                "considerar troca das baterias (ciclo máximo de 4 anos)."
                            )
                        else:
                            auto_notes.append(
                                f"[VIDA ÚTIL BATERIAS] Temperatura dentro da faixa até 25 °C ({t_val:.1f} °C): mantendo esta condição por muito tempo, "
                                "considerar a troca do banco de baterias após 4 anos."
                            )
                except ValueError:
                    pass

                comentario_final = comentario_user.strip()
                if auto_notes:
                    comentario_final = (comentario_final + "\n\n--- Análise Automática ---\n" + "\n".join(auto_notes)).strip()

                # 2. Árvore de subpastas no Google Drive
                try:
                    pot_f = float(potencia.replace(",", "."))
                except Exception:
                    pot_f = 0.0
                faixa = (
                    "ups ate 3kva" if pot_f <= 3
                    else "ups de 3kva a 10kva" if pot_f <= 10
                    else "ups de 10kva a 60kva" if pot_f <= 60
                    else "ups acima de 60kva"
                )
                letra_g = grupo.upper().replace("GRUPO", "").strip()
                subpastas = [
                    f"SAMARCO {site.strip()} GRUPO {letra_g}",
                    gerencia,
                    f"{tipo_manutencao} {faixa}"
                ]
                base_nome = f"Relatorio_OS_{os_num.strip()}_{tag.strip()}"

                # 3. Gera Excel em memória
                wb = Workbook()
                ws = wb.active
                ws.title = "Relatório Técnico"
                f_header = Font(size=11, bold=True, color="FFFFFF")
                f_section = Font(size=11, bold=True, color="004B87")
                f_bold = Font(size=10, bold=True)
                f_norm = Font(size=10)
                fill_dark = PatternFill(start_color="004B87", fill_type="solid")
                fill_light = PatternFill(start_color="E6F0FA", fill_type="solid")
                fill_gray = PatternFill(start_color="F2F2F2", fill_type="solid")
                border_thin = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

                for c_let in ['A', 'B', 'C', 'D', 'E']:
                    ws.column_dimensions[c_let].width = 24

                ws.merge_cells("A1:E1")
                ws["A1"] = f"RELATÓRIO TÉCNICO DE MANUTENÇÃO UPS - OS {os_num} | TAG {tag}"
                ws["A1"].font = Font(size=13, bold=True, color="004B87")

                info_rows = [
                    ("CLIENTE / SITE", f"{cliente} - {site}", "GERÊNCIA / GRUPO", f"{gerencia} / {grupo}"),
                    ("TOPOLOGIA", topologia, "TIPO MANUTENÇÃO", tipo_manutencao),
                    ("MODELO / POTÊNCIA", f"{modelo} ({potencia} kVA)", "SÉRIE / SALA", f"{num_serie} / {sala}"),
                    ("TEMP. AMBIENTE", f"{temp_amb} °C", "DATA BATERIAS", f"{bat_data} ({bat_marca})"),
                    ("TÉCNICO", tecnico, "RESP. CLIENTE", assinatura_cli)
                ]
                r_idx = 3
                for k1, v1, k2, v2 in info_rows:
                    ws.cell(r_idx, 1, k1).font = f_bold
                    ws.cell(r_idx, 2, v1).font = f_norm
                    ws.cell(r_idx, 3, k2).font = f_bold
                    ws.cell(r_idx, 4, v2).font = f_norm
                    for ci in range(1, 5):
                        ws.cell(r_idx, ci).border = border_thin
                    r_idx += 1

                r_idx += 1
                ws.merge_cells(f"A{r_idx}:E{r_idx}")
                ws.cell(r_idx, 1, f"MEDIÇÕES ELÉTRICAS ({topologia.upper()})").font = f_section
                ws.cell(r_idx, 1).fill = fill_light
                r_idx += 1

                headers = ["SETOR", "FASE RS / RN", "FASE ST / SN", "FASE TR / TN", "FREQ / VCC"]
                for i, h in enumerate(headers, 1):
                    c = ws.cell(r_idx, i, h)
                    c.font, c.fill, c.alignment, c.border = f_header, fill_dark, Alignment(horizontal="center"), border_thin
                r_idx += 1

                def vd(val):
                    return val.strip() if val and val.strip() else "-"

                m_rows = [
                    ["ENTRADA F/F", vd(m_ent["rs"]), vd(m_ent["st"]), vd(m_ent["tr"]), f"{m_ent['freq']} Hz"],
                    ["ENTRADA F/N", vd(m_ent["rn"]), vd(m_ent["sn"]), vd(m_ent["tn"]), ""],
                    ["CORRENTE ENT", vd(m_ent["irn"]), vd(m_ent["isn"]), vd(m_ent["itn"]), ""],
                    ["BYPASS F/F", vd(m_by["rs"]), vd(m_by["st"]), vd(m_by["tr"]), f"{m_by['freq']} Hz"],
                    ["BYPASS F/N", vd(m_by["rn"]), vd(m_by["sn"]), vd(m_by["tn"]), ""],
                    ["SAÍDA F/F", vd(m_out["rs"]), vd(m_out["st"]), vd(m_out["tr"]), f"{m_out['freq']} Hz"],
                    ["SAÍDA F/N", vd(m_out["rn"]), vd(m_out["sn"]), vd(m_out["tn"]), ""],
                    ["CORRENTE SAI", vd(m_out["irn"]), vd(m_out["isn"]), vd(m_out["itn"]), ""],
                    ["CARGA %", vd(p1), vd(p2), vd(p3), ""],
                    ["CARREGADOR", "-", "-", "-", f"{chg_vcc} Vcc"]
                ]
                for mr in m_rows:
                    for i, v in enumerate(mr, 1):
                        c = ws.cell(r_idx, i, v)
                        c.font, c.alignment, c.border = f_norm, Alignment(horizontal="center"), border_thin
                        if i == 1:
                            c.fill = fill_gray
                    r_idx += 1

                r_idx += 1
                ws.merge_cells(f"A{r_idx}:E{r_idx}")
                ws.cell(r_idx, 1, "OBSERVAÇÕES E ANÁLISE TÉCNICA").font = f_section
                ws.cell(r_idx, 1).fill = fill_light
                r_idx += 1

                linhas = comentario_final.split('\n') if comentario_final else [""]
                n_linhas = max(6, sum(max(1, math.ceil(len(l) / 105)) for l in linhas) + 2)
                ws.merge_cells(f"A{r_idx}:E{r_idx + n_linhas - 1}")
                ws.cell(r_idx, 1, comentario_final).alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
                for r_off in range(n_linhas):
                    ws.row_dimensions[r_idx + r_off].height = 20
                    for ci in range(1, 6):
                        ws.cell(r_idx + r_off, ci).border = border_thin
                r_idx += n_linhas + 1

                if fotos:
                    ws.merge_cells(f"A{r_idx}:E{r_idx}")
                    ws.cell(r_idx, 1, "REGISTRO FOTOGRÁFICO").font = f_section
                    ws.cell(r_idx, 1).fill = fill_light
                    r_idx += 1
                    for i, f_up in enumerate(fotos):
                        img_ex = ExcelImage(io.BytesIO(f_up.getvalue()))
                        img_ex.width, img_ex.height = 200, 150
                        col_let = 'A' if i % 2 == 0 else 'C'
                        ws.add_image(img_ex, f"{col_let}{r_idx + (i // 2) * 10}")

                excel_buf = io.BytesIO()
                wb.save(excel_buf)

                # 4. Gera PDF em memória
                pdf_buf = io.BytesIO()
                doc = SimpleDocTemplate(pdf_buf, pagesize=letter, rightMargin=30, leftMargin=30, topMargin=30, bottomMargin=30)
                st_t = ParagraphStyle(name='T', fontName='Helvetica-Bold', fontSize=14, textColor=colors.HexColor('#004B87'), alignment=1, spaceAfter=12)
                st_h = ParagraphStyle(name='H', fontName='Helvetica-Bold', fontSize=11, spaceBefore=10, spaceAfter=4)
                st_b = ParagraphStyle(name='B', fontName='Helvetica', fontSize=9, leading=12)

                story = [
                    Paragraph("RELATÓRIO DE MANUTENÇÃO UPS - VERTIV & SAMARCO", st_t),
                    Paragraph(f"<b>OS:</b> {os_num} | <b>Data:</b> {data_atend} | <b>Tag:</b> {tag} | <b>Topologia:</b> {topologia}", st_b),
                    Paragraph(f"<b>Site:</b> {site} | <b>Gerência:</b> {gerencia} | <b>Grupo:</b> {grupo} | <b>Potência:</b> {potencia} kVA", st_b),
                    Spacer(1, 10),
                    Paragraph("MEDIÇÕES ELÉTRICAS", st_h),
                    Table(
                        [["Setor", "Fase RS / RN", "Fase ST / SN", "Fase TR / TN", "Freq / Vcc"]] + m_rows,
                        colWidths=[90, 110, 110, 110, 100],
                        style=TableStyle([
                            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#004B87')),
                            ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
                            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                            ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CCCCCC')),
                            ('FONTSIZE', (0, 0), (-1, -1), 8)
                        ])
                    ),
                    Spacer(1, 12),
                    Paragraph("OBSERVAÇÕES E ANÁLISE TÉCNICA", st_h),
                    Paragraph(comentario_final.replace('\n', '<br/>'), st_b)
                ]

                if fotos:
                    story.append(Spacer(1, 12))
                    story.append(Paragraph("REGISTRO FOTOGRÁFICO", st_h))
                    for f_up in fotos:
                        story.append(PdfImage(io.BytesIO(f_up.getvalue()), width=250, height=180))
                        story.append(Spacer(1, 8))

                story.append(Spacer(1, 20))
                story.append(Paragraph(f"<b>Responsável Cliente:</b> {assinatura_cli} | <b>Técnico:</b> {tecnico}", st_b))
                doc.build(story)

                # 5. Envia Excel e PDF diretamente para o Google Drive (sem ZIP)
                try:
                    link_xlsx = enviar_para_google_drive(
                        root_folder_id,
                        subpastas,
                        f"{base_nome}.xlsx",
                        excel_buf.getvalue(),
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
                    link_pdf = enviar_para_google_drive(
                        root_folder_id,
                        subpastas,
                        f"{base_nome}.pdf",
                        pdf_buf.getvalue(),
                        "application/pdf"
                    )
                    st.success(f"Relatórios salvos com sucesso no Google Drive em: `{' / '.join(subpastas)}`")
                    if link_xlsx:
                        st.markdown(f"- [Abrir Excel no Google Drive]({link_xlsx})")
                    if link_pdf:
                        st.markdown(f"- [Abrir PDF no Google Drive]({link_pdf})")
                except Exception as err:
                    st.error(f"Erro ao enviar para o Google Drive: {err}")
