# -*- coding: utf-8 -*-
import io
import os
import math
import base64
from datetime import datetime
import requests
import streamlit as st
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.drawing.image import Image as ExcelImage
from reportlab.lib.pagesizes import letter
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    Image as PdfImage, KeepTogether
)
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib import colors

st.set_page_config(page_title="Relatório UPS - Vertiv & Samarco", page_icon="⚡", layout="centered")

st.title("⚡ Relatório de Manutenção UPS")
st.caption("Vertiv & Samarco — Preenchimento Mobile com Envio Direto ao Google Drive")


# ==============================================================================
# INTEGRAÇÃO GOOGLE DRIVE VIA APPS SCRIPT (PONTE)
# ==============================================================================
def enviar_para_google_drive(root_folder_id: str, subpastas: list, filename: str, file_bytes: bytes, mimetype: str) -> str:
    webapp_url = st.secrets.get("drive", {}).get("webapp_url", "").strip()
    if not webapp_url:
        raise ValueError("URL da ponte (webapp_url) não configurada nos Secrets do Streamlit.")

    caminho_subpastas = "/".join([s.strip() for s in subpastas if s.strip()])
    payload = {
        "root_folder_id": root_folder_id.strip(),
        "subfolder": caminho_subpastas,
        "file_name": filename,
        "mime_type": mimetype,
        "file_base64": base64.b64encode(file_bytes).decode("utf-8")
    }

    resp = requests.post(webapp_url, json=payload, timeout=60)
    resp.raise_for_status()

    try:
        resultado = resp.json()
    except Exception:
        raise RuntimeError(f"Resposta inválida do Apps Script: {resp.text[:300]}")

    if resultado.get("status") != "ok":
        raise RuntimeError(resultado.get("message", "Erro desconhecido ao salvar no Google Drive."))

    return resultado.get("url", "")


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
    potencia = col1.text_input("Potência Nominal (kVA)", value=get_def(['Potência', 'Potencia', 'kVA']))
    modelo = col2.text_input("Modelo", value=get_def(['Modelo', 'MODELO']))
    firmware = col1.text_input("Firmware", value=get_def(['Firmware', 'FIRMWARE']))
    tecnico = col2.text_input("Técnico Responsável")

    c_p1, c_p2, c_p3 = st.columns(3)
    sistema = c_p1.selectbox("Sistema", ["Singelo", "Paralelo"])
    contrato = c_p2.selectbox("Contrato/Avulso", ["Contrato", "Avulso"])
    topologia = c_p3.selectbox("Topologia UPS", ["Trifásico", "Bifásico", "Monofásico"], index=0)

    tipo_manutencao = st.selectbox(
        "Tipo de Manutenção",
        ["Preventiva sem Parada", "Preventiva com Parada", "Corretiva", "Startup"]
    )

    ci1, ci2, ci3 = st.columns(3)
    inst_multi = ci1.text_input("N° Multímetro")
    inst_amp = ci2.text_input("N° Amperímetro")
    inst_term = ci3.text_input("N° Termômetro")


# Condição para exibir medições específicas Engetron DWTT
mostrar_dwtt = (
    tipo_manutencao in ["Preventiva com Parada", "Corretiva"]
    and "engetron" in fabricante.strip().lower()
    and "dwtt" in modelo.strip().lower()
)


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
    st.divider()

    st.markdown("**Potência e Carga por Fase**")
    if topologia == "Monofásico":
        p1 = st.text_input("Carga Fase 1 (%)")
        p2, p3 = "", ""
        kva1 = st.text_input("Potência Aparente Fase 1 (kVA)")
        kva2, kva3 = "", ""
        kw1 = st.text_input("Potência Ativa Fase 1 (kW)")
        kw2, kw3 = "", ""
    elif topologia == "Bifásico":
        cp1, cp2 = st.columns(2)
        p1 = cp1.text_input("Carga Fase 1 (%)")
        p2 = cp2.text_input("Carga Fase 2 (%)")
        p3 = ""

        ck1, ck2 = st.columns(2)
        kva1 = ck1.text_input("Potência Aparente Fase 1 (kVA)")
        kva2 = ck2.text_input("Potência Aparente Fase 2 (kVA)")
        kva3 = ""

        cw1, cw2 = st.columns(2)
        kw1 = cw1.text_input("Potência Ativa Fase 1 (kW)")
        kw2 = cw2.text_input("Potência Ativa Fase 2 (kW)")
        kw3 = ""
    else:
        cp1, cp2, cp3 = st.columns(3)
        p1 = cp1.text_input("Carga Fase 1 (%)")
        p2 = cp2.text_input("Carga Fase 2 (%)")
        p3 = cp3.text_input("Carga Fase 3 (%)")

        ck1, ck2, ck3 = st.columns(3)
        kva1 = ck1.text_input("Potência Aparente Fase 1 (kVA)")
        kva2 = ck2.text_input("Potência Aparente Fase 2 (kVA)")
        kva3 = ck3.text_input("Potência Aparente Fase 3 (kVA)")

        cw1, cw2, cw3 = st.columns(3)
        kw1 = cw1.text_input("Potência Ativa Fase 1 (kW)")
        kw2 = cw2.text_input("Potência Ativa Fase 2 (kW)")
        kw3 = cw3.text_input("Potência Ativa Fase 3 (kW)")

    def somar_fases(*valores):
        total = 0.0
        preenchido = False
        for v in valores:
            texto = str(v).strip().replace(",", ".")
            if texto:
                try:
                    total += float(texto)
                    preenchido = True
                except ValueError:
                    pass
        if not preenchido:
            return ""
        return f"{total:.2f}".rstrip("0").rstrip(".")

    soma_kva = somar_fases(kva1, kva2, kva3)
    soma_kw = somar_fases(kw1, kw2, kw3)

    c_tot1, c_tot2, c_tot3 = st.columns(3)
    kva_total = c_tot1.text_input("Potência Total (kVA)", value=soma_kva)
    kw_total = c_tot2.text_input("Potência Total (kW)", value=soma_kw)
    chg_vcc = c_tot3.text_input("Tensão Carregador (Vcc)")
    # Bloco Condicional Engetron DWTT (Preventiva com Parada ou Corretiva)
    filtro_ent_uf = ""
    filtro_sai_uf = ""
    p878_24v = p878_vdca24 = p878_vdcb24 = p878_23_5v = ""
    p875_24v = p875_p15v = p875_m15v = p875_m5ref = ""
    p874_3_3v = p874_p5v = p874_p5vi = ""

    if mostrar_dwtt:
        st.divider()
        st.markdown("**Filtros e Cartões — Engetron DWTT (Preventiva c/ Parada / Corretiva)**")
        cf1, cf2 = st.columns(2)
        filtro_ent_uf = cf1.text_input("Filtro de Entrada (uF)")
        filtro_sai_uf = cf2.text_input("Filtro de Saída (uF)")

        st.markdown("*Placa 878*")
        c878_1, c878_2, c878_3, c878_4 = st.columns(4)
        p878_24v = c878_1.text_input("24Vdc (V)", key="p878_24v")
        p878_vdca24 = c878_2.text_input("Vdc A+24", key="p878_vdca24")
        p878_vdcb24 = c878_3.text_input("Vdc B+24", key="p878_vdcb24")
        p878_23_5v = c878_4.text_input("+23,5 Vdc", key="p878_23_5v")

        st.markdown("*Placa 875 Interface*")
        c875_1, c875_2, c875_3, c875_4 = st.columns(4)
        p875_24v = c875_1.text_input("24Vdc (V)", key="p875_24v")
        p875_p15v = c875_2.text_input("+15 Vdc", key="p875_p15v")
        p875_m15v = c875_3.text_input("-15 Vdc", key="p875_m15v")
        p875_m5ref = c875_4.text_input("-5 Ref", key="p875_m5ref")

        st.markdown("*Placa 874 CPU (RET/INV)*")
        c874_1, c874_2, c874_3 = st.columns(3)
        p874_3_3v = c874_1.text_input("+3,3V", key="p874_3_3v")
        p874_p5v = c874_2.text_input("+5 Vdc", key="p874_p5v")
        p874_p5vi = c874_3.text_input("+5VI Vdc", key="p874_p5vi")


with st.expander("3. Testes, Temperatura e Baterias", expanded=False):
    temp_amb = st.text_input("Temperatura Ambiente (°C)")
    bat_data = st.text_input("Data de Fabricação das Baterias (DD/MM/AAAA)")
    bat_marca = st.text_input("Marca / Modelo das Baterias")

    t_inv_by = st.selectbox("Transferência Inversor -> Bypass", ["OK", "NOK", "NA", "Não Autorizado"])
    t_by_inv = st.selectbox("Transferência Bypass -> Inversor", ["OK", "NOK", "NA", "Não Autorizado"])
    t_manual = st.selectbox("Operação Bypass Manual", ["OK", "NOK", "NA", "Não Autorizado"])
    t_falta = st.selectbox("Operação em Falta de Energia", ["OK", "NOK", "NA", "Não Autorizado"])
    t_ger = st.selectbox("Operação com Grupo Gerador", ["OK", "NOK", "NA", "Não Autorizado"])

    v_cap = st.selectbox("Verificação dos Capacitores", ["OK", "NA", "Necessita Troca"])
    v_com = st.selectbox("Comunicação com a UPS", ["OK", "NOK", "NA"])
    v_disp = st.selectbox("Verificação do Display/LCD", ["OK", "NA", "Necessita Troca"])
    v_filt = st.selectbox("Verificação dos Filtros", ["OK", "NA", "Necessita Troca"])


with st.expander("4. Observações, Destino Google Drive e Envio", expanded=True):
    comentario_user = st.text_area("Observações e Comentários do Técnico", height=120)
    fotos = st.file_uploader("Anexar Fotos (Galeria ou Câmera)", type=["jpg", "jpeg", "png"], accept_multiple_files=True)
    assinatura_cli = st.text_input("Responsável pelo Acompanhamento (Cliente)", value="Denis Gomes / Rodolfo Arcanjo")

    pasta_url = st.query_params.get("pasta", "")
    if isinstance(pasta_url, list):
        pasta_url = pasta_url[0] if pasta_url else ""

    root_id_default = pasta_url.strip() or st.secrets.get("drive", {}).get("root_folder_id", "")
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

                LOGO_VERTIV = "logo_vertiv.png"
                LOGO_SAMARCO = "logo_samarco.png"
                tem_logo_v = os.path.exists(LOGO_VERTIV)
                tem_logo_s = os.path.exists(LOGO_SAMARCO)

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

                ws.row_dimensions[1].height = 28
                ws.row_dimensions[2].height = 28
                ws.merge_cells("B1:D2")
                ws["B1"] = f"RELATÓRIO TÉCNICO DE MANUTENÇÃO UPS\nOS {os_num} | TAG {tag}"
                ws["B1"].font = Font(size=13, bold=True, color="004B87")
                ws["B1"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

                if tem_logo_v:
                    img_v = ExcelImage(LOGO_VERTIV)
                    img_v.width, img_v.height = 140, 44
                    ws.add_image(img_v, "A1")
                else:
                    ws["A1"] = "VERTIV"
                    ws["A1"].font = Font(size=12, bold=True, color="F26522")
                    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

                if tem_logo_s:
                    img_s = ExcelImage(LOGO_SAMARCO)
                    img_s.width, img_s.height = 135, 38
                    ws.add_image(img_s, "E1")
                else:
                    ws["E1"] = cliente.upper()
                    ws["E1"].font = Font(size=12, bold=True, color="004B87")
                    ws["E1"].alignment = Alignment(horizontal="center", vertical="center")

                r_idx = 4
                ws.merge_cells(f"A{r_idx}:E{r_idx}")
                ws.cell(r_idx, 1, "1. IDENTIFICAÇÃO DO ATENDIMENTO").font = f_section
                ws.cell(r_idx, 1).fill = fill_light
                r_idx += 1

                info_rows = [
                    ("NÚMERO DA O.S", os_num, "DATA", data_atend),
                    ("TAG DO EQUIPAMENTO", tag, "CLIENTE", cliente),
                    ("SITE", site, "GERÊNCIA", gerencia),
                    ("GRUPO", grupo, "SALA", sala),
                    ("N° DE SÉRIE", num_serie, "FABRICANTE", fabricante),
                    ("POTÊNCIA NOMINAL (kVA)", potencia, "MODELO", modelo),
                    ("TOPOLOGIA / SISTEMA", f"{topologia} / {sistema}", "TIPO MANUTENÇÃO", tipo_manutencao),
                    ("TÉCNICO RESPONSÁVEL", tecnico, "RESP. CLIENTE", assinatura_cli)
                ]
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
                ws.cell(r_idx, 1, f"2. MEDIÇÕES ELÉTRICAS ({topologia.upper()})").font = f_section
                ws.cell(r_idx, 1).fill = fill_light
                r_idx += 1

                headers = ["SETOR", "FASE RS / RN", "FASE ST / SN", "FASE TR / TN", "TOTAL / FREQ / VCC"]
                for i, h in enumerate(headers, 1):
                    c = ws.cell(r_idx, i, h)
                    c.font, c.fill, c.alignment, c.border = f_header, fill_dark, Alignment(horizontal="center"), border_thin
                r_idx += 1

                def vd(val):
                    return val.strip() if val and val.strip() else "-"

                m_rows = [
                    ["ENTRADA F/F", vd(m_ent["rs"]), vd(m_ent["st"]), vd(m_ent["tr"]), f"{m_ent['freq']} Hz" if m_ent['freq'].strip() else "-"],
                    ["ENTRADA F/N", vd(m_ent["rn"]), vd(m_ent["sn"]), vd(m_ent["tn"]), ""],
                    ["CORRENTE ENT", vd(m_ent["irn"]), vd(m_ent["isn"]), vd(m_ent["itn"]), ""],
                    ["BYPASS F/F", vd(m_by["rs"]), vd(m_by["st"]), vd(m_by["tr"]), f"{m_by['freq']} Hz" if m_by['freq'].strip() else "-"],
                    ["BYPASS F/N", vd(m_by["rn"]), vd(m_by["sn"]), vd(m_by["tn"]), ""],
                    ["SAÍDA F/F", vd(m_out["rs"]), vd(m_out["st"]), vd(m_out["tr"]), f"{m_out['freq']} Hz" if m_out['freq'].strip() else "-"],
                    ["SAÍDA F/N", vd(m_out["rn"]), vd(m_out["sn"]), vd(m_out["tn"]), ""],
                    ["CORRENTE SAI", vd(m_out["irn"]), vd(m_out["isn"]), vd(m_out["itn"]), ""],
                    ["CARGA %", vd(p1), vd(p2), vd(p3), ""],
                    ["POTÊNCIA (kVA)", vd(kva1), vd(kva2), vd(kva3), f"Total: {kva_total} kVA" if kva_total.strip() else "-"],
                    ["POTÊNCIA (kW)", vd(kw1), vd(kw2), vd(kw3), f"Total: {kw_total} kW" if kw_total.strip() else "-"],
                    ["CARREGADOR", "-", "-", "-", f"{chg_vcc} Vcc" if chg_vcc.strip() else "-"]
                ]
                for mr in m_rows:
                    for i, v in enumerate(mr, 1):
                        c = ws.cell(r_idx, i, v)
                        c.font, c.alignment, c.border = f_norm, Alignment(horizontal="center"), border_thin
                        if i == 1:
                            c.fill = fill_gray
                    r_idx += 1

                if mostrar_dwtt:
                    r_idx += 1
                    ws.merge_cells(f"A{r_idx}:E{r_idx}")
                    ws.cell(r_idx, 1, "MEDIÇÕES DE FILTROS E CARTÕES (ENGETRON DWTT)").font = f_section
                    ws.cell(r_idx, 1).fill = fill_light
                    r_idx += 1

                    dwtt_rows = [
                        ["FILTROS (uF)", f"Entrada: {vd(filtro_ent_uf)}", f"Saída: {vd(filtro_sai_uf)}", "-", "-"],
                        ["PLACA 878", f"24Vdc: {vd(p878_24v)}", f"Vdc A+24: {vd(p878_vdca24)}", f"Vdc B+24: {vd(p878_vdcb24)}", f"+23,5 Vdc: {vd(p878_23_5v)}"],
                        ["PLACA 875 INTERFACE", f"24Vdc: {vd(p875_24v)}", f"+15 Vdc: {vd(p875_p15v)}", f"-15 Vdc: {vd(p875_m15v)}", f"-5 Ref: {vd(p875_m5ref)}"],
                        ["PLACA 874 CPU (RET/INV)", f"+3,3V: {vd(p874_3_3v)}", f"+5 Vdc: {vd(p874_p5v)}", f"+5VI Vdc: {vd(p874_p5vi)}", "-"]
                    ]
                    for dr in dwtt_rows:
                        for i, v in enumerate(dr, 1):
                            c = ws.cell(r_idx, i, v)
                            c.font = f_bold if i == 1 else f_norm
                            c.alignment = Alignment(horizontal="center")
                            c.border = border_thin
                            if i == 1:
                                c.fill = fill_gray
                        r_idx += 1

                r_idx += 1
                ws.merge_cells(f"A{r_idx}:E{r_idx}")
                ws.cell(r_idx, 1, "3. TESTES DE TRANSFERÊNCIA E VERIFICAÇÕES").font = f_section
                ws.cell(r_idx, 1).fill = fill_light
                r_idx += 1

                testes_rows = [
                    ("TEMP. AMBIENTE (°C)", temp_amb, "CAPACITORES", v_cap),
                    ("DATA BATERIAS", bat_data, "COMUNICAÇÃO UPS", v_com),
                    ("MARCA/MOD. BATERIAS", bat_marca, "DISPLAY / LCD", v_disp),
                    ("TRANSF. INV -> BYPASS", t_inv_by, "FILTROS", v_filt),
                    ("TRANSF. BYPASS -> INV", t_by_inv, "BYPASS MANUAL", t_manual),
                    ("FALTA DE ENERGIA", t_falta, "GRUPO GERADOR", t_ger)
                ]
                for k1, v1, k2, v2 in testes_rows:
                    ws.cell(r_idx, 1, k1).font = f_bold
                    ws.cell(r_idx, 2, v1).font = f_norm
                    ws.cell(r_idx, 3, k2).font = f_bold
                    ws.cell(r_idx, 4, v2).font = f_norm
                    for ci in range(1, 5):
                        ws.cell(r_idx, ci).border = border_thin
                    r_idx += 1

                r_idx += 1
                ws.merge_cells(f"A{r_idx}:E{r_idx}")
                ws.cell(r_idx, 1, "4. OBSERVAÇÕES E ANÁLISE TÉCNICA").font = f_section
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
                    ws.cell(r_idx, 1, "5. REGISTRO FOTOGRÁFICO").font = f_section
                    ws.cell(r_idx, 1).fill = fill_light
                    ws.row_dimensions[r_idx].height = 24
                    r_idx += 2
                    for i, f_up in enumerate(fotos):
                        img_ex = ExcelImage(io.BytesIO(f_up.getvalue()))
                        img_ex.width, img_ex.height = 220, 165
                        col_let = 'A' if i % 2 == 0 else 'C'
                        ws.add_image(img_ex, f"{col_let}{r_idx + (i // 2) * 10}")
                    r_idx += ((len(fotos) + 1) // 2) * 10 + 1

                # Bloco final de assinatura e cliente no Excel
                ws.merge_cells(f"A{r_idx}:E{r_idx}")
                ws.cell(r_idx, 1, f"CLIENTE: {cliente}   |   RESPONSÁVEL PELO ACOMPANHAMENTO (CLIENTE): {assinatura_cli}   |   TÉCNICO: {tecnico}").font = f_bold
                ws.cell(r_idx, 1).fill = fill_gray
                ws.row_dimensions[r_idx].height = 24
                for ci in range(1, 6):
                    ws.cell(r_idx, ci).border = border_thin

                excel_buf = io.BytesIO()
                wb.save(excel_buf)

                # 4. Gera PDF em memória
                pdf_buf = io.BytesIO()
                doc = SimpleDocTemplate(pdf_buf, pagesize=letter, rightMargin=30, leftMargin=30, topMargin=25, bottomMargin=30)
                st_t = ParagraphStyle(name='T', fontName='Helvetica-Bold', fontSize=13, textColor=colors.HexColor('#004B87'), alignment=1, leading=16)
                st_h = ParagraphStyle(name='H', fontName='Helvetica-Bold', fontSize=11, textColor=colors.HexColor('#004B87'), spaceBefore=12, spaceAfter=8)
                st_b = ParagraphStyle(name='B', fontName='Helvetica', fontSize=9, leading=12)
                st_v = ParagraphStyle(name='LogoV', fontName='Helvetica-Bold', fontSize=13, textColor=colors.HexColor('#F26522'), alignment=0)
                st_s = ParagraphStyle(name='LogoS', fontName='Helvetica-Bold', fontSize=13, textColor=colors.HexColor('#004B87'), alignment=2)

                cell_left = PdfImage(LOGO_VERTIV, width=95, height=30) if tem_logo_v else Paragraph("VERTIV", st_v)
                cell_center = Paragraph("RELATÓRIO DE MANUTENÇÃO UPS", st_t)
                cell_right = PdfImage(LOGO_SAMARCO, width=95, height=26) if tem_logo_s else Paragraph(cliente.upper(), st_s)

                header_table = Table(
                    [[cell_left, cell_center, cell_right]],
                    colWidths=[115, 320, 115],
                    style=TableStyle([
                        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                        ('ALIGN', (0, 0), (0, 0), 'LEFT'),
                        ('ALIGN', (1, 0), (1, 0), 'CENTER'),
                        ('ALIGN', (2, 0), (2, 0), 'RIGHT'),
                        ('LINEBELOW', (0, 0), (-1, 0), 1.2, colors.HexColor('#004B87')),
                        ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
                    ])
                )

                story = [
                    header_table,
                    Spacer(1, 10),
                    Paragraph(f"<b>OS:</b> {os_num} &nbsp;|&nbsp; <b>Data:</b> {data_atend} &nbsp;|&nbsp; <b>Tag:</b> {tag} &nbsp;|&nbsp; <b>Topologia:</b> {topologia}", st_b),
                    Paragraph(f"<b>Cliente:</b> {cliente} &nbsp;|&nbsp; <b>Site:</b> {site} &nbsp;|&nbsp; <b>Gerência:</b> {gerencia} &nbsp;|&nbsp; <b>Grupo:</b> {grupo} &nbsp;|&nbsp; <b>Potência Nominal:</b> {potencia} kVA", st_b),
                    Paragraph(f"<b>Modelo:</b> {modelo} &nbsp;|&nbsp; <b>N° Série:</b> {num_serie} &nbsp;|&nbsp; <b>Tipo Manutenção:</b> {tipo_manutencao}", st_b),
                    Spacer(1, 10),
                    Paragraph("MEDIÇÕES ELÉTRICAS", st_h),
                    Table(
                        [["Setor", "Fase RS / RN", "Fase ST / SN", "Fase TR / TN", "Total / Freq / Vcc"]] + m_rows,
                        colWidths=[95, 105, 105, 105, 120],
                        style=TableStyle([
                            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#004B87')),
                            ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
                            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                            ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CCCCCC')),
                            ('FONTSIZE', (0, 0), (-1, -1), 8)
                        ])
                    )
                ]

                if mostrar_dwtt:
                    story.append(Spacer(1, 10))
                    story.append(Paragraph("MEDIÇÕES DE FILTROS E CARTÕES (ENGETRON DWTT)", st_h))
                    dwtt_pdf_rows = [
                        ["Bloco / Placa", "Ponto 1", "Ponto 2", "Ponto 3", "Ponto 4"],
                        ["Filtros (uF)", f"Entrada: {vd(filtro_ent_uf)}", f"Saída: {vd(filtro_sai_uf)}", "-", "-"],
                        ["Placa 878", f"24Vdc: {vd(p878_24v)}", f"Vdc A+24: {vd(p878_vdca24)}", f"Vdc B+24: {vd(p878_vdcb24)}", f"+23,5 Vdc: {vd(p878_23_5v)}"],
                        ["Placa 875 Interface", f"24Vdc: {vd(p875_24v)}", f"+15 Vdc: {vd(p875_p15v)}", f"-15 Vdc: {vd(p875_m15v)}", f"-5 Ref: {vd(p875_m5ref)}"],
                        ["Placa 874 CPU (RET/INV)", f"+3,3V: {vd(p874_3_3v)}", f"+5 Vdc: {vd(p874_p5v)}", f"+5VI Vdc: {vd(p874_p5vi)}", "-"]
                    ]
                    story.append(
                        Table(
                            dwtt_pdf_rows,
                            colWidths=[110, 105, 105, 105, 105],
                            style=TableStyle([
                                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#004B87')),
                                ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
                                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                                ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CCCCCC')),
                                ('FONTSIZE', (0, 0), (-1, -1), 8)
                            ])
                        )
                    )

                story.extend([
                    Spacer(1, 10),
                    Paragraph("TESTES E VERIFICAÇÕES TÉCNICAS", st_h),
                    Paragraph(
                        f"<b>Temp. Ambiente:</b> {temp_amb} °C &nbsp;|&nbsp; <b>Data Baterias:</b> {bat_data} ({bat_marca})<br/>"
                        f"<b>Inv -> Bypass:</b> {t_inv_by} &nbsp;|&nbsp; <b>Bypass -> Inv:</b> {t_by_inv} &nbsp;|&nbsp; <b>Bypass Manual:</b> {t_manual} &nbsp;|&nbsp; <b>Falta Energia:</b> {t_falta} &nbsp;|&nbsp; <b>Gerador:</b> {t_ger}<br/>"
                        f"<b>Capacitores:</b> {v_cap} &nbsp;|&nbsp; <b>Comunicação:</b> {v_com} &nbsp;|&nbsp; <b>Display:</b> {v_disp} &nbsp;|&nbsp; <b>Filtros:</b> {v_filt}",
                        st_b
                    ),
                    Spacer(1, 10),
                    Paragraph("OBSERVAÇÕES E ANÁLISE TÉCNICA", st_h),
                    Paragraph(comentario_final.replace('\n', '<br/>'), st_b)
                ])

                if fotos:
                    story.append(Spacer(1, 14))
                    linhas_fotos = []
                    for i in range(0, len(fotos), 2):
                        img1 = PdfImage(io.BytesIO(fotos[i].getvalue()), width=255, height=185)
                        if i + 1 < len(fotos):
                            img2 = PdfImage(io.BytesIO(fotos[i + 1].getvalue()), width=255, height=185)
                        else:
                            img2 = ""
                        linhas_fotos.append([img1, img2])

                    tabela_fotos = Table(
                        linhas_fotos,
                        colWidths=[275, 275],
                        style=TableStyle([
                            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                            ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                            ('TOPPADDING', (0, 0), (-1, -1), 6),
                            ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
                        ])
                    )
                    story.append(KeepTogether([
                        Paragraph("REGISTRO FOTOGRÁFICO", st_h),
                        Spacer(1, 8),
                        tabela_fotos
                    ]))

                story.append(Spacer(1, 22))
                footer_table = Table(
                    [[
                        Paragraph(f"<b>Cliente:</b> {cliente}", st_b),
                        Paragraph(f"<b>Responsável pelo Acompanhamento (Cliente):</b> {assinatura_cli}", st_b),
                        Paragraph(f"<b>Técnico:</b> {tecnico}", st_b)
                    ]],
                    colWidths=[120, 290, 140],
                    style=TableStyle([
                        ('LINEABOVE', (0, 0), (-1, 0), 0.8, colors.HexColor('#004B87')),
                        ('TOPPADDING', (0, 0), (-1, 0), 8),
                        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
                    ])
                )
                story.append(footer_table)
                doc.build(story)

                # 5. Envia Excel e PDF diretamente para o Google Drive via Apps Script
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
