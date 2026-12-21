import streamlit as st
import pandas as pd
import gspread
from google.oauth2.service_account import Credentials
import docx
import os
import re
import io
import time
from datetime import datetime
import requests
import fitz  # PyMuPDF
from PIL import Image

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle

# Configuração da página
st.set_page_config(page_title="Painel de Gestão - Defesa do Idoso SP", layout="wide")

# --- CONEXÃO COM O GOOGLE SHEETS ---
@st.cache_resource
def conectar_gsheets():
    try:
        scope = [
            "https://www.googleapis.com/auth/spreadsheets",
            "https://www.googleapis.com/auth/drive"
        ]
        
        creds_raw = st.secrets["connections"]["gsheets"]
        creds_dict = {k: v for k, v in creds_raw.items()}
        
        if "private_key" in creds_dict:
            creds_dict["private_key"] = creds_dict["private_key"].replace("\\n", "\n")
        
        credentials = Credentials.from_service_account_info(creds_dict, scopes=scope)
        client = gspread.authorize(credentials)
        
        spreadsheet_url = creds_dict["spreadsheet"]
        sh = client.open_by_url(spreadsheet_url)
        return sh
    except Exception as e:
        st.error(f"Erro ao conectar ao Google Sheets: {e}")
        return None

sh = conectar_gsheets()

# --- FUNÇÃO DE UPLOAD DE IMAGEM VIA IMGBB ---
def upload_imagem_imgbb(file_bytes):
    try:
        api_key = st.secrets.get("IMGBB_API_KEY", "")
        if not api_key:
            st.error("Chave 'IMGBB_API_KEY' não encontrada no Secrets do Streamlit!")
            return None

        img = Image.open(io.BytesIO(file_bytes))
        if img.mode in ("RGBA", "P"):
            img = img.convert("RGB")
        img.thumbnail((1200, 1200), Image.LANCZOS)
        
        buffer = io.BytesIO()
        img.save(buffer, format="JPEG", quality=80, optimize=True)
        img_bytes_compressed = buffer.getvalue()

        url = "https://api.imgbb.com/1/upload"
        payload = {"key": api_key}
        files = {"image": img_bytes_compressed}
        
        response = requests.post(url, data=payload, files=files)
        data = response.json()
        
        if response.status_code == 200 and data.get("success"):
            return data["data"]["url"]
        else:
            st.error(f"Erro no serviço de hospedagem ImgBB: {data.get('error', {}).get('message', 'Falha no envio')}")
            return None
    except Exception as e:
        st.error(f"Erro ao fazer upload da imagem: {e}")
        return None

# --- CONVERTE TODAS AS PÁGINAS DO PDF EM LINKS DE IMAGENS ---
def processar_pdf_todas_paginas(pdf_bytes):
    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        links_paginas = []
        for i, page in enumerate(doc):
            pix = page.get_pixmap(dpi=120)
            img_bytes = pix.tobytes("png")
            url_pag = upload_imagem_imgbb(img_bytes)
            if url_pag:
                links_paginas.append(url_pag)
        return "|".join(links_paginas)
    except Exception as e:
        st.error(f"Erro ao processar páginas do PDF: {e}")
        return None

# --- FUNÇÕES AUXILIARES DE BANCO DE DADOS ---
@st.cache_data(ttl=60)
def ler_aba(nome_aba):
    try:
        if sh is None: return pd.DataFrame()
        try:
            worksheet = sh.worksheet(nome_aba)
        except gspread.exceptions.WorksheetNotFound:
            worksheet = sh.add_worksheet(title=nome_aba, rows="1000", cols="40")
            return pd.DataFrame()
            
        data = worksheet.get_all_records()
        if not data:
            all_values = worksheet.get_all_values()
            if len(all_values) > 1:
                df = pd.DataFrame(all_values[1:], columns=all_values[0])
                return df.dropna(how="all")
            return pd.DataFrame()
            
        df = pd.DataFrame(data)
        return df.dropna(how="all")
    except Exception:
        return pd.DataFrame()

def salvar_aba(df, nome_aba):
    try:
        if sh is None: return False
        try:
            worksheet = sh.worksheet(nome_aba)
        except gspread.exceptions.WorksheetNotFound:
            worksheet = sh.add_worksheet(title=nome_aba, rows="1000", cols="40")
            
        worksheet.clear()
        
        df_clean = df.copy()
        for col in df_clean.columns:
            if pd.api.types.is_datetime64_any_dtype(df_clean[col]):
                df_clean[col] = df_clean[col].dt.strftime('%d/%m/%Y %H:%M:%S')
            else:
                df_clean[col] = df_clean[col].astype(str)
        
        df_clean = df_clean.fillna("")
        dados_lista = [df_clean.columns.values.tolist()] + df_clean.values.tolist()
        worksheet.update(dados_lista)
        st.cache_data.clear()
        return True
    except Exception as e:
        st.error(f"Erro ao salvar na aba {nome_aba}: {e}")
        return False

# --- CADASTRO DE INTERESSE EM FÓRUM DO IDOSO ---
DISTRITOS_SP = [
    "Água Rasa", "Alto de Pinheiros", "Anhanguera", "Aricanduva", "Artur Alvim",
    "Barra Funda", "Bela Vista", "Belém", "Bom Retiro", "Brás", "Brasilândia",
    "Butantã", "Cachoeirinha", "Cambuci", "Campo Belo", "Campo Grande", "Campo Limpo",
    "Cangaíba", "Capão Redondo", "Carrão", "Casa Verde", "Cidade Ademar", "Cidade Dutra",
    "Cidade Líder", "Cidade Tiradentes", "Consolação", "Cursino", "Ermelino Matarazzo",
    "Freguesia do Ó", "Grajaú", "Guaianases", "Iguatemi", "Ipiranga", "Itaim Bibi",
    "Itaim Paulista", "Itaquera", "Jabaquara", "Jaçanã", "Jaguara", "Jaguaré", "Jaraguá",
    "Jardim Ângela", "Jardim Helena", "Jardim Paulista", "Jardim São Luís", "José Bonifácio",
    "Lajeado", "Lapa", "Liberdade", "Limão", "Mandaqui", "Marsilac", "Moema", "Mooca",
    "Morumbi", "Parelheiros", "Pari", "Parque do Carmo", "Pedreira", "Penha", "Perdizes",
    "Perus", "Pinheiros", "Pirituba", "Ponte Rasa", "Raposo Tavares", "República", "Rio Pequeno",
    "Sacomã", "Santa Cecília", "Santana", "Santo Amaro", "Sapopemba", "Saúde", "São Domingos",
    "São Lucas", "São Mateus", "São Miguel Paulista", "São Rafael", "Sé", "Socorro", "Tatuapé",
    "Tremembé", "Tucuruvi", "Vila Andrade", "Vila Curuçá", "Vila Formosa", "Vila Guilherme",
    "Vila Jacuí", "Vila Leopoldina", "Vila Maria", "Vila Mariana", "Vila Matilde", "Vila Medeiros",
    "Vila Prudente", "Vila Sônia"
]

SUBPREFEITURAS_SP = [
    "Aricanduva/Formosa/Carrão", "Butantã", "Campo Limpo", "Capela do Socorro",
    "Casa Verde/Cachoeirinha", "Cidade Ademar", "Cidade Tiradentes", "Ermelino Matarazzo",
    "Freguesia/Brasilândia", "Guaianases", "Ipiranga", "Itaim Paulista", "Itaquera", "Jabaquara",
    "Jaçanã/Tremembé", "Lapa", "M'Boi Mirim", "Mooca", "Parelheiros", "Penha", "Perus/Anhanguera",
    "Pinheiros", "Pirituba/Jaraguá", "Santana/Tucuruvi", "Santo Amaro", "São Mateus",
    "São Miguel Paulista", "Sapopemba", "Sé", "Vila Maria/Vila Guilherme", "Vila Mariana", "Vila Prudente"
]

MAPA_DISTRITO_SUBPREFEITURA = {
    "Água Rasa": "Mooca", "Alto de Pinheiros": "Pinheiros", "Anhanguera": "Perus/Anhanguera",
    "Aricanduva": "Aricanduva/Formosa/Carrão", "Artur Alvim": "Penha", "Barra Funda": "Lapa",
    "Bela Vista": "Sé", "Belém": "Mooca", "Bom Retiro": "Sé", "Brás": "Mooca",
    "Brasilândia": "Freguesia/Brasilândia", "Butantã": "Butantã", "Cachoeirinha": "Casa Verde/Cachoeirinha",
    "Cambuci": "Sé", "Campo Belo": "Santo Amaro", "Campo Grande": "Santo Amaro", "Campo Limpo": "Campo Limpo",
    "Cangaíba": "Penha", "Capão Redondo": "Campo Limpo", "Carrão": "Aricanduva/Formosa/Carrão",
    "Casa Verde": "Casa Verde/Cachoeirinha", "Cidade Ademar": "Cidade Ademar", "Cidade Dutra": "Capela do Socorro",
    "Cidade Líder": "Itaquera", "Cidade Tiradentes": "Cidade Tiradentes", "Consolação": "Sé",
    "Cursino": "Ipiranga", "Ermelino Matarazzo": "Ermelino Matarazzo", "Freguesia do Ó": "Freguesia/Brasilândia",
    "Grajaú": "Capela do Socorro", "Guaianases": "Guaianases", "Iguatemi": "São Mateus", "Ipiranga": "Ipiranga",
    "Itaim Bibi": "Pinheiros", "Itaim Paulista": "Itaim Paulista", "Itaquera": "Itaquera", "Jabaquara": "Jabaquara",
    "Jaçanã": "Jaçanã/Tremembé", "Jaguara": "Lapa", "Jaguaré": "Lapa", "Jaraguá": "Pirituba/Jaraguá",
    "Jardim Ângela": "M'Boi Mirim", "Jardim Helena": "São Miguel Paulista", "Jardim Paulista": "Pinheiros",
    "Jardim São Luís": "M'Boi Mirim", "José Bonifácio": "Itaquera", "Lajeado": "Guaianases", "Lapa": "Lapa",
    "Liberdade": "Sé", "Limão": "Casa Verde/Cachoeirinha", "Mandaqui": "Santana/Tucuruvi", "Marsilac": "Parelheiros",
    "Moema": "Vila Mariana", "Mooca": "Mooca", "Morumbi": "Butantã", "Parelheiros": "Parelheiros", "Pari": "Mooca",
    "Parque do Carmo": "Itaquera", "Pedreira": "Cidade Ademar", "Penha": "Penha", "Perdizes": "Lapa", "Perus": "Perus/Anhanguera",
    "Pinheiros": "Pinheiros", "Pirituba": "Pirituba/Jaraguá", "Ponte Rasa": "Ermelino Matarazzo",
    "Raposo Tavares": "Butantã", "República": "Sé", "Rio Pequeno": "Butantã", "Sacomã": "Ipiranga",
    "Santa Cecília": "Sé", "Santana": "Santana/Tucuruvi", "Santo Amaro": "Santo Amaro", "Sapopemba": "Sapopemba",
    "Saúde": "Vila Mariana", "São Domingos": "Pirituba/Jaraguá", "São Lucas": "Vila Prudente", "São Mateus": "São Mateus",
    "São Miguel Paulista": "São Miguel Paulista", "São Rafael": "São Mateus", "Sé": "Sé", "Socorro": "Capela do Socorro",
    "Tatuapé": "Mooca", "Tremembé": "Jaçanã/Tremembé", "Tucuruvi": "Santana/Tucuruvi", "Vila Andrade": "Campo Limpo",
    "Vila Curuçá": "Itaim Paulista", "Vila Formosa": "Aricanduva/Formosa/Carrão", "Vila Guilherme": "Vila Maria/Vila Guilherme",
    "Vila Jacuí": "São Miguel Paulista", "Vila Leopoldina": "Lapa", "Vila Maria": "Vila Maria/Vila Guilherme",
    "Vila Mariana": "Vila Mariana", "Vila Matilde": "Penha", "Vila Medeiros": "Vila Maria/Vila Guilherme",
    "Vila Prudente": "Vila Prudente", "Vila Sônia": "Butantã"
}

def formatar_cpf(valor):
    numeros = re.sub(r"\D", "", str(valor))[:11]
    if len(numeros) == 11:
        return f"{numeros[:3]}.{numeros[3:6]}.{numeros[6:9]}-{numeros[9:]}"
    return str(valor).strip()

def formatar_telefone(valor):
    numeros = re.sub(r"\D", "", str(valor))[:11]
    if len(numeros) == 11:
        return f"({numeros[:2]}) {numeros[2:7]}-{numeros[7:]}"
    if len(numeros) == 10:
        return f"({numeros[:2]}) {numeros[2:6]}-{numeros[6:]}"
    return str(valor).strip()

def registrar_cadastro_forum(dados):
    try:
        if sh is None:
            return False, "Não foi possível conectar ao Google Sheets."
        nome_aba = "cadastro_foruns"
        try:
            worksheet = sh.worksheet(nome_aba)
        except gspread.exceptions.WorksheetNotFound:
            worksheet = sh.add_worksheet(title=nome_aba, rows="1000", cols="40")
            worksheet.append_row(list(dados.keys()), value_input_option="USER_ENTERED")
        worksheet.append_row(list(dados.values()), value_input_option="USER_ENTERED")
        st.cache_data.clear()
        return True, "Cadastro enviado com sucesso!"
    except Exception as e:
        return False, f"Erro ao gravar o cadastro: {e}"

# --- CARGA E CRUZAMENTO INICIAL DOS DADOS ---
def inicializar_planilha_se_vazia():
    df_cons = ler_aba("conselheiros")
    if df_cons.empty or (len(df_cons) == 1 and str(df_cons.iloc[0, 0]).strip() in ["1", "id"]):
        dados_cons = pd.DataFrame([
            {"id": "1", "nome": "Francisco Miguel Filho", "cargo": "Conselheiro", "telefone": "", "email": "", "regiao": "São Paulo", "foto": "", "observacoes": ""},
            {"id": "2", "nome": "Vanessa Nassif", "cargo": "Conselheira", "telefone": "", "email": "", "regiao": "São Paulo", "foto": "", "observacoes": ""}
        ])
        salvar_aba(dados_cons, "conselheiros")
        time.sleep(1)

    df_crono = ler_aba("cronograma_dados")
    if (df_crono.empty or (len(df_crono) == 1 and str(df_crono.iloc[0, 0]).strip() in ["1", "id"])) and os.path.exists("cronograma.docx"):
        try:
            doc = docx.Document("cronograma.docx")
            if len(doc.tables) > 0:
                rows_list = []
                table = doc.tables[0]
                for row in table.rows[3:]:
                    txts = [cell.text.replace('\n', ' ').strip() for cell in row.cells]
                    if not txts or len(txts) < 18: continue
                    distrito = txts[0]
                    if not distrito or distrito.upper().startswith("ZONA") or distrito.upper().startswith("DISTRITOS"): continue
                    
                    def sep(val, q=2):
                        if not val or val == '-' or val == '0-': return ['0'] * q
                        p = [x.strip() for x in re.split(r'[-–—]', str(val)) if x.strip()]
                        while len(p) < q: p.append('0')
                        return p[:q]
                    
                    cras, creas = sep(txts[7], 2)
                    ubs, ama = sep(txts[13], 2)
                    ursi, upa = sep(txts[16], 2)
                    cdi, pai = sep(txts[17], 2)
                    ceu, cdc, ccint = sep(txts[18], 3)
                    col18 = txts[19] if len(txts) > 19 else ""
                    ilpi_2, cdia, nci_2 = sep(col18, 3)
                    col19 = txts[20] if len(txts) > 20 else ""

                    rows_list.append({
                        "distrito": distrito, "ano_criacao": txts[1], "no_mapa": txts[2], "pop_total": txts[3],
                        "pop_masc": txts[4], "pop_fem": txts[5], "subpref_sn": txts[6], "cras": cras, "creas": creas,
                        "caei": txts[8].replace('-',''), "nci": txts[9].replace('-',''), "ilpi": txts[10].replace('-',''),
                        "bpc": txts[11], "rank_vun": txts[12], "ubs": ubs, "ama": ama, "idrpg": txts[14], "emad": txts[15],
                        "ursi": ursi, "upa": upa, "cdi": cdi, "pai": pai, "ceu": ceu, "cdc": cdc, "ccint": ccint,
                        "ilpi_2setor": ilpi_2, "cdia": cdia, "nci_2setor": nci_2, "outros_projetos": col19
                    })
                if rows_list:
                    salvar_aba(pd.DataFrame(rows_list), "cronograma_dados")
                    time.sleep(1)
        except Exception:
            pass

    df_sub = ler_aba("subprefeituras_dados")
    if (df_sub.empty or (len(df_sub) == 1 and str(df_sub.iloc[0, 0]).strip() in ["1", "id"])) and os.path.exists("Tabela Geral de Registros 2024 RECUPERADO (1).xlsx"):
        try:
            df_t = pd.read_excel("Tabela Geral de Registros 2024 RECUPERADO (1).xlsx", sheet_name="TOTAIS").dropna(how="all")
            if 'Unnamed: 0' in df_t.columns: df_t = df_t.drop(columns=['Unnamed: 0'])
            salvar_aba(df_t, "subprefeituras_dados")
            time.sleep(1)
        except Exception:
            pass

    df_reg = ler_aba("registros_base")
    if (df_reg.empty or (len(df_reg) == 1 and str(df_reg.iloc[0, 0]).strip() in ["1", "id"])) and os.path.exists("Tabela Geral de Registros 2024 RECUPERADO (1).xlsx"):
        try:
            df_b = pd.read_excel("Tabela Geral de Registros 2024 RECUPERADO (1).xlsx", sheet_name="Base de Dados", header=1).dropna(how="all")
            salvar_aba(df_b, "registros_base")
            time.sleep(1)
        except Exception:
            pass

inicializar_planilha_se_vazia()

# --- LISTAS AUXILIARES E MAPA DE ORDENAÇÃO DE MESES ---
MESES = ["Todos", "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]
ANOS = ["Todos", "2026", "2025", "2024", "2023"]

MAPA_MESES_NUMERO = {
    "Janeiro": 1, "Fevereiro": 2, "Março": 3, "Abril": 4,
    "Maio": 5, "Junho": 6, "Julho": 7, "Agosto": 8,
    "Setembro": 9, "Outubro": 10, "Novembro": 11, "Dezembro": 12
}

SENHAS_VALIDAS = ["kico21688", "res1aaa", "res2aaa"]

if "modo_edicao" not in st.session_state:
    st.session_state["modo_edicao"] = False
if "mostrar_form_forum" not in st.session_state:
    st.session_state["mostrar_form_forum"] = False

# --- FUNÇÃO PARA CONVERTER DF PARA EXCEL SELECIONANDO COLUNAS ---
def df_para_excel(df, colunas_selecionadas=None):
    output = io.BytesIO()
    df_export = df[colunas_selecionadas].copy() if colunas_selecionadas else df.copy()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df_export.to_excel(writer, index=False, sheet_name='Relatorio')
    return output.getvalue()


def gerar_pdf_cadastros_foruns(df, titulo="Relatório de Cadastros de Fóruns do Idoso", resumo=None):
    """Gera PDF legível, com cada cadastro em uma ficha para evitar sobreposição de colunas."""
    output = io.BytesIO()
    doc = SimpleDocTemplate(
        output,
        pagesize=A4,
        rightMargin=32,
        leftMargin=32,
        topMargin=32,
        bottomMargin=32,
        title=titulo,
        author="Painel de Gestão - Defesa do Idoso SP",
    )
    styles = getSampleStyleSheet()
    titulo_style = ParagraphStyle(
        "TituloRelatorio",
        parent=styles["Title"],
        alignment=TA_CENTER,
        fontSize=18,
        leading=22,
        spaceAfter=8,
    )
    subtitulo_style = ParagraphStyle(
        "SubtituloRelatorio",
        parent=styles["BodyText"],
        fontSize=9,
        leading=12,
        textColor=colors.HexColor("#555555"),
        spaceAfter=12,
    )
    secao_style = ParagraphStyle(
        "SecaoRelatorio",
        parent=styles["Heading2"],
        fontSize=12,
        leading=15,
        textColor=colors.HexColor("#1f4e78"),
        spaceBefore=4,
        spaceAfter=6,
    )
    campo_style = ParagraphStyle("Campo", parent=styles["BodyText"], fontSize=8.5, leading=11)
    valor_style = ParagraphStyle("Valor", parent=styles["BodyText"], fontSize=8.5, leading=11)

    elementos = [
        Paragraph(titulo, titulo_style),
        Paragraph(f"Gerado em: {datetime.now().strftime('%d/%m/%Y às %H:%M')}", subtitulo_style),
    ]

    if resumo:
        tabela_resumo = Table(
            [["Indicador", "Quantidade"]] + [[str(k), str(v)] for k, v in resumo.items()],
            colWidths=[330, 100],
            repeatRows=1,
        )
        tabela_resumo.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2f5597")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("GRID", (0, 0), (-1, -1), .4, colors.grey),
            ("ALIGN", (1, 1), (1, -1), "CENTER"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.whitesmoke, colors.HexColor("#eef3f8")]),
            ("TOPPADDING", (0, 0), (-1, -1), 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ]))
        elementos += [tabela_resumo, Spacer(1, 14)]

    if df is None or df.empty:
        elementos.append(Paragraph("Nenhum cadastro encontrado para os filtros selecionados.", styles["BodyText"]))
    else:
        dfp = df.copy().fillna("")
        nomes = {
            "id_cadastro": "ID do cadastro", "data_cadastro": "Data do cadastro", "status": "Status",
            "distrito": "Distrito", "subprefeitura": "Subprefeitura", "nome_interessado": "Interessado",
            "cpf": "CPF", "email": "E-mail", "telefone": "Telefone", "nome_forum_proposto": "Fórum proposto",
            "nome_forum_existente": "Fórum existente", "endereco_forum": "Endereço do Fórum",
            "pessoas_interessadas": "Pessoas interessadas", "forma_contato": "Forma preferencial de contato",
            "horario_contato": "Melhor horário para contato", "observacoes": "Observações",
            "motivacao": "Motivação", "assuntos_prioritarios": "Assuntos prioritários",
            "local_reunioes": "Local para reuniões", "local_disponivel": "Local disponível",
        }
        ordem = [c for c in nomes if c in dfp.columns]
        extras = [c for c in dfp.columns if c not in ordem and c != "data_cadastro_dt"]
        ordem += extras

        for n, (_, row) in enumerate(dfp.iterrows(), 1):
            elementos.append(Paragraph(f"Cadastro #{n}", secao_style))
            linhas = []
            for col in ordem:
                valor = str(row.get(col, "")).strip()
                if not valor or valor.lower() == "nan":
                    continue
                # Escapa caracteres especiais para o Paragraph do ReportLab.
                valor = valor.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
                valor = valor.replace("\n", "<br/>")
                linhas.append([
                    Paragraph(f"<b>{nomes.get(col, col)}</b>", campo_style),
                    Paragraph(valor, valor_style),
                ])
            if linhas:
                tabela = Table(linhas, colWidths=[155, 330], repeatRows=0, hAlign="LEFT")
                tabela.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#eef3f8")),
                    ("GRID", (0, 0), (-1, -1), .35, colors.HexColor("#b7c4d1")),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 6),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                    ("TOPPADDING", (0, 0), (-1, -1), 5),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                ]))
                elementos.append(tabela)
            if n < len(dfp):
                elementos.append(Spacer(1, 12))
                elementos.append(Paragraph("—", ParagraphStyle("Separador", parent=styles["BodyText"], alignment=TA_CENTER, textColor=colors.HexColor("#aaaaaa"))))
                elementos.append(Spacer(1, 4))

    doc.build(elementos)
    return output.getvalue()


def gerar_docx_cadastros_foruns(df, titulo="Relatório de Cadastros de Fóruns do Idoso", resumo=None):
    """Gera relatório DOCX editável, organizado em fichas por cadastro."""
    documento = docx.Document()
    secao = documento.sections[0]
    secao.top_margin = docx.shared.Cm(1.5)
    secao.bottom_margin = docx.shared.Cm(1.5)
    secao.left_margin = docx.shared.Cm(1.8)
    secao.right_margin = docx.shared.Cm(1.8)

    titulo_doc = documento.add_paragraph()
    titulo_doc.alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER
    run = titulo_doc.add_run(titulo)
    run.bold = True
    run.font.size = docx.shared.Pt(18)

    p = documento.add_paragraph(f"Gerado em: {datetime.now().strftime('%d/%m/%Y às %H:%M')}")
    p.alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER

    if resumo:
        documento.add_heading("Resumo", level=2)
        tabela_resumo = documento.add_table(rows=1, cols=2)
        tabela_resumo.style = "Table Grid"
        tabela_resumo.rows[0].cells[0].text = "Indicador"
        tabela_resumo.rows[0].cells[1].text = "Quantidade"
        for k, v in resumo.items():
            cells = tabela_resumo.add_row().cells
            cells[0].text = str(k)
            cells[1].text = str(v)

    if df is None or df.empty:
        documento.add_paragraph("Nenhum cadastro encontrado para os filtros selecionados.")
    else:
        dfp = df.copy().fillna("")
        nomes = {
            "id_cadastro": "ID do cadastro", "data_cadastro": "Data do cadastro", "status": "Status",
            "distrito": "Distrito", "subprefeitura": "Subprefeitura", "nome_interessado": "Interessado",
            "cpf": "CPF", "email": "E-mail", "telefone": "Telefone", "nome_forum_proposto": "Fórum proposto",
            "nome_forum_existente": "Fórum existente", "endereco_forum": "Endereço do Fórum",
            "pessoas_interessadas": "Pessoas interessadas", "forma_contato": "Forma preferencial de contato",
            "horario_contato": "Melhor horário para contato", "observacoes": "Observações",
            "motivacao": "Motivação", "assuntos_prioritarios": "Assuntos prioritários",
            "local_reunioes": "Local para reuniões", "local_disponivel": "Local disponível",
        }
        ordem = [c for c in nomes if c in dfp.columns]
        ordem += [c for c in dfp.columns if c not in ordem and c != "data_cadastro_dt"]

        for n, (_, row) in enumerate(dfp.iterrows(), 1):
            documento.add_heading(f"Cadastro #{n}", level=2)
            tabela = documento.add_table(rows=0, cols=2)
            tabela.style = "Table Grid"
            for col in ordem:
                valor = str(row.get(col, "")).strip()
                if not valor or valor.lower() == "nan":
                    continue
                cells = tabela.add_row().cells
                cells[0].text = nomes.get(col, col)
                cells[1].text = valor
                for run in cells[0].paragraphs[0].runs:
                    run.bold = True
            if n < len(dfp):
                documento.add_paragraph()

    output = io.BytesIO()
    documento.save(output)
    return output.getvalue()

# --- BARRA LATERAL ---
with st.sidebar:
    st.markdown("### 🔒 Controle de Acesso")
    if not st.session_state["modo_edicao"]:
        st.info("👁️ **Modo Consulta (Leitura)**")
        senha_input = st.text_input("Digite a senha para editar:", type="password", key="input_senha")
        if st.button("🔓 Ativar Modo Edição"):
            if senha_input in SENHAS_VALIDAS:
                st.session_state["modo_edicao"] = True
                st.success("Modo Edição Ativado!")
                st.rerun()
            else:
                st.error("Senha incorreta!")
    else:
        st.success("✏️ **Modo Edição Ativo**")
        if st.button("🔒 Sair do Modo Edição"):
            st.session_state["modo_edicao"] = False
            st.rerun()

# --- CABEÇALHO / IDENTIDADE VISUAL ---
st.markdown("""
<style>
/* Tema claro, simples e confortável para pessoas idosas */
:root {
    --azul: #2f6f95;
    --azul-claro: #eaf4f9;
    --verde: #3f7d5a;
    --verde-claro: #edf7f0;
    --texto: #3f3a33;
    --texto-suave: #6b6257;
    --borda: #ded4c5;
    --fundo-card: #ffffff;
}

[data-testid="stMarkdownContainer"] p,
[data-testid="stMarkdownContainer"] li,
[data-testid="stWidgetLabel"] p,
[data-testid="stCaptionContainer"] {
    font-size: 1.04rem;
    line-height: 1.6;
    color: var(--texto);
}
[data-testid="stWidgetLabel"] p {
    font-weight: 650;
}
[data-testid="stSidebar"] {
    background: #efe6d8;
    border-right: 1px solid var(--borda);
}
[data-testid="stSidebar"] * {
    color: var(--texto);
}
button[kind="secondary"], button[kind="primary"] {
    min-height: 48px;
    font-size: 1.03rem !important;
    border-radius: 10px !important;
}
button[kind="primary"] {
    background: var(--azul) !important;
    border-color: var(--azul) !important;
}
button[data-baseweb="tab"] {
    font-size: 1.02rem !important;
    font-weight: 650 !important;
    padding: 13px 14px !important;
    color: #334e5f !important;
}
[data-testid="stMetricValue"] {
    font-size: 2.05rem !important;
    color: #234f6a;
}
[data-testid="stMetricLabel"] {
    font-size: 1rem !important;
}
.idoso-hero {
    border: 1px solid #bcd3df;
    border-left: 6px solid var(--azul);
    border-radius: 14px;
    padding: 22px 24px;
    background: #ffffff;
    margin: 12px 0 22px 0;
}
.idoso-hero h2 {
    margin: 0 0 8px 0;
    font-size: 1.65rem;
    color: #244f68;
}
.idoso-hero p {
    margin: 0;
    font-size: 1.08rem;
    color: var(--texto);
}
.st-key-forum_cta_box {
    background: #ffffff !important;
    border: 1px solid #d59b00 !important;
    border-left: 6px solid #d59b00 !important;
    border-radius: 14px !important;
    padding: 18px 22px !important;
    margin: 8px 0 22px 0 !important;
}
.st-key-forum_cta_box h2 {
    margin: 0 0 8px 0 !important;
    font-size: 1.55rem !important;
    color: #244f68 !important;
}
.st-key-forum_cta_box p {
    margin: 0 !important;
    font-size: 1.06rem !important;
    color: var(--texto) !important;
}
.st-key-forum_cta_box div[data-testid="stButton"] button {
    min-height: 58px !important;
    background: #f7c4c4 !important;
    color: #111111 !important;
    border: 1px solid #d98f8f !important;
    border-radius: 10px !important;
    font-size: 1.02rem !important;
    font-weight: 800 !important;
    line-height: 1.2 !important;
}
.st-key-forum_cta_box div[data-testid="stButton"] button:hover {
    background: #f2b0b0 !important;
    border-color: #c87878 !important;
    color: #111111 !important;
}
.idoso-card {
    border: 1px solid var(--borda);
    border-radius: 14px;
    padding: 18px;
    min-height: 130px;
    background: var(--fundo-card);
}
.idoso-card h4 {
    margin: 0 0 8px 0;
    font-size: 1.12rem;
    color: #315f78;
}
.idoso-card p {
    margin: 0;
    font-size: 1rem;
    color: var(--texto-suave);
}
[data-testid="stExpander"] {
    border: 1px solid var(--borda);
    border-radius: 12px;
    background: #fffdf9;
}
[data-testid="stDataFrame"] {
    border: 1px solid var(--borda);
    border-radius: 10px;
}
</style>
""", unsafe_allow_html=True)

if os.path.exists("logo.png"):
    st.image("logo.png", width="stretch")

st.title("Painel de Gestão do Idoso — CMI São Paulo")
st.caption("Informação, acompanhamento e participação social em um só lugar.")
st.markdown("---")

@st.dialog("📝 Cadastro de Interesse — Fórum do Idoso", width="large")
def modal_cadastro_forum():
    st.info("Preencha os dados abaixo. As informações serão utilizadas para contato e acompanhamento da proposta do Fórum do Idoso.")

    with st.form("form_cadastro_forum", clear_on_submit=False):
        st.markdown("#### 1. Localização")
        col1, col2 = st.columns(2)
        with col1:
            distrito = st.selectbox("Bairro / Distrito *", DISTRITOS_SP, key="forum_distrito")
        subp_sugerida = MAPA_DISTRITO_SUBPREFEITURA.get(distrito, SUBPREFEITURAS_SP[0])
        with col2:
            subprefeitura = st.selectbox("Subprefeitura responsável *", SUBPREFEITURAS_SP, index=SUBPREFEITURAS_SP.index(subp_sugerida), key="forum_subprefeitura")

        col1, col2, col3 = st.columns([2, 1, 1])
        with col1:
            cep = st.text_input("CEP do endereço do Fórum", max_chars=9, key="forum_cep")
        with col2:
            numero_endereco = st.text_input("Número", key="forum_numero")
        with col3:
            complemento = st.text_input("Complemento", key="forum_complemento")
        endereco = st.text_input("Endereço de correspondência / referência do Fórum", key="forum_endereco")
        ponto_referencia = st.text_input("Ponto de referência", key="forum_ponto")

        st.markdown("#### 2. Situação atual do Fórum")
        forum_status = st.radio(
            "Você sabe informar se seu bairro/distrito já dispõe de algum Fórum do Idoso cadastrado? *",
            ["Sim", "Não", "Não sei informar"],
            horizontal=True,
            key="forum_status"
        )
        col1, col2 = st.columns(2)
        with col1:
            nome_forum_existente = st.text_input("Se sim, informe o nome do Fórum", key="forum_existente_nome")
        with col2:
            contato_forum_existente = st.text_input("Se souber, informe contato/site do Fórum existente", key="forum_existente_contato")

        st.markdown("#### 3. Pessoa interessada")
        col1, col2 = st.columns(2)
        with col1:
            nome_interessado = st.text_input("Nome completo *", key="forum_nome")
        with col2:
            cpf = st.text_input("CPF *", max_chars=14, key="forum_cpf")
        col1, col2 = st.columns(2)
        with col1:
            email = st.text_input("E-mail para contato *", key="forum_email")
        with col2:
            telefone = st.text_input("Telefone / WhatsApp *", key="forum_telefone")

        col1, col2 = st.columns(2)
        with col1:
            tipo_participacao = st.selectbox(
                "Como você pretende participar?",
                ["Organizador(a) / articulador(a)", "Integrante", "Voluntário(a)", "Apoio", "Ainda não sei", "Outro"],
                key="forum_tipo_participacao"
            )
        with col2:
            pessoas_interessadas = st.number_input("Quantas pessoas já demonstraram interesse?", min_value=0, max_value=10000, value=0, step=1, key="forum_qtd")

        st.markdown("#### 4. Proposta")
        nome_forum_proposto = st.text_input("Nome pretendido para o Fórum, se já houver uma ideia", key="forum_nome_proposto")
        tem_local_reuniao = st.radio("Já existe um local disponível para reuniões?", ["Sim", "Não", "Em negociação"], horizontal=True, key="forum_local")
        local_reuniao = st.text_input("Se houver, qual é o local disponível ou pretendido?", key="forum_local_nome")
        assuntos_prioritarios = st.text_area("Quais assuntos ou necessidades dos idosos do bairro você considera prioritários?", key="forum_assuntos")
        motivacao = st.text_area("Por que você gostaria de participar ou ajudar a criar esse Fórum?", key="forum_motivacao")
        observacoes = st.text_area("Outras informações que considera importantes", key="forum_observacoes")

        st.markdown("#### 5. Contato e autorização")
        melhor_horario = st.selectbox("Melhor horário para contato", ["Qualquer horário", "Manhã", "Tarde", "Noite"], key="forum_horario")
        forma_contato = st.selectbox("Forma preferencial de contato", ["WhatsApp", "Telefone", "E-mail"], key="forum_forma_contato")
        consentimento = st.checkbox("Autorizo o uso dos dados fornecidos para contato e acompanhamento desta proposta de Fórum do Idoso. *", key="forum_consentimento")

        st.markdown("---")
        col_enviar, col_cancelar = st.columns(2)
        with col_enviar:
            enviar = st.form_submit_button("✅ ENVIAR CADASTRO", type="primary", use_container_width=True)
        with col_cancelar:
            cancelar = st.form_submit_button("↩️ FECHAR", use_container_width=True)

        if cancelar:
            st.rerun()

        if enviar:
            cpf_numeros = re.sub(r"\D", "", cpf)
            email_ok = bool(re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", email.strip()))
            if not nome_interessado.strip() or len(cpf_numeros) != 11 or not email_ok or not telefone.strip() or not consentimento:
                st.error("Confira os campos obrigatórios: nome, CPF válido, e-mail válido, telefone e autorização de uso dos dados.")
            else:
                agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
                dados_cadastro = {
                    "id_cadastro": datetime.now().strftime("FORUM-%Y%m%d%H%M%S%f"),
                    "data_cadastro": agora,
                    "status": "Novo",
                    "distrito": distrito,
                    "subprefeitura": subprefeitura,
                    "cep": cep.strip(),
                    "endereco_forum": endereco.strip(),
                    "numero": numero_endereco.strip(),
                    "complemento": complemento.strip(),
                    "ponto_referencia": ponto_referencia.strip(),
                    "forum_ja_cadastrado": forum_status,
                    "nome_forum_existente": nome_forum_existente.strip(),
                    "contato_forum_existente": contato_forum_existente.strip(),
                    "nome_interessado": nome_interessado.strip(),
                    "cpf": formatar_cpf(cpf_numeros),
                    "email": email.strip(),
                    "telefone": formatar_telefone(telefone),
                    "tipo_participacao": tipo_participacao,
                    "pessoas_interessadas": int(pessoas_interessadas),
                    "nome_forum_proposto": nome_forum_proposto.strip(),
                    "local_reuniao": tem_local_reuniao,
                    "local_reuniao_detalhe": local_reuniao.strip(),
                    "assuntos_prioritarios": assuntos_prioritarios.strip(),
                    "motivacao": motivacao.strip(),
                    "observacoes": observacoes.strip(),
                    "melhor_horario": melhor_horario,
                    "forma_contato": forma_contato,
                    "consentimento": "Sim"
                }
                ok, mensagem = registrar_cadastro_forum(dados_cadastro)
                if ok:
                    st.success(mensagem)
                    time.sleep(1)
                    st.rerun()
                else:
                    st.error(mensagem)

# --- CENTRAL DE CADASTROS DE FÓRUNS (SOMENTE NO MODO EDIÇÃO) ---
if st.session_state["modo_edicao"]:
    st.markdown("## 🧓 Central de Cadastros — Fóruns do Idoso")
    df_foruns_admin = ler_aba("cadastro_foruns")
    if df_foruns_admin.empty:
        st.info("Ainda não há cadastros de interesse em Fóruns do Idoso.")
    else:
        if "data_cadastro" in df_foruns_admin.columns:
            df_foruns_admin["data_cadastro_dt"] = pd.to_datetime(df_foruns_admin["data_cadastro"], dayfirst=True, errors="coerce")
        else:
            df_foruns_admin["data_cadastro_dt"] = pd.NaT
        total_cad=len(df_foruns_admin)
        hoje_cad=int((df_foruns_admin["data_cadastro_dt"].dt.date == datetime.now().date()).sum())
        distritos_cad=int(df_foruns_admin.get("distrito",pd.Series(dtype=str)).replace("",pd.NA).dropna().nunique())
        status_series=df_foruns_admin.get("status",pd.Series(["Novo"]*len(df_foruns_admin),index=df_foruns_admin.index)).fillna("Novo").replace("", "Novo")
        novos_cad=int((status_series.astype(str).str.lower()=="novo").sum())
        m1,m2,m3,m4=st.columns(4)
        m1.metric("📋 Total de cadastros",total_cad)
        m2.metric("🆕 Novos",novos_cad)
        m3.metric("📅 Cadastrados hoje",hoje_cad)
        m4.metric("📍 Distritos envolvidos",distritos_cad)
        with st.expander("🔎 Filtrar e acompanhar cadastros",expanded=True):
            c1,c2,c3=st.columns(3)
            distritos_opts=sorted([str(x) for x in df_foruns_admin.get("distrito",pd.Series(dtype=str)).dropna().unique() if str(x).strip()])
            status_opts=sorted([str(x) for x in status_series.unique() if str(x).strip()])
            with c1: filtro_distrito=st.selectbox("Distrito",["Todos"]+distritos_opts,key="filtro_forum_distrito")
            with c2: filtro_status=st.selectbox("Status",["Todos"]+status_opts,key="filtro_forum_status")
            with c3: busca_forum=st.text_input("🔍 Buscar nome, e-mail, telefone ou Fórum",key="busca_forum")
            df_filtrado=df_foruns_admin.copy()
            if filtro_distrito!="Todos" and "distrito" in df_filtrado.columns: df_filtrado=df_filtrado[df_filtrado["distrito"].astype(str)==filtro_distrito]
            if filtro_status!="Todos" and "status" in df_filtrado.columns: df_filtrado=df_filtrado[df_filtrado["status"].fillna("Novo").replace("","Novo").astype(str)==filtro_status]
            if busca_forum.strip():
                termo=busca_forum.strip().lower(); mask=pd.Series(False,index=df_filtrado.index)
                for col in ["nome","email","telefone","nome_forum","distrito","subprefeitura"]:
                    if col in df_filtrado.columns: mask=mask|df_filtrado[col].astype(str).str.lower().str.contains(termo,na=False)
                df_filtrado=df_filtrado[mask]
            st.caption(f"Exibindo **{len(df_filtrado)}** cadastro(s) de **{len(df_foruns_admin)}**.")
            cols_admin=[c for c in df_filtrado.columns if c!="data_cadastro_dt"]
            with st.expander("📋 Ver todos os dados dos cadastros", expanded=False):
                st.dataframe(df_filtrado[cols_admin], width="stretch", hide_index=True)

            st.markdown("#### ✏️ Acompanhamento dos cadastros")
            if "id_cadastro" in df_filtrado.columns:
                cols_gestao = [c for c in ["id_cadastro", "data_cadastro", "distrito", "nome_interessado", "status", "observacoes"] if c in df_filtrado.columns]
                df_gestao = df_filtrado[cols_gestao].copy()
                if "status" in df_gestao.columns:
                    status_opcoes = ["Novo", "Em análise", "Em contato", "Fórum em formação", "Fórum cadastrado", "Arquivado"]
                    df_gestao["status"] = df_gestao["status"].fillna("Novo").replace("", "Novo")
                    df_gestao_edit = st.data_editor(
                        df_gestao, hide_index=True, width="stretch",
                        column_config={
                            "id_cadastro": st.column_config.TextColumn("ID", disabled=True),
                            "data_cadastro": st.column_config.TextColumn("Data", disabled=True),
                            "distrito": st.column_config.TextColumn("Distrito", disabled=True),
                            "nome_interessado": st.column_config.TextColumn("Interessado", disabled=True),
                            "status": st.column_config.SelectboxColumn("Status", options=status_opcoes, required=True),
                            "observacoes": st.column_config.TextColumn("Observações"),
                        },
                        key="editor_status_foruns"
                    )
                    if st.button("💾 Salvar acompanhamento dos cadastros", key="salvar_status_foruns"):
                        df_base = ler_aba("cadastro_foruns")
                        if not df_base.empty and "id_cadastro" in df_base.columns:
                            atualizacoes = df_gestao_edit.set_index("id_cadastro")
                            for idx_base, row_base in df_base.iterrows():
                                id_base = str(row_base.get("id_cadastro", ""))
                                if id_base in atualizacoes.index:
                                    if "status" in atualizacoes.columns:
                                        df_base.at[idx_base, "status"] = atualizacoes.loc[id_base, "status"]
                                    if "observacoes" in atualizacoes.columns:
                                        df_base.at[idx_base, "observacoes"] = atualizacoes.loc[id_base, "observacoes"]
                            if salvar_aba(df_base, "cadastro_foruns"):
                                st.success("Acompanhamento atualizado com sucesso!")
                                st.rerun()

                # Exclusão protegida: exige seleção, confirmação explícita e senha de edição já validada.
                st.markdown("#### 🗑️ Excluir cadastro")
                if "id_cadastro" in df_filtrado.columns and not df_filtrado.empty:
                    opcoes_exclusao = []
                    mapa_exclusao = {}
                    for _, r in df_filtrado.iterrows():
                        rid = str(r.get("id_cadastro", "")).strip()
                        if not rid:
                            continue
                        nome_r = str(r.get("nome_interessado", "")).strip() or "Sem nome"
                        dist_r = str(r.get("distrito", "")).strip() or "Sem distrito"
                        rotulo = f"{nome_r} — {dist_r} — {rid}"
                        opcoes_exclusao.append(rotulo)
                        mapa_exclusao[rotulo] = rid

                    if opcoes_exclusao:
                        cadastro_excluir = st.selectbox(
                            "Selecione o cadastro que deseja excluir",
                            ["Nenhum"] + opcoes_exclusao,
                            key="cadastro_forum_excluir"
                        )
                        confirmar_exclusao = st.checkbox(
                            "Confirmo que desejo excluir definitivamente este cadastro do Google Sheets.",
                            key="confirmar_exclusao_forum"
                        )
                        if st.button("🗑️ Excluir cadastro selecionado", type="secondary", key="excluir_cadastro_forum"):
                            if cadastro_excluir == "Nenhum":
                                st.warning("Selecione um cadastro para excluir.")
                            elif not confirmar_exclusao:
                                st.warning("Marque a confirmação antes de excluir.")
                            else:
                                id_excluir = mapa_exclusao[cadastro_excluir]
                                df_base = ler_aba("cadastro_foruns")
                                if not df_base.empty and "id_cadastro" in df_base.columns:
                                    antes = len(df_base)
                                    df_base = df_base[df_base["id_cadastro"].astype(str).str.strip() != id_excluir].copy()
                                    if len(df_base) == antes:
                                        st.error("O cadastro selecionado não foi encontrado na base atual.")
                                    elif salvar_aba(df_base, "cadastro_foruns"):
                                        st.success("Cadastro excluído com sucesso.")
                                        st.rerun()

            st.markdown("#### 📄 Relatórios")
            status_filtrado=df_filtrado.get("status",pd.Series(index=df_filtrado.index,dtype=str)).fillna("Novo").replace("","Novo")
            resumo={"Total de cadastros":len(df_filtrado),"Novos":int((status_filtrado.astype(str).str.lower()=="novo").sum()),"Distritos envolvidos":int(df_filtrado.get("distrito",pd.Series(index=df_filtrado.index,dtype=str)).replace("",pd.NA).dropna().nunique())}
            r1,r2,r3=st.columns(3)
            with r1:
                st.download_button("📊 Baixar relatório em Excel",data=df_para_excel(df_filtrado[cols_admin]),file_name="Relatorio_Cadastros_Foruns.xlsx",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",key="download_relatorio_foruns_excel")
            with r2:
                st.download_button("🖨️ Gerar relatório PDF para imprimir",data=gerar_pdf_cadastros_foruns(df_filtrado[cols_admin],resumo=resumo),file_name="Relatorio_Cadastros_Foruns.pdf",mime="application/pdf",key="download_relatorio_foruns_pdf")
            with r3:
                st.download_button("📝 Baixar relatório em Word",data=gerar_docx_cadastros_foruns(df_filtrado[cols_admin],resumo=resumo),file_name="Relatorio_Cadastros_Foruns.docx",mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",key="download_relatorio_foruns_docx")
        st.markdown("---")

# --- ABAS DA APLICAÇÃO ---
aba_inicio, aba_crono, aba_subpref, aba_conselheiros, aba_anotacoes, aba_registros, aba_mapa, aba_noticias, aba_sobre = st.tabs([
    "🏠 Início",
    "📋 Cronograma",
    "🏛️ Subprefeituras",
    "👥 Conselheiros",
    "📝 Anotações",
    "📌 Registros",
    "🗺️ Fotos e Mapas",
    "📰 Notícias",
    "ℹ️ Sobre"
])

# --- ABA INICIAL: LEITURA SIMPLIFICADA ---
with aba_inicio:
    st.markdown("""
    <div class="idoso-hero">
        <h2>🧓 Bem-vindo ao Painel do Idoso</h2>
        <p>Use as opções acima para consultar informações, documentos e registros. Os textos e controles foram organizados para facilitar a leitura e o uso.</p>
    </div>
    """, unsafe_allow_html=True)

    st.markdown("### Participe da criação de Fóruns do Idoso")
    with st.container(border=True, key="forum_cta_box"):
        col_texto, col_acao = st.columns([2.6, 1.0], vertical_alignment="center")
        with col_texto:
            st.markdown("<h2>🤝 Seu bairro precisa de um Fórum do Idoso?</h2>", unsafe_allow_html=True)
            st.markdown("<p>Conte para nós. O cadastro é simples e ajuda a identificar pessoas interessadas em organizar a participação social no bairro.</p>", unsafe_allow_html=True)
        with col_acao:
            if st.button("📣 CADASTRAR INTERESSE", use_container_width=True, key="btn_abrir_forum_inicio"):
                modal_cadastro_forum()

    st.markdown("### 🧭 O que você encontra aqui")
    c1, c2, c3 = st.columns(3)
    with c1:
        st.markdown('<div class="idoso-card"><h4>📋 Cronograma</h4><p>Consulte informações organizadas por distrito e acompanhe os dados disponíveis.</p></div>', unsafe_allow_html=True)
    with c2:
        st.markdown('<div class="idoso-card"><h4>👥 Pessoas e serviços</h4><p>Veja conselheiros, subprefeituras, registros e informações de apoio.</p></div>', unsafe_allow_html=True)
    with c3:
        st.markdown('<div class="idoso-card"><h4>📰 Documentos</h4><p>Acesse fotos, mapas, boletins, notícias e publicações.</p></div>', unsafe_allow_html=True)

    st.markdown("### 💡 Como usar")
    st.info("Escolha uma das abas no topo. Para administrar dados, inserir documentos ou acompanhar os cadastros de Fóruns, o responsável deve ativar o **Modo Edição** no menu lateral.")

# --- ABA 1: CRONOGRAMA ---
with aba_crono:
    st.markdown("### Cronograma por Distrito")
    df_crono = ler_aba("cronograma_dados")
    if not df_crono.empty:
        distritos = ["Todos os Distritos"] + sorted(list(df_crono["distrito"].astype(str).unique()))
        distrito_sel = st.selectbox("🔍 Selecione o Distrito para Filtrar:", distritos)
        df_exibir = df_crono[df_crono["distrito"] == distrito_sel] if distrito_sel != "Todos os Distritos" else df_crono.copy()
            
        if st.session_state["modo_edicao"]:
            with st.expander("➕ Adicionar Nova Coluna no Cronograma", expanded=False):
                nova_col_crono = st.text_input("Nome da Nova Coluna (Cronograma):", key="in_col_crono")
                if st.button("➕ Criar Coluna", key="btn_add_crono") and nova_col_crono:
                    if nova_col_crono not in df_crono.columns:
                        df_crono[nova_col_crono] = ""
                        if salvar_aba(df_crono, "cronograma_dados"):
                            st.success(f"Coluna '{nova_col_crono}' criada com sucesso!")
                            st.rerun()
                    else:
                        st.warning("Essa coluna já existe na tabela.")

            df_editado = st.data_editor(df_exibir, num_rows="dynamic", key="editor_crono", width="stretch")
            if st.button("💾 Salvar Alterações (Cronograma)"):
                if distrito_sel == "Todos os Distritos":
                    df_crono = df_editado
                else:
                    df_crono.update(df_editado)
                if salvar_aba(df_crono, "cronograma_dados"):
                    st.success("Dados salvos com sucesso!")
                    st.rerun()
        else:
            st.dataframe(df_exibir, width="stretch")
        
        # --- EXPORTAÇÃO PERSONALIZADA PARA EXCEL ---
        st.markdown("---")
        with st.expander("📥 Exportar Cronograma para Excel (Personalizado)"):
            cols_crono = st.multiselect(
                "Selecione as colunas para incluir no relatório Excel:",
                options=list(df_exibir.columns),
                default=list(df_exibir.columns),
                key="ms_cols_crono"
            )
            if cols_crono:
                st.download_button(
                    "📥 Baixar Cronograma em Excel",
                    data=df_para_excel(df_exibir, cols_crono),
                    file_name="Cronograma_Distritos.xlsx"
                )

# --- ABA 2: SUBPREFEITURAS ---
with aba_subpref:
    st.markdown("### Totais por Subprefeitura")
    df_sub = ler_aba("subprefeituras_dados")
    if not df_sub.empty:
        if st.session_state["modo_edicao"]:
            with st.expander("➕ Adicionar Nova Coluna em Subprefeituras", expanded=False):
                nova_col_sub = st.text_input("Nome da Nova Coluna (Subprefeituras):", key="in_col_sub")
                if st.button("➕ Criar Coluna", key="btn_add_sub") and nova_col_sub:
                    if nova_col_sub not in df_sub.columns:
                        df_sub[nova_col_sub] = ""
                        if salvar_aba(df_sub, "subprefeituras_dados"):
                            st.success(f"Coluna '{nova_col_sub}' criada com sucesso!")
                            st.rerun()
                    else:
                        st.warning("Essa coluna já existe na tabela.")

            df_edit = st.data_editor(df_sub, num_rows="dynamic", key="editor_sub", width="stretch")
            if st.button("💾 Salvar Alterações (Subprefeituras)"):
                if salvar_aba(df_edit, "subprefeituras_dados"):
                    st.success("Subprefeituras atualizadas!")
                    st.rerun()
        else:
            st.dataframe(df_sub, width="stretch")
        
        # --- EXPORTAÇÃO PERSONALIZADA PARA EXCEL ---
        st.markdown("---")
        with st.expander("📥 Exportar Subprefeituras para Excel (Personalizado)"):
            cols_sub = st.multiselect(
                "Selecione as colunas para incluir no relatório Excel:",
                options=list(df_sub.columns),
                default=list(df_sub.columns),
                key="ms_cols_sub"
            )
            if cols_sub:
                st.download_button(
                    "📥 Baixar Subprefeituras em Excel",
                    data=df_para_excel(df_sub, cols_sub),
                    file_name="Subprefeituras.xlsx"
                )

# --- MODAL PARA DETALHES DO CONSELHEIRO ---
@st.dialog("👤 Ficha Cadastral do Conselheiro", width="medium")
def modal_detalhes_conselheiro(row):
    st.subheader(str(row.get("nome", "Conselheiro")))
    col_m1, col_m2 = st.columns([1, 2])
    with col_m1:
        if str(row.get("foto", "")).strip():
            st.image(str(row["foto"]), width=150)
        else:
            st.markdown("👤 *Sem foto cadastrada*")
    with col_m2:
        st.markdown(f"**Cargo / Função:** {row.get('cargo', '-')}")
        st.markdown(f"**Região / Subprefeitura:** {row.get('regiao', '-')}")
        st.markdown(f"**Telefone:** {row.get('telefone', '-')}")
        st.markdown(f"**E-mail:** {row.get('email', '-')}")
    st.markdown("---")
    if str(row.get("observacoes", "")).strip():
        st.markdown(f"**Observações:**\n{row.get('observacoes')}")

# --- ABA 3: CONSELHEIROS MUNICIPAIS ---
with aba_conselheiros:
    st.markdown("### 👥 Conselheiros Municipais")
    df_cons = ler_aba("conselheiros")
    
    if st.session_state["modo_edicao"]:
        with st.expander("➕ Cadastrar Novo Conselheiro", expanded=False):
            with st.form("form_novo_conselheiro", clear_on_submit=True):
                col_c1, col_c2 = st.columns(2)
                with col_c1:
                    nome_c = st.text_input("Nome Completo:*")
                    cargo_c = st.text_input("Cargo / Função:")
                    telefone_c = st.text_input("Telefone:")
                with col_c2:
                    email_c = st.text_input("E-mail:")
                    regiao_c = st.text_input("Região / Subprefeitura:")
                    foto_c = st.file_uploader("Foto do Conselheiro (JPG/PNG):", type=["jpg", "png", "jpeg"])
                obs_c = st.text_area("Observações:")
                
                btn_cadastrar_cons = st.form_submit_button("💾 Cadastrar Conselheiro")
                
                if btn_cadastrar_cons and nome_c:
                    url_foto = ""
                    if foto_c:
                        url_foto = upload_imagem_imgbb(foto_c.read())
                    
                    novo_id = len(df_cons) + 1
                    novo_cons = pd.DataFrame([{
                        "id": str(novo_id),
                        "nome": nome_c,
                        "cargo": cargo_c,
                        "telefone": telefone_c,
                        "email": email_c,
                        "regiao": regiao_c,
                        "foto": url_foto if url_foto else "",
                        "observacoes": obs_c
                    }])
                    df_cons = pd.concat([df_cons, novo_cons], ignore_index=True)
                    if salvar_aba(df_cons, "conselheiros"):
                        st.success("Conselheiro cadastrado com sucesso!")
                        st.rerun()

        st.markdown("#### Lista de Conselheiros (Edição e Exclusão rápida)")
        if not df_cons.empty:
            for orig_idx_c, c_row in df_cons.iterrows():
                col_i1, col_i2, col_i3 = st.columns([3, 2, 1])
                with col_i1:
                    st.write(f"**{c_row.get('nome', '')}** ({c_row.get('cargo', '')})")
                with col_i2:
                    st.caption(f"📍 {c_row.get('regiao', '-')}")
                with col_i3:
                    if st.button("🗑️ Apagar", key=f"btn_del_cons_{orig_idx_c}"):
                        df_cons = df_cons.drop(index=orig_idx_c)
                        if salvar_aba(df_cons, "conselheiros"):
                            st.success("Conselheiro removido!")
                            st.rerun()
            st.markdown("---")
            
        st.markdown("#### Tabela Geral de Conselheiros")
        df_edit_c = st.data_editor(df_cons, num_rows="dynamic", key="editor_cons", width="stretch")
        if st.button("💾 Salvar Alterações Tabela (Conselheiros)"):
            if salvar_aba(df_edit_c, "conselheiros"):
                st.success("Conselheiros atualizados!")
                st.rerun()
    else:
        if not df_cons.empty:
            cols_grid_c = st.columns(3)
            for idx_c, (_, c_row) in enumerate(df_cons.iterrows()):
                with cols_grid_c[idx_c % 3]:
                    st.markdown(f"### {c_row.get('nome', '')}")
                    st.markdown(f"📍 **Região:** {c_row.get('regiao', '-')}")
                    
                    if str(c_row.get("foto", "")).strip():
                        st.image(str(c_row["foto"]), width=100)
                    else:
                        st.caption("👤 *Sem foto*")
                        
                    if st.button("👤 Ver Ficha / Detalhes", key=f"btn_ficha_{idx_c}"):
                        modal_detalhes_conselheiro(c_row)
                    st.markdown("---")
        else:
            st.info("Nenhum conselheiro cadastrado.")

# --- ABA 4: ANOTAÇÕES IMPORTANTES ---
with aba_anotacoes:
    st.markdown("### Anotações Importantes")
    df_anot = ler_aba("anotacoes")
    if st.session_state["modo_edicao"]:
        df_edit_a = st.data_editor(df_anot, num_rows="dynamic", key="editor_anot", width="stretch")
        if st.button("💾 Salvar Anotações"):
            if salvar_aba(df_edit_a, "anotacoes"):
                st.success("Anotações salvas com sucesso!")
                st.rerun()
    else:
        st.dataframe(df_anot, width="stretch")

# --- ABA 5: REGISTROS / CASAS DE REPOUSO ---
with aba_registros:
    st.markdown("### Registros Gerais e Casas de Repouso")
    df_reg = ler_aba("registros_base")
    if not df_reg.empty:
        if st.session_state["modo_edicao"]:
            with st.expander("➕ Adicionar Nova Coluna na Base de Registros", expanded=False):
                nova_col_reg = st.text_input("Nome da Nova Coluna (Registros):", key="in_col_reg")
                if st.button("➕ Criar Coluna", key="btn_add_reg") and nova_col_reg:
                    if nova_col_reg not in df_reg.columns:
                        df_reg[nova_col_reg] = ""
                        if salvar_aba(df_reg, "registros_base"):
                            st.success(f"Coluna '{nova_col_reg}' criada com sucesso!")
                            st.rerun()
                    else:
                        st.warning("Essa coluna já existe na tabela.")

            df_edit_r = st.data_editor(df_reg, num_rows="dynamic", key="editor_reg", width="stretch")
            if st.button("💾 Salvar Registros"):
                if salvar_aba(df_edit_r, "registros_base"):
                    st.success("Base de registros salva!")
                    st.rerun()
        else:
            st.dataframe(df_reg, width="stretch")

        # --- EXPORTAÇÃO PERSONALIZADA PARA EXCEL (NOVA FUNCIONALIDADE) ---
        st.markdown("---")
        with st.expander("📥 Exportar Base de Registros para Excel (Personalizado)"):
            cols_reg = st.multiselect(
                "Selecione as colunas para incluir no relatório Excel:",
                options=list(df_reg.columns),
                default=list(df_reg.columns),
                key="ms_cols_reg"
            )
            if cols_reg:
                st.download_button(
                    "📥 Baixar Base de Registros em Excel",
                    data=df_para_excel(df_reg, cols_reg),
                    file_name="Registros_Casas_Repouso.xlsx"
                )

# --- MODAL PARA ZOOM DE IMAGEM DA GALERIA ---
@st.dialog("🔍 Visualização Ampliada da Imagem")
def modal_zoom_imagem(titulo, url_img, mes, ano):
    st.subheader(titulo)
    st.caption(f"📅 Referência: {mes}/{ano}")
    st.image(url_img, use_column_width=True)

# --- ABA 6: FOTOS, MAPAS E LEGENDAS ---
with aba_mapa:
    st.markdown("### 🗺️ Galeria de Fotos, Mapas e Legendas")
    df_fotos = ler_aba("fotos_mapas")
    
    if st.session_state["modo_edicao"]:
        with st.expander("➕ Enviar Nova Foto ou Mapa", expanded=True):
            with st.form("form_upload_foto", clear_on_submit=True):
                tit_f = st.text_input("Título / Descrição da Imagem:*")
                col_f1, col_f2 = st.columns(2)
                with col_f1:
                    mes_f = st.selectbox("Mês de Referência:", MESES[1:])
                with col_f2:
                    ano_f = st.selectbox("Ano de Referência:", ANOS[1:])
                file_f = st.file_uploader("Selecione a Imagem (JPG, PNG):", type=["jpg", "png", "jpeg"])
                
                btn_env_f = st.form_submit_button("🚀 Salvar Foto na Galeria")
                
                if btn_env_f and tit_f and file_f:
                    bytes_f = file_f.read()
                    url_img = upload_imagem_imgbb(bytes_f)
                    
                    if url_img:
                        nova_f = pd.DataFrame([{
                            "titulo": tit_f,
                            "mes": mes_f,
                            "ano": ano_f,
                            "link_imagem": url_img,
                            "created_at": pd.Timestamp.now().strftime("%Y-%m-%d %H:%M:%S")
                        }])
                        df_fotos = pd.concat([df_fotos, nova_f], ignore_index=True)
                        if salvar_aba(df_fotos, "fotos_mapas"):
                            st.success("Foto/Mapa cadastrado com sucesso!")
                            st.rerun()

    col_m1, col_m2 = st.columns(2)
    with col_m1:
        filtro_mes = st.selectbox("Filtrar por Mês:", MESES, key="f_mes_foto")
    with col_m2:
        filtro_ano = st.selectbox("Filtrar por Ano:", ANOS, key="f_ano_foto")
        
    df_exibir_f = df_fotos.copy()
    if not df_exibir_f.empty:
        if filtro_mes != "Todos" and "mes" in df_exibir_f.columns:
            df_exibir_f = df_exibir_f[df_exibir_f["mes"] == filtro_mes]
        if filtro_ano != "Todos" and "ano" in df_exibir_f.columns:
            df_exibir_f = df_exibir_f[df_exibir_f["ano"] == filtro_ano]
            
        # Ordenação Cronológica (Ano Decrescente e Mês Decrescente)
        df_exibir_f["mes_num"] = df_exibir_f["mes"].map(MAPA_MESES_NUMERO).fillna(0)
        df_exibir_f["ano_num"] = pd.to_numeric(df_exibir_f["ano"], errors='coerce').fillna(0)
        df_exibir_f = df_exibir_f.sort_values(by=["ano_num", "mes_num"], ascending=[False, False])
            
        cols_grid = st.columns(4)
        for i, (original_idx, row_f) in enumerate(df_exibir_f.iterrows()):
            with cols_grid[i % 4]:
                st.markdown(f"**{row_f.get('titulo', '')}**")
                if str(row_f.get("link_imagem", "")).strip():
                    st.image(str(row_f["link_imagem"]), width=220)
                st.caption(f"📅 Referência: {row_f.get('mes', '')}/{row_f.get('ano', '')}")
                
                c_b1, c_b2 = st.columns(2)
                with c_b1:
                    if st.button("🔍 Expandir", key=f"btn_zoom_{i}"):
                        modal_zoom_imagem(row_f.get('titulo', ''), row_f['link_imagem'], row_f.get('mes', ''), row_f.get('ano', ''))
                with c_b2:
                    if st.session_state["modo_edicao"]:
                        if st.button("🗑️ Apagar", key=f"btn_del_foto_{i}"):
                            df_fotos = df_fotos.drop(index=original_idx)
                            if salvar_aba(df_fotos, "fotos_mapas"):
                                st.success("Foto removida!")
                                st.rerun()
                st.markdown("---")

# --- MODAL PARA LEITURA COMPLETA DE PDF (TODAS AS PÁGINAS) ---
@st.dialog("📄 Leitor do Boletim / Documento Completo", width="large")
def modal_leitor_pdf(titulo, links_str):
    st.subheader(titulo)
    if links_str and isinstance(links_str, str):
        paginas = [p.strip() for p in links_str.split("|") if p.strip()]
        st.info(f"Exibindo todas as {len(paginas)} páginas do documento. Deslize para baixo para ler.")
        for idx_p, url_pag in enumerate(paginas):
            st.markdown(f"**Página {idx_p + 1} de {len(paginas)}**")
            if url_pag.startswith("http"):
                st.image(url_pag, use_container_width=True)
            else:
                st.error(f"Erro ao carregar a página {idx_p + 1}.")
            st.markdown("---")
    else:
        st.error("Não foi possível carregar as páginas deste documento.")

# --- ABA 7: NOTÍCIAS E PUBLICAÇÕES ---
with aba_noticias:
    st.markdown("### 📰 Notícias e Publicações (PDF / Imagem)")
    df_not = ler_aba("noticias_pdf")
    
    if st.session_state["modo_edicao"]:
        with st.expander("➕ Enviar Nova Notícia ou Boletim", expanded=True):
            with st.form("form_noticia_pdf", clear_on_submit=True):
                tit_n = st.text_input("Título da Notícia / Boletim:*")
                col_n1, col_n2 = st.columns(2)
                with col_n1:
                    mes_n = st.selectbox("Mês de Referência:", MESES[1:])
                with col_n2:
                    ano_n = st.selectbox("Ano de Referência:", ANOS[1:])
                file_n = st.file_uploader("Selecione o arquivo (PDF, JPG, PNG):", type=["pdf", "jpg", "png", "jpeg"])
                
                btn_env_n = st.form_submit_button("🚀 Salvar Publicação")
                
                if btn_env_n and tit_n and file_n:
                    bytes_n = file_n.read()
                    url_paginas = None
                    
                    if file_n.name.lower().endswith('.pdf'):
                        url_paginas = processar_pdf_todas_paginas(bytes_n)
                    else:
                        url_paginas = upload_imagem_imgbb(bytes_n)
                        
                    if url_paginas:
                        capa = url_paginas.split("|")[0]
                        nova_n = pd.DataFrame([{
                            "titulo": tit_n,
                            "mes": mes_n,
                            "ano": ano_n,
                            "link_capa": capa,
                            "todas_paginas": url_paginas,
                            "created_at": pd.Timestamp.now().strftime("%Y-%m-%d %H:%M:%S")
                        }])
                        df_not = pd.concat([df_not, nova_n], ignore_index=True)
                        if salvar_aba(df_not, "noticias_pdf"):
                            st.success("Notícia/Boletim cadastrado com todas as páginas!")
                            st.rerun()

    col_fn1, col_fn2 = st.columns(2)
    with col_fn1:
        filtro_mes_n = st.selectbox("Filtrar por Mês:", MESES, key="f_mes_noticia")
    with col_fn2:
        filtro_ano_n = st.selectbox("Filtrar por Ano:", ANOS, key="f_ano_noticia")
        
    df_exibir_n = df_not.copy()
    if not df_exibir_n.empty:
        if filtro_mes_n != "Todos" and "mes" in df_exibir_n.columns:
            df_exibir_n = df_exibir_n[df_exibir_n["mes"] == filtro_mes_n]
        if filtro_ano_n != "Todos" and "ano" in df_exibir_n.columns:
            df_exibir_n = df_exibir_n[df_exibir_n["ano"] == filtro_ano_n]
            
        # Ordenação Cronológica (Ano Decrescente e Mês Decrescente)
        df_exibir_n["mes_num"] = df_exibir_n["mes"].map(MAPA_MESES_NUMERO).fillna(0)
        df_exibir_n["ano_num"] = pd.to_numeric(df_exibir_n["ano"], errors='coerce').fillna(0)
        df_exibir_n = df_exibir_n.sort_values(by=["ano_num", "mes_num"], ascending=[False, False])
            
        cols_n_grid = st.columns(3)
        for idx_n, (orig_idx_n, row_n) in enumerate(df_exibir_n.iterrows()):
            with cols_n_grid[idx_n % 3]:
                st.subheader(str(row_n.get("titulo", "")))
                if str(row_n.get("link_capa", "")).strip():
                    st.image(str(row_n["link_capa"]), width=240)
                st.caption(f"📅 Referência: {row_n.get('mes', '')}/{row_n.get('ano', '')}")
                
                todas_pags = str(row_n.get("todas_paginas", row_n.get("link_capa", "")))
                
                cb_n1, cb_n2 = st.columns(2)
                with cb_n1:
                    if st.button("📖 Abrir Boletim", key=f"btn_pdf_{idx_n}"):
                        modal_leitor_pdf(row_n.get('titulo', ''), todas_pags)
                with cb_n2:
                    if st.session_state["modo_edicao"]:
                        if st.button("🗑️ Apagar", key=f"btn_del_not_{idx_n}"):
                            df_not = df_not.drop(index=orig_idx_n)
                            if salvar_aba(df_not, "noticias_pdf"):
                                st.success("Publicação removida!")
                                st.rerun()
                st.markdown("---")

# --- ABA 8: SOBRE ---
with aba_sobre:
    st.markdown("### Sobre o Sistema")
    st.markdown("""
    **Painel Geral de Gestão - Políticas e Atenção ao Idoso (SP)**
    - Desenvolvido por Rodrigo Prado Miguel e Francisco Miguel Filho
    - **Banco de Dados:** Google Sheets
    - **Mídias e PDFs:** ImgBB Cloud API + Leitor Multi-Página
    - **Modo de Edição:** Protegido por Senha
    """)
