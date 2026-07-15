import csv
import base64
import hashlib
import io
import os
import platform
import re
import shutil
import subprocess
from datetime import date, datetime
from pathlib import Path
from uuid import uuid4

import pandas as pd
import streamlit as st
from jinja2 import Environment, StrictUndefined, TemplateError
from docx import Document as DocxDocument
from docxtpl import DocxTemplate
from docx.document import Document as DocxDocumentType
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph as DocxParagraph
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import PageBreak, Paragraph as PdfParagraph, SimpleDocTemplate, Spacer


st.set_page_config(page_title="IDSF | Gerador de Contratos", page_icon="📄", layout="wide")


def inject_brand_styles():
    st.markdown(
        """
        <style>
        :root {
            --idsf-green: #137333;
            --idsf-green-mid: #4F9D42;
            --idsf-lime: #8CBF31;
            --idsf-graphite: #444C46;
            --idsf-ink: #1C2921;
            --idsf-muted: #66736B;
            --idsf-line: #DDE7E0;
            --idsf-soft: #F3F7F4;
        }
        .stApp {
            background: linear-gradient(180deg, #F7FAF8 0%, #F2F6F3 100%);
            color: var(--idsf-ink);
        }
        [data-testid="stHeader"] { background: transparent; height: 0; }
        [data-testid="stToolbar"], #MainMenu, footer { visibility: hidden; }
        .block-container { max-width: 1440px; padding-top: 1.35rem; padding-bottom: 3rem; }
        [data-testid="stSidebar"] {
            background: #F0F5F1;
            border-right: 1px solid var(--idsf-line);
        }
        [data-testid="stSidebar"] > div:first-child { padding-top: 1.25rem; }
        [data-testid="stSidebar"] h2 {
            color: var(--idsf-graphite);
            font-size: .95rem;
            letter-spacing: .01em;
            margin-top: 1rem;
        }
        [data-testid="stSidebar"] p { color: var(--idsf-muted); }
        .idsf-appbar {
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 1rem;
            padding: .8rem 1rem;
            margin-bottom: 1rem;
            background: rgba(255,255,255,.92);
            border: 1px solid var(--idsf-line);
            border-radius: 18px;
            box-shadow: 0 8px 28px rgba(34, 73, 48, .06);
        }
        .idsf-brand { display: flex; align-items: center; min-width: 0; }
        .idsf-logo-frame {
            position: relative;
            width: 112px;
            height: 62px;
            overflow: hidden;
            flex: 0 0 112px;
        }
        .idsf-logo-frame img {
            position: absolute;
            width: 280px;
            max-width: none;
            left: 50%;
            top: 50%;
            transform: translate(-50%, -50%);
        }
        .idsf-brand-divider { width: 1px; height: 38px; margin: 0 1rem; background: var(--idsf-line); }
        .idsf-brand-kicker {
            color: var(--idsf-green);
            font-size: .72rem;
            font-weight: 800;
            letter-spacing: .14em;
        }
        .idsf-brand-name { color: var(--idsf-graphite); font-size: 1.02rem; font-weight: 700; }
        .idsf-environment {
            display: inline-flex;
            align-items: center;
            gap: .5rem;
            padding: .45rem .75rem;
            color: #486052;
            background: #EEF6F0;
            border-radius: 999px;
            font-size: .78rem;
            font-weight: 650;
            white-space: nowrap;
        }
        .idsf-environment-dot { width: 7px; height: 7px; border-radius: 50%; background: var(--idsf-lime); }
        .idsf-hero {
            position: relative;
            overflow: hidden;
            padding: 2rem 2.2rem;
            margin-bottom: 1rem;
            color: white;
            background: linear-gradient(120deg, #0E5B2A 0%, #137333 58%, #4F9D42 100%);
            border-radius: 22px;
            box-shadow: 0 14px 36px rgba(19, 115, 51, .18);
        }
        .idsf-hero::after {
            content: "";
            position: absolute;
            width: 260px;
            height: 260px;
            right: -75px;
            top: -115px;
            border: 38px solid rgba(255,255,255,.09);
            border-radius: 50%;
        }
        .idsf-hero-kicker { font-size: .72rem; font-weight: 800; letter-spacing: .14em; opacity: .78; }
        .idsf-hero h1 { margin: .35rem 0 .4rem; max-width: 780px; color: white; font-size: clamp(1.65rem, 3vw, 2.45rem); line-height: 1.12; }
        .idsf-hero p { margin: 0; max-width: 720px; color: rgba(255,255,255,.82); font-size: .98rem; }
        .idsf-progress {
            display: grid;
            grid-template-columns: repeat(5, 1fr);
            gap: .55rem;
            padding: .95rem 1rem;
            margin: 0 0 1rem;
            background: #FFFFFF;
            border: 1px solid var(--idsf-line);
            border-radius: 16px;
        }
        .idsf-step { display: flex; align-items: center; gap: .55rem; min-width: 0; color: #89938C; font-size: .75rem; font-weight: 700; }
        .idsf-step-number {
            display: grid;
            place-items: center;
            width: 26px;
            height: 26px;
            flex: 0 0 26px;
            border: 1px solid #CED8D1;
            border-radius: 50%;
            background: #F7F9F8;
        }
        .idsf-step.done { color: #4D6756; }
        .idsf-step.done .idsf-step-number { color: white; border-color: var(--idsf-green-mid); background: var(--idsf-green-mid); }
        .idsf-step.active { color: var(--idsf-green); }
        .idsf-step.active .idsf-step-number { color: white; border-color: var(--idsf-green); background: var(--idsf-green); box-shadow: 0 0 0 4px rgba(19,115,51,.1); }
        [data-testid="stFileUploaderDropzone"] {
            background: rgba(255,255,255,.8);
            border: 1.5px dashed #9BB9A3;
            border-radius: 14px;
        }
        [data-testid="stFileUploaderDropzone"]:hover { border-color: var(--idsf-green); background: #F8FCF9; }
        [data-testid="stFileUploaderDropzone"] button {
            color: var(--idsf-green) !important;
            border-color: #A7C3AE !important;
            border-radius: 9px !important;
            background: white !important;
        }
        [data-testid="stColumn"] {
            padding: 1.2rem 1.25rem;
            background: #FFFFFF;
            border: 1px solid var(--idsf-line);
            border-radius: 18px;
            box-shadow: 0 8px 24px rgba(40, 67, 50, .055);
        }
        [data-testid="stColumn"] h3 { color: var(--idsf-graphite); margin-top: 0; }
        .stTextArea textarea, [data-baseweb="select"] > div, .stTextInput input {
            border-color: #D5E1D8 !important;
            border-radius: 10px !important;
        }
        .stDownloadButton button {
            min-height: 2.85rem;
            border-radius: 11px !important;
            font-weight: 750 !important;
        }
        .stDownloadButton button[kind="primary"] {
            border-color: var(--idsf-green) !important;
            background: var(--idsf-green) !important;
            box-shadow: 0 8px 18px rgba(19,115,51,.18);
        }
        .idsf-welcome {
            padding: 1.5rem 1.65rem;
            background: white;
            border: 1px solid var(--idsf-line);
            border-left: 5px solid var(--idsf-lime);
            border-radius: 16px;
            box-shadow: 0 8px 22px rgba(40,67,50,.05);
        }
        .idsf-welcome h3 { color: var(--idsf-graphite); margin: 0 0 .45rem; }
        .idsf-welcome p { color: var(--idsf-muted); margin: .35rem 0; }
        .idsf-field-example { display: inline-block; margin-top: .45rem; padding: .55rem .75rem; color: #31513A; background: #EFF6F1; border-radius: 9px; font-family: monospace; font-size: .84rem; }
        @media (max-width: 800px) {
            .block-container { padding: .75rem .75rem 2rem; }
            .idsf-appbar { align-items: flex-start; }
            .idsf-logo-frame { width: 94px; flex-basis: 94px; }
            .idsf-brand-divider, .idsf-environment { display: none; }
            .idsf-hero { padding: 1.5rem; border-radius: 18px; }
            .idsf-progress { grid-template-columns: 1fr 1fr; }
            [data-testid="stColumn"] { padding: 1rem; }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def brand_header():
    logo_path = Path(__file__).resolve().parent / "assets" / "idsf_logo.png"
    logo_data = base64.b64encode(logo_path.read_bytes()).decode("ascii")
    st.markdown(
        f"""
        <div class="idsf-appbar">
            <div class="idsf-brand">
                <div class="idsf-logo-frame"><img src="data:image/png;base64,{logo_data}" alt="Logo ID"></div>
                <div class="idsf-brand-divider"></div>
                <div>
                    <div class="idsf-brand-kicker">IDSF</div>
                    <div class="idsf-brand-name">Gerador de Contratos</div>
                </div>
            </div>
            <div class="idsf-environment"><span class="idsf-environment-dot"></span>Ambiente interno</div>
        </div>
        <section class="idsf-hero">
            <div class="idsf-hero-kicker">DOCUMENTOS • OPERAÇÕES</div>
            <h1>Gerador de Contratos - ID Contas Digitais</h1>
            <p>Importe os dados, aplique o modelo oficial e gere o documento final em poucos passos.</p>
        </section>
        """,
        unsafe_allow_html=True,
    )


def render_progress(current_step: int):
    labels = ["Planilha", "Modelo Word", "Registro", "Conferência", "Download"]
    items = []
    for number, label in enumerate(labels, start=1):
        state = "done" if number < current_step else "active" if number == current_step else ""
        marker = "✓" if number < current_step else str(number)
        items.append(
            f'<div class="idsf-step {state}"><span class="idsf-step-number">{marker}</span><span>{label}</span></div>'
        )
    st.markdown(f'<div class="idsf-progress">{"".join(items)}</div>', unsafe_allow_html=True)


inject_brand_styles()

DEFAULT_TEMPLATE = """CONTRATO DE PRESTAÇÃO DE SERVIÇOS

Pelo presente instrumento, de um lado {{ nome }}, inscrito(a) no CPF/CNPJ sob nº {{ cpf_cnpj }}, com endereço em {{ endereco }}, doravante denominado(a) CONTRATANTE, e, de outro lado, a CONTRATADA, resolvem celebrar o presente contrato.

1. OBJETO

O presente contrato tem por objeto {{ objeto }}.

2. VALOR

Pelos serviços, o CONTRATANTE pagará o valor de {{ valor }}.

3. VIGÊNCIA

Este contrato terá início em {{ data_inicio }} e término em {{ data_fim }}.

E, por estarem de acordo, firmam o presente instrumento.

{{ cidade }}, {{ data_assinatura }}.


____________________________________
{{ nome }}
CONTRATANTE


____________________________________
CONTRATADA
"""


def check_password() -> bool:
    """Proteção simples, ativada quando APP_PASSWORD estiver configurada."""
    expected = os.getenv("APP_PASSWORD")
    if not expected:
        try:
            expected = st.secrets.get("APP_PASSWORD")
        except (FileNotFoundError, KeyError):
            expected = None
    if not expected:
        return True
    supplied = st.sidebar.text_input("Senha da equipe", type="password")
    if supplied == expected:
        return True
    st.info("Informe a senha da equipe para acessar o gerador.")
    return False


def normalize_value(value):
    if pd.isna(value):
        return ""
    if isinstance(value, (pd.Timestamp, datetime, date)):
        return value.strftime("%d/%m/%Y")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def read_table(uploaded_file) -> pd.DataFrame:
    suffix = uploaded_file.name.rsplit(".", 1)[-1].lower()
    if suffix in {"xlsx", "xls"}:
        return pd.read_excel(uploaded_file, dtype=object)
    raw = uploaded_file.getvalue()
    sample = raw[:4096].decode("utf-8-sig", errors="replace")
    try:
        delimiter = csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
    except csv.Error:
        delimiter = ";"
    return pd.read_csv(io.BytesIO(raw), sep=delimiter, dtype=object, encoding="utf-8-sig")


def iter_docx_blocks(parent):
    """Percorre parágrafos e tabelas do Word na ordem em que aparecem."""
    if isinstance(parent, DocxDocumentType):
        parent_element = parent.element.body
    elif isinstance(parent, _Cell):
        parent_element = parent._tc
    else:
        raise TypeError("Elemento do Word não suportado")

    for child in parent_element.iterchildren():
        if isinstance(child, CT_P):
            yield DocxParagraph(child, parent)
        elif isinstance(child, CT_Tbl):
            yield Table(child, parent)


def read_docx_template(uploaded_file) -> str:
    document = DocxDocument(io.BytesIO(uploaded_file.getvalue()))
    blocks = []
    for block in iter_docx_blocks(document):
        if isinstance(block, DocxParagraph):
            blocks.append(block.text)
        else:
            for table_row in block.rows:
                cells = [cell.text.strip().replace("\n", " ") for cell in table_row.cells]
                blocks.append(" | ".join(cells))
        blocks.append("")
    return "\n".join(blocks).strip()


def placeholders(template: str) -> list[str]:
    return sorted(set(re.findall(r"{{\s*([a-zA-Z_][a-zA-Z0-9_]*)\s*}}", template)))


def render_contract(template: str, row: dict) -> str:
    env = Environment(undefined=StrictUndefined, autoescape=False)
    return env.from_string(template).render(**row)


def create_filled_docx(uploaded_file, row: dict) -> bytes:
    """Preenche o DOCX sem reconstruir sua diagramação."""
    template = DocxTemplate(io.BytesIO(uploaded_file.getvalue()))
    env = Environment(undefined=StrictUndefined, autoescape=True)
    template.render(row, jinja_env=env)
    buffer = io.BytesIO()
    template.save(buffer)
    return buffer.getvalue()


@st.cache_data(show_spinner=False, ttl=3600, max_entries=20)
def convert_docx_to_pdf(docx_bytes: bytes) -> bytes:
    """Usa o Word no Windows ou LibreOffice em servidores Linux."""
    directory = Path(__file__).resolve().parent / ".runtime"
    directory.mkdir(exist_ok=True)
    token = uuid4().hex
    docx_path = directory / f"{token}.docx"
    pdf_path = directory / f"{token}.pdf"

    try:
        docx_path.write_bytes(docx_bytes)

        if platform.system() == "Windows":
            try:
                import pythoncom
                import win32com.client

                pythoncom.CoInitialize()
                word = None
                document = None
                try:
                    word = win32com.client.DispatchEx("Word.Application")
                    word.Visible = False
                    word.DisplayAlerts = 0
                    document = word.Documents.Open(str(docx_path.resolve()), ReadOnly=True)
                    document.SaveAs(str(pdf_path.resolve()), FileFormat=17)
                finally:
                    if document is not None:
                        document.Close(False)
                    if word is not None:
                        word.Quit()
                    pythoncom.CoUninitialize()
            except Exception as exc:
                raise RuntimeError(f"o Microsoft Word não conseguiu converter o arquivo ({exc})") from exc
        else:
            office = shutil.which("libreoffice") or shutil.which("soffice")
            if not office:
                raise RuntimeError("o servidor não possui LibreOffice para converter o Word em PDF")
            result = subprocess.run(
                [office, "--headless", "--convert-to", "pdf", "--outdir", str(directory), str(docx_path)],
                capture_output=True,
                text=True,
                timeout=90,
                check=False,
            )
            if result.returncode != 0:
                raise RuntimeError(result.stderr.strip() or "falha na conversão pelo LibreOffice")

        if not pdf_path.exists():
            raise RuntimeError("o conversor não criou o PDF")
        return pdf_path.read_bytes()
    finally:
        for working_file in (docx_path, pdf_path):
            try:
                working_file.unlink(missing_ok=True)
            except OSError:
                pass


def footer(canvas, doc):
    canvas.saveState()
    canvas.setFont("Helvetica", 8)
    canvas.drawCentredString(A4[0] / 2, 1.1 * cm, f"Página {doc.page}")
    canvas.restoreState()


def create_pdf(text: str) -> bytes:
    buffer = io.BytesIO()
    document = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=2.5 * cm,
        leftMargin=2.5 * cm,
        topMargin=2.2 * cm,
        bottomMargin=2.0 * cm,
        title="Contrato",
    )
    styles = getSampleStyleSheet()
    title = ParagraphStyle(
        "ContractTitle", parent=styles["Title"], fontName="Helvetica-Bold",
        fontSize=14, leading=18, alignment=TA_CENTER, spaceAfter=18,
    )
    body = ParagraphStyle(
        "ContractBody", parent=styles["BodyText"], fontName="Helvetica",
        fontSize=10.5, leading=16, alignment=TA_JUSTIFY, spaceAfter=10,
    )
    story = []
    blocks = re.split(r"\n\s*\n", text.strip())
    for index, block in enumerate(blocks):
        clean = block.strip()
        if not clean:
            continue
        if clean == "---QUEBRA-DE-PAGINA---":
            story.append(PageBreak())
            continue
        safe = clean.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        safe = safe.replace("\n", "<br/>")
        story.append(PdfParagraph(safe, title if index == 0 else body))
        story.append(Spacer(1, 4))
    document.build(story, onFirstPage=footer, onLaterPages=footer)
    return buffer.getvalue()


if not check_password():
    st.stop()

brand_header()

with st.sidebar:
    st.header("1. Base de dados")
    uploaded = st.file_uploader("Planilha Excel ou CSV", type=["xlsx", "xls", "csv"])
    st.caption("A primeira linha deve conter os nomes das colunas.")
    st.header("2. Modelo do contrato")
    uploaded_contract = st.file_uploader(
        "Contrato em Word",
        type=["docx"],
        help="Use campos como {{ nome }} no texto do documento.",
    )
    st.caption("Aceita arquivos .docx. Deixe vazio para usar o modelo de exemplo.")

if not uploaded:
    render_progress(1)
    st.markdown(
        """
        <div class="idsf-welcome">
            <h3>Comece pela base de dados</h3>
            <p>Envie uma planilha Excel ou CSV na barra lateral. Cada linha representa um contrato e a primeira linha deve conter os nomes dos campos.</p>
            <p>Exemplos de colunas:</p>
            <span class="idsf-field-example">nome · cpf_cnpj · endereco · objeto · valor · data_inicio · data_fim</span>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.stop()

try:
    dataframe = read_table(uploaded)
    dataframe.columns = [str(column).strip() for column in dataframe.columns]
except Exception as exc:
    st.error(f"Não foi possível ler a planilha: {exc}")
    st.stop()

if dataframe.empty:
    st.warning("A planilha não contém registros.")
    st.stop()

with st.sidebar:
    st.header("3. Identificação")
    label_column = st.selectbox("Coluna para identificar o contrato", dataframe.columns)

labels = [f"{index + 1} — {normalize_value(value)}" for index, value in enumerate(dataframe[label_column])]

render_progress(3)
with st.container(border=True):
    st.markdown("### Escolha o registro")
    selected_label = st.selectbox("Escolha uma linha", labels)
selected_index = labels.index(selected_label)

row = {column: normalize_value(value) for column, value in dataframe.iloc[selected_index].items()}

if uploaded_contract:
    try:
        initial_template = read_docx_template(uploaded_contract)
        if not initial_template:
            raise ValueError("o documento está vazio")
        template_fingerprint = hashlib.sha1(uploaded_contract.getvalue()).hexdigest()[:10]
        template_widget_key = f"template_{template_fingerprint}"
    except Exception as exc:
        st.error(f"Não foi possível ler o contrato em Word: {exc}")
        st.stop()
else:
    initial_template = DEFAULT_TEMPLATE
    template_widget_key = "template_example"

left, right = st.columns([1.05, 0.95], gap="large")
with left:
    st.subheader("4. Modelo do contrato")
    if uploaded_contract:
        st.success(f"Modelo carregado: {uploaded_contract.name}")
    template = st.text_area(
        "Edite o texto e use {{ nome_da_coluna }} para inserir dados",
        value=initial_template,
        height=560,
        key=template_widget_key,
    )

with right:
    st.subheader("5. Conferência e PDF")
    needed = placeholders(template)
    missing = [field for field in needed if field not in row]
    if missing:
        st.error("Colunas ausentes na planilha: " + ", ".join(missing))
        st.stop()
    try:
        rendered = render_contract(template, row)
    except TemplateError as exc:
        st.error(f"Há um problema no modelo: {exc}")
        st.stop()

    with st.expander("Dados usados", expanded=False):
        st.dataframe(pd.DataFrame([row]), use_container_width=True, hide_index=True)
    st.text_area("Prévia do conteúdo", value=rendered, height=400, disabled=True)
    safe_name = re.sub(r"[^a-zA-Z0-9_-]+", "_", row.get(label_column, "contrato")).strip("_") or "contrato"
    if uploaded_contract:
        try:
            filled_docx = create_filled_docx(uploaded_contract, row)
        except Exception as exc:
            st.error(f"Não foi possível preencher o contrato em Word: {exc}")
            st.stop()

        try:
            with st.spinner("Convertendo o Word para PDF sem alterar a formatação..."):
                pdf = convert_docx_to_pdf(filled_docx)
        except Exception as exc:
            pdf = None
            st.warning(f"O Word foi preenchido, mas o PDF não pôde ser criado: {exc}")

        if pdf:
            st.download_button(
                "Baixar contrato em PDF",
                data=pdf,
                file_name=f"contrato_{safe_name}.pdf",
                mime="application/pdf",
                type="primary",
                use_container_width=True,
            )
        st.download_button(
            "Baixar contrato preenchido em Word",
            data=filled_docx,
            file_name=f"contrato_{safe_name}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )
    else:
        pdf = create_pdf(rendered)
        st.download_button(
            "Baixar contrato em PDF",
            data=pdf,
            file_name=f"contrato_{safe_name}.pdf",
            mime="application/pdf",
            type="primary",
            use_container_width=True,
        )
