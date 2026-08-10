import streamlit as st
import subprocess
import os
import tempfile
import shutil
import uuid
from pathlib import Path
import platform
import time
import random
import docx
from docx.oxml.ns import qn
from xml.sax.saxutils import escape
import openpyxl

# ---------------------------------------------------------------------------
# SETUP DO PATH DO LIBREOFFICE
# ---------------------------------------------------------------------------
def setup_libreoffice_path():
    """Adiciona o LibreOffice ao PATH do sistema se necessário."""
    if platform.system() == "Windows":
        possible_paths = [
            r"C:\Program Files\LibreOffice\program",
            r"C:\Program Files (x86)\LibreOffice\program",
        ]
    elif platform.system() == "Darwin":
        possible_paths = ["/Applications/LibreOffice.app/Contents/MacOS"]
    else:
        possible_paths = ["/usr/bin", "/usr/local/bin"]

    for path in possible_paths:
        if os.path.exists(path) and path not in os.environ.get("PATH", ""):
            os.environ["PATH"] = path + os.pathsep + os.environ.get("PATH", "")
            break

setup_libreoffice_path()

# ---------------------------------------------------------------------------
# CONFIGURAÇÃO DE PÁGINA E CSS (EXATAMENTE O SEU CSS COMPACTO DE ZERO ESPAÇO)
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="Leitor de Documentos",
    page_icon="📄",
    layout="centered",
    initial_sidebar_state="collapsed",
)

st.markdown("""
<style>
    .main {
        background-color: #ffffff;
        color: #333333;
    }
    .block-container {
        padding-top: 0.5rem !important;
        padding-bottom: 0.5rem !important;
        max-width: 50rem !important;
    }
    header {display: none !important;}
    footer {display: none !important;}
    #MainMenu {display: none !important;}
    div[data-testid="stAppViewBlockContainer"] {
        padding-top: 0 !important;
        padding-bottom: 0 !important;
    }
    div[data-testid="stVerticalBlock"] {
        gap: 0.35rem !important;
    }
    .element-container {
        margin-top: 0 !important;
        margin-bottom: 0 !important;
    }
    /* Cada página do documento renderizada como imagem */
    div[data-testid="stImage"] img {
        border: 1px solid #e5e5e5;
        box-shadow: 0 1px 6px rgba(0, 0, 0, 0.12);
        border-radius: 4px;
    }
</style>
""", unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# TABELA DE NORMALIZAÇÃO DE NOMES POSTSCRIPT DE FONTES
# ---------------------------------------------------------------------------
POSTSCRIPT_TO_FAMILY = {
    'ArialMT': 'Arial',
    'Arial-BoldMT': 'Arial',
    'Arial-ItalicMT': 'Arial',
    'Arial-BoldItalicMT': 'Arial',
    'ArialBlack': 'Arial Black',
    'Verdana-Bold': 'Verdana',
    'Verdana-Italic': 'Verdana',
    'Verdana-BoldItalic': 'Verdana',
    'TimesNewRomanPSMT': 'Times New Roman',
    'TimesNewRomanPS-BoldMT': 'Times New Roman',
    'TimesNewRomanPS-ItalicMT': 'Times New Roman',
    'TimesNewRomanPS-BoldItalicMT': 'Times New Roman',
    'CourierNewPSMT': 'Courier New',
    'CourierNewPS-BoldMT': 'Courier New',
    'CourierNewPS-ItalicMT': 'Courier New',
    'CourierNewPS-BoldItalicMT': 'Courier New',
    'Calibri-Bold': 'Calibri',
    'Calibri-Italic': 'Calibri',
    'Calibri-Light': 'Calibri Light',
    'Tahoma-Bold': 'Tahoma',
}

# ---------------------------------------------------------------------------
# SANITIZAÇÃO DE XML DO DOCX
# ---------------------------------------------------------------------------
def sanitize_docx_xml(input_docx_path: str, output_docx_path: str):
    """
    Higieniza a estrutura interna do DOCX antes de passar para o LibreOffice.
    """
    try:
        doc = docx.Document(input_docx_path)

        def clean_rFonts(rPr):
            if rPr is None:
                return
            rFonts = rPr.find(qn('w:rFonts'))
            if rFonts is not None:
                for attr in ['asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'csTheme', 'cstheme']:
                    if qn(f'w:{attr}') in rFonts.attrib:
                        del rFonts.attrib[qn(f'w:{attr}')]

                for font_key in ['ascii', 'hAnsi', 'cs']:
                    val = rFonts.attrib.get(qn(f'w:{font_key}'))
                    if val:
                        if val in POSTSCRIPT_TO_FAMILY:
                            val = POSTSCRIPT_TO_FAMILY[val]
                        elif '-' in val:
                            base_name = val.split('-')[0]
                            if base_name in ['Verdana', 'Arial', 'Calibri', 'Tahoma', 'Georgia', 'Cambria', 'Helvetica']:
                                val = base_name
                        rFonts.attrib[qn(f'w:{font_key}')] = val

        for style in doc.styles:
            if hasattr(style, '_element') and style._element is not None:
                clean_rFonts(style._element.find(qn('w:rPr')))

        def process_paragraph(p):
            pPr = p._p.get_or_add_pPr()
            clean_rFonts(pPr.find(qn('w:rPr')))
            for run in p.runs:
                rPr_run = run._r.get_or_add_rPr()
                clean_rFonts(rPr_run)

        for p in doc.paragraphs:
            process_paragraph(p)

        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        process_paragraph(p)

        doc.save(output_docx_path)
        return True
    except Exception:
        shutil.copy2(input_docx_path, output_docx_path)
        return False

# ---------------------------------------------------------------------------
# HIGIENIZAÇÃO E LAYOUT AUTOMÁTICO DE PLANILHAS EXCEL (XLSX)
# ---------------------------------------------------------------------------
def _cell_display_len(cell) -> int:
    """Estima quantos caracteres a célula ocupa quando exibida."""
    value = cell.value
    if value is None:
        return 0
    if hasattr(value, "strftime"):
        # Data/hora: o texto exibido segue o formato (ex.: dd/mm/yyyy → 10).
        fmt = (cell.number_format or "").replace("\\", "").replace('"', "")
        return max(len(fmt), 10)
    return len(str(value))


def _used_bounds(ws):
    """Última linha/coluna com conteúdo REAL (ignora o range vazio inflado,
    tipo A1:Z1000 numa planilha que só tem dados até R707)."""
    max_row = max_col = 0
    for row in ws.iter_rows():
        for cell in row:
            if cell.value not in (None, ""):
                if cell.row > max_row:
                    max_row = cell.row
                if cell.column > max_col:
                    max_col = cell.column
    return max_row, max_col


def _autofit_columns(ws, max_row: int, max_col: int):
    """Alarga cada coluna para caber o conteúdo, ignorando células mescladas."""
    from openpyxl.utils import get_column_letter

    merged = set()
    for rng in ws.merged_cells.ranges:
        for row in ws[rng.coord]:
            for cell in row:
                merged.add(cell.coordinate)

    for c in range(1, max_col + 1):
        widest = 0
        for r in range(1, max_row + 1):
            cell = ws.cell(row=r, column=c)
            if cell.coordinate in merged:
                continue
            length = _cell_display_len(cell)
            if length > widest:
                widest = length
        if widest > 0:
            # +2 de folga; piso 8, teto 60 (evita coluna gigante).
            ws.column_dimensions[get_column_letter(c)].width = min(
                max(widest + 2, 8), 60
            )


def _fit_merged_titles(ws):
    """Alarga as colunas sob um título MESCLADO para o texto não ser cortado."""
    from openpyxl.utils import get_column_letter, range_boundaries

    for rng in ws.merged_cells.ranges:
        min_col, min_row, max_col, _ = range_boundaries(rng.coord)
        anchor = ws.cell(row=min_row, column=min_col)
        text_len = _cell_display_len(anchor)
        if text_len <= 0:
            continue
        # A largura do openpyxl é em caracteres da fonte padrão (~11pt). Um
        # título 16pt/negrito ocupa muito mais, então escalamos por fonte/negrito.
        size = anchor.font.size if (anchor.font and anchor.font.size) else 11
        bold = 1.08 if (anchor.font and anchor.font.bold) else 1.0
        needed = text_len * (size / 11.0) * bold + 2
        cols = range(min_col, max_col + 1)
        total = sum(
            ws.column_dimensions[get_column_letter(c)].width or 8.43 for c in cols
        )
        if needed > total:
            extra = (needed - total) / (max_col - min_col + 1)
            for c in cols:
                letter = get_column_letter(c)
                current = ws.column_dimensions[letter].width or 8.43
                ws.column_dimensions[letter].width = min(current + extra, 60)


def sanitize_xlsx_page_setup(input_xlsx_path: str, output_xlsx_path: str):
    """
    Prepara a planilha para virar um PDF legível:
    - RECORTA para a faixa de dados real (evita imprimir mil linhas/colunas
      vazias que geram dezenas de páginas em branco e encolhem tudo);
    - Paisagem/A4 ajustado à largura de 1 página;
    - Colunas ao conteúdo (datas não viram "###"), títulos mesclados inteiros,
      altura de linha para fontes grandes; margens confortáveis.
    """
    from openpyxl.utils import get_column_letter

    try:
        wb = openpyxl.load_workbook(input_xlsx_path)
        for ws in wb.worksheets:
            max_row, max_col = _used_bounds(ws)
            if max_row == 0 or max_col == 0:
                continue  # aba vazia — deixa como está

            # 1. Área de impressão = só os dados reais (o pulo do gato).
            ws.print_area = f"A1:{get_column_letter(max_col)}{max_row}"

            # 2. Paisagem / A4, ajustado à largura de 1 página.
            ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
            ws.page_setup.paperSize = ws.PAPERSIZE_A4
            ws.sheet_properties.pageSetUpPr.fitToPage = True
            ws.page_setup.fitToWidth = 1
            ws.page_setup.fitToHeight = 0  # linhas fluem por várias páginas

            # 3. Margens confortáveis.
            ws.page_margins.top = 0.5
            ws.page_margins.bottom = 0.5
            ws.page_margins.left = 0.4
            ws.page_margins.right = 0.4
            ws.page_margins.header = 0.3
            ws.page_margins.footer = 0.3

            # 4. Altura de linha para fontes grandes (título não cortado no topo).
            for r in range(1, max_row + 1):
                max_font_size = 0
                for c in range(1, max_col + 1):
                    cell = ws.cell(row=r, column=c)
                    if cell.value is not None and cell.font and cell.font.size:
                        if cell.font.size > max_font_size:
                            max_font_size = cell.font.size
                if max_font_size > 0:
                    needed_height = max_font_size * 1.35 + 5
                    current_height = ws.row_dimensions[r].height or 15
                    if current_height < needed_height:
                        ws.row_dimensions[r].height = round(needed_height, 2)

            # 5. Largura das colunas ao conteúdo (datas/títulos inteiros).
            _autofit_columns(ws, max_row, max_col)
            _fit_merged_titles(ws)

        wb.save(output_xlsx_path)
        return True
    except Exception:
        shutil.copy2(input_xlsx_path, output_xlsx_path)
        return False

# ---------------------------------------------------------------------------
# GERENCIAMENTO DE FONTES E FONTCONFIG COM TTL CACHE (24 HORAS)
# ---------------------------------------------------------------------------
STATIC_FONTS_DIR = Path(__file__).resolve().parent / "static" / "fonts"
FONT_EXTENSIONS = {".ttf", ".otf", ".ttc", ".otc"}

@st.cache_resource(ttl=86400, show_spinner=False)
def prepare_font_environment():
    """
    Executa a cópia de fontes e fontconfig 1x a cada 24h.
    """
    user_fonts = Path.home() / ".fonts"
    user_share_fonts = Path.home() / ".local" / "share" / "fonts"
    
    for d in [user_fonts, user_share_fonts]:
        d.mkdir(parents=True, exist_ok=True)

    if STATIC_FONTS_DIR.is_dir():
        for font_path in STATIC_FONTS_DIR.rglob("*"):
            if font_path.is_file() and font_path.suffix.lower() in FONT_EXTENSIONS:
                for target_dir in [user_fonts, user_share_fonts]:
                    dest = target_dir / font_path.name
                    if not dest.exists() or dest.stat().st_size != font_path.stat().st_size:
                        try:
                            shutil.copy2(font_path, dest)
                        except OSError:
                            pass

    if platform.system() == "Linux":
        try:
            subprocess.run(["fc-cache", "-fv", str(STATIC_FONTS_DIR), str(user_fonts)], capture_output=True, timeout=15)
        except Exception:
            pass

    config_dir = Path.home() / ".config" / "fontconfig"
    config_dir.mkdir(parents=True, exist_ok=True)
    conf_file = config_dir / "fonts.conf"

    xml_lines = [
        '<?xml version="1.0"?>',
        '<!DOCTYPE fontconfig SYSTEM "fonts.dtd">',
        '<fontconfig>',
        '  <include ignore_missing="yes">/etc/fonts/fonts.conf</include>',
        f'  <dir>{escape(str(STATIC_FONTS_DIR))}</dir>',
        f'  <dir>{escape(str(user_fonts))}</dir>',
        f'  <dir>{escape(str(user_share_fonts))}</dir>',
        '',
        '  <!-- Aliases para direcionar fontes PostScript para as fontes reais -->',
    ]

    sans_family_maps = [
        ("ArialMT", ["Arial", "Liberation Sans", "DejaVu Sans", "sans-serif"]),
        ("Arial", ["Arial", "Liberation Sans", "DejaVu Sans", "sans-serif"]),
        ("Verdana-Bold", ["Verdana", "DejaVu Sans", "sans-serif"]),
        ("Verdana", ["Verdana", "DejaVu Sans", "Liberation Sans", "sans-serif"]),
        ("Helvetica", ["Arial", "Liberation Sans", "sans-serif"]),
        ("Calibri", ["Calibri", "Carlito", "Liberation Sans", "sans-serif"]),
        ("Tahoma", ["Tahoma", "DejaVu Sans", "sans-serif"]),
        ("Segoe UI", ["Segoe UI", "DejaVu Sans", "sans-serif"]),
    ]

    for source_font, target_list in sans_family_maps:
        xml_lines.append('  <alias>')
        xml_lines.append(f'    <family>{escape(source_font)}</family>')
        xml_lines.append('    <prefer>')
        for tgt in target_list:
            xml_lines.append(f'      <family>{escape(tgt)}</family>')
        xml_lines.append('    </prefer>')
        xml_lines.append('  </alias>')

    xml_lines.extend([
        '  <!-- Redirecionamento global: impede que Sans-serif caia em Serif -->',
        '  <match target="pattern">',
        '    <test qual="all" name="family" compare="not_eq"><string>serif</string></test>',
        '    <test qual="all" name="family" compare="not_eq"><string>monospace</string></test>',
        '    <test qual="all" name="family" compare="not_eq"><string>sans-serif</string></test>',
        '    <edit name="family" mode="append" binding="weak">',
        '      <string>sans-serif</string>',
        '    </edit>',
        '  </match>',
        '</fontconfig>'
    ])

    conf_file.write_text("\n".join(xml_lines), encoding="utf-8")

    env = os.environ.copy()
    env["FONTCONFIG_FILE"] = str(conf_file)
    env["FONTCONFIG_PATH"] = str(config_dir)
    env["SAL_VCL_FONTPATH"] = f"{STATIC_FONTS_DIR}:{user_fonts}:{user_share_fonts}"
    return env

# ---------------------------------------------------------------------------
# REGISTRO DE SUBSTITUIÇÃO INTERNO DO LIBREOFFICE
# ---------------------------------------------------------------------------
def _build_lo_registry_substitutions():
    rules = [
        ("ArialMT", "Arial"),
        ("Verdana-Bold", "Verdana"),
        ("Verdana", "Verdana"),
        ("Helvetica", "Arial"),
        ("Calibri", "Calibri"),
        ("Tahoma", "DejaVu Sans"),
        ("TimesNewRomanPSMT", "Times New Roman"),
        ("CourierNewPSMT", "Courier New"),
    ]
    items = [
        '<?xml version="1.0" encoding="UTF-8"?>',
        '<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">',
        '<item oor:path="/org.openoffice.Office.Common/Font/Substitution"><prop oor:name="Replacement" oor:op="fuse"><value>true</value></prop></item>',
    ]
    for i, (replace_f, sub_f) in enumerate(rules):
        items.append(
            f'<item oor:path="/org.openoffice.Office.Common/Font/Substitution/FontPairs"><node oor:name="_{i}" oor:op="replace">'
            f'<prop oor:name="Always" oor:op="fuse"><value>true</value></prop>'
            f'<prop oor:name="OnScreenOnly" oor:op="fuse"><value>false</value></prop>'
            f'<prop oor:name="ReplaceFont" oor:op="fuse"><value>{escape(replace_f)}</value></prop>'
            f'<prop oor:name="SubstituteFont" oor:op="fuse"><value>{escape(sub_f)}</value></prop>'
            '</node></item>'
        )
    items.append("</oor:items>")
    return "\n".join(items)

def inject_lo_profile_settings(profile_dir: Path):
    try:
        profile_dir.mkdir(parents=True, exist_ok=True)
        (profile_dir / "registrymodifications.xcu").write_text(_build_lo_registry_substitutions(), encoding="utf-8")
    except OSError:
        pass

# ---------------------------------------------------------------------------
# PIPELINE DE CONVERSÃO PARA PDF
# ---------------------------------------------------------------------------
def run_lo_subprocess_with_backoff(cmd_args, env, max_retries=3, base_delay=0.5, max_delay=3.0):
    for attempt in range(max_retries):
        try:
            result = subprocess.run(
                cmd_args,
                capture_output=True,
                text=True,
                timeout=120,
                env=env,
            )
            if result.returncode == 0:
                return result
        except (subprocess.TimeoutExpired, OSError):
            pass

        if attempt < max_retries - 1:
            calculated_delay = min(max_delay, base_delay * (2 ** attempt))
            jitter = random.uniform(0, 0.3)
            time.sleep(calculated_delay + jitter)

    return None

def convert_to_pdf(input_file, output_dir):
    input_path = Path(input_file)
    profile_dir = Path(tempfile.gettempdir()) / f"lo_profile_{uuid.uuid4().hex}"
    ext = input_path.suffix.lower()

    try:
        # Pre-processamento inteligente de DOCX e XLSX
        if ext in [".docx", ".doc"]:
            sanitized_file = Path(tempfile.gettempdir()) / f"sanitized_{uuid.uuid4().hex}.docx"
            sanitize_docx_xml(str(input_path), str(sanitized_file))
            target_input = sanitized_file
        elif ext == ".xlsx":
            sanitized_file = Path(tempfile.gettempdir()) / f"sanitized_{uuid.uuid4().hex}.xlsx"
            sanitize_xlsx_page_setup(str(input_path), str(sanitized_file))
            target_input = sanitized_file
        else:
            sanitized_file = None
            target_input = input_path

        inject_lo_profile_settings(profile_dir)
        env = prepare_font_environment()

        result = None
        for cmd in ("soffice", "libreoffice"):
            cmd_args = [
                cmd,
                "--headless",
                "--norestore",
                f"-env:UserInstallation=file://{profile_dir}",
                "--convert-to", "pdf",
                "--outdir", str(output_dir),
                str(target_input),
            ]
            result = run_lo_subprocess_with_backoff(cmd_args, env=env)
            if result and result.returncode == 0:
                break

        if result is None or result.returncode != 0:
            error_msg = result.stderr.strip() if result and result.stderr else "Erro na conversão"
            st.error(f"❌ Erro na conversão: {error_msg}")
            return None

        pdf_generated = Path(output_dir) / (target_input.stem + ".pdf")
        final_pdf = Path(output_dir) / (input_path.stem + ".pdf")

        if pdf_generated.exists() and pdf_generated != final_pdf:
            pdf_generated.rename(final_pdf)

        if final_pdf.exists() and final_pdf.stat().st_size > 0:
            return str(final_pdf)

        return None

    except Exception as e:
        st.error(f"❌ Erro ao converter: {str(e)}")
        return None
    finally:
        shutil.rmtree(profile_dir, ignore_errors=True)
        if 'sanitized_file' in locals() and sanitized_file and sanitized_file.exists():
            try:
                sanitized_file.unlink()
            except OSError:
                pass

# ---------------------------------------------------------------------------
# EXIBIÇÃO DO PDF NO NAVEGADOR
# ---------------------------------------------------------------------------
def _is_blank_page(page) -> bool:
    """Página é 'em branco' só se não tem NADA: sem texto, imagem ou traço.
    Conservador de propósito — uma página com rodapé/número não é pulada."""
    if page.get_text("text").strip():
        return False
    if page.get_images():
        return False
    try:
        if page.get_drawings():
            return False
    except Exception:
        pass
    return True


def _pdf_bytes_sem_paginas_vazias(pdf_path: str) -> bytes:
    """Devolve os bytes do PDF sem páginas totalmente vazias (ex.: parágrafo
    final que o Office empurra para uma 2ª folha). Usa PyMuPDF só para APAGAR
    páginas — NÃO rasteriza (o desenho fica com o navegador, que respeita as
    fontes). Mantém pelo menos uma página."""
    import fitz  # PyMuPDF

    doc = fitz.open(pdf_path)
    try:
        keep = [i for i in range(doc.page_count) if not _is_blank_page(doc[i])]
        if not keep:
            keep = [0]  # nunca deixar zero páginas
        if len(keep) < doc.page_count:
            doc.select(keep)  # mantém só as não-vazias (API inequívoca)
        return doc.tobytes()
    finally:
        doc.close()


@st.cache_data(show_spinner=False)
def documento_em_pdf(file_bytes: bytes, filename: str) -> bytes | None:
    """Converte o arquivo em bytes de PDF (limpo de páginas vazias), UMA vez por
    arquivo. Cacheado pelos bytes+nome: mudar o zoom NÃO reconverte (senão o
    LibreOffice rodaria de novo a cada clique)."""
    ext = Path(filename).suffix.lower()
    with tempfile.TemporaryDirectory() as temp_dir:
        input_path = Path(temp_dir) / filename
        input_path.write_bytes(file_bytes)
        if ext == ".pdf":
            pdf_path = str(input_path)
        else:
            pdf_path = convert_to_pdf(str(input_path), temp_dir)
            if pdf_path is None:
                return None
        return _pdf_bytes_sem_paginas_vazias(pdf_path)


# Visualizador próprio (HTML/JS): páginas como imagem num contêiner com
# `overflow:auto` (scroll horizontal E vertical GARANTIDOS por CSS) + um zoom
# FLUTUANTE que eu controlo (−, %, +, Ajustar à largura, e Ctrl+roda). Não
# depende do componente de PDF, que não rolava na horizontal no iframe embutido.
_VIEWER_HEAD = """<style>
html,body{margin:0;height:100%;font-family:system-ui,-apple-system,Segoe UI,sans-serif}
#wrap{height:100%;overflow:auto;background:#f4f4f4;padding:12px;box-sizing:border-box}
#pages{visibility:hidden}
#pages img{display:block;margin:0 auto 14px auto;max-width:none;box-shadow:0 1px 8px rgba(0,0,0,.2)}
#zoom{position:fixed;top:10px;right:16px;display:flex;gap:2px;align-items:center;
background:rgba(32,32,36,.92);color:#fff;border-radius:22px;padding:5px 8px;
font-size:13px;z-index:20;box-shadow:0 2px 8px rgba(0,0,0,.3)}
#zoom button{background:none;border:0;color:#fff;font-size:17px;line-height:1;cursor:pointer;
padding:3px 9px;border-radius:8px}
#zoom button:hover{background:rgba(255,255,255,.18)}
#pct{min-width:46px;text-align:center;font-variant-numeric:tabular-nums}
</style>"""

_VIEWER_ZOOM = """<div id="zoom">
<button id="zout" title="Reduzir">&minus;</button>
<span id="pct">100%</span>
<button id="zin" title="Ampliar">+</button>
<button id="zfit" title="Ajustar a largura">&#8596;</button>
</div>"""

_VIEWER_JS = """<script>
(function(){
var wrap=document.getElementById('wrap');
var pages=document.getElementById('pages');
var pct=document.getElementById('pct');
var imgs=[].slice.call(pages.querySelectorAll('img'));
var baseW=1, scale=1;
function apply(){var w=Math.round(baseW*scale);imgs.forEach(function(i){i.style.width=w+'px';});pct.textContent=Math.round(scale*100)+'%';}
function fit(){var avail=wrap.clientWidth-28;scale=Math.min(1,avail/baseW);if(!isFinite(scale)||scale<=0){scale=1;}apply();}
function ready(){baseW=Math.max.apply(null,imgs.map(function(i){return i.naturalWidth||0;}).concat([1]));pages.style.visibility='visible';fit();}
document.getElementById('zin').onclick=function(){scale=Math.min(6,scale*1.25);apply();};
document.getElementById('zout').onclick=function(){scale=Math.max(0.15,scale/1.25);apply();};
document.getElementById('zfit').onclick=fit;
wrap.addEventListener('wheel',function(e){if(e.ctrlKey){e.preventDefault();scale=Math.max(0.15,Math.min(6,scale*(e.deltaY<0?1.1:0.9)));apply();}},{passive:false});
var pend=imgs.filter(function(i){return !i.complete;}).length;
if(pend===0){ready();}else{imgs.forEach(function(i){var done=function(){pend--;if(pend===0){ready();}};i.addEventListener('load',done);i.addEventListener('error',done);});}
})();
</script>"""


def render_pdf(pdf_bytes: bytes):
    """Visualizador próprio: páginas como imagem (fontes do servidor já corretas
    → fiel) num contêiner com scroll horizontal e vertical + zoom flutuante que
    eu controlo. Para planilha em paisagem, dá para ampliar e rolar até a última
    coluna."""
    import base64
    import fitz  # PyMuPDF
    from streamlit.components.v1 import html as components_html

    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    try:
        imagens = []
        for page in doc:
            pix = page.get_pixmap(dpi=140)  # nítido; tamanho natural
            b64 = base64.b64encode(pix.tobytes("png")).decode("ascii")
            imagens.append('<img src="data:image/png;base64,' + b64 + '"/>')
    finally:
        doc.close()

    pagina = (
        _VIEWER_HEAD
        + '<div id="wrap"><div id="pages">'
        + "".join(imagens)
        + "</div></div>"
        + _VIEWER_ZOOM
        + _VIEWER_JS
    )
    components_html(pagina, height=820, scrolling=False)


# ---------------------------------------------------------------------------
# MAIN INTERFACE — LEITOR
# ---------------------------------------------------------------------------
def main():
    # `type=None` (padrão do st.file_uploader) aceita TUDO e — de propósito —
    # o Streamlit NÃO mostra a lista gigante de extensões (ela só aparece quando
    # `type` é informado). A caixa fica compacta dentro de uma coluna central.
    _, middle, _ = st.columns([1, 2, 1])
    with middle:
        uploaded_file = st.file_uploader(
            "Arraste e solte seu arquivo aqui",
            type=None,
            label_visibility="collapsed",
        )
        if uploaded_file is None:
            st.markdown(
                "<p style='text-align:center;color:#888;font-size:0.85rem;margin-top:0.4rem'>"
                "Word, Excel, PowerPoint, PDF e mais — abre direto no navegador."
                "</p>",
                unsafe_allow_html=True,
            )

    if uploaded_file is None:
        return

    if (uploaded_file.size / (1024 * 1024)) > 200:
        st.error("❌ Arquivo muito grande! Máximo: 200MB")
        st.stop()

    with st.spinner("Abrindo documento..."):
        # Cacheado por arquivo: só converte na 1ª vez; mudar o zoom reaproveita.
        pdf_bytes = documento_em_pdf(uploaded_file.getvalue(), uploaded_file.name)

    if pdf_bytes is None:
        st.error("❌ Não foi possível abrir este arquivo.")
        return

    render_pdf(pdf_bytes)


if __name__ == "__main__":
    main()
