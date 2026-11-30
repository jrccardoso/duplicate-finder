"""
common.py
---------
Código partilhado pelas ferramentas deste repositório (duplicate_finder.py e
small_files.py): percorrer diretorias, mover ficheiros para quarentena mantendo
a estrutura de pastas e formatar/ler os relatórios Excel.
"""

import os
import sys
import shutil
from datetime import datetime

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation


# Pastas de quarentena e relatórios criados pelas ferramentas deste repositório.
# São sempre ignorados na análise, para que uma nova execução não volte a
# encontrar ficheiros já movidos nem trate os próprios relatórios como dados.
QUARANTINE_DIR_NAMES = ("Quarentena_Duplicados", "Quarentena_Pequenos")
REPORT_PREFIXES      = ("relatorio_duplicados_", "relatorio_pequenos_")


def configure_console():
    """Garante que os emojis/acentos não rebentam na consola Windows (cp1252)."""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass


def format_size(size_bytes):
    """Converte bytes para formato legível."""
    for unit in ["B", "KB", "MB", "GB", "TB"]:
        if size_bytes < 1024:
            return f"{size_bytes:.2f} {unit}"
        size_bytes /= 1024
    return f"{size_bytes:.2f} PB"


# ── Análise de diretorias ────────────────────────────────────────────────────

def is_generated_report(fname):
    """True se o ficheiro é um relatório gerado por estas ferramentas
    (incluindo o ficheiro de bloqueio "~$..." que o Excel cria ao abri-lo)."""
    name = fname[2:] if fname.startswith("~$") else fname
    name = name.lower()
    return name.endswith(".xlsx") and name.startswith(REPORT_PREFIXES)


def iter_files(root_dir, exclude_dirs=()):
    """
    Percorre root_dir (e sub-pastas) e devolve (caminho, tamanho) de cada ficheiro.
    Salta as pastas em exclude_dirs, as pastas de quarentena e os relatórios
    gerados por estas ferramentas.
    """
    excluded = {os.path.normcase(os.path.abspath(d)) for d in exclude_dirs if d}
    quarantine_names = {os.path.normcase(n) for n in QUARANTINE_DIR_NAMES}

    for dirpath, dirnames, filenames in os.walk(root_dir):
        # Alterar dirnames no sítio impede o os.walk de entrar nessas pastas
        dirnames[:] = [
            d for d in dirnames
            if os.path.normcase(d) not in quarantine_names
            and os.path.normcase(os.path.abspath(os.path.join(dirpath, d))) not in excluded
        ]
        for fname in filenames:
            if is_generated_report(fname):
                continue
            fpath = os.path.join(dirpath, fname)
            try:
                size = os.path.getsize(fpath)
            except OSError:
                continue
            yield fpath, size


def scan_roots(root_dirs, exclude_dirs=()):
    """
    Percorre uma ou mais diretorias e devolve [(caminho, tamanho), ...].
    Se uma diretoria estiver dentro de outra, cada ficheiro conta uma só vez.
    """
    files, seen = [], set()
    for root_dir in root_dirs:
        print(f"\n🔍 A analisar: {root_dir}")
        count = 0
        for path, size in iter_files(root_dir, exclude_dirs):
            key = os.path.normcase(path)
            if key in seen:
                continue
            seen.add(key)
            files.append((path, size))
            count += 1
        print(f"   ✅ {count} ficheiros encontrados")

    print(f"\n📁 Total combinado: {len(files)} ficheiro(s) em {len(root_dirs)} diretoria(s)")
    return files


# ── Quarentena ───────────────────────────────────────────────────────────────

def common_base_dir(paths):
    """Pasta-mãe comum a todos os ficheiros, ou None se estiverem em discos diferentes."""
    dirs = {os.path.dirname(os.path.abspath(p)) for p in paths}
    if not dirs:
        return None
    try:
        return os.path.commonpath(list(dirs))
    except ValueError:  # discos diferentes (ex.: C:\ e D:\)
        return None


def quarantine_relpath(path, base_dir):
    """
    Caminho relativo com que o ficheiro fica guardado na quarentena.
    Mantém as sub-pastas a partir de base_dir. Se o ficheiro estiver fora de
    base_dir (ou noutro disco), usa o caminho completo com a letra do disco
    como primeira pasta (ex.: C:\\Pasta\\x.txt -> C\\Pasta\\x.txt).
    """
    path = os.path.abspath(path)
    if base_dir:
        try:
            rel = os.path.relpath(path, base_dir)
        except ValueError:
            rel = None
        if rel and rel != os.pardir and not rel.startswith(os.pardir + os.sep):
            return rel

    drive, tail = os.path.splitdrive(path)
    drive = drive.replace(":", "").strip("\\/").replace("\\", "_").replace("/", "_")
    return os.path.join(drive, tail.lstrip("\\/"))


def _unique_dest(dest):
    """Se dest já existir, acrescenta um sufixo numérico (_1, _2, ...) até ficar livre."""
    if not os.path.exists(dest):
        return dest
    base, ext = os.path.splitext(dest)
    n = 1
    while os.path.exists(f"{base}_{n}{ext}"):
        n += 1
    return f"{base}_{n}{ext}"


def quarantine_files(paths, quarantine_dir, base_dir=None):
    """
    Move os ficheiros para quarantine_dir, mantendo as sub-pastas relativas a
    base_dir (ver quarantine_relpath). Colisões de nome recebem um sufixo numérico.
    Devolve (moved, errors): moved = {origem: destino}, errors = [(origem, erro)].
    """
    moved, errors = {}, []
    print(f"\n📦 A mover para: {quarantine_dir}")
    for path in paths:
        if not os.path.exists(path):
            print(f"   ⚠️  Já não existe (ignorado): {path}")
            continue
        try:
            dest = _unique_dest(os.path.join(quarantine_dir, quarantine_relpath(path, base_dir)))
            os.makedirs(os.path.dirname(dest), exist_ok=True)
            shutil.move(path, dest)
            moved[path] = dest
            print(f"   ↪ {os.path.relpath(dest, quarantine_dir)}")
        except OSError as e:
            errors.append((path, str(e)))
            print(f"   ⚠️  Erro ao mover {path}: {e}")

    print(f"\n   ✅ {len(moved)} ficheiro(s) movido(s)" +
          (f" | ⚠️  {len(errors)} erro(s)" if errors else ""))
    return moved, errors


# ── Relatório Excel ──────────────────────────────────────────────────────────

HEADER_FILL = PatternFill("solid", start_color="1F4E79")
EDIT_FILL   = PatternFill("solid", start_color="FFF2CC")  # colunas editáveis ("Manter?", "Mover?")
HEADER_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=11)
BODY_FONT   = Font(name="Arial", size=10)
BOLD_FONT   = Font(name="Arial", bold=True, size=10)
CENTER      = Alignment(horizontal="center", vertical="center")
LEFT        = Alignment(horizontal="left", vertical="center", wrap_text=True)
thin_border = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin")
)


def style_cell(cell, font=None, fill=None, alignment=None, border=None):
    if font:      cell.font      = font
    if fill:      cell.fill      = fill
    if alignment: cell.alignment = alignment
    if border:    cell.border    = border


def report_path(directory, prefix):
    """Caminho do relatório: <directory>\\<prefix><data_hora>.xlsx"""
    return os.path.join(directory, f"{prefix}{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")


def write_summary_sheet(ws, title, metrics):
    """Preenche a folha "Resumo": título, data de geração e tabela Métrica/Valor."""
    ws.title = "Resumo"
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:D1")
    ws["A1"] = title
    style_cell(ws["A1"], font=Font(name="Arial", bold=True, size=16, color="1F4E79"), alignment=CENTER)
    ws.row_dimensions[1].height = 35

    ws.merge_cells("A2:D2")
    ws["A2"] = f"Gerado em: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}"
    style_cell(ws["A2"], font=Font(name="Arial", size=10, color="595959"), alignment=CENTER)
    ws.row_dimensions[2].height = 20

    # Linha 3 fica vazia; tabela a partir da linha 4
    for col, h in enumerate(["Métrica", "Valor"], 1):
        cell = ws.cell(row=4, column=col, value=h)
        style_cell(cell, font=HEADER_FONT, fill=HEADER_FILL, alignment=CENTER, border=thin_border)

    for i, (label, value) in enumerate(metrics, 5):
        ws[f"A{i}"] = label
        ws[f"B{i}"] = value
        style_cell(ws[f"A{i}"], font=BODY_FONT, alignment=LEFT,   border=thin_border)
        style_cell(ws[f"B{i}"], font=BOLD_FONT, alignment=CENTER, border=thin_border)

    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 30


def write_header_row(ws, headers):
    """Escreve e formata a linha de cabeçalhos (linha 1) e congela-a."""
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        style_cell(cell, font=HEADER_FONT, fill=HEADER_FILL, alignment=CENTER, border=thin_border)
    ws.row_dimensions[1].height = 22
    ws.freeze_panes = "A2"


def set_column_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def add_yes_no_validation(ws, title, prompt):
    """Cria um dropdown SIM/NÃO; as células são adicionadas depois com dv.add(cell)."""
    dv = DataValidation(type="list", formula1='"SIM,NÃO"', allow_blank=True)
    dv.promptTitle = title
    dv.prompt = prompt
    ws.add_data_validation(dv)
    return dv


def is_yes(value, accepted):
    """Interpreta o valor de uma coluna editável como "sim" (valores em `accepted`)."""
    if value is None:
        return False
    return str(value).strip().upper() in accepted


def load_details_sheet(excel_path, required):
    """
    Abre a folha "Detalhes" de um relatório e devolve (ws, header), em que
    header = {nome da coluna em minúsculas: índice 1-based}. Tolerante a
    colunas reordenadas; falha com ValueError se faltar alguma de `required`.
    """
    wb = load_workbook(excel_path, data_only=True)
    if "Detalhes" not in wb.sheetnames:
        raise ValueError("O Excel não tem uma folha 'Detalhes'. "
                         "Usa um relatório gerado por esta ferramenta.")
    ws = wb["Detalhes"]

    header = {}
    for col, cell in enumerate(ws[1], 1):
        if cell.value:
            header[str(cell.value).strip().lower()] = col

    missing = [h for h in required if h not in header]
    if missing:
        raise ValueError(f"Colunas em falta no Excel: {', '.join(missing)}. "
                         "O ficheiro tem de ser um relatório gerado por esta ferramenta.")
    return ws, header
