"""
small_files.py
--------------
Encontra os ficheiros com tamanho inferior a um limite em uma ou mais
diretorias (e sub-diretorias), gera um relatório Excel e move-os para uma
pasta de quarentena, mantendo as sub-pastas de origem.

Modos de utilização:

  1) ANÁLISE — gera o relatório Excel (com coluna editável "Mover?"):
        python small_files.py <dir1> [dir2 ...] --max-size <tamanho> [--quarantine <pasta>] [--move]

  2) APLICAR — lê um Excel já revisto e move os ficheiros marcados com SIM:
        python small_files.py --apply <relatorio.xlsx> [--quarantine <pasta>] [--dry-run]

O limite aceita as unidades B, KB, MB, GB e TB (base 1024), com ponto ou
vírgula decimal: 500, 500B, 10KB, 1.5MB, "1,5 MB". Só contam os ficheiros com
tamanho ESTRITAMENTE inferior ao limite.

Fluxo recomendado (revisão humana):
    a) Corre a análise (sem --move) para gerar o Excel.
    b) Abre o Excel, folha "Detalhes". Todos os ficheiros vêm marcados com SIM
       na coluna "Mover?"; muda para NÃO (ou apaga) nos que queres deixar no sítio.
    c) Corre com --apply <excel> (primeiro com --dry-run) para mover os marcados.

Exemplos:
    python small_files.py "C:\\Projetos\\Cliente" --max-size 10KB
    python small_files.py "C:\\Pasta1" "C:\\Pasta2" --max-size 1MB --move
    python small_files.py --apply "C:\\Projetos\\Cliente\\relatorio_pequenos_20250101_120000.xlsx" --dry-run

Dependências (instalar uma vez):
    pip install openpyxl
"""

import os
import re
import sys
import math
import argparse
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

from common import (
    configure_console, format_size, scan_roots, common_base_dir, quarantine_files,
    style_cell, report_path, write_summary_sheet, write_header_row, set_column_widths,
    add_yes_no_validation, is_yes, load_details_sheet,
    BODY_FONT, CENTER, LEFT, EDIT_FILL, thin_border,
)

configure_console()

QUARANTINE_NAME = "Quarentena_Pequenos"
REPORT_PREFIX   = "relatorio_pequenos_"

ROW_FILL = PatternFill("solid", start_color="FCE4D6")

# Valores aceites na coluna "Mover?" como "mover este ficheiro".
# (Não inclui "MANTER": nesta coluna seria ambíguo.)
MOVE_VALUES = {"SIM", "X", "YES", "TRUE", "1", "MOVER", "V", "✓"}

_UNITS = {
    "": 1, "B": 1,
    "K": 1024,     "KB": 1024,
    "M": 1024**2,  "MB": 1024**2,
    "G": 1024**3,  "GB": 1024**3,
    "T": 1024**4,  "TB": 1024**4,
}


# ── Utilitários ──────────────────────────────────────────────────────────────

def parse_size(text):
    """Converte '500', '10KB', '1.5MB' ou '1,5 MB' em bytes (para o argparse)."""
    m = re.fullmatch(r"\s*(\d+(?:[.,]\d+)?)\s*([A-Za-z]*)\s*", str(text))
    unit = m.group(2).upper() if m else None
    if unit not in _UNITS:
        raise argparse.ArgumentTypeError(
            f"tamanho inválido: '{text}'. Usa, por exemplo, 500B, 10KB, 1.5MB ou 2GB.")
    value = float(m.group(1).replace(",", ".")) * _UNITS[unit]
    if value <= 0:
        raise argparse.ArgumentTypeError("o tamanho tem de ser maior que zero.")
    # Arredonda para cima: "menos de 0.1KB" (102,4 B) inclui um ficheiro de 102 B
    return math.ceil(value)


# ── Lógica principal ─────────────────────────────────────────────────────────

def find_small_files(root_dirs, max_size, exclude_dirs=()):
    """Devolve [(caminho, tamanho)] dos ficheiros com tamanho < max_size, por caminho."""
    files = scan_roots(root_dirs, exclude_dirs)
    small = sorted(((p, s) for p, s in files if s < max_size), key=lambda f: f[0].lower())
    total = sum(s for _, s in small)
    print(f"   ✅ {len(small)} ficheiro(s) com menos de {format_size(max_size)} "
          f"({format_size(total)} no total)")
    return small


# ── Relatório Excel ──────────────────────────────────────────────────────────

def create_excel_report(small_files, output_path, moved_files, max_size):
    """Gera o relatório Excel com duas folhas: Resumo e Detalhes."""
    wb = Workbook()

    # ── Folha 1: Resumo ───────────────────────────────────────────────────
    write_summary_sheet(wb.active, "Relatório de Ficheiros Pequenos", [
        ("Limite (ficheiros com menos de)",     format_size(max_size)),
        ("Ficheiros encontrados abaixo do limite", len(small_files)),
        ("Espaço ocupado por estes ficheiros",  format_size(sum(s for _, s in small_files))),
        ("Ficheiros movidos para quarentena",   len(moved_files)),
    ])

    # ── Folha 2: Detalhes ─────────────────────────────────────────────────
    ws = wb.create_sheet("Detalhes")
    ws.sheet_view.showGridLines = False

    headers = ["Mover?", "Nome do Ficheiro", "Caminho Completo", "Tamanho",
               "Tamanho (bytes)", "Data de Modificação", "Estado"]
    write_header_row(ws, headers)
    COL_MOVER = 1

    dv = add_yes_no_validation(ws, "Mover ficheiro?",
        "SIM para mover este ficheiro para a quarentena; NÃO (ou vazio) para o deixar no sítio.")

    for row, (path, size) in enumerate(small_files, 2):
        try:
            mtime = datetime.fromtimestamp(os.path.getmtime(path)).strftime("%d/%m/%Y %H:%M")
        except OSError:
            mtime = "—"
        estado = "Movido para quarentena" if path in moved_files else "Por mover"

        values = ["SIM", os.path.basename(path), path, format_size(size), size, mtime, estado]
        for col, val in enumerate(values, 1):
            cell = ws.cell(row=row, column=col, value=val)
            fill = EDIT_FILL if col == COL_MOVER else ROW_FILL
            align = CENTER if col == COL_MOVER else LEFT
            style_cell(cell, font=BODY_FONT, fill=fill, alignment=align, border=thin_border)
        dv.add(ws.cell(row=row, column=COL_MOVER))
        ws.row_dimensions[row].height = 18

    set_column_widths(ws, [10, 35, 75, 12, 16, 22, 26])
    # Filtros no cabeçalho, para filtrar por pasta, extensão ou tamanho
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(small_files) + 1}"

    wb.save(output_path)
    print(f"\n📊 Relatório Excel guardado em: {output_path}")


# ── Aplicar decisões a partir do Excel ───────────────────────────────────────

def apply_from_excel(excel_path, quarantine_dir, dry_run=False):
    """Lê o Excel e move para quarentena os ficheiros marcados com SIM em "Mover?"."""
    print(f"\n📖 A ler decisões de: {excel_path}")
    ws, header = load_details_sheet(excel_path, ["caminho completo", "mover?"])
    c_path, c_move = header["caminho completo"], header["mover?"]

    all_paths, to_move = [], []
    for r in range(2, ws.max_row + 1):
        path = ws.cell(row=r, column=c_path).value
        if not path:
            continue
        path = str(path)
        all_paths.append(path)
        if is_yes(ws.cell(row=r, column=c_move).value, MOVE_VALUES):
            to_move.append(path)

    print(f"   ✅ {len(all_paths)} ficheiro(s) no relatório")
    print(f"\n📋 Resumo: mover {len(to_move)} | deixar no sítio {len(all_paths) - len(to_move)}")

    if not to_move:
        print("\nℹ️  Nenhum ficheiro marcado com SIM na coluna 'Mover?' — nada a mover.")
        return "nothing", {}

    if dry_run:
        print("\nℹ️  Modo simulação (--dry-run) — nada foi movido. Ficheiros que seriam movidos:")
        for p in to_move:
            print(f"   ↪ {p}")
        return "dry_run", {}

    moved, _ = quarantine_files(to_move, quarantine_dir, base_dir=common_base_dir(all_paths))
    return "ok", moved


# ── Entry point ───────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Move para quarentena os ficheiros abaixo de um tamanho, com relatório Excel."
    )
    parser.add_argument("roots", nargs="*",
        help="Uma ou mais diretorias a analisar. Ex: C:\\Pasta1 C:\\Pasta2")
    parser.add_argument("--max-size", type=parse_size, metavar="TAMANHO", default=None,
        help="Limite de tamanho: contam os ficheiros ESTRITAMENTE menores. "
             "Ex: 500B, 10KB, 1.5MB, 2GB (base 1024).")
    parser.add_argument("--quarantine", default=None,
        help=f"Pasta de quarentena. Por omissão: <primeira diretoria>\\{QUARANTINE_NAME}")
    parser.add_argument("--move", action="store_true",
        help="Move logo os ficheiros encontrados para quarentena. "
             "Sem esta flag só gera o relatório (modo seguro).")
    parser.add_argument("--apply", metavar="EXCEL", default=None,
        help="Lê um relatório Excel já revisto e move os ficheiros marcados com SIM "
             "na coluna 'Mover?'.")
    parser.add_argument("--dry-run", action="store_true",
        help="Com --apply: mostra o que seria movido, sem mover nada.")

    args = parser.parse_args()
    if args.dry_run and not args.apply:
        parser.error("--dry-run só funciona com --apply. Sem --move, a análise já não move nada.")

    # ── Modo APLICAR: executa a partir de um Excel revisto ────────────────
    if args.apply:
        excel_path = os.path.abspath(args.apply)
        if not os.path.isfile(excel_path):
            print(f"❌ Excel não encontrado: {excel_path}")
            sys.exit(1)
        quarantine_dir = args.quarantine or os.path.join(os.path.dirname(excel_path), QUARANTINE_NAME)
        try:
            status, _ = apply_from_excel(excel_path, quarantine_dir, dry_run=args.dry_run)
        except ValueError as e:
            print(f"❌ {e}")
            sys.exit(1)

        print("\n✅ Concluído!")
        if status == "ok":
            print(f"   Quarentena : {quarantine_dir}\n")
        sys.exit(0)

    # ── Modo ANÁLISE ──────────────────────────────────────────────────────
    if not args.roots:
        print("❌ Indica pelo menos uma diretoria a analisar, ou usa --apply <excel>.")
        parser.print_help()
        sys.exit(1)
    if args.max_size is None:
        print("❌ Indica o limite de tamanho com --max-size (ex.: --max-size 10KB).")
        sys.exit(1)

    roots = [os.path.abspath(r) for r in args.roots]
    for r in roots:
        if not os.path.isdir(r):
            print(f"❌ Diretoria não encontrada: {r}")
            sys.exit(1)

    quarantine_dir = os.path.abspath(args.quarantine or os.path.join(roots[0], QUARANTINE_NAME))
    output_path    = report_path(roots[0], REPORT_PREFIX)

    # 1. Scan (a quarentena e relatórios anteriores ficam de fora)
    small = find_small_files(roots, args.max_size, exclude_dirs=[quarantine_dir])

    if not small:
        print(f"\n✅ Nenhum ficheiro com menos de {format_size(args.max_size)}!")
        sys.exit(0)

    # 2. Mover (opcional)
    moved_files = {}
    if args.move:
        paths = [p for p, _ in small]
        moved_files, _ = quarantine_files(paths, quarantine_dir, base_dir=common_base_dir(paths))
    else:
        print("\nℹ️  Modo de leitura — nenhum ficheiro foi movido.")
        print("   Revê o Excel e usa --apply, ou adiciona --move para mover logo.")

    # 3. Relatório Excel
    create_excel_report(small, output_path, moved_files, args.max_size)

    print("\n✅ Concluído!")
    if args.move:
        print(f"   Quarentena : {quarantine_dir}")
    print(f"   Relatório  : {output_path}\n")


if __name__ == "__main__":
    main()
