"""
duplicate_finder.py
-------------------
Encontra ficheiros duplicados em uma ou mais diretorias (e sub-diretorias),
gera um relatório Excel e move os duplicados para uma pasta de quarentena
(mantendo as sub-pastas de origem). O código partilhado está em common.py.

Modos de utilização:

  1) ANÁLISE — gera o relatório Excel (com coluna editável "Manter?"):
        python duplicate_finder.py <dir1> [dir2 ...] [--quarantine <pasta>] [--move]

  2) APLICAR — lê um Excel já preenchido e move os não-mantidos para quarentena:
        python duplicate_finder.py --apply <relatorio.xlsx> [--quarantine <pasta>] [--dry-run]

Fluxo recomendado (revisão humana):
    a) Corre a análise (sem --move) para gerar o Excel.
    b) Abre o Excel, folha "Detalhes", e marca SIM na coluna "Manter?" nas
       cópias que queres preservar (pelo menos uma por grupo; podes manter várias).
    c) Corre com --apply <excel> para mover as restantes para quarentena.
       Cada grupo é validado: se algum ficar sem nenhum SIM, nada é movido.

Exemplos:
    python duplicate_finder.py "C:\\Projetos\\Cliente"
    python duplicate_finder.py "C:\\Pasta1" "C:\\Pasta2"
    python duplicate_finder.py "C:\\Pasta1" "C:\\Pasta2" --quarantine "C:\\Quarentena" --move
    python duplicate_finder.py --apply "C:\\Pasta1\\relatorio_duplicados_20250101_120000.xlsx"
    python duplicate_finder.py --apply "C:\\...\\relatorio.xlsx" --dry-run

Dependências (instalar uma vez):
    pip install openpyxl
"""

import os
import sys
import hashlib
import argparse
from collections import defaultdict
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import PatternFill

from common import (
    configure_console, format_size, scan_roots, common_base_dir, quarantine_files,
    style_cell, report_path, write_summary_sheet, write_header_row, set_column_widths,
    add_yes_no_validation, is_yes, load_details_sheet,
    BODY_FONT, CENTER, LEFT, EDIT_FILL, thin_border,
)

configure_console()


# ── Utilitários ──────────────────────────────────────────────────────────────

def hash_file(path, chunk_size=8192):
    """Calcula o hash MD5 de um ficheiro."""
    h = hashlib.md5()
    try:
        with open(path, "rb") as f:
            while chunk := f.read(chunk_size):
                h.update(chunk)
        return h.hexdigest()
    except (PermissionError, OSError):
        return None


# ── Lógica principal ─────────────────────────────────────────────────────────

def scan_files(root_dirs, exclude_dirs=()):
    """
    Percorre uma ou mais diretorias e agrupa todos os ficheiros por tamanho.
    Ignora exclude_dirs, as pastas de quarentena e os relatórios gerados.
    """
    size_map = defaultdict(list)
    for path, size in scan_roots(root_dirs, exclude_dirs):
        size_map[size].append(path)
    return size_map


def find_duplicates(size_map):
    """
    Agrupa por tamanho primeiro (rápido), depois calcula hash
    apenas nos grupos com mais de 1 ficheiro (eficiente).
    """
    print("⚙️  A calcular hashes dos candidatos a duplicados...")
    hash_map = defaultdict(list)
    candidates = sum(len(v) for v in size_map.values() if len(v) > 1)
    processed = 0

    for paths in size_map.values():
        if len(paths) < 2:
            continue
        for path in paths:
            fhash = hash_file(path)
            if fhash:
                hash_map[fhash].append(path)
            processed += 1
            if processed % 50 == 0:
                print(f"   ... {processed}/{candidates} ficheiros processados")

    duplicates = {h: ps for h, ps in hash_map.items() if len(ps) > 1}
    total_dup_groups = len(duplicates)
    total_dup_files = sum(len(v) - 1 for v in duplicates.values())
    print(f"   ✅ {total_dup_groups} grupos de duplicados | {total_dup_files} ficheiros a remover")
    return duplicates


# ── Relatório Excel ──────────────────────────────────────────────────────────

ORIGINAL_FILL = PatternFill("solid", start_color="E2EFDA")
DUP_FILL      = PatternFill("solid", start_color="FCE4D6")

# Valores aceites na coluna "Manter?" como "manter este ficheiro"
KEEP_VALUES = {"SIM", "X", "YES", "TRUE", "1", "MANTER", "V", "✓"}


def create_excel_report(duplicates, output_path, moved_files):
    """Gera o relatório Excel com duas folhas: Resumo e Detalhes."""
    wb = Workbook()

    # ── Folha 1: Resumo ───────────────────────────────────────────────────
    total_groups    = len(duplicates)
    total_dup_files = sum(len(v) - 1 for v in duplicates.values())
    total_wasted    = sum(os.path.getsize(p) for paths in duplicates.values() for p in paths[1:] if os.path.exists(p))

    write_summary_sheet(wb.active, "Relatório de Ficheiros Duplicados", [
        ("Grupos de duplicados encontrados", total_groups),
        ("Ficheiros duplicados (a remover)", total_dup_files),
        ("Espaço desperdiçado",              format_size(total_wasted)),
        ("Ficheiros movidos para quarentena", len(moved_files)),
    ])

    # ── Folha 2: Detalhes ─────────────────────────────────────────────────
    ws = wb.create_sheet("Detalhes")
    ws.sheet_view.showGridLines = False

    write_header_row(ws, ["Grupo", "Manter?", "Tipo", "Nome do Ficheiro", "Caminho Completo",
                          "Tamanho", "Data de Modificação", "Estado", "Hash"])

    # Índice da coluna "Manter?" (1-based)
    COL_MANTER = 2

    # Dropdown SIM/NÃO na coluna "Manter?"
    dv = add_yes_no_validation(ws, "Manter ficheiro?",
        "Escreve SIM para manter este ficheiro; deixa vazio (ou NÃO) para mover.")

    row = 2
    for group_num, (fhash, paths) in enumerate(sorted(duplicates.items()), 1):
        for idx, path in enumerate(paths):
            tipo  = "✅ Original" if idx == 0 else "🔁 Duplicado"
            fill  = ORIGINAL_FILL if idx == 0 else DUP_FILL
            fname = os.path.basename(path)
            # Pré-preenche "SIM" na cópia auto-detetada como original
            manter = "SIM" if idx == 0 else ""

            try:
                size  = os.path.getsize(path) if os.path.exists(path) else 0
                mtime = datetime.fromtimestamp(os.path.getmtime(path)).strftime("%d/%m/%Y %H:%M") \
                        if os.path.exists(path) else "—"
            except OSError:
                size, mtime = 0, "—"

            estado = "Movido para quarentena" if path in moved_files else (
                     "Original (mantido)"     if idx == 0 else "Duplicado (não movido)")

            values = [group_num, manter, tipo, fname, path,
                      format_size(size), mtime, estado, fhash]
            for col, val in enumerate(values, 1):
                cell = ws.cell(row=row, column=col, value=val)
                # A coluna "Manter?" fica com fill amarelo para sinalizar que é editável
                cell_fill = EDIT_FILL if col == COL_MANTER else fill
                align = CENTER if col == COL_MANTER else LEFT
                style_cell(cell, font=BODY_FONT, fill=cell_fill, alignment=align, border=thin_border)

            dv.add(ws.cell(row=row, column=COL_MANTER))
            ws.row_dimensions[row].height = 18
            row += 1

        # Linha separadora entre grupos
        ws.append([])
        row += 1

    set_column_widths(ws, [8, 10, 14, 35, 65, 12, 22, 28, 34])

    wb.save(output_path)
    print(f"\n📊 Relatório Excel guardado em: {output_path}")


# ── Quarentena ───────────────────────────────────────────────────────────────

def move_to_quarantine(duplicates, quarantine_dir):
    """
    Move os duplicados (mantém sempre o primeiro de cada grupo) para a pasta de
    quarentena, mantendo as sub-pastas de origem.
    Devolve {origem: destino} dos ficheiros movidos.
    """
    to_move   = [p for paths in duplicates.values() for p in paths[1:]]  # índice 0 = "original"
    all_paths = [p for paths in duplicates.values() for p in paths]
    moved, _ = quarantine_files(to_move, quarantine_dir, base_dir=common_base_dir(all_paths))
    return moved


# ── Aplicar decisões a partir do Excel ───────────────────────────────────────

def read_decisions(excel_path):
    """
    Lê a folha 'Detalhes' do Excel e devolve os grupos com as decisões.
    Estrutura devolvida: { hash: [ {path, keep, group, row}, ... ] }
    """
    ws, header = load_details_sheet(excel_path, ["caminho completo", "hash", "manter?", "grupo"])

    c_path  = header["caminho completo"]
    c_hash  = header["hash"]
    c_keep  = header["manter?"]
    c_group = header["grupo"]

    groups = defaultdict(list)
    for r in range(2, ws.max_row + 1):
        path = ws.cell(row=r, column=c_path).value
        fhash = ws.cell(row=r, column=c_hash).value
        if not path or not fhash:  # linha separadora ou vazia
            continue
        groups[str(fhash)].append({
            "path":  str(path),
            "keep":  is_yes(ws.cell(row=r, column=c_keep).value, KEEP_VALUES),
            "group": ws.cell(row=r, column=c_group).value,
            "row":   r,
        })
    return groups


def validate_decisions(groups):
    """
    Garante que cada grupo tem PELO MENOS um ficheiro marcado para manter.
    Devolve a lista de grupos inválidos (vazia se tudo ok).
    """
    invalid = []
    for fhash, items in groups.items():
        if not any(it["keep"] for it in items):
            invalid.append((fhash, items))
    return invalid


def apply_from_excel(excel_path, quarantine_dir, dry_run=False):
    """Lê o Excel, valida as decisões e move os não-mantidos para quarentena."""
    print(f"\n📖 A ler decisões de: {excel_path}")
    groups = read_decisions(excel_path)

    total_files = sum(len(v) for v in groups.values())
    print(f"   ✅ {len(groups)} grupo(s) | {total_files} ficheiro(s) no relatório")

    # 1. Validação — nenhum grupo pode ficar sem "manter"
    invalid = validate_decisions(groups)
    if invalid:
        print(f"\n❌ Validação falhou: {len(invalid)} grupo(s) sem nenhum ficheiro marcado como 'manter':")
        for fhash, items in invalid:
            grp = items[0]["group"] if items else "?"
            print(f"   • Grupo {grp} (hash {fhash[:8]}…) — {len(items)} cópias, 0 marcadas com SIM")
            for it in items:
                print(f"       - {it['path']}")
        print("\n   Nenhum ficheiro foi movido. Corrige o Excel (marca SIM em pelo menos "
              "uma linha de cada grupo) e volta a correr.")
        return "invalid", []

    # 2. Recolhe o que vai ser movido (tudo o que não está marcado para manter)
    to_move = []
    for items in groups.values():
        for it in items:
            if not it["keep"]:
                to_move.append(it["path"])

    kept = total_files - len(to_move)
    print(f"\n📋 Resumo: manter {kept} | mover {len(to_move)}")

    if dry_run:
        print("\nℹ️  Modo simulação (--dry-run) — nada foi movido. Ficheiros que seriam movidos:")
        for p in to_move:
            print(f"   ↪ {p}")
        return "dry_run", []

    # 3. Mover para quarentena (mantendo as sub-pastas de origem)
    all_paths = [it["path"] for items in groups.values() for it in items]
    moved, _ = quarantine_files(to_move, quarantine_dir, base_dir=common_base_dir(all_paths))
    return "ok", moved


# ── Entry point ───────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Detetor de ficheiros duplicados com relatório Excel e quarentena."
    )
    parser.add_argument("roots", nargs="*",
        help="Uma ou mais diretorias a analisar. Ex: C:\\Pasta1 C:\\Pasta2")
    parser.add_argument("--quarantine", default=None,
        help="Pasta de quarentena. Por omissão: <primeira diretoria>\\Quarentena_Duplicados")
    parser.add_argument("--move", action="store_true",
        help="Ativa a movimentação dos duplicados para quarentena. "
             "Sem esta flag só gera o relatório (modo seguro).")
    parser.add_argument("--apply", metavar="EXCEL", default=None,
        help="Lê um relatório Excel já preenchido (coluna 'Manter?') e move os "
             "não-mantidos para quarentena. Valida que cada grupo tem pelo menos "
             "um ficheiro marcado com SIM.")
    parser.add_argument("--dry-run", action="store_true",
        help="Com --apply: valida e mostra o que seria movido, sem mover nada.")

    args = parser.parse_args()
    if args.dry_run and not args.apply:
        parser.error("--dry-run só funciona com --apply. Sem --move, a análise já não move nada.")

    # ── Modo APLICAR: executa a partir de um Excel preenchido ─────────────
    if args.apply:
        excel_path = os.path.abspath(args.apply)
        if not os.path.isfile(excel_path):
            print(f"❌ Excel não encontrado: {excel_path}")
            sys.exit(1)
        quarantine_dir = args.quarantine or os.path.join(
            os.path.dirname(excel_path), "Quarentena_Duplicados")
        try:
            status, moved = apply_from_excel(excel_path, quarantine_dir, dry_run=args.dry_run)
        except ValueError as e:
            print(f"❌ {e}")
            sys.exit(1)

        if status == "invalid":
            sys.exit(2)  # validação falhou — nada movido
        print("\n✅ Concluído!")
        if status == "ok":
            print(f"   Quarentena : {quarantine_dir}\n")
        sys.exit(0)

    # ── Modo ANÁLISE ──────────────────────────────────────────────────────
    if not args.roots:
        print("❌ Indica pelo menos uma diretoria a analisar, ou usa --apply <excel>.")
        parser.print_help()
        sys.exit(1)

    roots = [os.path.abspath(r) for r in args.roots]

    for r in roots:
        if not os.path.isdir(r):
            print(f"❌ Diretoria não encontrada: {r}")
            sys.exit(1)

    quarantine_dir = os.path.abspath(args.quarantine or os.path.join(roots[0], "Quarentena_Duplicados"))
    output_path    = report_path(roots[0], "relatorio_duplicados_")

    # 1. Scan (a quarentena e relatórios anteriores ficam de fora)
    size_map   = scan_files(roots, exclude_dirs=[quarantine_dir])

    # 2. Duplicados
    duplicates = find_duplicates(size_map)

    if not duplicates:
        print("\n✅ Nenhum ficheiro duplicado encontrado!")
        sys.exit(0)

    # 3. Mover (opcional)
    moved_files = {}
    if args.move:
        moved_files = move_to_quarantine(duplicates, quarantine_dir)
    else:
        print("\nℹ️  Modo de leitura — nenhum ficheiro foi movido.")
        print("   Para mover os duplicados, adiciona --move ao comando.")

    # 4. Relatório Excel
    create_excel_report(duplicates, output_path, moved_files)

    print("\n✅ Concluído!")
    if args.move:
        print(f"   Quarentena : {quarantine_dir}")
    print(f"   Relatório  : {output_path}\n")


if __name__ == "__main__":
    main()
