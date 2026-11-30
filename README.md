# duplicate-finder

Ferramentas de linha de comandos para limpar pastas, com relatório Excel e pasta de quarentena (nada é apagado):

| Script | O que faz |
|---|---|
| [`duplicate_finder.py`](#utilização--duplicados) | Deteta ficheiros **duplicados** numa ou mais diretorias (e sub-diretorias) |
| [`small_files.py`](#utilização--ficheiros-pequenos) | Encontra os ficheiros **abaixo de um tamanho** (ex.: menos de 10 KB) |

![Python](https://img.shields.io/badge/python-3.12%2B-blue)
![Platform](https://img.shields.io/badge/plataforma-Windows-lightgrey)

## Funcionalidades

- 🔍 Analisa **múltiplas diretorias** em simultâneo, incluindo sub-pastas
- ⚡ Deteção de duplicados eficiente em duas fases: agrupa primeiro por **tamanho**, só calcula o **hash MD5** nos candidatos
- 📏 Filtro por **tamanho máximo** com unidades (`500B`, `10KB`, `1.5MB`, `2GB`)
- 📊 Gera um **relatório Excel** com duas folhas (Resumo + Detalhes) formatadas
- ✍️ **Coluna editável** (`Manter?` nos duplicados, `Mover?` nos ficheiros pequenos) — decides no Excel o que é movido
- ✅ Modo **`--apply`** — lê o Excel revisto e move só o que decidiste; com **`--dry-run`** mostra primeiro o que seria movido
- 📦 Move para uma **pasta de quarentena**, **mantendo as sub-pastas de origem**
- 🛡️ **Modo seguro por omissão** — sem a flag `--move`, nada é movido; apenas gera o relatório
- ♻️ Ignora as pastas de quarentena e os relatórios de execuções anteriores, por isso podes voltar a correr na mesma pasta

## Requisitos

- Python 3.12 ou superior
- [openpyxl](https://pypi.org/project/openpyxl/) (instalado via `requirements.txt`)

## Instalação

### Windows (rápido)

Executa o script de setup, que cria o ambiente virtual e instala as dependências:

```bash
setup.bat
```

### Manual (multiplataforma)

```bash
python -m venv venv
# Windows:
venv\Scripts\activate
# Linux/macOS:
source venv/bin/activate

pip install -r requirements.txt
```

## Utilização — duplicados

O `duplicate_finder.py` tem dois modos: **análise** (gera o Excel) e **aplicar** (lê o Excel preenchido e move).

```bash
# Modo análise
python duplicate_finder.py <dir1> [dir2 ...] [--quarantine <pasta>] [--move]

# Modo aplicar (a partir de um Excel revisto)
python duplicate_finder.py --apply <relatorio.xlsx> [--quarantine <pasta>] [--dry-run]
```

| Argumento | Descrição |
|---|---|
| `dir1 [dir2 ...]` | Uma ou mais diretorias a analisar (modo análise) |
| `--quarantine <pasta>` | Pasta de quarentena. Por omissão: `<primeira diretoria>\Quarentena_Duplicados` (análise) ou `<pasta do Excel>\Quarentena_Duplicados` (aplicar) |
| `--move` | Ativa a movimentação dos duplicados já na análise. Sem esta flag, apenas gera o relatório |
| `--apply <excel>` | Lê um relatório Excel já preenchido e move os não-mantidos para quarentena |
| `--dry-run` | Com `--apply`: valida e mostra o que seria movido, **sem mover nada** |

### Fluxo recomendado (revisão humana em 2 passos)

Este fluxo permite-te escolher manualmente qual das cópias fica como "original" antes de mover fosse o que for:

1. **Analisar** — gera o Excel (nada é movido):

   ```bash
   python duplicate_finder.py "C:\Pasta1" "C:\Pasta2"
   ```

2. **Rever no Excel** — abre o `.xlsx`, vai à folha **Detalhes** e, na coluna amarela **`Manter?`**, escreve `SIM` na linha da cópia que queres preservar em cada grupo. A cópia auto-detetada já vem com `SIM` — muda para a que preferires. Podes manter mais do que uma por grupo; tens de manter pelo menos uma.

3. **Aplicar** — lê o Excel e move as restantes para quarentena:

   ```bash
   # Simulação primeiro (recomendado): mostra o que seria movido
   python duplicate_finder.py --apply "C:\Pasta1\relatorio_duplicados_20250101_120000.xlsx" --dry-run

   # Execução real
   python duplicate_finder.py --apply "C:\Pasta1\relatorio_duplicados_20250101_120000.xlsx"
   ```

   Se algum grupo ficar sem nenhum `SIM`, o script **aborta e não move nada**, indicando os grupos por corrigir.

### Outros exemplos

Só gerar o relatório (modo seguro, nada é movido):

```bash
python duplicate_finder.py "C:\Projetos\Cliente"
```

Analisar e mover logo os duplicados (mantém o primeiro de cada grupo, sem revisão manual):

```bash
python duplicate_finder.py "C:\Pasta1" "C:\Pasta2" --quarantine "C:\Quarentena" --move
```

## Utilização — ficheiros pequenos

O `small_files.py` encontra os ficheiros com tamanho **estritamente inferior** a um limite e funciona com os mesmos dois modos.

```bash
# Modo análise
python small_files.py <dir1> [dir2 ...] --max-size <tamanho> [--quarantine <pasta>] [--move]

# Modo aplicar (a partir de um Excel revisto)
python small_files.py --apply <relatorio.xlsx> [--quarantine <pasta>] [--dry-run]
```

| Argumento | Descrição |
|---|---|
| `dir1 [dir2 ...]` | Uma ou mais diretorias a analisar (modo análise) |
| `--max-size <tamanho>` | Limite: contam os ficheiros com **menos** deste tamanho. Aceita `B`, `KB`, `MB`, `GB`, `TB` (base 1024), com ponto ou vírgula: `500`, `10KB`, `1.5MB`, `"1,5 MB"` |
| `--quarantine <pasta>` | Pasta de quarentena. Por omissão: `<primeira diretoria>\Quarentena_Pequenos` (análise) ou `<pasta do Excel>\Quarentena_Pequenos` (aplicar) |
| `--move` | Move logo todos os ficheiros encontrados. Sem esta flag, apenas gera o relatório |
| `--apply <excel>` | Lê um relatório Excel já revisto e move os ficheiros marcados com `SIM` |
| `--dry-run` | Com `--apply`: mostra o que seria movido, **sem mover nada** |

### Fluxo recomendado

1. **Analisar** — gera o Excel (nada é movido):

   ```bash
   python small_files.py "C:\Pasta1" --max-size 10KB
   ```

2. **Rever no Excel** — na folha **Detalhes**, todos os ficheiros vêm com `SIM` na coluna amarela **`Mover?`**. Muda para `NÃO` (ou apaga) nos que queres deixar no sítio. A coluna `Tamanho (bytes)` e os filtros do cabeçalho ajudam a ordenar e filtrar por pasta ou extensão.

3. **Aplicar** — move os marcados com `SIM` para quarentena:

   ```bash
   python small_files.py --apply "C:\Pasta1\relatorio_pequenos_20250101_120000.xlsx" --dry-run
   python small_files.py --apply "C:\Pasta1\relatorio_pequenos_20250101_120000.xlsx"
   ```

## Como funciona

1. **Scan** — percorre todas as diretorias indicadas (cada ficheiro conta uma só vez, mesmo que uma diretoria esteja dentro de outra). As pastas de quarentena (`Quarentena_Duplicados`, `Quarentena_Pequenos`) e os relatórios `relatorio_*.xlsx` de execuções anteriores são ignorados.
2. **Seleção**
   - *Duplicados:* agrupa por tamanho e só nos grupos com mais de um ficheiro calcula o hash MD5, confirmando duplicados reais sem processar ficheiros únicos.
   - *Ficheiros pequenos:* fica com os ficheiros abaixo de `--max-size`.
3. **Relatório** — cria um `.xlsx` com o resumo e o detalhe de cada ficheiro. Nos duplicados, a folha **Detalhes** inclui a coluna editável `Manter?` e uma coluna `Hash` que identifica os grupos de forma fiável no passo de aplicação.
4. **Quarentena** (opcional) — com `--move`, move os ficheiros para a pasta de quarentena. Nos duplicados, mantém sempre o primeiro ficheiro de cada grupo como original.
5. **Aplicar** (opcional) — com `--apply <excel>`, relê o relatório revisto e move o que foi decidido. Nos duplicados, valida que cada grupo tem pelo menos um `SIM` na coluna `Manter?` e agrupa pelo `Hash`, pelo que podes reordenar as linhas do Excel à vontade.

## Output

- **Relatório Excel:** `relatorio_duplicados_<timestamp>.xlsx` ou `relatorio_pequenos_<timestamp>.xlsx`, criado na primeira diretoria analisada.
- **Quarentena:** pasta `Quarentena_Duplicados` ou `Quarentena_Pequenos` com os ficheiros movidos, **na mesma estrutura de sub-pastas** que tinham (a partir da pasta comum a todos os ficheiros do relatório). Por exemplo, `C:\Pasta1\docs\a.txt` vai para `...\Quarentena_Pequenos\docs\a.txt`. Se já existir um ficheiro com o mesmo nome no destino, é acrescentado um sufixo numérico (`a_1.txt`).

## Estrutura do projeto

| Ficheiro | Conteúdo |
|---|---|
| `duplicate_finder.py` | Ferramenta de duplicados |
| `small_files.py` | Ferramenta de ficheiros pequenos |
| `common.py` | Código partilhado: análise de diretorias, quarentena e formatação/leitura do Excel |
| `setup.bat` | Cria o ambiente virtual e instala as dependências (Windows) |

## Contribuições

Contribuições são bem-vindas! Abre um _issue_ para reportar bugs ou sugerir melhorias,
ou envia um _pull request_.

## Licença

Distribuído sob a licença MIT. Ver [LICENSE](LICENSE) para mais detalhes.
