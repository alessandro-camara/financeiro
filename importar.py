"""
importar.py — Controle Financeiro Pessoal
==========================================
Coloque os arquivos na pasta entrada/ e execute:

    python importar.py

O script detecta automaticamente OFX e CSV, importa para o
Google Sheets e move os arquivos processados para processados/.

Estrutura de pastas:
    financeiro/
    ├── importar.py
    ├── credenciais.json
    ├── entrada/          ← coloque os arquivos aqui
    └── processados/      ← arquivos movidos após importar

As categorias e regras de classificação são lidas diretamente
do Google Sheets — sem precisar editar o script.

  • Resumo Anual  → define quais categorias/subcategorias existem
  • Aba Categorias → define as regras de classificação automática

Dependências:
    pip install gspread anthropic
"""

import re
import csv
import json
import hashlib
import shutil
from datetime import datetime, date
from pathlib import Path

import gspread

# ─────────────────────────────────────────────
#  CONFIGURAÇÕES — ajuste antes de rodar
# ─────────────────────────────────────────────
CREDENCIAIS_JSON  = "credenciais.json"
NOME_PLANILHA     = "2026 Meu Orçamento"
ANTHROPIC_KEY     = ""        # opcional — preencha para classificação por IA
PASTA_ENTRADA     = Path("entrada")
PASTA_PROCESSADOS = Path("processados")

# Lançamentos do OFX para IGNORAR (evita duplicidade com faturas)
IGNORAR_MEMO = [
    "PAGAMENTO EFETUADO",   # pagamento de fatura no CSV do cartão — ignorar
    "PAGAMENTO FAT",
]

# Dentro das FATURAS de cartão: linhas que são o pagamento da fatura anterior
# (crédito no cartão). Ignoradas — o pagamento já aparece no extrato da conta
# como "FATURA PAGA ..." (Transferência). "PAGAMENTO COM SALDO" é o texto do
# layout XLSX "fatura-paga-final ..." do Itaú (nov/2026).
PAGAMENTOS_FATURA_CARTAO = [
    "PAGAMENTO EFETUADO",
    "PAGAMENTO COM SALDO",
    "PAYMENT",
    "PGTO FAT",
]

# Lançamentos que são automaticamente classificados como Transferência
TRANSFERENCIAS_MEMO = [
    ("FATURA PAGA", "TRANSFERÊNCIAS", "Pagamento de fatura de cartão"),
]

# Nomes antigos de conta gravados na aba "Lançamentos Manuais" → nome usado
# como Origem pelo importador. Necessário para o lookup (data, valor, conta)
# casar com linhas gravadas antes da padronização do index.html.
ALIASES_CONTA = {
    "Cartão Itaú": "Fatura Itaú",
}

# Final do cartão (4 dígitos) → origem. Usado quando o nome do arquivo não
# cita o banco (ex.: "fatura-paga-final 0493-outubro2026.xlsx").
CARTOES_FINAL = {
    "0493": "Fatura Itaú",           # Personnalite Mult The Essential Mastercard
    "3373": "Fatura Pão de Açúcar",  # Pão De Açúcar Gold Mastercard
}

# Trecho do nome do cartão dentro da fatura → origem. Verificado em ordem
# (Pão de Açúcar antes, pois também é Mastercard emitido pelo Itaú).
CARTOES_TEXTO = [
    ("PÃO DE AÇÚCAR", "Fatura Pão de Açúcar"),
    ("PAO DE ACUCAR", "Fatura Pão de Açúcar"),
    ("PERSONNALITE",  "Fatura Itaú"),
    ("ITAÚ",          "Fatura Itaú"),
    ("ITAU",          "Fatura Itaú"),
]

# ─────────────────────────────────────────────
#  MESES
# ─────────────────────────────────────────────
MESES_NOME = {
    "janeiro": 1, "fevereiro": 2, "marco": 3,
    "abril": 4, "maio": 5, "junho": 6, "julho": 7,
    "agosto": 8, "setembro": 9, "outubro": 10,
    "novembro": 11, "dezembro": 12,
    "jan": 1, "fev": 2, "mar": 3, "abr": 4, "mai": 5, "jun": 6,
    "jul": 7, "ago": 8, "set": 9, "out": 10, "nov": 11, "dez": 12,
}

# ─────────────────────────────────────────────
#  DETECÇÃO DE ORIGEM PELO NOME DO ARQUIVO
# ─────────────────────────────────────────────

def origem_pelo_nome(filepath: Path) -> str:
    nome = filepath.stem.lower()
    nome = (nome
        .replace("ã","a").replace("â","a").replace("á","a").replace("à","a")
        .replace("é","e").replace("ê","e")
        .replace("í","i").replace("î","i")
        .replace("õ","o").replace("ô","o").replace("ó","o")
        .replace("ú","u").replace("û","u")
        .replace("ç","c"))
    nome = re.sub(r"[_\-]+", " ", nome)
    nome = re.sub(r"\b\d{6,}\b", "", nome).strip()

    # final do cartão no nome (ex.: "fatura paga final 0493 outubro2026")
    m = re.search(r"final\s*(\d{4})(?!\d)", nome)
    if m and m.group(1) in CARTOES_FINAL:
        return CARTOES_FINAL[m.group(1)]

    MAPEAMENTO = [
        (["extrato", "conta corrente"],  "Conta Corrente Itaú"),
        (["extrato"],                    "Conta Corrente Itaú"),
        (["conta corrente"],             "Conta Corrente Itaú"),
        (["acucar"],                     "Fatura Pão de Açúcar"),
        (["fatura", "itau"],             "Fatura Itaú"),
        (["itau"],                       "Fatura Itaú"),
        (["nubank"],                     "Fatura Nubank"),
        (["bradesco"],                   "Fatura Bradesco"),
        (["santander"],                  "Fatura Santander"),
        (["inter"],                      "Fatura Inter"),
        (["c6"],                         "Fatura C6"),
        (["xp"],                         "Fatura XP"),
        (["fatura"],                     f"Fatura ({filepath.stem})"),
    ]
    for palavras, origem in MAPEAMENTO:
        if all(p in nome for p in palavras):
            return origem
    return "Outros"


# ─────────────────────────────────────────────
#  MÊS DE REFERÊNCIA DO ARQUIVO
# ─────────────────────────────────────────────

def mes_referencia_arquivo(filepath: Path):
    nome = filepath.stem.lower()
    nome = re.sub(r"[_\-]+", " ", nome)
    nome = re.sub(r"\b\d{6,}\b", "", nome)
    # sem \b: o ano pode vir grudado no mês (ex.: "outubro2026")
    ano_match = re.search(r"(?<!\d)(20\d{2})(?!\d)", nome)
    ano = int(ano_match.group(1)) if ano_match else datetime.now().year
    for nome_mes, num_mes in MESES_NOME.items():
        if nome_mes in nome:
            return (ano, num_mes)
    mes_match = re.search(r"\b(0?[1-9]|1[0-2])\b", nome)
    if mes_match:
        return (ano, int(mes_match.group(1)))
    return None


def origem_pelo_conteudo(linhas_texto, padrao: str) -> str:
    """
    Procura o nome do cartão no cabeçalho da fatura (antes da tabela de
    lançamentos) e devolve a origem. Ex.: "Pão De Açúcar Gold Mastercard -
    final 3373" → "Fatura Pão de Açúcar". Se não reconhecer, devolve `padrao`
    (a origem deduzida pelo nome do arquivo).
    """
    for texto in linhas_texto:
        up = texto.upper()
        for trecho, origem in CARTOES_TEXTO:
            if trecho in up:
                return origem
        m = re.search(r"FINAL\s*(\d{4})(?!\d)", up)
        if m and m.group(1) in CARTOES_FINAL:
            return CARTOES_FINAL[m.group(1)]
    return padrao


def ajustar_mes(data, mes_ref):
    if not mes_ref:
        return data
    ano_ref, num_mes_ref = mes_ref
    ref = date(ano_ref, num_mes_ref, 1)
    data_inicio = date(data.year, data.month, 1)
    if data_inicio < ref:
        return ref
    return data


# ─────────────────────────────────────────────
#  LEITURA DE ARQUIVOS
# ─────────────────────────────────────────────

def parse_ofx(filepath: Path) -> list[dict]:
    with open(filepath, encoding="latin-1", errors="replace") as f:
        content = f.read()
    transacoes = []
    blocos = re.findall(r"<STMTTRN>(.*?)</STMTTRN>", content, re.DOTALL)
    for bloco in blocos:
        def get(tag):
            m = re.search(rf"<{tag}>(.*?)(?:<|\n)", bloco)
            return m.group(1).strip() if m else ""
        fitid     = get("FITID")
        memo      = get("MEMO").strip()
        valor_str = get("TRNAMT").replace(",", ".")
        dt_str    = get("DTPOSTED")[:8]
        try:
            valor = float(valor_str)
            data  = datetime.strptime(dt_str, "%Y%m%d").date()
        except ValueError:
            continue
        transacoes.append({
            "data": data, "descricao": memo,
            "valor": valor, "origem": "Conta Corrente Itaú", "fitid": fitid,
        })
    return transacoes


def parse_csv_cartao(filepath: Path, origem: str = "Cartão", mes_ref=None) -> list[dict]:
    transacoes = []
    with open(filepath, encoding="utf-8-sig", errors="replace") as f:
        reader = csv.DictReader(f)
        for row in reader:
            row = {k.strip().lower(): v.strip() for k, v in row.items()}
            data_val  = row.get("data") or row.get("date") or ""
            desc_val  = (row.get("lançamento") or row.get("lancamento")
                         or row.get("descrição") or row.get("descricao") or "")
            valor_val = row.get("valor") or row.get("value") or "0"
            if not data_val or not desc_val:
                continue
            data = None
            for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
                try:
                    data = datetime.strptime(data_val, fmt).date()
                    break
                except ValueError:
                    continue
            if not data:
                continue
            valor_str = valor_val.replace("R$", "").strip()
            if "," in valor_str and "." in valor_str:
                valor_str = valor_str.replace(".", "").replace(",", ".")
            elif "," in valor_str:
                valor_str = valor_str.replace(",", ".")
            try:
                valor = float(valor_str)
            except ValueError:
                continue
            if valor <= 0:
                continue
            desc_up = desc_val.upper()
            if any(p in desc_up for p in PAGAMENTOS_FATURA_CARTAO):
                continue
            data_original = data  # data real da compra (lookup em Lançamentos Manuais)
            data = ajustar_mes(data, mes_ref)
            transacoes.append({
                "data": data, "data_original": data_original,
                "descricao": desc_val.strip(),
                "valor": -valor, "origem": origem, "fitid": None,
            })
    return transacoes


def parse_pdf_naja(filepath: Path, data_minima=None) -> list[dict]:
    """
    Lê o relatório de Fechamento de Conta Financeira (Fortes AG).
    Regra: saída da empresa = receita do usuário; entrada = despesa.
    Só importa lançamentos L- (contábeis); ignora T- (transferências bancárias).
    """
    try:
        import pdfplumber
    except ImportError:
        print("  ⚠ pdfplumber não instalado. Execute: pip install pdfplumber")
        return []

    with pdfplumber.open(str(filepath)) as pdf:
        texto = "\n".join(p.extract_text() or "" for p in pdf.pages)

    def parse_valor(s):
        s = s.strip().replace(".", "").replace(",", ".")
        if s.startswith("(") and s.endswith(")"):
            try:
                return -float(s[1:-1])
            except:
                return 0.0
        try:
            return float(s)
        except:
            return 0.0

    RE_DATA   = re.compile(r"^Data:\s*(\d{2}/\d{2}/\d{4})")
    RE_LANCTO = re.compile(
        r"^L\s*-\s*\d+\s+(.+?)\s+"
        r"([\d.]+,\d{2}|\([\d.,]+\))\s+"
        r"([\d.]+,\d{2}|\([\d.,]+\))\s+"
        r"([\d.]+,\d{2}|\([\d.,]+\))$"
    )
    RE_OBS  = re.compile(r"^Obs:\s*(.+)$")
    RE_SKIP = re.compile(
        r"^(Total da|Conta:|Fecha|Licenc|Empre|Estab|Conta\(s\)|"
        r"Período|Imprimir|Data Mov|segunda|terça|quarta|quinta|"
        r"sexta|sábado|domingo)",
        re.IGNORECASE
    )
    # referência de mês/ano dentro do Obs (ex: "Abril/2026", "2026.04") — a Naja
    # às vezes corrige esse texto num relatório gerado no mês seguinte para o
    # mesmo lançamento (mesma data, mesmo valor); removê-la do Obs usado na
    # deduplicação evita reimportar o mesmo lançamento como novo
    RE_MES_ANO_OBS = re.compile(
        r"\b(janeiro|fevereiro|mar[çc]o|abril|maio|junho|julho|agosto|"
        r"setembro|outubro|novembro|dezembro)\b\.?\s*/?\s*\d{4}(?:\.\d{2})?",
        re.IGNORECASE,
    )

    transacoes = []
    data_atual = None
    ultimo_idx = None

    for linha in texto.splitlines():
        linha = linha.strip()
        if not linha:
            continue

        m = RE_DATA.match(linha)
        if m:
            data_atual = datetime.strptime(m.group(1), "%d/%m/%Y").date()
            ultimo_idx = None
            continue

        if RE_SKIP.match(linha):
            continue

        m = RE_LANCTO.match(linha)
        if m and data_atual:
            if data_minima and data_atual < data_minima:
                ultimo_idx = None
                continue

            descricao = m.group(1).strip()
            entrada   = parse_valor(m.group(2))
            saida     = parse_valor(m.group(3))

            if saida > 0:
                valor = saida       # receita
            elif entrada > 0:
                valor = -entrada    # despesa
            else:
                ultimo_idx = None
                continue

            transacoes.append({
                "data":            data_atual,
                "descricao":       descricao,
                "descricao_dedup": descricao,  # sem o Obs — o Obs pode ser corrigido
                                                # entre gerações do relatório (ex: mês
                                                # errado) e não deve gerar duplicidade
                "valor":     valor,
                "origem":    "Naja",
                "fitid":     None,
            })
            ultimo_idx = len(transacoes) - 1
            continue

        m = RE_OBS.match(linha)
        if m and ultimo_idx is not None:
            obs = m.group(1).strip()
            obs_dedup = RE_MES_ANO_OBS.sub("", obs)
            transacoes[ultimo_idx]["descricao"] += " - " + obs
            transacoes[ultimo_idx]["descricao_dedup"] += " - " + obs_dedup
            ultimo_idx = None

    return transacoes


def parse_xlsx_pao_acucar(filepath: Path, origem: str, mes_ref=None) -> list[dict]:
    """
    Lê fatura do Pão de Açúcar em XLSX.
    Dados a partir da linha com cabeçalho: Data | Lançamento | Parcelamento | Valor
    Ignora pagamentos (valor negativo).
    """
    try:
        import openpyxl
        wb = openpyxl.load_workbook(str(filepath), read_only=True, data_only=True)
        ws = wb.active
    except Exception as e:
        print(f"  ⚠ Erro ao ler XLSX: {e}")
        return []

    transacoes = []
    lendo = False
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    cabecalho_txt = []  # linhas antes da tabela — usadas para achar o cartão

    for row in rows:
        cells = [str(c).strip() if c is not None else "" for c in row]

        # detecta linha de cabeçalho
        if not lendo:
            if any("Data" in c or "data" in c for c in cells) and any("Valor" in c or "valor" in c for c in cells):
                lendo = True
                origem = origem_pelo_conteudo(cabecalho_txt, origem)
            else:
                cabecalho_txt.append(" ".join(cells))
            continue

        # para ao encontrar subtotal ou linha vazia
        if not any(cells) or any("Subtotal" in c or "subtotal" in c or "SUBTOTAL" in c for c in cells):
            continue

        # col B = data, col C = lançamento, col E = valor
        if len(row) < 5:
            continue
        data_val  = row[1]
        desc_val  = str(row[2]).strip() if row[2] else ""
        valor_val = row[4]

        if not data_val or not desc_val or valor_val is None:
            continue

        # parse data
        from datetime import datetime as dt
        if hasattr(data_val, 'date'):
            data = data_val.date()
        else:
            try:
                data = dt.strptime(str(data_val).strip(), "%d/%m/%Y").date()
            except:
                continue

        try:
            valor = float(str(valor_val).replace(",", "."))
        except:
            continue

        # ignora apenas pagamento de fatura — estornos (negativos) são importados
        if valor == 0:
            continue
        if any(p in desc_val.upper() for p in PAGAMENTOS_FATURA_CARTAO):
            continue

        data_original = data  # data real da compra (lookup em Lançamentos Manuais)
        data = ajustar_mes(data, mes_ref)
        transacoes.append({
            "data":      data,
            "data_original": data_original,
            "descricao": desc_val,
            "valor":     -valor,
            "origem":    origem,
            "fitid":     None,
        })

    return transacoes


def parse_xls_itau(filepath: Path, origem: str, mes_ref=None) -> list[dict]:
    """
    Lê fatura do Itaú em XLS.
    Dados após linha de cabeçalho: data | lançamento | | valor
    """
    try:
        import xlrd
        wb = xlrd.open_workbook(str(filepath))
        ws = wb.sheet_by_index(0)
    except ImportError:
        print("  ⚠ xlrd não instalado. Execute: pip install xlrd")
        return []
    except Exception as e:
        print(f"  ⚠ Erro ao ler XLS: {e}")
        return []

    from datetime import datetime as dt
    import xlrd as _xlrd

    transacoes = []
    lendo = False
    cabecalho_txt = []  # linhas antes da tabela — usadas para achar o cartão
    origem_detectada = False

    for i in range(ws.nrows):
        row = ws.row_values(i)
        cells = [str(c).strip() for c in row]

        # detecta linha de cabeçalho: "data", "lançamento", "valor"
        if not lendo:
            if cells[0].lower() in ("data",) and any("valor" in c.lower() for c in cells):
                lendo = True
                if not origem_detectada:
                    origem = origem_pelo_conteudo(cabecalho_txt, origem)
                    origem_detectada = True
            else:
                cabecalho_txt.append(" ".join(cells))
            continue

        # para em linha totalmente vazia ou com "total"
        if not any(c for c in cells):
            continue
        if any("total" in c.lower() for c in cells if c):
            lendo = False
            continue

        data_val  = row[0]
        desc_val  = str(row[1]).strip() if row[1] else ""
        valor_val = row[3] if len(row) > 3 else None

        if not data_val or not desc_val or valor_val is None or valor_val == "":
            continue

        # parse data — pode ser string "DD/MM/YYYY" ou serial do Excel
        data = None
        if isinstance(data_val, float):
            try:
                data = _xlrd.xldate_as_datetime(data_val, wb.datemode).date()
            except:
                pass
        if data is None:
            for fmt in ("%Y-%m-%d", "%d/%m/%Y"):
                try:
                    data = dt.strptime(str(data_val).strip(), fmt).date()
                    break
                except:
                    pass
        if data is None:
            continue

        try:
            valor = float(str(valor_val).replace(",", "."))
        except:
            continue

        # ignora apenas pagamento de fatura — estornos (negativos) são importados
        if valor == 0:
            continue
        if any(p in desc_val.upper() for p in PAGAMENTOS_FATURA_CARTAO):
            continue

        data_original = data  # data real da compra (lookup em Lançamentos Manuais)
        data = ajustar_mes(data, mes_ref)
        transacoes.append({
            "data":      data,
            "data_original": data_original,
            "descricao": desc_val,
            "valor":     -valor,
            "origem":    origem,
            "fitid":     None,
        })

    return transacoes


def detectar_e_ler(filepath: Path) -> tuple[list[dict], str]:
    ext    = filepath.suffix.lower()
    nome   = filepath.stem.lower()
    origem = origem_pelo_nome(filepath)

    if ext in (".ofx", ".qfx"):
        return parse_ofx(filepath), "OFX"

    if ext == ".pdf":
        # relatório Naja — só importa lançamentos a partir de 2026-01-01
        data_minima = date(2026, 1, 1)
        return parse_pdf_naja(filepath, data_minima), "PDF"

    if ext == ".csv":
        mes_ref = mes_referencia_arquivo(filepath)
        return parse_csv_cartao(filepath, origem, mes_ref), "CSV"

    if ext == ".xlsx":
        mes_ref = mes_referencia_arquivo(filepath)
        return parse_xlsx_pao_acucar(filepath, origem, mes_ref), "XLSX"

    if ext == ".xls":
        mes_ref = mes_referencia_arquivo(filepath)
        return parse_xls_itau(filepath, origem, mes_ref), "XLS"

    # fallback: tenta detectar pelo conteúdo
    try:
        with open(filepath, encoding="latin-1", errors="replace") as f:
            inicio = f.read(200)
        if "<OFX>" in inicio or "OFXHEADER" in inicio:
            return parse_ofx(filepath), "OFX"
        if "," in inicio:
            mes_ref = mes_referencia_arquivo(filepath)
            return parse_csv_cartao(filepath, origem, mes_ref), "CSV"
    except Exception:
        pass
    return [], "DESCONHECIDO"


# ─────────────────────────────────────────────
#  FILTROS
# ─────────────────────────────────────────────

def deve_ignorar(descricao: str) -> bool:
    desc_up = descricao.upper()
    return any(p in desc_up for p in IGNORAR_MEMO)


# ─────────────────────────────────────────────
#  LEITURA DO SHEETS
# ─────────────────────────────────────────────

def carregar_estrutura_categorias(sh) -> set[tuple[str, str]]:
    """
    Lê o Resumo Anual e extrai todos os pares (categoria, subcategoria) válidos.
    Estrutura real da planilha:
      - Col A preenchida + Col B vazia  → linha de categoria/grupo
      - Col A vazia     + Col B preenchida → linha de subcategoria/item
    """
    try:
        ws = sh.worksheet("Resumo Anual")
        dados = ws.get_all_values()
    except Exception:
        print("  ⚠ Aba 'Resumo Anual' não encontrada")
        return set()

    estrutura = set()
    categoria_atual = ""

    for row in dados[2:]:  # pula título (L1) e cabeçalho (L2)
        if not any(row):
            continue
        col_a = row[0].strip() if len(row) > 0 else ""
        col_b = row[1].strip() if len(row) > 1 else ""

        if col_a and not col_b:
            # linha de categoria (ex: "Habitação", "Alimentação")
            categoria_atual = col_a
        elif col_b and not col_a and categoria_atual:
            # linha de subcategoria (ex: "Condomínio", "Supermercado")
            estrutura.add((categoria_atual, col_b))

    return estrutura


def carregar_regras(sh) -> list[dict]:
    """
    Lê regras da aba Categorias.
    Estrutura: Palavra-chave | Grupo | Categoria | Subcategoria | Observações
    Todas as regras são ativas — sem coluna Ativo.
    """
    try:
        ws = sh.worksheet("Categorias")
        dados = ws.get_all_values()
    except Exception:
        print("  ⚠ Aba Categorias não encontrada")
        return []
    regras = []
    for row in dados[1:]:
        if len(row) < 4 or not row[0].strip():
            continue
        regras.append({
            "chave":        row[0].strip(),
            "grupo":        row[1].strip(),
            "categoria":    row[2].strip(),
            "subcategoria": row[3].strip(),
        })
    return regras


def lista_categorias_ia(estrutura: set[tuple]) -> list[str]:
    """Monta lista 'Categoria > Subcategoria' para passar à IA."""
    cats = sorted([f"{cat} > {sub}" for cat, sub in estrutura])
    cats.append("A classificar > ")
    return cats


def grupo_da_regra(regra: dict) -> str:
    """Retorna o grupo da regra (RENDA FAMILIAR TOTAL, DESPESAS TOTAIS, INVESTIMENTOS)."""
    return regra.get("grupo", "")


# ─────────────────────────────────────────────
#  CLASSIFICAÇÃO
# ─────────────────────────────────────────────

def carregar_classificacoes_manuais(sh) -> dict:
    """
    Lê a aba 'Lançamentos Manuais' preenchida pelo formulário HTML.
    Retorna dicionário de lookup: {(data, valor_abs, conta): {grupo, categoria, subcategoria}}
    Usado para classificar lançamentos que vierem do OFX/CSV/PDF com mesma data+valor+conta.
    NUNCA importa diretamente — serve apenas como fonte de classificação.
    """
    try:
        ws = sh.worksheet("Lançamentos Manuais")
        dados = ws.get_all_values()
    except Exception:
        return {}

    lookup = {}
    for row in dados[1:]:
        if len(row) < 3 or not row[0].strip():
            continue
        try:
            data = datetime.strptime(row[0].strip(), "%d/%m/%Y").date()
        except ValueError:
            continue

        valor_str = str(row[2]).replace(".", "").replace(",", ".").strip()
        try:
            valor_abs = round(abs(float(valor_str)), 2)
        except ValueError:
            continue

        conta      = row[4].strip() if len(row) > 4 else ""
        conta      = ALIASES_CONTA.get(conta, conta)
        tipo     = row[3].strip() if len(row) > 3 else ""
        categoria  = row[5].strip() if len(row) > 5 else ""
        subcateg   = row[6].strip() if len(row) > 6 else ""

        chave = (data, valor_abs, conta)
        lookup[chave] = {
            "grupo":        tipo,
            "categoria":    categoria,
            "subcategoria": subcateg,
        }

    return lookup


def carregar_rateios(sh) -> list[dict]:
    """
    Lê a aba Rateio.
    Estrutura: Início | Palavra-chave | Grupo | Categoria | Subcategoria | Valor
    Retorna lista de dicts ordenada por data.
    """
    try:
        ws = sh.worksheet("Rateio")
        dados = ws.get_all_values()
    except Exception:
        return []

    rateios = []
    for row in dados[1:]:
        if len(row) < 5 or not row[0].strip() or not row[1].strip():
            continue
        try:
            inicio = datetime.strptime(row[0].strip(), "%d/%m/%Y").date()
        except ValueError:
            try:
                inicio = datetime.strptime(row[0].strip(), "%Y-%m-%d").date()
            except ValueError:
                continue

        valor_str = row[5].strip() if len(row) > 5 else ""
        valor_fixo = None
        if valor_str:
            try:
                valor_fixo = float(
                    valor_str.replace(".", "").replace(",", ".")
                )
            except ValueError:
                pass

        rateios.append({
            "inicio":       inicio,
            "chave":        row[1].strip(),
            "grupo":        row[2].strip() if len(row) > 2 else "",
            "categoria":    row[3].strip() if len(row) > 3 else "",
            "subcategoria": row[4].strip() if len(row) > 4 else "",
            "valor_fixo":   valor_fixo,
        })

    return rateios


def aplicar_rateio(t: dict, rateios: list[dict]) -> list[dict] | None:
    """
    Verifica se o lançamento tem rateio definido.
    Busca pela maior data de início <= data do lançamento.
    Match deve ser EXATO (não contém).
    Retorna lista de lançamentos divididos ou None se não houver rateio.
    """
    desc_up = t["descricao"].upper().strip()
    data_lanc = t["data"]

    # filtra rateios onde descrição COMEÇA COM a palavra-chave e data de início válida
    candidatos = [
        r for r in rateios
        if desc_up.startswith(r["chave"].upper().strip())
        and r["inicio"] <= data_lanc
    ]

    if not candidatos:
        return None

    # agrupa por data de início e pega a mais recente
    maior_inicio = max(r["inicio"] for r in candidatos)
    linhas = [r for r in candidatos if r["inicio"] == maior_inicio]

    valor_total = abs(t["valor"])
    sinal = 1 if t["valor"] > 0 else -1

    # calcula soma dos valores fixos
    soma_fixos = sum(r["valor_fixo"] for r in linhas if r["valor_fixo"] is not None)
    resto = round(valor_total - soma_fixos, 2)

    resultado = []
    resto_aplicado = False

    for linha in linhas:
        novo = dict(t)  # copia o lançamento original
        novo["grupo"]        = linha["grupo"]
        novo["categoria"]    = linha["categoria"]
        novo["subcategoria"] = linha["subcategoria"]

        if linha["valor_fixo"] is not None:
            novo["valor"] = sinal * linha["valor_fixo"]
        else:
            # linha sem valor fixo recebe o resto
            novo["valor"] = sinal * resto
            resto_aplicado = True

        resultado.append(novo)

    # se todas as linhas têm valor fixo, cria linha de resto automaticamente
    # (só se restar algo relevante)
    if not resto_aplicado and abs(resto) > 0.01:
        nova = dict(t)
        nova["valor"] = sinal * resto
        nova["grupo"] = ""
        nova["categoria"] = "A classificar"
        nova["subcategoria"] = ""
        resultado.append(nova)

    return resultado


def classificar_por_regras(descricao: str, regras: list[dict],
                            estrutura: set[tuple]) -> dict | None:
    """
    Classifica pela aba Categorias do Sheets.
    Prioridade: match EXATO primeiro, depois CONTÉM.
    Retorna grupo (da coluna Grupo da aba Categorias), categoria e subcategoria.
    """
    desc_up = descricao.upper().strip()

    # 1ª passagem — match exato
    for regra in regras:
        chave = str(regra.get("chave", "")).upper().strip()
        if not chave:
            continue
        if desc_up == chave:
            cat   = regra.get("categoria", "")
            sub   = regra.get("subcategoria", "")
            grupo = regra.get("grupo", "")
            if estrutura and (cat, sub) not in estrutura:
                print(f"    ⚠ '{chave}' → '{cat} > {sub}' "
                      f"não encontrado no Resumo Anual")
            return {"grupo": grupo, "categoria": cat, "subcategoria": sub}

    # 2ª passagem — contém
    for regra in regras:
        chave = str(regra.get("chave", "")).upper().strip()
        if not chave:
            continue
        if chave in desc_up:
            cat   = regra.get("categoria", "")
            sub   = regra.get("subcategoria", "")
            grupo = regra.get("grupo", "")
            if estrutura and (cat, sub) not in estrutura:
                print(f"    ⚠ '{chave}' → '{cat} > {sub}' "
                      f"não encontrado no Resumo Anual")
            return {"grupo": grupo, "categoria": cat, "subcategoria": sub}

    return None


def classificar_por_ia(descricao: str, cats_ia: list[str]) -> dict:
    if not ANTHROPIC_KEY:
        return {"grupo": "", "categoria": "A classificar", "subcategoria": ""}
    try:
        import anthropic
        client = anthropic.Anthropic(api_key=ANTHROPIC_KEY)
        cats_str = "\n".join(f"- {c}" for c in cats_ia)
        prompt = (
            f"Classifique o lançamento bancário brasileiro abaixo.\n\n"
            f"Lançamento: {descricao}\n\n"
            f"Categorias disponíveis:\n{cats_str}\n\n"
            f"Responda APENAS com JSON:\n"
            f'{{\"categoria\": \"...\", \"subcategoria\": \"...\"}}\n'
            f"Se não souber: {{\"categoria\": \"A classificar\", \"subcategoria\": \"\"}}"
        )
        resp = client.messages.create(
            model="claude-sonnet-4-6", max_tokens=100,
            messages=[{"role": "user", "content": prompt}]
        )
        text = re.sub(r"```json|```", "", resp.content[0].text).strip()
        result = json.loads(text)
        return {"grupo": "", **result}
    except Exception as e:
        print(f"    ⚠ IA indisponível ({e})")
        return {"grupo": "", "categoria": "A classificar", "subcategoria": ""}


def classificar(t: dict, regras: list[dict], estrutura: set[tuple],
                cats_ia: list[str], classificacoes_manuais: dict = None) -> dict:
    # 0. Transferências fixas (fatura de cartão etc.)
    desc_up = t["descricao"].upper()
    for memo, grupo, categoria in TRANSFERENCIAS_MEMO:
        if memo.upper() in desc_up:
            return {
                "grupo":            grupo,
                "categoria":        categoria,
                "subcategoria":     "",
                "classificado_por": "Regra",
            }

    # 1. Lançamentos Manuais — busca por Data + Valor + Conta
    #    Tenta primeiro a data REAL da compra (data_original): faturas jogam
    #    compras de meses anteriores para o dia 1 do mês da fatura
    #    (ajustar_mes), mas o lançamento manual foi gravado com a data real.
    if classificacoes_manuais:
        valor_abs = round(abs(t["valor"]), 2)
        cls = None
        for d in (t.get("data_original"), t["data"]):
            if d is not None:
                cls = classificacoes_manuais.get((d, valor_abs, t["origem"]))
                if cls:
                    break
        if cls:
            return {
                "grupo":            cls.get("grupo", ""),
                "categoria":        cls.get("categoria", "A classificar"),
                "subcategoria":     cls.get("subcategoria", ""),
                "classificado_por": "Lançamento Manual",
            }

    # 2. Regras da aba Categorias do Sheets
    cls = classificar_por_regras(t["descricao"], regras, estrutura)
    if cls:
        return {**cls, "classificado_por": "Regra"}

    # 3. IA com as categorias do Resumo Anual
    cls = classificar_por_ia(t["descricao"], cats_ia)
    return {**cls, "classificado_por": "IA"}


# ─────────────────────────────────────────────
#  DEDUPLICAÇÃO
# ─────────────────────────────────────────────

def chave_dedup(t: dict) -> str:
    if t.get("fitid"):
        return f"FITID:{t['fitid']}"
    desc = t.get("descricao_dedup") or t["descricao"]
    raw = f"{t['data']}|{desc.upper().strip()}|{round(t['valor'], 2)}"
    return "HASH:" + hashlib.md5(raw.encode()).hexdigest()


def carregar_lancamentos_existentes(ws) -> dict:
    try:
        dados = ws.get_all_values()
    except Exception:
        return {}
    existentes = {}
    for i, row in enumerate(dados[1:], start=2):
        chave = None
        if len(row) > 9 and row[9]:
            chave = row[9]
        elif len(row) >= 3:
            try:
                dt  = datetime.strptime(row[0], "%d/%m/%Y").date()
                val = float(str(row[2]).replace(",", "."))
                raw = f"{dt}|{row[1].upper().strip()}|{round(val, 2)}"
                chave = "HASH:" + hashlib.md5(raw.encode()).hexdigest()
            except Exception:
                pass
        if chave:
            classificado_por = row[7].strip() if len(row) > 7 else ""
            existentes[chave] = {"row_index": i, "classificado_por": classificado_por}
    return existentes


def classificado_por_usuario(valor: str) -> bool:
    return valor.strip().lower() in ("eu", "manual", "meu", "usuario", "usuário")


# ─────────────────────────────────────────────
#  ESCRITA NO SHEETS
# ─────────────────────────────────────────────

def obter_ou_criar_aba_mes(sh, ano_mes: str):
    try:
        return sh.worksheet(ano_mes)
    except gspread.exceptions.WorksheetNotFound:
        print(f"  → Criando aba {ano_mes}...")
        ws = sh.add_worksheet(ano_mes, rows=500, cols=9)
        ws.update([["Data", "Descrição", "Valor", "Tipo",
                    "Origem", "Categoria", "Subcategoria",
                    "Classificado por", "Projeto", "_chave_dedup"]], "A1")
        sid = ws._properties["sheetId"]
        sh.batch_update({"requests": [
            {"repeatCell": {
                "range": {"sheetId": sid, "startRowIndex": 0, "endRowIndex": 1,
                          "startColumnIndex": 0, "endColumnIndex": 9},
                "cell": {"userEnteredFormat": {
                    "backgroundColor": {"red": 0.114, "green": 0.208, "blue": 0.384},
                    "textFormat": {"bold": True, "fontSize": 10,
                                   "foregroundColor": {"red": 1, "green": 1, "blue": 1}},
                    "horizontalAlignment": "CENTER",
                }},
                "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment)",
            }},
            {"updateSheetProperties": {
                "properties": {"sheetId": sid,
                               "gridProperties": {"frozenRowCount": 1}},
                "fields": "gridProperties.frozenRowCount",
            }},
        ]})
        return ws


def tipo_lancamento(t: dict) -> str:
    """
    Retorna exatamente o valor da coluna Grupo da aba Categorias.
    Fallback pelo sinal do valor se grupo não estiver disponível.
    """
    grupo = t.get("grupo", "").strip()
    if grupo:
        return grupo
    # fallback pelo sinal do valor
    return "RECEITAS" if t["valor"] > 0 else "DESPESAS"


def atualizar_transacoes(ws, atualizacoes: list[tuple]):
    """Atualiza tipo, origem, categoria, subcategoria e classificado_por em batch."""
    if not atualizacoes:
        return
    data = []
    for row_index, t in atualizacoes:
        data.append({
            "range": f"D{row_index}:H{row_index}",
            "values": [[
                tipo_lancamento(t),
                t["origem"],
                t.get("categoria", "A classificar"),
                t.get("subcategoria", ""),
                t.get("classificado_por", ""),
            ]]
        })
    ws.batch_update(data, value_input_option="USER_ENTERED")


def escrever_transacoes(ws, transacoes: list[dict]):
    if not transacoes:
        return
    rows = []
    for t in transacoes:
        valor = abs(t["valor"])
        rows.append([
            t["data"].strftime("%d/%m/%Y"),
            t["descricao"],
            valor,
            tipo_lancamento(t),
            t["origem"],
            t.get("categoria", "A classificar"),
            t.get("subcategoria", ""),
            t.get("classificado_por", ""),
            "",          # col I — Projeto (preenchido manualmente)
            t["_chave"], # col J — chave de deduplicação (interna)
        ])
    rows.sort(key=lambda r: datetime.strptime(r[0], "%d/%m/%Y"))
    ws.append_rows(rows, value_input_option="USER_ENTERED")


# ─────────────────────────────────────────────
#  MOVER ARQUIVOS PROCESSADOS
# ─────────────────────────────────────────────

def mover_para_processados(filepath: Path):
    PASTA_PROCESSADOS.mkdir(exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    destino = PASTA_PROCESSADOS / f"{timestamp}_{filepath.name}"
    shutil.move(str(filepath), str(destino))
    return destino


# ─────────────────────────────────────────────
#  MAIN
# ─────────────────────────────────────────────

def main():
    print("\n" + "═" * 50)
    print("  CONTROLE FINANCEIRO — IMPORTAÇÃO")
    print("═" * 50 + "\n")

    PASTA_ENTRADA.mkdir(exist_ok=True)
    arquivos = [
        f for f in PASTA_ENTRADA.iterdir()
        if f.is_file() and not f.name.startswith(".")
        and f.suffix.lower() in (".ofx", ".qfx", ".csv", ".txt", ".pdf", ".xls", ".xlsx")
    ]

    if not arquivos:
        print(f"📂 Pasta '{PASTA_ENTRADA}' está vazia.")
        print("   Coloque os arquivos OFX e CSV lá e rode novamente.\n")
        return

    print(f"📂 {len(arquivos)} arquivo(s) encontrado(s) em '{PASTA_ENTRADA}':")
    for f in arquivos:
        print(f"   • {f.name}")
    print()

    # ── Conecta no Sheets ──────────────────────
    print("🔗 Conectando ao Google Sheets...")
    try:
        gc = gspread.service_account(filename=CREDENCIAIS_JSON)
        sh = gc.open(NOME_PLANILHA)
    except FileNotFoundError:
        print(f"\n❌ Arquivo '{CREDENCIAIS_JSON}' não encontrado.")
        return
    except Exception as e:
        print(f"\n❌ Erro ao conectar: {e}")
        return

    # ── Carrega estrutura e regras do Sheets ───
    estrutura = carregar_estrutura_categorias(sh)
    regras    = carregar_regras(sh)
    rateios   = carregar_rateios(sh)
    cats_ia   = lista_categorias_ia(estrutura)
    print(f"   ✓ {len(estrutura)} pares categoria/subcategoria carregados do Resumo Anual")
    print(f"   ✓ {len(regras)} regras de classificação carregadas")
    print(f"   ✓ {len(rateios)} linhas de rateio carregadas\n")

    # ── Carrega classificações manuais do Sheets ──
    classificacoes_manuais = carregar_classificacoes_manuais(sh)
    if classificacoes_manuais:
        print(f"  📱 {len(classificacoes_manuais)} classificação(ões) manual(is) carregada(s)")

    # ── Lê todos os arquivos ───────────────────
    todas: list[dict] = []
    arquivos_lidos = []

    for filepath in sorted(arquivos):
        trans, tipo = detectar_e_ler(filepath)
        if tipo == "DESCONHECIDO":
            print(f"  ⚠ {filepath.name} — formato não reconhecido, ignorado")
            continue
        print(f"  📄 {filepath.name} ({tipo}) → {len(trans)} lançamentos")
        todas.extend(trans)
        arquivos_lidos.append(filepath)

    if not todas:
        print("\n⚠ Nenhum lançamento encontrado nos arquivos.")
        return

    antes = len(todas)
    todas = [t for t in todas if not deve_ignorar(t["descricao"])]
    ignorados = antes - len(todas)
    if ignorados:
        print(f"\n  🔕 {ignorados} lançamento(s) filtrado(s) "
              f"(pagamentos de fatura / rendimentos automáticos)")

    print(f"\n  Total para processar: {len(todas)} lançamentos\n")

    # ── Agrupa por mês ─────────────────────────
    por_mes: dict[str, list] = {}
    for t in todas:
        ano_mes = t["data"].strftime("%Y-%m")
        por_mes.setdefault(ano_mes, []).append(t)

    # ── Processa cada mês ──────────────────────
    total_importados    = 0
    total_duplicatas    = 0
    total_a_classificar = 0

    for ano_mes, trans_mes in sorted(por_mes.items()):
        print(f"{'─' * 50}")
        print(f"📅 {ano_mes}  ({len(trans_mes)} lançamentos no período)")

        ws         = obter_ou_criar_aba_mes(sh, ano_mes)
        existentes = carregar_lancamentos_existentes(ws)

        novos        = []
        atualizacoes = []
        duplicatas   = 0

        for t in trans_mes:
            chave = chave_dedup(t)

            # verifica se tem rateio definido para este lançamento
            linhas_rateio = aplicar_rateio(t, rateios)

            if linhas_rateio:
                # lançamento dividido em múltiplas linhas
                # cada subdivisão tem chave única: chave_original_0, chave_original_1...
                for idx, sub_t in enumerate(linhas_rateio):
                    sub_chave = chave + f"_{idx}"
                    sub_t["_chave"] = sub_chave
                    if sub_t.get("categoria", "A classificar") == "A classificar":
                        total_a_classificar += 1
                    # verifica se esta subdivisão já existe (pela sub_chave)
                    if sub_chave in existentes:
                        info = existentes[sub_chave]
                        if classificado_por_usuario(info["classificado_por"]):
                            duplicatas += 1
                        else:
                            atualizacoes.append((info["row_index"], sub_t))
                    else:
                        # subdivisão nova — sempre adiciona
                        # se o lançamento original existia (sem rateio), marca para deletar
                        novos.append(sub_t)

                # se o lançamento original existia sem rateio, remove-o
                # substituindo pelo primeiro sub-lançamento e adicionando os demais
                if chave in existentes and chave + "_0" not in existentes:
                    info = existentes[chave]
                    if not classificado_por_usuario(info["classificado_por"]):
                        # substitui a linha original pelo primeiro sub-lançamento
                        primeiro = novos.pop()  # remove o último adicionado (idx=0 foi o primeiro)
                        # reorganiza: atualiza a linha existente com o primeiro rateio
                        # os demais continuam como novos
                        sub_novos = [s for s in novos if s["_chave"].startswith(chave + "_")]
                        for s in sub_novos:
                            novos.remove(s)
                        atualizacoes.append((info["row_index"], linhas_rateio[0]))
                        for sub_t in linhas_rateio[1:]:
                            novos.append(sub_t)
            else:
                cls = classificar(t, regras, estrutura, cats_ia, classificacoes_manuais)
                t["categoria"]        = cls.get("categoria", "A classificar")
                t["subcategoria"]     = cls.get("subcategoria", "")
                t["grupo"]            = cls.get("grupo", "")
                t["classificado_por"] = cls.get("classificado_por", "")
                t["_chave"]           = chave

                if t["categoria"] == "A classificar":
                    total_a_classificar += 1

                if chave in existentes:
                    info = existentes[chave]
                    if classificado_por_usuario(info["classificado_por"]):
                        duplicatas += 1
                    else:
                        atualizacoes.append((info["row_index"], t))
                else:
                    novos.append(t)

        print(f"   Protegidos (classificados por você) : {duplicatas}")
        print(f"   Reclassificados                     : {len(atualizacoes)}")
        print(f"   Novos para importar                 : {len(novos)}")

        if atualizacoes:
            atualizar_transacoes(ws, atualizacoes)

        if novos:
            escrever_transacoes(ws, novos)
            total_importados += len(novos)

        total_duplicatas += duplicatas

        if novos:
            cats_count: dict[str, int] = {}
            for t in novos:
                cats_count[t["categoria"]] = cats_count.get(t["categoria"], 0) + 1
            print("   Por categoria:")
            for cat, n in sorted(cats_count.items(), key=lambda x: -x[1]):
                flag = " ⚠" if cat == "A classificar" else ""
                print(f"      {cat}: {n}{flag}")

    # ── Move arquivos processados ──────────────
    print(f"\n{'─' * 50}")
    print("📦 Movendo arquivos para 'processados/'...")
    for filepath in arquivos_lidos:
        destino = mover_para_processados(filepath)
        print(f"   ✓ {filepath.name} → processados/{destino.name}")

    # ── Resumo final ───────────────────────────
    print(f"\n{'═' * 50}")
    print(f"✅ IMPORTAÇÃO CONCLUÍDA")
    print(f"   Importados  : {total_importados} lançamentos")
    print(f"   Duplicatas  : {total_duplicatas} ignorados")
    if total_a_classificar:
        print(f"   ⚠ A classificar: {total_a_classificar} — revise na planilha")
    print(f"{'═' * 50}\n")


if __name__ == "__main__":
    main()
