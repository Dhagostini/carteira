"""
Automacao: Emissao do Relatorio "Carteira Diaria" - Portal Sinqia (Limine)
Fundo:     FIDC CAPIA (56661864 - CAPIA FIDC SUB)
Data base: D-7 conforme calendario de dias uteis (dias_uteis.xlsx)
Destino:   Google Drive G: -> estrutura de pastas automatica
           SQLite local   -> carteira_sinqia.db

Dependencias:
    pip install playwright python-dotenv openpyxl pdfplumber
    python -m playwright install chromium

Obs.: o portal baixa o relatorio como PDF (mesmo que a extensao seja .pdf).
      O script extrai as posicoes do PDF usando bounding boxes das palavras.
"""

import os
import re
import json
import sqlite3
import asyncio
import ctypes
import urllib.request
from datetime import datetime
from pathlib import Path
from dotenv import load_dotenv
from playwright.async_api import async_playwright, TimeoutError as PlaywrightTimeout

try:
    import openpyxl
except ImportError:
    raise ImportError("Execute: pip install openpyxl")

try:
    import pdfplumber
except ImportError:
    raise ImportError("Execute: pip install pdfplumber")

# ---------------------------------------------
# Configuracoes
# ---------------------------------------------
load_dotenv(Path(__file__).parent / ".env")

URL_PORTAL      = "https://controladoria.liminedtvm.com.br/SinqiaFundos/servlet/SQCTRL"
USUARIO         = os.getenv("SINQIA_USUARIO", "")
SENHA           = os.getenv("SINQIA_SENHA", "")

# Webhook do Google Chat para alerta de falha (opcional). Se vazio, nao notifica.
GCHAT_WEBHOOK   = os.getenv("GCHAT_WEBHOOK_URL", "")

LISTA_FUNDO     = "CAPIA"
CARTEIRA_TEXTO  = "56661864"

PLANILHA_DU     = Path(__file__).parent / "dias_uteis.xlsx"
DRIVE_RAIZ      = Path("G:\\Meu Drive")

# Banco de dados SQLite (criado automaticamente na pasta do script)
DB_CAMINHO      = Path(__file__).parent / "carteira_sinqia.db"
TABELA          = "carteira_diaria"

# Tempo maximo esperando o CSV (ms).
DOWNLOAD_TIMEOUT  = 90000
MAX_TENTATIVAS    = 2
ESPERA_ENTRE      = 15  # segundos entre tentativas

# Frases que o portal usa ao recusar a emissao por falta de dados / data invalida.
GATILHOS_ERRO_PORTAL = [
    "pode ser superior",
    "pode ser inferior",
    "nao ha posic",
    "sem posic",
    "nao existe posic",
    "nao ha dados",
    "sem dados",
    "data invalid",
    "posicao nao encontrada",
]

MESES_PT = {
    "Janeiro":1,"Fevereiro":2,"Março":3,"Abril":4,
    "Maio":5,"Junho":6,"Julho":7,"Agosto":8,
    "Setembro":9,"Outubro":10,"Novembro":11,"Dezembro":12
}


class DadosIndisponiveis(Exception):
    """Portal recusou a emissao por falta de dados/data invalida."""


# ---------------------------------------------
# Log
# ---------------------------------------------
def log(msg: str):
    print(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}")


# ---------------------------------------------
# Alerta Google Chat
# ---------------------------------------------
def notificar_falha(titulo: str, detalhe: str):
    if not GCHAT_WEBHOOK:
        return
    texto = f"*{titulo}*\n{detalhe}"
    try:
        req = urllib.request.Request(
            GCHAT_WEBHOOK,
            data=json.dumps({"text": texto}).encode("utf-8"),
            headers={"Content-Type": "application/json; charset=UTF-8"},
            method="POST",
        )
        urllib.request.urlopen(req, timeout=15)
        log("  Alerta enviado ao Google Chat.")
    except Exception as e:
        log(f"  (nao foi possivel enviar alerta ao Google Chat: {e})")


# ---------------------------------------------
# Anti-suspensao
# ---------------------------------------------
ES_CONTINUOUS      = 0x80000000
ES_SYSTEM_REQUIRED = 0x00000001


def impedir_suspensao():
    try:
        ctypes.windll.kernel32.SetThreadExecutionState(
            ES_CONTINUOUS | ES_SYSTEM_REQUIRED
        )
    except (AttributeError, OSError):
        pass


def liberar_suspensao():
    try:
        ctypes.windll.kernel32.SetThreadExecutionState(ES_CONTINUOUS)
    except (AttributeError, OSError):
        pass


# ---------------------------------------------
# Dias uteis
# ---------------------------------------------
def carregar_dias_uteis() -> list:
    if not PLANILHA_DU.exists():
        raise FileNotFoundError(
            f"Planilha nao encontrada: {PLANILHA_DU}\n"
            "Coloque o arquivo 'dias_uteis.xlsx' na mesma pasta do script."
        )
    wb = openpyxl.load_workbook(PLANILHA_DU, read_only=True, data_only=True)
    ws = wb.active
    datas = []
    for row in ws.iter_rows(min_col=1, max_col=1, values_only=True):
        valor = row[0]
        if isinstance(valor, datetime):
            datas.append(valor.replace(hour=0, minute=0, second=0, microsecond=0))
        elif isinstance(valor, str):
            for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
                try:
                    datas.append(datetime.strptime(valor.strip(), fmt))
                    break
                except ValueError:
                    continue
    wb.close()
    if not datas:
        raise ValueError("Nenhuma data encontrada na planilha. Verifique se as datas estao na coluna A.")
    return sorted(datas)


def calcular_ultimos_dias_uteis(n: int = 7) -> list:
    """Retorna os últimos n dias úteis até hoje (do mais antigo ao mais recente)."""
    hoje = datetime.today().replace(hour=0, minute=0, second=0, microsecond=0)
    dias_uteis = carregar_dias_uteis()
    anteriores = [d for d in dias_uteis if d <= hoje]
    if len(anteriores) < n:
        raise ValueError(f"Nao ha {n} dias uteis suficientes na planilha.")
    return anteriores[-n:]


def data_ja_no_banco(data_base_str: str) -> bool:
    """Retorna True se já existem registros para essa data no banco SQLite."""
    if not DB_CAMINHO.exists():
        return False
    try:
        conn = sqlite3.connect(DB_CAMINHO)
        cur  = conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' AND name=?", (TABELA,)
        )
        if not cur.fetchone():
            conn.close()
            return False
        cur = conn.execute(
            f'SELECT COUNT(*) FROM "{TABELA}" WHERE data_base = ?', (data_base_str,)
        )
        count = cur.fetchone()[0]
        conn.close()
        return count > 0
    except Exception:
        return False


# ---------------------------------------------
# Pasta destino (Drive)
# ---------------------------------------------
def pasta_destino(data_base: datetime) -> Path:
    pasta = DRIVE_RAIZ / data_base.strftime("%Y") / data_base.strftime("%Y %m")
    pasta.mkdir(parents=True, exist_ok=True)
    return pasta


def nome_arquivo(data_base: datetime) -> str:
    # Extensão .csv — o portal gera CSVbr quando FORMATO_SAIDA está configurado.
    # Se por algum motivo baixar PDF, o script detecta automaticamente e parseia como PDF.
    return f"{data_base.strftime('%Y %m %d')} - Capia FIDC - Limine - Carteira Diária.csv"


# ---------------------------------------------
# Parser PDF -> linhas estruturadas
# ---------------------------------------------

# Limites x de cada coluna (em pontos PDF), calibrados nos cabeçalhos do relatório Limine.
# Se o layout mudar, ajuste os valores de x0/x1 abaixo.
_COLUNAS_PDF = [
    ("titulo",         0,    76),
    ("nome",          76,   177),
    ("espec",        177,   263),
    ("quant_atual",  263,   356),
    ("pu_custo",     356,   433),
    ("custo_atual",  433,   516),
    ("pu_mercado",   516,   587),
    ("mercado_atual",587,   656),
    ("pct_atv",      656,   690),
    ("dt_aplic",     690,   745),
    ("dt_venc",      745,   799),
    ("taxa",         799,   819),
    ("rc",           819, 99999),
]

# Colunas que existirão no banco (schema fixo, derivado do layout do PDF)
_COLUNAS_DB = [c for c, *_ in _COLUNAS_PDF] + ["tipo_linha"]

# Linhas acima desse y (pts) são cabeçalho da página — ignorar
_TOP_DADOS_MIN = 120


def parsear_pdf_carteira(caminho_pdf: Path) -> tuple[dict, list[dict]]:
    """
    Extrai posições do PDF de Carteira Diária do portal Limine/Sinqia.
    Usa bounding boxes (x0) de cada palavra para distribuí-las nas colunas certas.

    Retorna:
        metadata  – dict com carteira_id e posicao_em
        posicoes  – lista de dicts com as colunas de _COLUNAS_DB
    """
    metadata: dict = {}
    posicoes: list[dict] = []

    # Textos de linhas que devem ser ignoradas (cabeçalho, rodapé, seções extras)
    _IGNORAR = re.compile(
        r"©|Sinqia|^Grupo$|^Título$|Rentabilidade|Índice|"
        r"Número de Cotas|^CDI\b|^IPCA\b|Pag:\s*\d",
        re.IGNORECASE,
    )

    with pdfplumber.open(str(caminho_pdf)) as pdf:
        for pg_idx, page in enumerate(pdf.pages):
            words = page.extract_words(x_tolerance=3, y_tolerance=3)

            # Metadados apenas da primeira página
            if pg_idx == 0:
                full_text = page.extract_text() or ""
                m = re.search(r"Posição em:\s*(\d{2}/\d{2}/\d{4})", full_text)
                if m:
                    metadata["posicao_em"] = m.group(1)
                m = re.search(r"Carteira:\s*(\d+)", full_text)
                if m:
                    metadata["carteira_id"] = m.group(1)

            # Agrupa palavras por linha (arredonda top para 1 pt de tolerância)
            rows_by_y: dict[int, list] = {}
            for w in words:
                rows_by_y.setdefault(round(w["top"]), []).append(w)

            for y, rwords in sorted(rows_by_y.items()):
                if y < _TOP_DADOS_MIN:
                    continue

                # Distribui palavras nas colunas pelo PONTO MÉDIO (x0+x1)/2.
                # Usar só x0 falha com números right-aligned que "transbordam" para
                # a esquerda da fronteira da coluna — o midpoint cai sempre dentro.
                row: dict[str, list] = {col: [] for col, *_ in _COLUNAS_PDF}
                for w in rwords:
                    mid = (w["x0"] + w["x1"]) / 2
                    for col, x0, x1 in _COLUNAS_PDF:
                        if x0 <= mid < x1:
                            row[col].append(w["text"])
                            break

                row_str = {col: " ".join(ws).strip() for col, ws in row.items()}
                titulo  = row_str.get("titulo", "")

                # Ignora linhas de cabeçalho/rodapé/rentabilidade
                linha_completa = " ".join(row_str.values())
                if not linha_completa.strip():
                    continue
                if _IGNORAR.search(titulo or linha_completa):
                    continue
                # Linhas sem título são subtotais de grupo — ignorar
                if not titulo:
                    continue
                # Linha de rentabilidade (pág. 2): título começa com número longo
                if re.match(r"[\d\.]+,\d{4,}", titulo):
                    continue

                # tipo_linha: "grupo" se espec parece código contábil (1.00.00)
                espec = row_str.get("espec", "")
                row_str["tipo_linha"] = (
                    "grupo" if re.match(r"\d+\.\d{2}\.\d{2}$", espec) else "posicao"
                )

                posicoes.append(row_str)

    return metadata, posicoes


# ---------------------------------------------
# Banco de dados SQLite
# ---------------------------------------------
def _criar_tabela_se_necessario(conn: sqlite3.Connection):
    cur = conn.cursor()
    cur.execute(
        "SELECT name FROM sqlite_master WHERE type='table' AND name=?", (TABELA,)
    )
    if cur.fetchone():
        return  # já existe

    col_defs = ",\n    ".join(f'"{c}" TEXT' for c in _COLUNAS_DB)
    cur.execute(f"""CREATE TABLE IF NOT EXISTS "{TABELA}" (
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    data_base  TEXT NOT NULL,
    data_carga TEXT NOT NULL,
    {col_defs}
)""")
    cur.execute(f'CREATE INDEX IF NOT EXISTS idx_data_base ON "{TABELA}" (data_base)')
    conn.commit()
    log(f"  Tabela '{TABELA}' criada. Banco: {DB_CAMINHO}")


def _is_pdf(caminho: Path) -> bool:
    """Verifica se o arquivo é um PDF pelos primeiros bytes."""
    try:
        with open(caminho, "rb") as f:
            return f.read(4) == b"%PDF"
    except OSError:
        return False


def parsear_csv_carteira(caminho_csv: Path) -> tuple[dict, list[dict]]:
    """
    Extrai posições do CSV no formato CSVbr da Sinqia/Limine.

    Estrutura de cada linha de dados (LayCrtDia;V):
      col[0]  = nº linha          col[1]  = 'LayCrtDia'   col[2]  = 'V'
      col[11] = Titulo            col[12] = Nome           col[13] = Espec
      col[14] = Qt (quant_atual)  col[17] = PuCst          col[18] = VlCst
      col[19] = PuMrc             col[20] = VlMrc (valor mercado)
      col[22] = DataVenc          col[24] = VlAtvPL (PL total — igual em todas linhas)
      col[56] = VlTaxa            col[57] = DataAplic
    """
    import csv as _csv

    # Leitura com fallback de encoding
    conteudo = None
    for enc in ("utf-8-sig", "latin-1", "utf-8"):
        try:
            raw = caminho_csv.read_bytes().replace(b"\x00", b"")
            conteudo = raw.decode(enc)
            break
        except (UnicodeDecodeError, UnicodeError):
            continue

    if conteudo is None:
        raise ValueError(f"Nao foi possivel ler o arquivo: {caminho_csv}")

    linhas = list(_csv.reader(conteudo.splitlines(), delimiter=";"))

    def _col(row: list[str], idx: int) -> str:
        return row[idx].strip() if idx < len(row) else ""

    def _num(row: list[str], idx: int) -> str:
        """Retorna valor numérico BR formatado com separador de milhar."""
        s = _col(row, idx)
        if not s or s == "0,0" or s == "0":
            return ""
        try:
            v = float(s.replace(",", "."))
            # Reconverte para formato BR com ponto de milhar
            inteiro, dec = f"{v:,.2f}".split(".")
            inteiro = inteiro.replace(",", ".")
            return f"{inteiro},{dec}"
        except ValueError:
            return s

    metadata: dict = {}
    posicoes: list[dict] = []

    for row in linhas:
        if len(row) < 21:
            continue
        if _col(row, 1) != "LayCrtDia" or _col(row, 2) != "V":
            continue

        titulo = _col(row, 11)
        if not titulo:
            continue

        # Calcula pct_atv = VlMrc / VlAtvPL * 100
        pct_atv = ""
        try:
            vl_mrc  = float(_col(row, 20).replace(",", "."))
            vl_pl   = float(_col(row, 24).replace(",", "."))
            if vl_pl:
                pct_atv = f"{vl_mrc / vl_pl * 100:.2f}".replace(".", ",")
        except (ValueError, ZeroDivisionError):
            pass

        posicoes.append({
            "titulo":         titulo,
            "nome":           _col(row, 12),
            "espec":          _col(row, 13),
            "quant_atual":    _num(row, 14),
            "pu_custo":       _num(row, 17),
            "custo_atual":    _num(row, 18),
            "pu_mercado":     _num(row, 19),
            "mercado_atual":  _num(row, 20),
            "pct_atv":        pct_atv,
            "dt_aplic":       _col(row, 57),
            "dt_venc":        _col(row, 22),
            "taxa":           _num(row, 56),
            "rc":             _col(row, 23),
            "tipo_linha":     "posicao",
        })

    return metadata, posicoes


def inserir_carteira(caminho_pdf: Path, data_base: datetime):
    """
    Extrai posicoes do arquivo (CSV ou PDF, detectado automaticamente) e insere no SQLite.
    Se ja existirem registros para a data_base, substitui (DELETE + INSERT).
    """
    if _is_pdf(caminho_pdf):
        log("Arquivo detectado como PDF — usando parser PDF...")
        metadata, posicoes = parsear_pdf_carteira(caminho_pdf)
    else:
        log("Arquivo detectado como CSV — usando parser CSV...")
        metadata, posicoes = parsear_csv_carteira(caminho_pdf)

    if not posicoes:
        log("  Nenhuma linha extraida do PDF. Verifique o arquivo.")
        return

    n_posicoes = sum(1 for p in posicoes if p["tipo_linha"] == "posicao")
    log(f"  {len(posicoes)} linhas extraidas ({n_posicoes} posicoes + grupos).")
    if metadata:
        log(f"  Posição em: {metadata.get('posicao_em', '?')}  Carteira: {metadata.get('carteira_id', '?')}")

    conn = sqlite3.connect(DB_CAMINHO)
    _criar_tabela_se_necessario(conn)
    cur = conn.cursor()

    data_base_str  = data_base.strftime("%Y-%m-%d")
    data_carga_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # Substitui dados da data se já existirem
    cur.execute(f'SELECT COUNT(*) FROM "{TABELA}" WHERE data_base = ?', (data_base_str,))
    existentes = cur.fetchone()[0]
    if existentes:
        log(f"  Removendo {existentes} registros anteriores de {data_base_str}...")
        cur.execute(f'DELETE FROM "{TABELA}" WHERE data_base = ?', (data_base_str,))

    ph       = ", ".join("?" for _ in _COLUNAS_DB)
    cols_sql = ", ".join(f'"{c}"' for c in _COLUNAS_DB)
    sql      = f'INSERT INTO "{TABELA}" (data_base, data_carga, {cols_sql}) VALUES (?, ?, {ph})'

    for pos in posicoes:
        valores = [data_base_str, data_carga_str] + [pos.get(c, "") for c in _COLUNAS_DB]
        cur.execute(sql, valores)

    conn.commit()
    conn.close()
    log(f"  {len(posicoes)} registros inseridos no banco para {data_base_str}.")


# ---------------------------------------------
# Deteccao de erro do portal
# ---------------------------------------------
def _sem_acento(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKD", s) if not unicodedata.combining(c))


def extrair_erro_portal(txt: str):
    if not txt:
        return None
    plano = _sem_acento(txt).lower()
    if not any(g in plano for g in GATILHOS_ERRO_PORTAL):
        return None
    linhas = [l.strip() for l in txt.splitlines() if l.strip()]
    apos_erros = []
    capt = False
    for l in linhas:
        if _sem_acento(l).lower().startswith("erros"):
            capt = True
            continue
        if capt:
            apos_erros.append(l)
    if apos_erros:
        return " ".join(apos_erros)
    for l in linhas:
        if any(g in _sem_acento(l).lower() for g in GATILHOS_ERRO_PORTAL):
            return l
    return "Erro reportado pelo portal (ver screenshot)."


async def capturar_screenshot(page, tag: str):
    try:
        nome = Path(__file__).parent / f"erro_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{tag}.png"
        await page.screenshot(path=str(nome), full_page=True)
        log(f"  Screenshot salvo: {nome}")
    except Exception as e:
        log(f"  (nao foi possivel salvar screenshot: {e})")


# ---------------------------------------------
# Selecionar formato de saída no portal
# ---------------------------------------------

# Formato preferido. O portal oferece: PDF, CSVbr, CSVus, CSVbrImage, CSVusImage, TXTbr, TXTus
# "CSVbr" = separador ";" e decimal ",". Altere para "CSVus" se preferir "," e "."
FORMATO_SAIDA = "CSVbr"


async def selecionar_formato_saida(page) -> bool:
    """
    Seleciona FORMATO_SAIDA no dropdown 'Formato de Saída' do portal Limine.
    O dropdown fica visível na tela de Carteira Diária antes de clicar Ok.
    """
    try:
        selects = page.locator("select")
        count = await selects.count()
        for i in range(count):
            sel = selects.nth(i)
            opts = await sel.locator("option").all_text_contents()
            opts_limpos = [o.strip() for o in opts]
            if FORMATO_SAIDA in opts_limpos:
                await sel.select_option(label=FORMATO_SAIDA)
                log(f"  Formato de saída '{FORMATO_SAIDA}' selecionado.")
                return True
    except Exception as e:
        log(f"  (erro ao selecionar formato: {e})")

    log(f"  AVISO: dropdown 'Formato de Saída' nao encontrado (opcao '{FORMATO_SAIDA}' ausente).")
    log("  O portal ira baixar no formato padrao (provavelmente PDF).")
    return False


# ---------------------------------------------
# Uma tentativa completa de emissao
# ---------------------------------------------
async def _tentar_emitir(p, data_base, data_base_fmt, pasta, caminho_pdf):
    browser = await p.chromium.launch(
        headless=True,
        downloads_path=str(pasta),
    )
    context = await browser.new_context(
        accept_downloads=True,
        viewport={"width": 1280, "height": 900},
    )
    page = await context.new_page()

    try:
        # 1. LOGIN
        log("Acessando portal...")
        await page.goto(URL_PORTAL, wait_until="networkidle")
        log("Preenchendo credenciais...")
        await page.fill('input[type="text"]', USUARIO)
        await page.fill('input[type="password"]', SENHA)
        await page.click('button:has-text("Entrar"), input[value="Entrar"]')
        await page.wait_for_load_state("networkidle")
        log("Login realizado.")

        # 2. NAVEGAR ATE CARTEIRA DIARIA
        log("Navegando para Relatorios > Carteira Diaria...")
        await page.click('text=Relatórios')
        await page.wait_for_selector('text=Gerencial', timeout=8000)
        link = page.locator('text=Carteira Diária').first
        await link.wait_for(state="attached", timeout=8000)
        await link.scroll_into_view_if_needed()
        await page.wait_for_timeout(500)
        await link.evaluate("el => el.click()")
        await page.wait_for_load_state("networkidle", timeout=30000)
        await page.wait_for_timeout(1500)
        log("Tela Carteira Diaria carregada.")

        # 3. CLICAR "SELECIONAR POR LISTA"
        log("Clicando em 'Selecionar por lista'...")
        await page.click('text=Selecionar por lista')
        await page.wait_for_timeout(1500)

        # 4. SELECIONAR LISTA "CAPIA"
        log(f"Selecionando Lista: {LISTA_FUNDO}...")
        btn_lista = page.locator('#select_m_IP_Carteira_cbList-button')
        await btn_lista.click()
        await page.wait_for_selector('#select_m_IP_Carteira_cbList-menu', state='visible', timeout=5000)
        capia_li = page.locator('#select_m_IP_Carteira_cbList-menu li').filter(has_text=LISTA_FUNDO)
        await capia_li.first.click()
        log(f"  Lista '{LISTA_FUNDO}' selecionada.")
        await page.wait_for_timeout(1500)

        # 5. SELECIONAR CARTEIRA
        log(f"Selecionando Carteira: {CARTEIRA_TEXTO}...")
        btn_carteira = page.locator('#select_m_IP_Carteira_cbPort-button')
        await btn_carteira.click()
        await page.wait_for_timeout(800)
        menu_carteira = page.locator('#select_m_IP_Carteira_cbPort-menu')
        for _ in range(15):
            count = await menu_carteira.locator('li').count()
            if count > 1:
                break
            await page.wait_for_timeout(500)
        carteira_li = menu_carteira.locator('li').filter(has_text=CARTEIRA_TEXTO)
        await carteira_li.first.click()
        log(f"  Carteira selecionada.")
        await page.wait_for_timeout(1500)

        # 6. MARCAR CHECKBOX "BASE DIARIA"
        log("Verificando checkbox Base Diaria...")
        try:
            cb_base = page.get_by_label("Base Diária")
            if not await cb_base.is_checked():
                await cb_base.check()
                log("  Base Diaria marcado.")
            else:
                log("  Base Diaria ja marcado.")
        except Exception:
            await page.evaluate("""
                () => {
                    for (const cb of document.querySelectorAll('input[type=checkbox]')) {
                        const p = cb.closest('td,div,label,span');
                        if (p && p.textContent.includes('Base') && !cb.checked) cb.click();
                    }
                }
            """)
        await page.wait_for_timeout(800)

        # 7. PREENCHER DATA BASE
        log(f"Preenchendo data base: {data_base_fmt}...")
        campo_data = page.locator('#el_cp_m_TF_DtPosicao_dateField')
        await campo_data.wait_for(state="visible", timeout=5000)
        await campo_data.click()
        await page.keyboard.press("Control+a")
        await campo_data.fill(data_base_fmt)
        await page.keyboard.press("Tab")
        await page.wait_for_timeout(500)
        valor_data = await campo_data.input_value()
        log(f"  Data: {valor_data}")
        if data_base_fmt not in (valor_data or ""):
            raise ValueError(
                f"Campo de data ficou com '{valor_data}', esperado '{data_base_fmt}'."
            )

        # 8. SELECIONAR FORMATO DE SAIDA + MARCAR CHECKBOX DOWNLOAD
        log(f"Selecionando formato de saida: {FORMATO_SAIDA}...")
        await selecionar_formato_saida(page)
        await page.wait_for_timeout(400)

        log("Marcando checkbox Download...")
        try:
            cb_dl = page.get_by_label("Download")
            if not await cb_dl.is_checked():
                await cb_dl.check()
                log("  Download marcado.")
            else:
                log("  Download ja marcado.")
        except Exception:
            checkboxes = page.locator('input[type="checkbox"]')
            count = await checkboxes.count()
            if count > 0:
                await checkboxes.nth(count - 1).check()
        await page.wait_for_timeout(500)

        # 9. CLICAR OK — com trava contra erro da plataforma
        log(f"Clicando em Ok e aguardando download ({FORMATO_SAIDA})...")

        loop = asyncio.get_event_loop()
        erro_portal = {"msg": None}
        erro_event = asyncio.Event()

        async def _inspecionar_popup(popup):
            try:
                await popup.wait_for_load_state("domcontentloaded", timeout=15000)
            except Exception:
                pass
            try:
                txt = await popup.evaluate(
                    "() => document.body ? document.body.innerText : ''"
                ) or ""
            except Exception:
                txt = ""
            msg = extrair_erro_portal(txt)
            if msg and not erro_event.is_set():
                erro_portal["msg"] = msg
                erro_event.set()

        def _on_popup(popup):
            loop.create_task(_inspecionar_popup(popup))

        context.on("page", _on_popup)

        download_future = loop.create_future()

        def _on_download(d):
            if not download_future.done():
                download_future.set_result(d)

        page.on("download", _on_download)

        async def _aguardar_download():
            return await download_future

        tarefa_dl = asyncio.ensure_future(_aguardar_download())

        clicou_ok = False
        for seletor in ['input[value="Ok"]', 'button:has-text("Ok")',
                        'input[value="OK"]', 'button:has-text("OK")']:
            try:
                await page.click(seletor, timeout=3000)
                clicou_ok = True
                break
            except PlaywrightTimeout:
                continue
        if not clicou_ok:
            tarefa_dl.cancel()
            raise PlaywrightTimeout("Botao 'Ok' nao encontrado na tela.")

        tarefa_erro = asyncio.ensure_future(erro_event.wait())
        done, pendentes = await asyncio.wait(
            {tarefa_dl, tarefa_erro},
            timeout=DOWNLOAD_TIMEOUT / 1000,
            return_when=asyncio.FIRST_COMPLETED,
        )
        for t in pendentes:
            t.cancel()

        if erro_event.is_set():
            msg = erro_portal["msg"] or "Erro nao especificado pelo portal."
            await capturar_screenshot(page, "sem_dados")
            raise DadosIndisponiveis(msg)

        if tarefa_dl not in done:
            await capturar_screenshot(page, "timeout")
            raise PlaywrightTimeout("Download nao disparou (sem erro explicito do portal).")

        download = tarefa_dl.result()

        # Salva no destino final
        await download.save_as(caminho_pdf)
        temp = Path(await download.path())
        if temp.exists() and temp != caminho_pdf:
            temp.unlink()
        log(f"Arquivo salvo: {caminho_pdf}")
        return True

    finally:
        await context.close()
        await browser.close()


# Quantos dias úteis para trás baixar a cada execução
JANELA_DIAS_UTEIS = 7


# ---------------------------------------------
# Automacao principal
# ---------------------------------------------
async def executar():
    if not USUARIO or not SENHA:
        raise ValueError(
            "Credenciais nao encontradas.\n"
            "Defina SINQIA_USUARIO e SINQIA_SENHA no arquivo .env"
        )

    datas = calcular_ultimos_dias_uteis(JANELA_DIAS_UTEIS)
    log(f"Janela: {datas[0].strftime('%d/%m/%Y')} → {datas[-1].strftime('%d/%m/%Y')} ({len(datas)} dias uteis)")

    # Separa o que falta baixar do que já existe
    pendentes = []
    for data_base in datas:
        data_str = data_base.strftime("%Y-%m-%d")
        data_fmt = data_base.strftime("%d/%m/%Y")
        pasta    = pasta_destino(data_base)
        caminho  = pasta / nome_arquivo(data_base)

        if data_ja_no_banco(data_str):
            log(f"  [{data_fmt}] ja no banco — ignorando.")
            continue
        if caminho.exists():
            log(f"  [{data_fmt}] arquivo no Drive, sem registro no banco — inserindo...")
            inserir_carteira(caminho, data_base)
            continue
        pendentes.append((data_base, data_fmt, pasta, caminho))

    if not pendentes:
        log("Todas as datas ja estao no banco. Nada a baixar.")
        return

    log(f"\n{len(pendentes)} data(s) para baixar: {', '.join(d[1] for d in pendentes)}")

    falhas_tecnicas = []

    async with async_playwright() as p:
        for data_base, data_base_fmt, pasta, caminho in pendentes:
            log(f"\n===== {data_base_fmt} =====")
            ultimo_erro = None
            sucesso = False

            for tentativa in range(1, MAX_TENTATIVAS + 1):
                try:
                    if not caminho.exists():
                        await _tentar_emitir(p, data_base, data_base_fmt, pasta, caminho)
                    else:
                        log("  Arquivo ja presente — tentando insercao no banco...")
                    inserir_carteira(caminho, data_base)
                    sucesso = True
                    break

                except DadosIndisponiveis as e:
                    # Plataforma sem dados para esta data — avisa e passa para a próxima
                    log(f"  Plataforma sem dados: {e}")
                    log("  Pulando para a proxima data.")
                    sucesso = True  # nao e falha tecnica, e situacao esperada
                    break

                except Exception as e:
                    ultimo_erro = e
                    log(f"  Tentativa {tentativa}/{MAX_TENTATIVAS} falhou: {e}")
                    if tentativa < MAX_TENTATIVAS:
                        log(f"  Aguardando {ESPERA_ENTRE}s...")
                        await asyncio.sleep(ESPERA_ENTRE)

            if not sucesso:
                log(f"  FALHA apos {MAX_TENTATIVAS} tentativas — continuando para proxima data.")
                falhas_tecnicas.append((data_base_fmt, ultimo_erro))

    if falhas_tecnicas:
        resumo = "\n".join(f"  {d}: {e}" for d, e in falhas_tecnicas)
        notificar_falha(
            f"❌ Capia (Sinqia) — {len(falhas_tecnicas)} falha(s) tecnica(s)",
            f"Datas com falha:\n{resumo}",
        )
        raise RuntimeError(
            f"{len(falhas_tecnicas)} data(s) falharam:\n{resumo}"
        )


if __name__ == "__main__":
    impedir_suspensao()
    try:
        asyncio.run(executar())
        log("Concluido com sucesso.")
    except DadosIndisponiveis:
        log("Encerrado: plataforma sem dados (ver mensagem acima).")
    except Exception as e:
        log(f"Falha: {e}")
        log("Aguardando proximo horario agendado.")
    finally:
        liberar_suspensao()
