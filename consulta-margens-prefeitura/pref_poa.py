from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import (
    TimeoutException,
    StaleElementReferenceException,
    ElementClickInterceptedException,
)

from pathlib import Path
from datetime import datetime

import pandas as pd
import time
import traceback
import unicodedata
import sqlite3
import hashlib
import sys
from urllib.parse import quote
import json
import re
import os
# python pref_poa.py --sincronizar-google

# ---------- Login e senha ----------

usuario = os.getenv("PORTAL_USUARIO", "")
senha_acesso = os.getenv("PORTAL_SENHA", "senha")

url_login = os.getenv("PORTAL_URL", "")


# ---------- Google Sheets: conexão direta ----------

ID_PLANILHA_GOOGLE = os.getenv("GOOGLE_PLANILHA_ID", "")
ID_ABA_GOOGLE = int(os.getenv("GOOGLE_ABA_ID", "0"))
SINCRONIZAR_GOOGLE = os.getenv("SINCRONIZAR_GOOGLE") == "1"


# ---------- Base e tamanho do lote ----------

QUANTIDADE_POR_EXECUCAO = 1000


# Atualiza o Excel a cada 200 consultas e também ao encerrar.
ATUALIZAR_EXCEL_A_CADA = 200
consultas_desde_exportacao = 0

# NOVAS: somente matrículas nunca consultadas.
# FALHAS: somente matrículas já tentadas e com pendência/falha.
# TODAS: consulta novamente as primeiras N matrículas da base.

# MODO = "NOVAS"
MODO = "FALHAS"


pasta = Path(__file__).resolve().parent
arquivo_base = pasta / "base_local.csv"
arquivo_saida = pasta / "consulta_margens.xlsx"
arquivo_banco = pasta / "consulta_margens.sqlite3"


# ---------- Leitura e preparação do CSV ----------

def normalizar_coluna(texto):
    texto = unicodedata.normalize("NFKD", str(texto))

    texto = "".join(
        caractere
        for caractere in texto
        if not unicodedata.combining(caractere)
    )

    return " ".join(texto.casefold().strip().split())


def normalizar_matricula(valor):
    texto = str(valor).strip()

    # Aceita matrícula exportada como 123.0.
    if re.fullmatch(r"[0-9]+\.0+", texto):
        texto = texto.split(".")[0]

    # Preserva zeros no início.
    return texto if re.fullmatch(r"[0-9]+", texto) else ""


def ler_base(caminho):
    if not caminho.is_file():
        raise FileNotFoundError(
            f"Coloque o CSV na mesma pasta do código: {caminho}"
        )

    for codificacao in ("utf-8-sig", "cp1252"):
        try:
            base = pd.read_csv(
                caminho,
                sep=None,
                engine="python",
                dtype=str,
                encoding=codificacao,
                keep_default_na=False,
            )
            break

        except UnicodeDecodeError:
            continue

    else:
        raise ValueError(
            "Não foi possível identificar a codificação do CSV."
        )

    colunas = {}

    for coluna in base.columns:
        chave = normalizar_coluna(coluna)

        if chave in colunas:
            raise ValueError(f"Coluna duplicada no CSV: {coluna}")

        colunas[chave] = coluna

    if "nome" not in colunas or "matricula" not in colunas:
        raise ValueError(
            "O CSV precisa das colunas Nome e Matrícula. "
            f"Encontradas: {list(base.columns)}"
        )

    base = base[
        [colunas["nome"], colunas["matricula"]]
    ].copy()

    base.columns = ["Nome na base", "Matrícula"]

    base["Nome na base"] = base["Nome na base"].str.strip()

    base["Matrícula"] = base["Matrícula"].map(
        normalizar_matricula
    )

    invalidas = int(base["Matrícula"].eq("").sum())

    if invalidas:
        print(
            "Linhas ignoradas por matrícula vazia/inválida: "
            f"{invalidas}"
        )

    base = base.loc[base["Matrícula"].ne("")].copy()

    duplicadas = int(base.duplicated("Matrícula").sum())

    if duplicadas:
        print(f"Matrículas repetidas ignoradas: {duplicadas}")

    return base.drop_duplicates(
        "Matrícula",
        keep="first",
    )


# ---------- Banco SQLite ----------

def abrir_banco(caminho):
    conexao = sqlite3.connect(caminho, timeout=30)

    conexao.execute("""
        CREATE TABLE IF NOT EXISTS consultas (
            matricula TEXT PRIMARY KEY,
            resultado TEXT NOT NULL,
            situacao TEXT NOT NULL,
            atualizado_em TEXT NOT NULL,
            tentativas INTEGER NOT NULL DEFAULT 1
        )
    """)

    conexao.commit()

    # Recupera registros antigos salvos antes de receber um status final.
    with conexao:
        for matricula, payload in conexao.execute(
            "SELECT matricula, resultado FROM consultas"
        ).fetchall():
            registro = json.loads(payload)
            if not str(registro.get("Status", "")).strip():
                registro["Status"] = "Interrompido"
                anterior = str(registro.get("Observação", "")).strip()
                motivo = (
                    "Execução anterior terminou sem status final. "
                    "Reconsultar usando MODO = FALHAS."
                )
                registro["Observação"] = " | ".join(
                    parte for parte in (anterior, motivo) if parte
                )
                conexao.execute(
                    "UPDATE consultas SET resultado = ?, situacao = 'falha' "
                    "WHERE matricula = ?",
                    (json.dumps(registro, ensure_ascii=False), matricula),
                )
    preparar_google(conexao)
    return conexao


def situacao_registro(registro):
    status = str(registro.get("Status", ""))

    return (
        "sucesso"
        if status in {
            "Concluído",
            "Consultado — mês não exibido",
        }
        else "falha"
    )


def salvar_registro(conexao, registro):
    matricula = normalizar_matricula(
        registro["Matrícula"]
    )

    if not matricula:
        raise ValueError(
            "Tentativa de salvar matrícula inválida."
        )

    registro = dict(registro)
    registro["Matrícula"] = matricula

    with conexao:
        conexao.execute("""
            INSERT INTO consultas (
                matricula,
                resultado,
                situacao,
                atualizado_em,
                tentativas
            )
            VALUES (?, ?, ?, ?, 1)

            ON CONFLICT(matricula) DO UPDATE SET
                resultado = excluded.resultado,
                situacao = excluded.situacao,
                atualizado_em = excluded.atualizado_em,
                tentativas = consultas.tentativas + 1
        """, (
            matricula,
            json.dumps(
                registro,
                ensure_ascii=False,
            ),
            situacao_registro(registro),
            datetime.now().astimezone().isoformat(
                timespec="seconds"
            ),
        ))
        registrar_pendente_google(conexao, registro)


# ---------- Importação do Excel anterior ----------

def importar_excel_anterior(conexao, caminho):
    # Importa o Excel existente somente quando o banco está vazio.
    quantidade = conexao.execute(
        "SELECT COUNT(*) FROM consultas"
    ).fetchone()[0]

    if quantidade or not caminho.is_file():
        return

    anterior = pd.read_excel(
        caminho,
        dtype=str,
        keep_default_na=False,
    )

    if "Matrícula" not in anterior.columns:
        raise ValueError(
            "O Excel existente não contém a coluna Matrícula."
        )

    for registro in anterior.to_dict("records"):
        matricula = normalizar_matricula(
            registro.get("Matrícula", "")
        )

        if matricula:
            registro["Matrícula"] = matricula
            salvar_registro(conexao, registro)

    print(
        "Resultados do Excel existente importados para o banco."
    )


# ---------- Seleção do lote ----------

def selecionar_lote(base, conexao, quantidade, modo):
    if not isinstance(quantidade, int) or quantidade < 1:
        raise ValueError(
            "QUANTIDADE_POR_EXECUCAO deve ser um inteiro positivo."
        )

    modo = modo.upper().strip()

    if modo not in {"NOVAS", "FALHAS", "TODAS"}:
        raise ValueError(
            "MODO deve ser NOVAS, FALHAS ou TODAS."
        )

    existentes = dict(
        conexao.execute(
            "SELECT matricula, situacao FROM consultas"
        ).fetchall()
    )

    if modo == "NOVAS":
        selecionada = base.loc[
            ~base["Matrícula"].isin(existentes)
        ]

    elif modo == "FALHAS":
        falhas = {
            matricula
            for matricula, situacao in existentes.items()
            if situacao == "falha"
        }

        selecionada = base.loc[
            base["Matrícula"].isin(falhas)
        ]

    else:
        selecionada = base

    print(f"Matrículas únicas válidas no CSV: {len(base)}")
    print(
        f"Disponíveis no modo {modo}: {len(selecionada)}"
    )

    return selecionada.head(quantidade).copy()


# ---------- Excel acumulado ----------

def exportar_excel(conexao, caminho):
    registros = [
        json.loads(linha[0])
        for linha in conexao.execute(
            "SELECT resultado FROM consultas ORDER BY rowid"
        )
    ]

    if not registros:
        return

    temporario = caminho.with_name(
        caminho.stem + ".temporario.xlsx"
    )

    try:
        pd.DataFrame(registros).to_excel(
            temporario,
            index=False,
        )

        temporario.replace(caminho)

        print(f"Excel acumulado atualizado: {caminho}")

    except PermissionError:
        print(
            "Não foi possível atualizar o Excel. "
            "Feche o arquivo no Excel e execute novamente. "
            "Os resultados continuam salvos no banco."
        )

    finally:
        temporario.unlink(missing_ok=True)


# ---------- Sincronização direta com Google Sheets ----------

def versao_google(registro):
    texto = json.dumps(registro, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(texto.encode("utf-8")).hexdigest()


def registrar_pendente_google(conexao, registro):
    conexao.execute("""
        INSERT INTO google_envios (matricula, versao, enviado_em)
        VALUES (?, ?, NULL)
        ON CONFLICT(matricula) DO UPDATE SET
            versao = excluded.versao, enviado_em = NULL
        WHERE google_envios.versao <> excluded.versao
    """, (str(registro["Matrícula"]), versao_google(registro)))


def preparar_google(conexao):
    with conexao:
        conexao.execute("""
            CREATE TABLE IF NOT EXISTS google_envios (
                matricula TEXT PRIMARY KEY,
                versao TEXT NOT NULL,
                enviado_em TEXT
            )
        """)
        for (payload,) in conexao.execute("SELECT resultado FROM consultas").fetchall():
            registrar_pendente_google(conexao, json.loads(payload))


def letra_coluna(numero):
    texto = ""
    while numero:
        numero, resto = divmod(numero - 1, 26)
        texto = chr(65 + resto) + texto
    return texto


def criar_sessao_google():
    try:
        from google.oauth2 import service_account
        from google.auth.transport.requests import AuthorizedSession
    except ImportError as erro:
        raise RuntimeError(
            "Instale a biblioteca no terminal: python -m pip install --user google-auth requests"
        ) from erro

    credencial = Path(os.getenv("GOOGLE_CREDENCIAL", "credencial"))
    if not credencial.is_file():
        raise RuntimeError("Configure GOOGLE_CREDENCIAL com o caminho de um arquivo local.")
    credenciais = service_account.Credentials.from_service_account_file(
        str(credencial), scopes=["https://www.googleapis.com/auth/spreadsheets"]
    )
    return AuthorizedSession(credenciais)


def requisicao_google(sessao, metodo, url, **kwargs):
    resposta = sessao.request(metodo, url, timeout=60, **kwargs)
    if not 200 <= resposta.status_code < 300:
        raise RuntimeError(
            f"Google Sheets respondeu HTTP {resposta.status_code}. "
            "Confira o acesso da conta de serviço, a API ativada e a conexão."
        )
    return resposta.json()


def sincronizar_google(conexao):
    if not SINCRONIZAR_GOOGLE:
        print("Sincronização Google desativada. Resultados mantidos no banco.")
        return False

    preparar_google(conexao)
    total = conexao.execute(
        "SELECT COUNT(*) FROM google_envios WHERE enviado_em IS NULL"
    ).fetchone()[0]
    print(f"Resultados pendentes no Google Sheets: {total}.")
    if not total:
        return True

    sessao = None
    try:
        sessao = criar_sessao_google()
        url = "https://sheets.googleapis.com/v4/spreadsheets/" + ID_PLANILHA_GOOGLE
        meta = requisicao_google(
            sessao, "GET", url,
            params={"fields": "sheets(properties(sheetId,title,gridProperties(rowCount)))"},
        )
        aba = next((
            item["properties"] for item in meta.get("sheets", [])
            if item["properties"]["sheetId"] == ID_ABA_GOOGLE
        ), None)
        if aba is None:
            raise RuntimeError("A aba configurada não foi encontrada no Google Sheets.")

        nome_aba = "'" + aba["title"].replace("'", "''") + "'"
        limite_linhas = aba["gridProperties"]["rowCount"]
        cabecalho = requisicao_google(
            sessao, "GET", url + "/values/" + quote(nome_aba + "!1:1", safe=""),
        ).get("values", [])
        if not cabecalho:
            raise RuntimeError("A planilha online precisa ter seus cabeçalhos na linha 1.")
        cabecalho = [str(c).strip() for c in cabecalho[0]]
        if len([c for c in cabecalho if c]) != len(set(c for c in cabecalho if c)):
            raise RuntimeError("Há cabeçalhos duplicados na planilha online.")
        obrigatorios = [
            "Matrícula", "Cliente", "Empresa", "Margem", "Margem Crédito",
            "Margem Benefícios", "Saldo da Margem Normal",
            "Saldo da Margem Cartão de Crédito", "Saldo da Margem Cartão Benefício",
            "Status", "Observação",
        ]
        faltantes = [c for c in obrigatorios if c not in cabecalho]
        if faltantes:
            raise RuntimeError("Colunas ausentes na planilha online: " + ", ".join(faltantes))
        colunas = {campo: cabecalho.index(campo) + 1 for campo in obrigatorios}
        if "Nome na base" in cabecalho:
            colunas["Nome na base"] = cabecalho.index("Nome na base") + 1

        coluna_id = letra_coluna(colunas["Matrícula"])
        valores = requisicao_google(
            sessao, "GET", url + "/values/" + quote(
                nome_aba + "!" + coluna_id + "2:" + coluna_id + str(limite_linhas), safe=""
            ), params={"valueRenderOption": "UNFORMATTED_VALUE"},
        ).get("values", [])
        indice = {}
        for linha, valores_linha in enumerate(valores, start=2):
            if not valores_linha:
                continue
            matricula = normalizar_matricula(valores_linha[0])
            if not matricula:
                continue
            if matricula in indice:
                raise RuntimeError(
                    "Há matrícula duplicada na planilha online. Corrija a duplicação antes de sincronizar."
                )
            indice[matricula] = linha
        proxima_linha = len(valores) + 2

        while True:
            pendentes = conexao.execute("""
                SELECT c.matricula, c.resultado, g.versao
                FROM consultas c JOIN google_envios g ON g.matricula = c.matricula
                WHERE g.enviado_em IS NULL
                ORDER BY c.rowid LIMIT 50
            """).fetchall()
            if not pendentes:
                print("Google Sheets atualizado. Mesmo link e mesma aba.")
                return True

            alteracoes = []
            ultima_linha = 1
            for matricula, payload, versao in pendentes:
                registro = json.loads(payload)
                if matricula not in indice:
                    indice[matricula] = proxima_linha
                    proxima_linha += 1
                linha = indice[matricula]
                ultima_linha = max(ultima_linha, linha)
                for campo, coluna in colunas.items():
                    if campo not in registro:
                        continue
                    valor = registro[campo]
                    if valor is None:
                        valor = ""
                    alteracoes.append({
                        "range": f"{nome_aba}!{letra_coluna(coluna)}{linha}",
                        "values": [[valor]],
                    })

            if ultima_linha > limite_linhas:
                requisicao_google(sessao, "POST", url + ":batchUpdate", json={
                    "requests": [{"appendDimension": {
                        "sheetId": ID_ABA_GOOGLE, "dimension": "ROWS",
                        "length": ultima_linha - limite_linhas,
                    }}]
                })
                limite_linhas = ultima_linha

            requisicao_google(sessao, "POST", url + "/values:batchUpdate", json={
                "valueInputOption": "RAW", "data": alteracoes,
            })
            # Só confirma no banco depois de o Google aceitar a gravação.
            momento = datetime.now().astimezone().isoformat(timespec="seconds")
            with conexao:
                for matricula, _, versao in pendentes:
                    conexao.execute("""
                        UPDATE google_envios SET enviado_em = ?
                        WHERE matricula = ? AND versao = ?
                    """, (momento, matricula, versao))
            print(f"Google Sheets confirmou {len(pendentes)} matrícula(s).")

    except Exception as erro:
        print(f"Sincronização Google pendente: {erro}")
        print("Os resultados permanecem no banco. Reenvie com:")
        print("python pref_poa.py --sincronizar-google")
        return False
    finally:
        if sessao is not None:
            sessao.close()


# Atualiza somente a planilha online, sem consultar novamente o portal.
if "--sincronizar-google" in sys.argv:
    if not arquivo_banco.is_file():
        raise SystemExit("Banco consulta_margens.sqlite3 não encontrado nesta pasta.")
    banco_envio = abrir_banco(arquivo_banco)
    try:
        confirmado = sincronizar_google(banco_envio)
    finally:
        banco_envio.close()
    raise SystemExit(0 if confirmado else 1)


# ---------- Preparar base e lote antes de abrir o Chrome ----------

if not url_login or not usuario or senha_acesso in {"", "senha"}:
    raise SystemExit("Configure PORTAL_URL, PORTAL_USUARIO e PORTAL_SENHA para um ambiente autorizado.")

base = ler_base(arquivo_base)
banco = abrir_banco(arquivo_banco)

try:
    importar_excel_anterior(
        banco,
        arquivo_saida,
    )

    lote = selecionar_lote(
        base,
        banco,
        QUANTIDADE_POR_EXECUCAO,
        MODO,
    )

    lista_matricula = lote["Matrícula"].tolist()

    nomes_base = dict(
        zip(
            lote["Matrícula"],
            lote["Nome na base"],
        )
    )

    print(
        f"Este lote consultará "
        f"{len(lista_matricula)} matrícula(s)."
    )

    if not lista_matricula:
        exportar_excel(banco, arquivo_saida)
        sincronizar_google(banco)

        print(
            "Nenhuma matrícula disponível neste modo. "
            "O Chrome não será aberto."
        )

        raise SystemExit(0)

except BaseException:
    banco.close()
    raise


# ---------- Chrome ----------

options = webdriver.ChromeOptions()

try:
    servico = Service(
        ChromeDriverManager().install()
    )

    navegador = webdriver.Chrome(
        service=servico,
        options=options,
    )

    navegador.maximize_window()
    navegador.implicitly_wait(0)

    espera = WebDriverWait(
        navegador,
        10,
        poll_frequency=0.2,
    )

except BaseException:
    banco.close()
    raise


# ---------- XPaths ----------

xpath_login = (
    "/html/body/table/tbody/tr[2]/td[2]/table/tbody/tr/td/"
    "form/table/tbody/tr[3]/td[2]/table/tbody/tr/td/table/"
    "tbody/tr[1]/td[2]/p/input"
)

xpath_senha = (
    "/html/body/table/tbody/tr[2]/td[2]/table/tbody/tr/td/"
    "form/table/tbody/tr[3]/td[2]/table/tbody/tr/td/table/"
    "tbody/tr[4]/td[2]/p/input"
)

xpath_entrar = (
    "/html/body/table/tbody/tr[2]/td[2]/table/tbody/tr/td/"
    "form/table/tbody/tr[3]/td[2]/table/tbody/tr/td/table/"
    "tbody/tr[6]/td[2]/p/input"
)

xpath_voltar_sistema = (
    "/html/body/table/tbody/tr[2]/td[2]/table/tbody/tr/td/"
    "form/table/tbody/tr[2]/td[2]/a"
)

xpath_botao_aviso = (
    '//div[contains(@class,"ui-dialog-buttonpane")]//button'
)

xpath_campo_matricula = (
    "/html/body/table/tbody/tr[2]/td[2]/table[2]/"
    "tbody/tr/td/form/table/tbody/tr[3]/td[2]/"
    "table/tbody/tr/td/table/tbody/tr[1]/td[2]/p/input"
)

xpath_buscar = (
    "/html/body/table/tbody/tr[2]/td[2]/table[2]/"
    "tbody/tr/td/form/table/tbody/tr[3]/td[2]/"
    "table/tbody/tr/td/table/tbody/tr[3]/td[2]/p/input"
)

xpath_mes = '//*[@id="linha1"]/td[1]'
xpath_saldo_margem = '//*[@id="linha1"]/td[6]'


# ---------- Avisos e camada que bloqueia os cliques ----------

def fechar_avisos():
    limite = time.monotonic() + 10

    while time.monotonic() < limite:
        clicou = False
        botao_visivel = False

        for botao in navegador.find_elements(
            By.XPATH,
            xpath_botao_aviso,
        ):
            try:
                if not botao.is_displayed():
                    continue

                botao_visivel = True

                if botao.is_enabled():
                    botao.click()
                    clicou = True
                    break

            except (
                StaleElementReferenceException,
                ElementClickInterceptedException,
            ):
                botao_visivel = True
                break

        if clicou:
            # Somente após fechar um aviso.
            time.sleep(0.1)
            continue

        try:
            overlay_visivel = any(
                elemento.is_displayed()
                for elemento in navegador.find_elements(
                    By.CSS_SELECTOR,
                    ".ui-widget-overlay",
                )
            )

        except StaleElementReferenceException:
            continue

        if not overlay_visivel and not botao_visivel:
            return

        time.sleep(0.1)

    raise TimeoutException(
        "Um aviso ou a camada ui-widget-overlay continua "
        "bloqueando a página."
    )


# ---------- Clique com tratamento de aviso ----------

def clicar_elemento(localizador, descricao):
    def tentar(driver):
        fechar_avisos()

        try:
            elemento = EC.element_to_be_clickable(
                localizador
            )(driver)

            if not elemento:
                return False

            elemento.click()
            return True

        except (
            ElementClickInterceptedException,
            StaleElementReferenceException,
        ):
            return False

    espera.until(
        tentar,
        message=f"Não consegui clicar em: {descricao}",
    )

    fechar_avisos()


# ---------- Menus ----------

def normalizar_texto(texto):
    texto = unicodedata.normalize(
        "NFKD",
        texto,
    )

    texto = "".join(
        caractere
        for caractere in texto
        if not unicodedata.combining(caractere)
    )

    return " ".join(texto.casefold().split())


def localizar_menu(driver, nome):
    nome_normalizado = normalizar_texto(nome)

    for link in driver.find_elements(
        By.XPATH,
        "/html/body/table/tbody/tr[2]/td[1]//a",
    ):
        try:
            if (
                link.is_displayed()
                and link.is_enabled()
                and normalizar_texto(link.text)
                == nome_normalizado
            ):
                return link

        except StaleElementReferenceException:
            return False

    return False


def clicar_menu(nome):
    def tentar(driver):
        fechar_avisos()

        try:
            menu = localizar_menu(driver, nome)

            if not menu:
                return False

            menu.click()
            return True

        except (
            ElementClickInterceptedException,
            StaleElementReferenceException,
        ):
            return False

    espera.until(
        tentar,
        message=f"Não consegui abrir o menu: {nome}",
    )

    fechar_avisos()


# ---------- Login ----------

def fazer_login():
    print("Fazendo login...")

    navegador.get(url_login)

    login = espera.until(
        EC.visibility_of_element_located((
            By.XPATH,
            xpath_login,
        ))
    )

    login.clear()
    login.send_keys(usuario)

    senha = espera.until(
        EC.visibility_of_element_located((
            By.XPATH,
            xpath_senha,
        ))
    )

    senha.clear()
    senha.send_keys(senha_acesso)

    clicar_elemento(
        (By.XPATH, xpath_entrar),
        "Entrar",
    )

    espera.until(
        lambda driver: localizar_menu(
            driver,
            "Outras Matrículas",
        ),
        message="Login não confirmado.",
    )

    fechar_avisos()


# ---------- Encerrar e voltar ----------

def encerrar_sessao():
    print("Encerrando sessão...")

    clicar_menu("Encerrar")

    clicar_elemento(
        (By.XPATH, xpath_voltar_sistema),
        "Voltar ao sistema",
    )

    espera.until(
        EC.visibility_of_element_located((
            By.XPATH,
            xpath_login,
        ))
    )


# ---------- Leitura imediata dos campos opcionais ----------

def texto_visivel(xpath):
    for elemento in navegador.find_elements(
        By.XPATH,
        xpath,
    ):
        if elemento.is_displayed():
            texto = elemento.text.strip()

            if texto:
                return texto

    return ""


# ---------- Empresa e margens: uma vez por matrícula ----------

def coletar_dados_fixos():
    campos = {
        "empresa": "Empresa",
        "margem": "Margem",
        "margem credito": "Margem Crédito",
        "margem beneficios": "Margem Benefícios",
    }

    encontrados = {}

    def localizar_campos(driver):
        try:
            linhas = driver.find_elements(
                By.XPATH,
                '//*[@id="idStrutsFormName"]/table[1]/tbody/tr | '
                '//*[@id="idStrutsFormName"]/table[1]/tr',
            )

            for linha in linhas:
                if not linha.is_displayed():
                    continue

                celulas = linha.find_elements(
                    By.XPATH,
                    "./td | ./th",
                )

                for indice, celula in enumerate(
                    celulas[:-1]
                ):
                    rotulo = normalizar_texto(
                        celula.text
                    ).rstrip(":").strip()

                    if rotulo in campos:
                        proxima = celulas[indice + 1]
                        valor = proxima.text.strip()

                        if (
                            proxima.is_displayed()
                            and valor
                        ):
                            encontrados[
                                campos[rotulo]
                            ] = valor

            if all(
                nome in encontrados
                for nome in campos.values()
            ):
                return encontrados.copy()

        except StaleElementReferenceException:
            return False

        return False

    try:
        espera.until(localizar_campos)

    except TimeoutException:
        pass

    return encontrados


# ---------- Saldo de cada tipo ----------

def consultar_saldo(indice, nome_tipo):
    print(f"Consultando {nome_tipo}...")

    clicar_menu(
        "Consignações/Margem Consignável"
    )

    def selecionar_tipo(driver):
        fechar_avisos()

        try:
            elemento = EC.element_to_be_clickable(
                (By.ID, "margens")
            )(driver)

            if not elemento:
                return False

            Select(elemento).select_by_index(
                indice
            )

            return True

        except (
            ElementClickInterceptedException,
            StaleElementReferenceException,
        ):
            return False

    espera.until(
        selecionar_tipo,
        message=(
            f"Não consegui selecionar {nome_tipo}."
        ),
    )

    clicar_elemento(
        (By.ID, "cmdOK"),
        "Consultar",
    )

    espera.until(
        lambda driver: driver.execute_script(
            "return document.readyState"
        ) == "complete"
    )

    espera.until(
        EC.visibility_of_element_located((
            By.ID,
            "margens",
        ))
    )

    fechar_avisos()

    # Sem espera para mês ausente.
    mes = texto_visivel(xpath_mes)

    if not mes:
        print(
            f"{nome_tipo}: mês não exibido. "
            "Próximo tipo."
        )

        return "Mês não exibido", ""

    # Não clica no mês.
    saldo = texto_visivel(
        xpath_saldo_margem
    )

    if not saldo:
        print(
            f"{nome_tipo}: mês encontrado, "
            "mas saldo vazio."
        )

        return (
            "Saldo não exibido",
            f"{nome_tipo}: mês {mes} encontrado, "
            "mas saldo não exibido.",
        )

    print(
        f"{nome_tipo} | Mês: {mes} | "
        f"Saldo da Margem: {saldo}"
    )

    return saldo, ""


# ---------- Salvamento por matrícula ----------

def salvar_dados(registro):
    global consultas_desde_exportacao

    salvar_registro(banco, registro)
    consultas_desde_exportacao += 1

    total = banco.execute("SELECT COUNT(*) FROM consultas").fetchone()[0]
    print(
        f"Salvo no banco: matrícula {registro['Matrícula']}. "
        f"Total acumulado: {total}."
    )

    if consultas_desde_exportacao >= ATUALIZAR_EXCEL_A_CADA:
        exportar_excel(banco, arquivo_saida)
        consultas_desde_exportacao = 0


# ---------- Execução ----------

try:
    for matricula in lista_matricula:
        inicio_matricula = time.monotonic()

        print(
            f"\nConsultando matrícula: {matricula}"
        )

        registro = {
            "Matrícula": matricula,
            "Nome na base": nomes_base.get(
                matricula,
                "",
            ),
            "Cliente": "Não coletado",
            "Empresa": "Não coletado",
            "Margem": "Não coletado",
            "Margem Crédito": "Não coletado",
            "Margem Benefícios": "Não coletado",
            "Saldo da Margem Normal": "Não consultado",
            "Saldo da Margem Cartão de Crédito": "Não consultado",
            "Saldo da Margem Cartão Benefício": "Não consultado",
            "Status": "",
            "Observação": "",
        }

        observacoes = []
        login_confirmado = False
        etapa = "Login"

        try:
            fazer_login()
            login_confirmado = True

            etapa = "Abrir consulta da matrícula"

            # ---------- Abrir matrícula ----------

            clicar_menu("Outras Matrículas")

            campo_matricula = espera.until(
                EC.visibility_of_element_located((
                    By.XPATH,
                    xpath_campo_matricula,
                ))
            )

            campo_matricula.clear()
            campo_matricula.send_keys(
                str(matricula)
            )

            clicar_elemento(
                (By.XPATH, xpath_buscar),
                "Buscar matrícula",
            )

            cliente = espera.until(
                EC.visibility_of_element_located((
                    By.XPATH,
                    "/html/body/table/tbody/tr[2]/td[2]/"
                    "table[1]/tbody/tr[1]/td",
                ))
            )

            registro["Cliente"] = (
                cliente.text.strip()
            )

            # ---------- Empresa e três margens ----------

            clicar_menu(
                "Consignações/Margem Consignável"
            )

            dados_fixos = coletar_dados_fixos()
            registro.update(dados_fixos)

            for campo in [
                "Empresa",
                "Margem",
                "Margem Crédito",
                "Margem Benefícios",
            ]:
                if campo not in dados_fixos:
                    observacoes.append(
                        f"Não foi possível ler {campo}."
                    )

            if not dados_fixos and not navegador.find_elements(By.ID, "margens"):
                raise TimeoutException(
                    "O portal não exibiu os campos de margem nem o seletor "
                    "para este vínculo. A consulta precisa de revisão; "
                    "nenhum valor foi presumido como zero."
                )

            # ---------- Normal ----------

            try:
                saldo, motivo = consultar_saldo(
                    0,
                    "Normal",
                )

                registro[
                    "Saldo da Margem Normal"
                ] = saldo

                if motivo:
                    observacoes.append(motivo)

            except (
                TimeoutException,
                StaleElementReferenceException,
            ) as erro:
                registro[
                    "Saldo da Margem Normal"
                ] = "Falha na consulta"

                observacoes.append(
                    "Normal: "
                    f"{erro.msg or 'Falha na leitura.'}"
                )

            # ---------- Cartão de crédito ----------

            try:
                saldo, motivo = consultar_saldo(
                    1,
                    "Cartão de crédito",
                )

                registro[
                    "Saldo da Margem Cartão de Crédito"
                ] = saldo

                if motivo:
                    observacoes.append(motivo)

            except (
                TimeoutException,
                StaleElementReferenceException,
            ) as erro:
                registro[
                    "Saldo da Margem Cartão de Crédito"
                ] = "Falha na consulta"

                observacoes.append(
                    "Cartão de crédito: "
                    f"{erro.msg or 'Falha na leitura.'}"
                )

            # ---------- Cartão benefício ----------

            try:
                saldo, motivo = consultar_saldo(
                    2,
                    "Cartão benefício",
                )

                registro[
                    "Saldo da Margem Cartão Benefício"
                ] = saldo

                if motivo:
                    observacoes.append(motivo)

            except (
                TimeoutException,
                StaleElementReferenceException,
            ) as erro:
                registro[
                    "Saldo da Margem Cartão Benefício"
                ] = "Falha na consulta"

                observacoes.append(
                    "Cartão benefício: "
                    f"{erro.msg or 'Falha na leitura.'}"
                )

            colunas_saldo = [
                "Saldo da Margem Normal",
                "Saldo da Margem Cartão de Crédito",
                "Saldo da Margem Cartão Benefício",
            ]

            if observacoes:
                registro["Status"] = (
                    "Consultado com pendências"
                )

            elif any(
                registro[coluna] == "Mês não exibido"
                for coluna in colunas_saldo
            ):
                registro["Status"] = (
                    "Consultado — mês não exibido"
                )

            else:
                registro["Status"] = "Concluído"

        except TimeoutException as erro:
            registro["Status"] = (
                "Falha ao abrir consulta"
            )

            observacoes.append(
                f"{etapa}: "
                f"{erro.msg or 'Elemento obrigatório não encontrado.'}"
            )

        except KeyboardInterrupt:
            registro["Status"] = "Interrompido"
            observacoes.append(
                "Consulta interrompida pelo usuário antes de terminar. "
                "Os dados já lidos foram preservados."
            )
            raise

        except Exception as erro:
            registro["Status"] = "Erro inesperado"
            observacoes.append(f"{type(erro).__name__}: {erro}")
            raise

        finally:
            if not str(registro.get("Status", "")).strip():
                registro["Status"] = "Interrompido"
                observacoes.append("Consulta terminou sem status final.")

            registro["Observação"] = (
                " | ".join(observacoes)
            )

            try:
                salvar_dados(registro)

            finally:
                if login_confirmado:
                    encerrar_sessao()

            if not login_confirmado:
                print(
                    "Login falhou. Lote interrompido "
                    "para não repetir tentativas de acesso."
                )
                break

            duracao = (
                time.monotonic()
                - inicio_matricula
            )

            print(
                f"Matrícula {matricula} finalizada "
                f"em {duracao:.1f} segundos."
            )

    print(
        f"\nProcesso finalizado. Arquivo: {arquivo_saida}"
    )

except Exception:
    print("\nErro inesperado.")
    print("URL atual:", navegador.current_url)
    traceback.print_exc()

finally:
    # Exporta uma única vez, inclusive após Ctrl+C.
    # Cada consulta já foi salva individualmente no banco.
    try:
        navegador.quit()

    finally:
        try:
            exportar_excel(
                banco,
                arquivo_saida,
            )

        finally:
            try:
                sincronizar_google(banco)
            finally:
                banco.close()