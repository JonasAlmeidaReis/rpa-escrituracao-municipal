from __future__ import annotations

import getpass
import re
import time
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pandas as pd
from selenium import webdriver
from selenium.common.exceptions import ElementNotInteractableException, TimeoutException
from selenium.webdriver import ActionChains
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.select import Select
from selenium.webdriver.support.ui import WebDriverWait

DEFAULT_LAYOUT_PATH = Path("layout") / "Layout_RPAs.xlsx"
DEFAULT_LAYOUT_SHEET = "Layout"


@dataclass
class Credentials:
    username: str = ""
    password: str = ""


class BrowserSession:
    def __init__(self, timeout_seconds: int = 10) -> None:
        self.driver = webdriver.Chrome()
        self.driver.maximize_window()
        self.wait = WebDriverWait(self.driver, timeout_seconds)

    def close(self) -> None:
        self.driver.quit()


def normalize_key(value: str) -> str:
    text = unicodedata.normalize("NFKD", str(value))
    text = "".join(char for char in text if not unicodedata.combining(char))
    text = re.sub(r"[^a-zA-Z0-9]+", "_", text.lower()).strip("_")
    return text


def is_missing(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, str):
        return value.strip() == ""
    return bool(pd.isna(value))


def parse_decimal(value: Any) -> float:
    if is_missing(value):
        raise ValueError("valor numérico ausente.")

    if isinstance(value, (int, float)):
        return float(value)

    text = str(value).strip()
    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        text = text.replace(",", ".")

    return float(text)


def to_cnpj(value: Any) -> str:
    digits = "".join(char for char in str(value) if char.isdigit())
    if len(digits) > 14:
        raise ValueError(f"CNPJ inválido (mais de 14 dígitos): {value}")
    return digits.zfill(14)


def to_date(value: Any, fmt: str) -> str:
    date_value = pd.to_datetime(value, dayfirst=True, errors="coerce")
    if pd.isna(date_value):
        raise ValueError(f"Data inválida: {value}")
    return date_value.strftime(fmt)


def to_day(value: Any) -> str:
    return to_date(value, "%d")


def to_money_text(value: Any) -> str:
    if isinstance(value, str) and value.strip():
        return value.strip()
    return f"{parse_decimal(value):.2f}".replace(".", ",")


def to_cent_value(value: Any) -> str:
    return str(int(round(parse_decimal(value) * 100)))


def to_aliquota_milhar(value: Any) -> str:
    return f"{int(round(parse_decimal(value) * 100)):03d}"


def require_value(row: pd.Series, column: str, row_number: int) -> Any:
    if column not in row or is_missing(row[column]):
        raise ValueError(f"Coluna obrigatória '{column}' vazia na linha {row_number}.")
    return row[column]


def optional_text(row: pd.Series, column: str, default: str = "") -> str:
    if column not in row or is_missing(row[column]):
        return default
    return str(row[column]).strip()


def ask_text(prompt: str, allow_empty: bool = False, default: str = "") -> str:
    while True:
        value = input(prompt).strip()
        if value:
            return value
        if allow_empty:
            return default
        print("Campo obrigatório.")


def ask_secret(prompt: str, allow_empty: bool = False, default: str = "") -> str:
    while True:
        value = getpass.getpass(prompt).strip()
        if value:
            return value
        if allow_empty:
            return default
        print("Campo obrigatório.")


def ask_yes_no(prompt: str, default: bool = False) -> bool:
    hint = "S/n" if default else "s/N"
    raw = input(f"{prompt} [{hint}]: ").strip().lower()
    if not raw:
        return default
    return raw in {"s", "sim", "y", "yes"}


def clear_and_type(element: Any, value: Any, tab_after: bool = False) -> None:
    element.click()
    element.send_keys(Keys.CONTROL, "a")
    element.send_keys(Keys.DELETE)
    element.send_keys(str(value))
    if tab_after:
        element.send_keys(Keys.TAB)


def action_type_with_tab(driver: Any, element: Any, value: Any) -> None:
    actions = ActionChains(driver)
    actions.click(on_element=element)
    actions.send_keys(str(value))
    actions.send_keys(Keys.TAB)
    actions.perform()


def find_and_click_optional(driver: Any, by: str, locator: str, timeout: int = 3) -> bool:
    try:
        element = WebDriverWait(driver, timeout).until(EC.presence_of_element_located((by, locator)))
        element.click()
        return True
    except TimeoutException:
        return False


def normalize_competencia_mm_yyyy(value: str) -> str:
    digits = "".join(char for char in value if char.isdigit())
    if len(digits) != 6:
        raise ValueError("Competência inválida. Use MMYYYY ou MM/YYYY.")
    month = int(digits[:2])
    year = int(digits[2:])
    if month < 1 or month > 12:
        raise ValueError("Mês inválido na competência.")
    if year < 2000:
        raise ValueError("Ano inválido na competência.")
    return f"{digits[:2]}/{digits[2:]}"


def normalize_competencia_mmyyyy(value: str) -> str:
    digits = "".join(char for char in value if char.isdigit())
    if len(digits) != 6:
        raise ValueError("Competência inválida. Use MMYYYY.")
    month = int(digits[:2])
    year = int(digits[2:])
    if month < 1 or month > 12:
        raise ValueError("Mês inválido na competência.")
    if year < 2000:
        raise ValueError("Ano inválido na competência.")
    return digits


COLUMN_ALIASES = {
    "rpa": {"rpa", "cidade", "municipio", "automacao"},
    "tipo": {"tipo"},
    "serie": {"serie"},
    "numero": {"numero", "nf", "numero_nota"},
    "data_prestacao": {"data_prestacao", "data_de_prestacao"},
    "data_pagamento": {"data_pagamento", "data_de_pagamento"},
    "cnpj": {"cnpj", "cpf_cnpj", "cnpj_cpf", "documento"},
    "valor_servico": {"valor_servico", "valor_do_servico", "valor"},
    "aliquota": {"aliquota", "aliquota_percentual"},
    "codigo_servico": {"codigo_servico", "cod_servico"},
    "indice_cnae": {"indice_cnae"},
    "indice_codigo_servico": {"indice_codigo_servico", "indice_cod_servico"},
}

ALIAS_LOOKUP = {}
for canonical, aliases in COLUMN_ALIASES.items():
    for alias in aliases:
        ALIAS_LOOKUP[normalize_key(alias)] = canonical


def load_layout(path: Path) -> pd.DataFrame:
    if not path.exists():
        raise FileNotFoundError(f"Layout não encontrado: {path}")

    try:
        df = pd.read_excel(path, sheet_name=DEFAULT_LAYOUT_SHEET)
    except ValueError:
        df = pd.read_excel(path)

    if df.empty:
        raise ValueError("O layout está vazio.")

    renamed_columns: dict[str, str] = {}
    seen_canonical: dict[str, str] = {}

    for original in df.columns:
        normalized = normalize_key(str(original))
        canonical = ALIAS_LOOKUP.get(normalized, normalized)
        if canonical in seen_canonical:
            previous = seen_canonical[canonical]
            raise ValueError(
                f"Colunas duplicadas detectadas para '{canonical}': '{previous}' e '{original}'."
            )
        renamed_columns[original] = canonical
        seen_canonical[canonical] = str(original)

    df = df.rename(columns=renamed_columns)
    df = df.dropna(how="all").reset_index(drop=True)
    return df


def normalize_rpa_value(value: Any) -> str:
    key = normalize_key(str(value))
    synonyms = {
        "campinas": "campinas",
        "campo_grande": "campo_grande",
        "caxias_do_sul": "caxias_do_sul",
        "natal": "natal",
        "salvador": "salvador",
        "rpa_campinas": "campinas",
        "rpa_campo_grande": "campo_grande",
        "rpa_caxias_do_sul": "caxias_do_sul",
        "rpa_natal": "natal",
        "rpa_salvador": "salvador",
    }
    return synonyms.get(key, key)


class BaseWorkflow:
    key: str = ""
    label: str = ""
    timeout_seconds: int = 10
    requires_username: bool = True
    requires_password: bool = True
    required_columns: tuple[str, ...] = tuple()

    def ask_params(self) -> dict[str, Any]:
        return {}

    def login_and_navigate(self, session: BrowserSession, creds: Credentials, params: dict[str, Any]) -> None:
        raise NotImplementedError

    def process_row(
        self,
        session: BrowserSession,
        row: pd.Series,
        row_number: int,
        params: dict[str, Any],
    ) -> None:
        raise NotImplementedError


class CampinasWorkflow(BaseWorkflow):
    key = "campinas"
    label = "Campinas (SP)"
    required_columns = ("numero", "data_prestacao", "cnpj", "valor_servico")

    def ask_params(self) -> dict[str, Any]:
        while True:
            try:
                competencia = normalize_competencia_mmyyyy(
                    ask_text("Competência (MMYYYY) para Campinas: ")
                )
                break
            except ValueError as error:
                print(error)
        return {"competencia": competencia}

    def login_and_navigate(self, session: BrowserSession, creds: Credentials, params: dict[str, Any]) -> None:
        driver = session.driver
        wait = session.wait

        driver.get("https://novanfse.campinas.sp.gov.br/notafiscal/paginas/portal/#/login")

        wait.until(EC.presence_of_element_located((By.NAME, "cpfCnpj"))).send_keys(creds.username)
        wait.until(EC.presence_of_element_located((By.NAME, "senha"))).send_keys(creds.password)

        print("Aguardando 20 segundos para validações manuais da página de login.")
        time.sleep(20)

        wait.until(
            EC.presence_of_element_located(
                (By.XPATH, "/html/body/div[1]/div/main/div/div/div/div[3]/div[1]/div/div[3]/button")
            )
        ).click()

        menu_nfse = wait.until(
            EC.presence_of_element_located((By.XPATH, "/html/body/div[2]/nav/div/ul/form/ul/li[11]/a"))
        )
        driver.execute_script("arguments[0].scrollIntoView(true);", menu_nfse)
        menu_nfse.click()

        wait.until(
            EC.presence_of_element_located((By.XPATH, "/html/body/div[2]/nav/div/ul/form/ul/li[11]/ul/li[1]/a"))
        ).click()

    def process_row(
        self,
        session: BrowserSession,
        row: pd.Series,
        row_number: int,
        params: dict[str, Any],
    ) -> None:
        driver = session.driver
        wait = session.wait

        numero = str(require_value(row, "numero", row_number)).strip()
        data_prestacao = to_date(require_value(row, "data_prestacao", row_number), "%d%m%Y")
        cnpj = to_cnpj(require_value(row, "cnpj", row_number))
        valor_servico = to_money_text(require_value(row, "valor_servico", row_number))
        competencia = params["competencia"]
        codigo_servico = optional_text(row, "codigo_servico", default="662230000")

        data_element = wait.until(EC.presence_of_element_located((By.ID, "formNotaFiscal:idDataEmissao_input")))
        clear_and_type(data_element, data_prestacao, tab_after=True)

        competencia_element = wait.until(
            EC.presence_of_element_located((By.ID, "formNotaFiscal:idCompetencia:idCalendar_input"))
        )
        clear_and_type(competencia_element, competencia, tab_after=True)

        wait.until(EC.presence_of_element_located((By.ID, "formNotaFiscal:idDocumentoDocumento_label"))).click()
        documento_item = wait.until(EC.presence_of_element_located((By.ID, "formNotaFiscal:idDocumentoDocumento_11")))
        driver.execute_script("arguments[0].scrollIntoView(true);", documento_item)
        documento_item.click()

        wait.until(
            EC.presence_of_element_located((By.ID, "formNotaFiscal:idDocumentoNumeroNotaFiscal:inputText"))
        ).send_keys(numero)

        wait.until(
            EC.presence_of_element_located((By.ID, "formNotaFiscal:idCpfCnpjPessoa:idInputMaskCpfCnpj:inputText"))
        ).send_keys(cnpj)

        wait.until(
            EC.presence_of_element_located(
                (
                    By.XPATH,
                    "/html/body/div[2]/main/form[1]/div[2]/div[1]/div/div[2]/div/div/span/div/div/div/span/div/div/div[4]/a",
                )
            )
        ).click()

        time.sleep(2)

        try:
            gravar_cnpj = wait.until(
                EC.presence_of_element_located((By.XPATH, "/html/body/div[8]/form/span/div/div/div[4]/a[2]"))
            )
            driver.execute_script("arguments[0].scrollIntoView(true);", gravar_cnpj)
            gravar_cnpj.click()
            time.sleep(2)
            wait.until(
                EC.presence_of_element_located((By.XPATH, "/html/body/div[16]/div/div[3]/div/button"))
            ).click()
        except (TimeoutException, ElementNotInteractableException):
            find_and_click_optional(driver, By.XPATH, "/html/body/div[15]/div/button")

        servico = wait.until(EC.presence_of_element_located((By.ID, "formNotaFiscal:idAtividadeLivre:codeLookup")))
        driver.execute_script("arguments[0].scrollIntoView(true);", servico)
        time.sleep(1)
        clear_and_type(servico, codigo_servico, tab_after=True)

        recolhimento = wait.until(EC.presence_of_element_located((By.ID, "formNotaFiscal:somTipoRecolhimento_label")))
        driver.execute_script("arguments[0].scrollIntoView(true);", recolhimento)
        recolhimento.click()
        wait.until(EC.presence_of_element_located((By.XPATH, '//li[text()="Retido na Fonte"]'))).click()

        valor = wait.until(
            EC.presence_of_element_located(
                (
                    By.XPATH,
                    "/html/body/div[2]/main/form[1]/div[2]/div[1]/div/div[5]/div/div/div[2]/div/div[2]/div/div/span/input[1]",
                )
            )
        )
        driver.execute_script("arguments[0].scrollIntoView(true);", valor)
        clear_and_type(valor, valor_servico, tab_after=True)

        salvar = wait.until(EC.presence_of_element_located((By.ID, "formNotaFiscal:idCommandLinkEmissaoNotaFiscal")))
        driver.execute_script("arguments[0].scrollIntoView(true);", salvar)
        salvar.click()
        time.sleep(2)

        driver.get(
            "https://novanfse.campinas.sp.gov.br/notafiscal/paginas/notafiscal/emissaoNotaFiscalData.jsf?TIPO=NFT&faces-redirect=true"
        )


class CampoGrandeWorkflow(BaseWorkflow):
    key = "campo_grande"
    label = "Campo Grande (MS)"
    required_columns = ("tipo", "numero", "data_prestacao", "cnpj", "valor_servico", "aliquota")

    def ask_params(self) -> dict[str, Any]:
        while True:
            try:
                competencia = normalize_competencia_mm_yyyy(
                    ask_text("Competência (MMYYYY ou MM/YYYY) para Campo Grande: ")
                )
                break
            except ValueError as error:
                print(error)
        return {"competencia": competencia}

    def login_and_navigate(self, session: BrowserSession, creds: Credentials, params: dict[str, Any]) -> None:
        driver = session.driver
        wait = session.wait

        driver.get("https://nfse.pmcg.ms.gov.br/NotaFiscal/index.php")
        driver.switch_to.frame("principal")

        wait.until(
            EC.presence_of_element_located((By.XPATH, "/html/body/div[2]/div[1]/div/div[1]/div/div[2]/ul/li[2]/a"))
        ).click()

        wait.until(EC.presence_of_element_located((By.ID, "rLogin"))).send_keys(creds.username)
        wait.until(EC.presence_of_element_located((By.ID, "rSenha"))).send_keys(creds.password)
        wait.until(EC.presence_of_element_located((By.ID, "btnEntrar"))).click()

        wait.until(
            EC.presence_of_element_located(
                (By.XPATH, "/html/body/table/tbody/tr/td/table/tbody/tr[2]/td/table/tbody/tr[3]/td[2]/div[1]/ul/li/a")
            )
        ).click()
        time.sleep(2)

        wait.until(
            EC.presence_of_element_located(
                (By.XPATH, "/html/body/table/tbody/tr/td/table/tbody/tr[2]/td/table/tbody/tr[3]/td[2]/div[20]/ul/li/a")
            )
        ).click()

        competencia = wait.until(EC.presence_of_element_located((By.ID, "competencia")))
        clear_and_type(competencia, params["competencia"], tab_after=True)
        time.sleep(6)

    def process_row(
        self,
        session: BrowserSession,
        row: pd.Series,
        row_number: int,
        params: dict[str, Any],
    ) -> None:
        driver = session.driver
        wait = session.wait

        tipo = optional_text(row, "tipo")
        numero = str(require_value(row, "numero", row_number)).strip()
        data_prestacao = to_day(require_value(row, "data_prestacao", row_number))
        cnpj = to_cnpj(require_value(row, "cnpj", row_number))
        valor_servico = to_cent_value(require_value(row, "valor_servico", row_number))
        aliquota = str(require_value(row, "aliquota", row_number)).strip()

        cnpj_element = wait.until(EC.presence_of_element_located((By.ID, "presCpfCNPJ")))
        action_type_with_tab(driver, cnpj_element, cnpj)

        if normalize_key(tipo) == "recibo":
            Select(wait.until(EC.presence_of_element_located((By.ID, "cmbUFPrest")))).select_by_value("MS")
            time.sleep(1)
            Select(wait.until(EC.presence_of_element_located((By.ID, "selCidadePrest")))).select_by_value(
                "CAMPO GRANDE"
            )

        servico = Select(wait.until(EC.presence_of_element_located((By.ID, "selServico"))))
        servico.select_by_value("9999" if normalize_key(tipo) == "recibo" else "0710")

        wait.until(EC.presence_of_element_located((By.ID, "data"))).send_keys(data_prestacao)

        documento = Select(wait.until(EC.presence_of_element_located((By.ID, "cmbDocumento"))))
        documento.select_by_value("OT" if normalize_key(tipo) == "recibo" else "OM")
        time.sleep(1)

        Select(wait.until(EC.presence_of_element_located((By.ID, "operacao")))).select_by_value("A")
        wait.until(EC.presence_of_element_located((By.ID, "numeroNF"))).send_keys(numero)

        valor = wait.until(EC.presence_of_element_located((By.ID, "valorNota")))
        action_type_with_tab(driver, valor, valor_servico)

        aliquota_element = wait.until(EC.presence_of_element_located((By.ID, "aliquota")))
        action_type_with_tab(driver, aliquota_element, aliquota)

        wait.until(EC.presence_of_element_located((By.ID, "acao"))).click()
        time.sleep(1)


class CaxiasWorkflow(BaseWorkflow):
    key = "caxias_do_sul"
    label = "Caxias do Sul (RS)"
    required_columns = ("numero", "data_prestacao", "cnpj", "valor_servico", "aliquota")

    def login_and_navigate(self, session: BrowserSession, creds: Credentials, params: dict[str, Any]) -> None:
        driver = session.driver
        wait = session.wait

        driver.get("https://nfse.caxias.rs.gov.br/autenticacao/login")
        wait.until(EC.presence_of_element_located((By.ID, "idUser"))).send_keys(creds.username)
        wait.until(EC.presence_of_element_located((By.ID, "idSenha"))).send_keys(creds.password)
        wait.until(EC.presence_of_element_located((By.ID, "btnLogin"))).click()

        wait.until(EC.presence_of_element_located((By.ID, "MENU_NFSE"))).click()
        time.sleep(1)

        dmst = wait.until(EC.presence_of_element_located((By.ID, "MENU_DMST")))
        driver.execute_script("arguments[0].scrollIntoView(true);", dmst)
        dmst.click()
        time.sleep(1)

        registrar = wait.until(EC.presence_of_element_located((By.ID, "MENU_DMST_REGISTRAR/dmst/registrar")))
        driver.execute_script("arguments[0].scrollIntoView(true);", registrar)
        registrar.click()

    def process_row(
        self,
        session: BrowserSession,
        row: pd.Series,
        row_number: int,
        params: dict[str, Any],
    ) -> None:
        driver = session.driver
        wait = session.wait

        numero = str(require_value(row, "numero", row_number)).strip()
        data_prestacao = to_date(require_value(row, "data_prestacao", row_number), "%d%m%Y")
        cnpj = to_cnpj(require_value(row, "cnpj", row_number))
        valor_servico = to_cent_value(require_value(row, "valor_servico", row_number))
        aliquota = str(require_value(row, "aliquota", row_number)).strip()

        wait.until(EC.presence_of_element_located((By.ID, "numero"))).send_keys(numero)
        wait.until(EC.presence_of_element_located((By.ID, "numeroNotaNacional"))).send_keys(numero)

        data_emissao = wait.until(EC.presence_of_element_located((By.ID, "dataEmissao")))
        clear_and_type(data_emissao, data_prestacao, tab_after=True)
        time.sleep(1)

        cnpj_element = wait.until(EC.presence_of_element_located((By.ID, "cnpjCpfPrestador")))
        cnpj_element.send_keys(cnpj)

        enviar_cnpj = wait.until(EC.presence_of_element_located((By.ID, "methodButtoncnpjCpfPrestador")))
        driver.execute_script("arguments[0].scrollIntoView(true);", enviar_cnpj)
        enviar_cnpj.click()

        codigo = wait.until(EC.presence_of_element_located((By.ID, "acLei116auto")))
        codigo.send_keys("10.01")
        time.sleep(1)
        codigo.send_keys(Keys.ARROW_DOWN)
        codigo.send_keys(Keys.TAB)

        wait.until(EC.presence_of_element_located((By.ID, "valorUnitario"))).send_keys(valor_servico)

        aliquota_input = wait.until(EC.presence_of_element_located((By.ID, "aliquota")))
        clear_and_type(aliquota_input, aliquota, tab_after=True)

        observacao = wait.until(EC.presence_of_element_located((By.ID, "observacoes")))
        driver.execute_script("arguments[0].scrollIntoView(true);", observacao)
        time.sleep(1)

        wait.until(EC.presence_of_element_located((By.ID, "btnSalvarServico"))).click()
        time.sleep(1)

        registrar = wait.until(EC.presence_of_element_located((By.ID, "btnRegistrarServicoTomado")))
        driver.execute_script("arguments[0].scrollIntoView(true);", registrar)
        registrar.click()
        time.sleep(1)

        wait.until(EC.presence_of_element_located((By.ID, "btnRegistrarNovoServicoTomado"))).click()
        time.sleep(1)


class NatalWorkflow(BaseWorkflow):
    key = "natal"
    label = "Natal (RN)"
    required_columns = (
        "tipo",
        "numero",
        "data_prestacao",
        "data_pagamento",
        "cnpj",
        "valor_servico",
        "aliquota",
    )

    def ask_params(self) -> dict[str, Any]:
        while True:
            try:
                competencia = normalize_competencia_mmyyyy(
                    ask_text("Competência (MMYYYY) para Natal: ")
                )
                break
            except ValueError as error:
                print(error)

        while True:
            tipo_declaracao = ask_text("Tipo da declaração (1 = Normal | 2 = Retificadora): ")
            if tipo_declaracao in {"1", "2"}:
                break
            print("Tipo inválido. Digite 1 ou 2.")

        return {"competencia": competencia, "tipo_declaracao": tipo_declaracao}

    def login_and_navigate(self, session: BrowserSession, creds: Credentials, params: dict[str, Any]) -> None:
        driver = session.driver
        wait = session.wait

        driver.get("https://directa.natal.rn.gov.br/")
        wait.until(EC.presence_of_element_located((By.ID, "login__username"))).send_keys(creds.username)
        wait.until(EC.presence_of_element_located((By.ID, "login__password"))).send_keys(creds.password)
        wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div/form[1]/div[3]/input"))).click()

        time.sleep(10)

        driver.switch_to.frame("mainsystem")
        driver.switch_to.frame("mainform")

        wait.until(EC.presence_of_element_located((By.ID, "Menu-item-400"))).click()
        time.sleep(1)
        wait.until(EC.presence_of_element_located((By.ID, "Menu-item-458"))).click()
        wait.until(EC.presence_of_element_located((By.ID, "Menu-item-459"))).click()

        iframe = wait.until(
            EC.presence_of_element_located((By.XPATH, "/html/body/form/div/div/div/div[2]/div/div/div/div/iframe"))
        )
        driver.switch_to.frame(iframe)
        ultimo_iframe = wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/iframe")))
        driver.switch_to.frame(ultimo_iframe)

        wait.until(
            EC.presence_of_element_located((By.XPATH, "/html/body/form[1]/div/div/div[1]/div[6]/div/button"))
        ).click()
        wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div[6]/ul/li[2]"))).click()

        wait.until(EC.presence_of_element_located((By.ID, "WFRInput640508"))).send_keys(params["competencia"])

        if params["tipo_declaracao"] == "1":
            wait.until(EC.presence_of_element_located((By.ID, "option640502-0"))).click()
        else:
            wait.until(EC.presence_of_element_located((By.ID, "option640502-1"))).click()

        continuar = wait.until(EC.presence_of_element_located((By.ID, "btnProximoInfGerais")))
        driver.execute_script("arguments[0].scrollIntoView(true);", continuar)
        time.sleep(1)
        continuar.click()
        time.sleep(1)
        wait.until(EC.presence_of_element_located((By.ID, "btnProximoContribuinte"))).click()

    def process_row(
        self,
        session: BrowserSession,
        row: pd.Series,
        row_number: int,
        params: dict[str, Any],
    ) -> None:
        driver = session.driver
        wait = session.wait

        tipo = optional_text(row, "tipo")
        serie = optional_text(row, "serie", default="A")
        numero = str(require_value(row, "numero", row_number)).strip()
        data_prestacao = to_date(require_value(row, "data_prestacao", row_number), "%d%m%Y")
        data_pagamento = to_date(require_value(row, "data_pagamento", row_number), "%d%m%Y")
        cnpj = to_cnpj(require_value(row, "cnpj", row_number))
        valor_servico = to_cent_value(require_value(row, "valor_servico", row_number))
        aliquota = to_aliquota_milhar(require_value(row, "aliquota", row_number))

        wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/form[1]/div/div/div[3]/div[5]/div/button"))).click()

        tab_button = wait.until(EC.presence_of_element_located((By.ID, "tabButton2")))
        driver.execute_script("arguments[0].scrollIntoView(true);", tab_button)
        time.sleep(1)

        if normalize_key(tipo) == "recibo":
            wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div[6]/ul/li[3]"))).click()
        else:
            wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div[6]/ul/li[2]"))).click()

        if normalize_key(tipo) != "recibo":
            wait.until(EC.presence_of_element_located((By.ID, "WFRInput640532"))).send_keys(serie)
            wait.until(EC.presence_of_element_located((By.ID, "WFRInput640529"))).send_keys(numero)

        wait.until(EC.presence_of_element_located((By.ID, "WFRInput640521"))).send_keys(data_prestacao)
        wait.until(EC.presence_of_element_located((By.ID, "WFRInput640522"))).send_keys(data_pagamento)

        wait.until(EC.presence_of_element_located((By.ID, "option640498-1"))).click()
        time.sleep(1)
        wait.until(EC.presence_of_element_located((By.ID, "WFRInput640523"))).send_keys(cnpj)
        wait.until(EC.presence_of_element_located((By.ID, "WFRInput640539"))).send_keys(valor_servico)
        wait.until(EC.presence_of_element_located((By.ID, "option640497-1"))).click()

        if aliquota != "500":
            wait.until(
                EC.presence_of_element_located((By.XPATH, "/html/body/form[1]/div/div/div[3]/div[30]/div/button"))
            ).click()
            time.sleep(1)
            wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/div[6]/ul/li[8]"))).click()

            aliquota_input = wait.until(EC.presence_of_element_located((By.ID, "WFRInput640515")))
            clear_and_type(aliquota_input, aliquota)

        wait.until(EC.presence_of_element_located((By.TAG_NAME, "body"))).click()
        wait.until(EC.presence_of_element_located((By.ID, "btnIncluiDoc"))).click()
        time.sleep(1)


class SalvadorWorkflow(BaseWorkflow):
    key = "salvador"
    label = "Salvador (BA)"
    requires_username = False
    requires_password = False
    timeout_seconds = 7
    required_columns = ("numero", "data_prestacao", "cnpj", "valor_servico", "aliquota")

    def ask_params(self) -> dict[str, Any]:
        espera = ask_text(
            "Tempo de espera para autenticação com certificado (segundos) [40]: ",
            allow_empty=True,
            default="40",
        )
        try:
            tempo_espera = int(float(espera))
        except ValueError:
            tempo_espera = 40
        return {"tempo_espera": max(0, tempo_espera)}

    def login_and_navigate(self, session: BrowserSession, creds: Credentials, params: dict[str, Any]) -> None:
        driver = session.driver
        wait = session.wait

        driver.get("https://nfse.salvador.ba.gov.br/site/contribuinte/Default.aspx")
        time.sleep(params["tempo_espera"])

        wait.until(EC.presence_of_element_located((By.XPATH, "/html/body/article/nav/ul/li[5]/a"))).click()

    def process_row(
        self,
        session: BrowserSession,
        row: pd.Series,
        row_number: int,
        params: dict[str, Any],
    ) -> None:
        wait = session.wait

        numero = str(require_value(row, "numero", row_number)).strip()
        data_prestacao = to_date(require_value(row, "data_prestacao", row_number), "%d%m%Y")
        cnpj = to_cnpj(require_value(row, "cnpj", row_number))
        valor_servico = to_cent_value(require_value(row, "valor_servico", row_number))
        aliquota = to_aliquota_milhar(require_value(row, "aliquota", row_number))
        indice_cnae = optional_text(row, "indice_cnae", default="344")
        indice_codigo = optional_text(row, "indice_codigo_servico", default="1")
        serie = optional_text(row, "serie", default="A")

        wait.until(EC.presence_of_element_located((By.ID, "tbCPFCNPJPrestador"))).send_keys(cnpj)
        wait.until(EC.presence_of_element_located((By.ID, "btAvancar"))).click()

        data_element = wait.until(EC.presence_of_element_located((By.ID, "tbDataPrestacao")))
        action_type_with_tab(session.driver, data_element, data_prestacao)
        time.sleep(1)

        wait.until(EC.presence_of_element_located((By.ID, "rblSemEmissao"))).click()
        time.sleep(1)

        numero_nf = wait.until(EC.presence_of_element_located((By.ID, "tbNumDocFiscal")))
        action_type_with_tab(session.driver, numero_nf, numero)
        time.sleep(1)

        serie_nf = wait.until(EC.presence_of_element_located((By.ID, "tbSerieDocFiscal")))
        action_type_with_tab(session.driver, serie_nf, serie)
        time.sleep(1)

        wait.until(
            EC.presence_of_element_located(
                (
                    By.XPATH,
                    "/html/body/article/form/div[3]/table[2]/tbody/tr/td/div[1]/table[3]/tbody/tr[3]/td/table/tbody/tr[2]/td[1]/div[1]/a",
                )
            )
        ).click()
        wait.until(
            EC.presence_of_element_located(
                (
                    By.XPATH,
                    f"/html/body/article/form/div[3]/table[2]/tbody/tr/td/div[1]/table[3]/tbody/tr[3]/td/table/tbody/tr[2]/td[1]/div[1]/div/ul/li[{indice_cnae}]",
                )
            )
        ).click()

        wait.until(
            EC.presence_of_element_located(
                (
                    By.XPATH,
                    "/html/body/article/form/div[3]/table[2]/tbody/tr/td/div[1]/table[3]/tbody/tr[3]/td/table/tbody/tr[2]/td[1]/div[2]/a",
                )
            )
        ).click()
        wait.until(
            EC.presence_of_element_located(
                (
                    By.XPATH,
                    f"/html/body/article/form/div[3]/table[2]/tbody/tr/td/div[1]/table[3]/tbody/tr[3]/td/table/tbody/tr[2]/td[1]/div[2]/div/ul/li[{indice_codigo}]",
                )
            )
        ).click()

        wait.until(EC.presence_of_element_located((By.ID, "rblSimplesNacional_0"))).click()
        time.sleep(1)

        aliquota_input = wait.until(EC.presence_of_element_located((By.ID, "tbAliquota")))
        clear_and_type(aliquota_input, aliquota)
        wait.until(EC.presence_of_element_located((By.ID, "tbValor"))).send_keys(valor_servico)
        wait.until(EC.presence_of_element_located((By.ID, "ckNaoVisualizar"))).click()
        wait.until(EC.presence_of_element_located((By.ID, "btEmitir"))).click()

        alerta = wait.until(EC.alert_is_present())
        alerta.accept()

        find_and_click_optional(session.driver, By.ID, "btVoltar")
        time.sleep(1)


WORKFLOWS: list[BaseWorkflow] = [
    CampinasWorkflow(),
    CampoGrandeWorkflow(),
    CaxiasWorkflow(),
    NatalWorkflow(),
    SalvadorWorkflow(),
]

WORKFLOW_BY_KEY = {workflow.key: workflow for workflow in WORKFLOWS}


def select_workflow() -> BaseWorkflow:
    print("Selecione o RPA para executar:")
    for index, workflow in enumerate(WORKFLOWS, start=1):
        print(f"{index}. {workflow.label} ({workflow.key})")

    while True:
        choice = ask_text("Opção: ")
        if choice.isdigit():
            index = int(choice)
            if 1 <= index <= len(WORKFLOWS):
                return WORKFLOWS[index - 1]

        normalized = normalize_rpa_value(choice)
        if normalized in WORKFLOW_BY_KEY:
            return WORKFLOW_BY_KEY[normalized]

        print("Opção inválida. Tente novamente.")


def collect_credentials(workflow: BaseWorkflow) -> Credentials:
    if not workflow.requires_username and not workflow.requires_password:
        return Credentials()

    username = ""
    password = ""
    if workflow.requires_username:
        username = ask_text("Usuário/Login: ")
    if workflow.requires_password:
        password = ask_secret("Senha: ")
    return Credentials(username=username, password=password)


def filter_layout_by_workflow(df: pd.DataFrame, workflow_key: str) -> pd.DataFrame:
    if "rpa" not in df.columns:
        return df.copy()

    filtered = df.copy()
    filtered["rpa"] = filtered["rpa"].apply(normalize_rpa_value)
    filtered = filtered[filtered["rpa"] == workflow_key]
    return filtered.reset_index(drop=True)


def validate_required_columns(df: pd.DataFrame, required_columns: tuple[str, ...]) -> None:
    missing = [column for column in required_columns if column not in df.columns]
    if missing:
        raise ValueError(f"Layout sem colunas obrigatórias: {', '.join(missing)}")


def run_workflow(workflow: BaseWorkflow) -> None:
    raw_layout = ask_text(
        f"Caminho do layout [Enter para '{DEFAULT_LAYOUT_PATH.as_posix()}']: ",
        allow_empty=True,
        default=str(DEFAULT_LAYOUT_PATH),
    )
    layout_path = Path(raw_layout)

    df = load_layout(layout_path)
    validate_required_columns(df, workflow.required_columns)
    df = filter_layout_by_workflow(df, workflow.key)
    if df.empty:
        raise ValueError(
            "Nenhuma linha encontrada para o RPA selecionado. Verifique a coluna 'rpa' no layout."
        )

    credentials = collect_credentials(workflow)
    params = workflow.ask_params()
    continue_on_error = ask_yes_no("Continuar processamento em caso de erro de linha?", default=False)

    session = BrowserSession(timeout_seconds=workflow.timeout_seconds)
    processed = 0
    errors: list[str] = []

    try:
        workflow.login_and_navigate(session, credentials, params)

        for position, (_, row) in enumerate(df.iterrows(), start=2):
            try:
                workflow.process_row(session, row, position, params)
                numero = optional_text(row, "numero", default="-")
                cnpj_text = optional_text(row, "cnpj", default="-")
                cnpj = to_cnpj(cnpj_text) if cnpj_text != "-" else "-"
                print(f"[OK] Linha {position} | Nota {numero} | CNPJ {cnpj}")
                processed += 1
            except Exception as error:
                message = f"[ERRO] Linha {position}: {error}"
                print(message)
                errors.append(message)
                if not continue_on_error:
                    break
    finally:
        session.close()
        print("\nProcessamento finalizado.")
        print(f"Linhas processadas com sucesso: {processed}")
        print(f"Linhas com erro: {len(errors)}")
        if errors:
            print("\nResumo dos erros:")
            for item in errors:
                print(item)
        print("\nFeche o navegador após revisar os resultados.")


def main() -> None:
    print("=== Projeto Genérico de RPAs Municipais ===")
    print("Observação: utilize sempre o layout único e as credenciais da sua organização.")

    workflow = select_workflow()
    print(f"RPA selecionado: {workflow.label}")

    try:
        run_workflow(workflow)
    except KeyboardInterrupt:
        print("\nExecução interrompida pelo usuário.")
    except Exception as error:
        print(f"\nFalha na execução: {error}")


if __name__ == "__main__":
    main()
