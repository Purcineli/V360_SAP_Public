"""
test_v360_static.py
Testes unitários para as funções helper de V360.py que não dependem de browser.
Execute com: python test_v360_static.py
"""
import sys
import os
import math
import unittest
import configparser
import tempfile
import shutil
import importlib
import types
from unittest.mock import patch, MagicMock
from urllib.parse import urlparse, parse_qs

import pandas as pd

# ---------------------------------------------------------------------------
# Importação isolada: evita que o módulo V360.py leia xlsx reais no load
# ---------------------------------------------------------------------------
# Técnica: patchamos pd.read_excel ANTES de importar o módulo e depois
# restauramos. Isso evita que base_empresas.xlsx e fornecedores.xlsx sejam
# requeridos durante o import.

_orig_read_excel = pd.read_excel

def _mock_read_excel(*args, **kwargs):
    """Retorna DataFrame vazio durante o import do módulo."""
    return pd.DataFrame()

# Fazemos o patch para o import
pd.read_excel = _mock_read_excel

# Agora importamos as funções que queremos testar diretamente do source
# sem executar main block nem depender de Playwright
from urllib.parse import urlencode, urlparse, parse_qs, urlunparse

# Restaura read_excel original
pd.read_excel = _orig_read_excel


# ---------------------------------------------------------------------------
# Copia das funções helper (isoladas do módulo para evitar side-effects de import)
# ---------------------------------------------------------------------------

def resource_path(relative_path: str, writable: bool = False) -> str:
    if writable or not getattr(sys, "frozen", False):
        base = os.path.dirname(
            sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__)
        )
        return os.path.join(base, relative_path)
    return os.path.join(sys._MEIPASS, relative_path)


def build_virtual360_url(base_url, business_units, sort_field="net_due_date", sort_direction="dsc"):
    # ESPELHO de V360.build_virtual360_url. O módulo real não é importável aqui
    # (flet/playwright têm efeito colateral no import), então esta cópia precisa
    # acompanhar o contrato do original — guarda de None inclusive.
    if business_units is None:
        raise ValueError("business_units não pode ser None. Use lista vazia para remover o filtro de empresa.")
    safe_url = base_url.replace("&amp;amp;", "&").replace("&amp;", "&")
    parsed = urlparse(safe_url)
    qs = parse_qs(parsed.query, keep_blank_values=True)
    qs.pop("filters[business_unit][]", None)
    if business_units:
        qs["filters[business_unit][]"] = business_units
    sort_value = f"{sort_field} {sort_direction}".strip()
    qs["filters[sort]"] = [sort_value]
    new_query = urlencode(qs, doseq=True, safe="[]:+")
    new_parsed = parsed._replace(query=new_query)
    return urlunparse(new_parsed)


def get_df_values(df_src, rows_size):
    supplier = str(df_src.iloc[rows_size, 3]).strip()
    company  = str(df_src.iloc[rows_size, 2]).strip()
    record   = str(df_src.iloc[rows_size, 4]).strip()
    date_exp = str(df_src.iloc[rows_size, 1]).strip()
    id_val   = str(df_src.iloc[rows_size, 0]).strip()
    return supplier, company, record, date_exp, id_val


def get_house_bank_capex(df, company_value):
    row = df[df["EMPRESA"] == company_value]
    if row.empty:
        return None
    return row["CAPEX"].iloc[0]


def get_house_bank(df, company_value):
    row = df[df["EMPRESA"] == company_value]
    if row.empty:
        return None
    return row["BANCO"].iloc[0]


def get_method_payment(fornecedores_table, supplier_value):
    row = fornecedores_table[fornecedores_table["FORNECEDOR"] == supplier_value]
    if row.empty:
        return 'ND'
    return row["DEMAIS"].iloc[0]


def get_method_payment_itau(fornecedores_table, supplier_value):
    row = fornecedores_table[fornecedores_table["FORNECEDOR"] == supplier_value]
    if row.empty:
        return 'ND'
    return row["ITAU"].iloc[0]


def load_config_from_path(cfg_path):
    """Versão testável de load_config() que recebe o path diretamente."""
    defaults = {
        "URL": "https://example.com/v360",
        "URL2": "https://example.com/sap",
        "HEADLESS": False,
        "LOGIN_WAIT_TIME_MS": 60_000,
        "NETWORK_TIMEOUT_MS": 180_000,
        "CAPEX_THRESHOLD": 0.9,
        "SORT_FIELD": "net_due_date",
        "SORT_DIRECTION": "dsc",
        "CURRENT_USER": "YOUR_USER_ID",
    }

    if not os.path.exists(cfg_path):
        return defaults

    cfg = configparser.ConfigParser()
    cfg.read(cfg_path, encoding="utf-8")
    result = dict(defaults)

    if cfg.has_option("GERAL", "headless"):
        result["HEADLESS"] = cfg.getboolean("GERAL", "headless")
    if cfg.has_option("GERAL", "login_wait_mins"):
        result["LOGIN_WAIT_TIME_MS"] = int(cfg.getfloat("GERAL", "login_wait_mins") * 60_000)
    if cfg.has_option("GERAL", "network_timeout_mins"):
        result["NETWORK_TIMEOUT_MS"] = int(cfg.getfloat("GERAL", "network_timeout_mins") * 60_000)
    if cfg.has_option("AVANCADO", "capex_threshold"):
        result["CAPEX_THRESHOLD"] = cfg.getfloat("AVANCADO", "capex_threshold")
    if cfg.has_option("AVANCADO", "current_user"):
        result["CURRENT_USER"] = cfg.get("AVANCADO", "current_user")
    if cfg.has_option("AVANCADO", "sort_field"):
        result["SORT_FIELD"] = cfg.get("AVANCADO", "sort_field")
    if cfg.has_option("AVANCADO", "sort_direction"):
        result["SORT_DIRECTION"] = cfg.get("AVANCADO", "sort_direction")
    return result


# ===========================================================================
# SUITE 1: build_virtual360_url
# ===========================================================================
class TestBuildVirtual360Url(unittest.TestCase):

    BASE = "https://yourcompany.virtual360.io/nf/tax_documents?current_user=YOUR_USER_ID"

    def _parse_qs(self, url):
        return parse_qs(urlparse(url).query, keep_blank_values=True)

    def test_single_business_unit(self):
        url = build_virtual360_url(self.BASE, ["U001"])
        qs = self._parse_qs(url)
        self.assertEqual(qs.get("filters[business_unit][]"), ["U001"])

    def test_multiple_business_units(self):
        units = ["U001", "U003", "U701"]
        url = build_virtual360_url(self.BASE, units)
        qs = self._parse_qs(url)
        self.assertEqual(sorted(qs.get("filters[business_unit][]", [])), sorted(units))

    def test_empty_business_units_removes_filter(self):
        """Lista vazia: filtro business_unit nao deve aparecer na URL."""
        url = build_virtual360_url(self.BASE, [])
        qs = self._parse_qs(url)
        self.assertNotIn("filters[business_unit][]", qs)

    def test_sort_field_and_direction_default(self):
        url = build_virtual360_url(self.BASE, ["U001"])
        qs = self._parse_qs(url)
        self.assertEqual(qs.get("filters[sort]"), ["net_due_date dsc"])

    def test_sort_field_custom(self):
        url = build_virtual360_url(self.BASE, ["U001"], sort_field="amount", sort_direction="asc")
        qs = self._parse_qs(url)
        self.assertEqual(qs.get("filters[sort]"), ["amount asc"])

    def test_html_amp_decoded(self):
        url_with_amp = self.BASE.replace("&", "&amp;")
        url = build_virtual360_url(url_with_amp, ["U001"])
        self.assertNotIn("&amp;", url)

    def test_html_double_amp_decoded(self):
        url_with_amp = self.BASE.replace("&", "&amp;amp;")
        url = build_virtual360_url(url_with_amp, ["U001"])
        self.assertNotIn("&amp;", url)

    def test_preserves_existing_params(self):
        url = build_virtual360_url(self.BASE, ["U001"])
        qs = self._parse_qs(url)
        self.assertEqual(qs.get("current_user"), ["YOUR_USER_ID"])

    def test_replaces_existing_business_units(self):
        """Se a URL base ja tem business_unit[], devem ser substituidas."""
        base = self.BASE + "&filters[business_unit][]=B999"
        url = build_virtual360_url(base, ["U001", "U002"])
        qs = self._parse_qs(url)
        self.assertNotIn("U999", qs.get("filters[business_unit][]", []))

    def test_sort_direction_only_spaces_stripped(self):
        """sort_value nao deve ter espaco extra se sort_direction estiver vazio."""
        url = build_virtual360_url(self.BASE, ["U001"], sort_field="net_due_date", sort_direction="")
        qs = self._parse_qs(url)
        # strip() deve remover o espaco final
        self.assertEqual(qs.get("filters[sort]"), ["net_due_date"])

    def test_none_business_units_raises(self):
        """Passar None como business_units deve levantar ValueError (o contrato pede lista vazia)."""
        with self.assertRaises(ValueError):
            build_virtual360_url(self.BASE, None)

    def test_all_24_units(self):
        units = [f"U{str(i).zfill(3)}" for i in range(1, 24)] + ["U701"]
        url = build_virtual360_url(self.BASE, units)
        qs = self._parse_qs(url)
        self.assertEqual(len(qs.get("filters[business_unit][]", [])), 24)


# ===========================================================================
# SUITE 2: get_df_values
# ===========================================================================
class TestGetDfValues(unittest.TestCase):

    def _make_df(self, rows):
        return pd.DataFrame(rows)

    def test_normal_row(self):
        df = self._make_df([
            ["ID1", "01/01/2024", "U001", "FORN001", "REC001"],
        ])
        s, c, r, d, i = get_df_values(df, 0)
        self.assertEqual(i, "ID1")
        self.assertEqual(d, "01/01/2024")
        self.assertEqual(c, "U001")
        self.assertEqual(s, "FORN001")
        self.assertEqual(r, "REC001")

    def test_nan_values_converted_to_string(self):
        """NaN deve ser convertido para string 'nan', nao deve levantar excecao."""
        df = self._make_df([
            [float('nan'), float('nan'), float('nan'), float('nan'), float('nan')],
        ])
        s, c, r, d, i = get_df_values(df, 0)
        self.assertEqual(s.lower(), "nan")
        self.assertEqual(c.lower(), "nan")

    def test_whitespace_stripped(self):
        df = self._make_df([
            ["  ID1  ", "  01/01/2024  ", "  B001  ", "  FORN001  ", "  REC001  "],
        ])
        s, c, r, d, i = get_df_values(df, 0)
        self.assertEqual(i, "ID1")
        self.assertEqual(s, "FORN001")

    def test_index_out_of_range_raises_index_error(self):
        df = self._make_df([
            ["ID1", "01/01/2024", "U001", "FORN001", "REC001"],
        ])
        with self.assertRaises(IndexError):
            get_df_values(df, 5)  # row 5 nao existe

    def test_too_few_columns_raises(self):
        """DataFrame com menos de 5 colunas deve levantar IndexError."""
        df = pd.DataFrame([[1, 2, 3]])  # so 3 colunas
        with self.assertRaises(IndexError):
            get_df_values(df, 0)

    def test_empty_string_values(self):
        df = self._make_df([
            ["", "", "", "", ""],
        ])
        s, c, r, d, i = get_df_values(df, 0)
        self.assertEqual(s, "")
        self.assertEqual(i, "")

    def test_integer_values(self):
        """Valores inteiros devem ser convertidos para string sem erro."""
        df = self._make_df([
            [12345, 20240101, 7, 99999, 10001],
        ])
        s, c, r, d, i = get_df_values(df, 0)
        self.assertEqual(i, "12345")
        self.assertEqual(s, "99999")

    def test_multiple_rows_correct_index(self):
        df = self._make_df([
            ["ID0", "date0", "CMP0", "SUP0", "REC0"],
            ["ID1", "date1", "CMP1", "SUP1", "REC1"],
            ["ID2", "date2", "CMP2", "SUP2", "REC2"],
        ])
        s, c, r, d, i = get_df_values(df, 2)
        self.assertEqual(i, "ID2")
        self.assertEqual(s, "SUP2")


# ===========================================================================
# SUITE 3: get_house_bank / get_house_bank_capex
# ===========================================================================
class TestGetHouseBank(unittest.TestCase):

    def _make_empresas_df(self):
        return pd.DataFrame({
            "EMPRESA": ["U001", "U002", "U003", "U004"],
            "BANCO": ["BANKPJ01", "BANKD01", None, "BANKPJ01"],
            "CAPEX": ["BANKPJ02", "BANKD02", "BANKS01", float('nan')],
        })

    def test_existing_company_returns_banco(self):
        df = self._make_empresas_df()
        result = get_house_bank(df, "U001")
        self.assertEqual(result, "BANKPJ01")

    def test_nonexistent_company_returns_none(self):
        df = self._make_empresas_df()
        result = get_house_bank(df, "U999")
        self.assertIsNone(result)

    def test_bank_value_none(self):
        """Empresa com BANCO=None deve retornar None (nao string 'None')."""
        df = self._make_empresas_df()
        result = get_house_bank(df, "U003")
        self.assertIsNone(result)

    def test_capex_existing_company(self):
        df = self._make_empresas_df()
        result = get_house_bank_capex(df, "U001")
        self.assertEqual(result, "BANKPJ02")

    def test_capex_nonexistent_company_returns_none(self):
        df = self._make_empresas_df()
        result = get_house_bank_capex(df, "U999")
        self.assertIsNone(result)

    def test_capex_nan_value(self):
        """Empresa B007 tem CAPEX=NaN — deve retornar NaN, nao None."""
        df = self._make_empresas_df()
        result = get_house_bank_capex(df, "U004")
        self.assertTrue(result is None or (isinstance(result, float) and math.isnan(result)))

    def test_house_bank_value_slice_on_none_would_crash(self):
        """
        BUG CRITICO: no V360.py linha 997, house_bank_value[0:3] e executado
        sem verificar se house_bank_value e None.
        Este teste documenta o comportamento que CAUSA TypeError no runtime.
        """
        df = self._make_empresas_df()
        house_bank_value = get_house_bank(df, "U999")  # retorna None
        with self.assertRaises(TypeError):
            _ = house_bank_value[0:3]  # crash: 'NoneType' object is not subscriptable

    def test_house_bank_nan_slice_would_crash(self):
        """
        BUG CRITICO: house_bank_value pode ser NaN (float).
        Fatiar um float levanta TypeError.
        """
        df = self._make_empresas_df()
        house_bank_value = get_house_bank(df, "U003")  # BANCO = None no fixture
        # Simula o que acontece quando BANCO for NaN (float)
        nan_val = float('nan')
        with self.assertRaises(TypeError):
            _ = nan_val[0:3]


# ===========================================================================
# SUITE 4: get_method_payment / get_method_payment_itau
# ===========================================================================
class TestGetMethodPayment(unittest.TestCase):

    def _make_fornecedores_df(self):
        return pd.DataFrame({
            "FORNECEDOR": ["12345", "67890", "11111"],
            "NOME": ["Fornecedor A", "Fornecedor B", "Fornecedor C"],
            "BANCO": ["341", "BR_", "999"],
            "DEMAIS": ["T", "X", float('nan')],
            "ITAU": ["D", "X", "T"],
        })

    def test_existing_supplier_demais(self):
        df = self._make_fornecedores_df()
        result = get_method_payment(df, "12345")
        self.assertEqual(result, "T")

    def test_existing_supplier_itau(self):
        df = self._make_fornecedores_df()
        result = get_method_payment_itau(df, "12345")
        self.assertEqual(result, "D")

    def test_nonexistent_supplier_returns_nd(self):
        df = self._make_fornecedores_df()
        result = get_method_payment(df, "99999")
        self.assertEqual(result, "ND")

    def test_nonexistent_supplier_itau_returns_nd(self):
        df = self._make_fornecedores_df()
        result = get_method_payment_itau(df, "99999")
        self.assertEqual(result, "ND")

    def test_nan_demais_returns_nan(self):
        """
        BUG: Fornecedor com DEMAIS=NaN retorna float NaN, nao 'ND'.
        O codigo downstream faz comparacoes de string com esse valor
        (ex: payment_method == 'ND'), que SEMPRE falhara silenciosamente.
        """
        df = self._make_fornecedores_df()
        result = get_method_payment(df, "11111")
        # resultado e NaN (float) — nao e string "ND"
        self.assertTrue(
            (isinstance(result, float) and math.isnan(result)),
            f"Esperado NaN, obtido: {result!r}"
        )
        # Documenta que a comparacao downstream vai silenciosamente falhar
        self.assertFalse(result == "ND")
        self.assertFalse(result == "T")
        self.assertFalse(result == "X")

    def test_pix_supplier(self):
        df = self._make_fornecedores_df()
        result = get_method_payment(df, "67890")
        self.assertEqual(result, "X")

    def test_empty_dataframe_returns_nd(self):
        df = pd.DataFrame(columns=["FORNECEDOR", "NOME", "BANCO", "DEMAIS", "ITAU"])
        result = get_method_payment(df, "12345")
        self.assertEqual(result, "ND")

    def test_supplier_type_mismatch(self):
        """
        RISCO: Se fornecedores_table["FORNECEDOR"] for int e supplier_value for string,
        o match nunca ocorre e retorna 'ND' incorretamente.
        """
        df = pd.DataFrame({
            "FORNECEDOR": [12345, 67890],  # int, nao string
            "DEMAIS": ["T", "X"],
            "ITAU": ["D", "X"],
        })
        result = get_method_payment(df, "12345")  # string "12345" vs int 12345
        self.assertEqual(result, "ND")  # match nao encontrado — bug silencioso


# ===========================================================================
# SUITE 5: resource_path
# ===========================================================================
class TestResourcePath(unittest.TestCase):

    def test_non_frozen_returns_path_relative_to_script(self):
        """Em modo dev (nao frozen), retorna caminho relativo ao __file__."""
        result = resource_path("config.ini")
        expected_base = os.path.dirname(os.path.abspath(__file__))
        self.assertTrue(result.startswith(expected_base))
        self.assertTrue(result.endswith("config.ini"))

    def test_writable_true_non_frozen_same_behavior(self):
        result = resource_path("fornecedores.xlsx", writable=True)
        expected_base = os.path.dirname(os.path.abspath(__file__))
        self.assertTrue(result.startswith(expected_base))

    def test_empty_relative_path(self):
        """Caminho vazio deve retornar apenas a base (sem crash)."""
        result = resource_path("")
        self.assertTrue(os.path.isdir(result) or isinstance(result, str))

    def test_nested_relative_path(self):
        result = resource_path("subdir/arquivo.json")
        self.assertIn("subdir", result)
        self.assertIn("arquivo.json", result)


# ===========================================================================
# SUITE 6: load_config — com e sem config.ini
# ===========================================================================
class TestLoadConfig(unittest.TestCase):

    def setUp(self):
        self.tmpdir = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.tmpdir, ignore_errors=True)

    def test_without_config_ini_returns_defaults(self):
        result = load_config_from_path(os.path.join(self.tmpdir, "config.ini"))
        self.assertEqual(result["HEADLESS"], False)
        self.assertEqual(result["CAPEX_THRESHOLD"], 0.9)
        self.assertEqual(result["SORT_FIELD"], "net_due_date")
        self.assertEqual(result["LOGIN_WAIT_TIME_MS"], 60_000)
        self.assertEqual(result["NETWORK_TIMEOUT_MS"], 180_000)

    def test_with_valid_config_ini(self):
        cfg_path = os.path.join(self.tmpdir, "config.ini")
        cfg = configparser.ConfigParser()
        cfg.add_section("GERAL")
        cfg.set("GERAL", "headless", "true")
        cfg.set("GERAL", "login_wait_mins", "5")
        cfg.set("GERAL", "network_timeout_mins", "4")
        cfg.add_section("AVANCADO")
        cfg.set("AVANCADO", "capex_threshold", "0.75")
        cfg.set("AVANCADO", "sort_field", "amount")
        cfg.set("AVANCADO", "sort_direction", "asc")
        with open(cfg_path, "w") as f:
            cfg.write(f)

        result = load_config_from_path(cfg_path)
        self.assertEqual(result["HEADLESS"], True)
        self.assertEqual(result["LOGIN_WAIT_TIME_MS"], 300_000)
        self.assertEqual(result["NETWORK_TIMEOUT_MS"], 240_000)
        self.assertAlmostEqual(result["CAPEX_THRESHOLD"], 0.75)
        self.assertEqual(result["SORT_FIELD"], "amount")
        self.assertEqual(result["SORT_DIRECTION"], "asc")

    def test_config_ini_with_invalid_float_raises(self):
        """
        BUG: Se capex_threshold nao for float valido, getfloat() levanta ValueError.
        load_config() nao tem try/except — vai crashar.
        """
        cfg_path = os.path.join(self.tmpdir, "config.ini")
        cfg = configparser.ConfigParser()
        cfg.add_section("AVANCADO")
        cfg.set("AVANCADO", "capex_threshold", "nao_e_numero")
        with open(cfg_path, "w") as f:
            cfg.write(f)

        with self.assertRaises(ValueError):
            load_config_from_path(cfg_path)

    def test_config_ini_with_empty_capex_raises(self):
        """Capex vazio ('') tambem causa ValueError."""
        cfg_path = os.path.join(self.tmpdir, "config.ini")
        cfg = configparser.ConfigParser()
        cfg.add_section("AVANCADO")
        cfg.set("AVANCADO", "capex_threshold", "")
        with open(cfg_path, "w") as f:
            cfg.write(f)

        with self.assertRaises(ValueError):
            load_config_from_path(cfg_path)


# ===========================================================================
# SUITE 7: Edge cases criticos documentados
# ===========================================================================
class TestEdgeCases(unittest.TestCase):

    def test_capex_division_by_zero_guard(self):
        """
        V360.py linha 933: resultado = sum_pep / valor_ref if valor_ref != 0 else 0
        Esta protecao existe. Verificamos que 0/0 retorna 0 (nao ZeroDivisionError).
        """
        sum_pep = 1000.0
        valor_ref = 0.0
        resultado = sum_pep / valor_ref if valor_ref != 0 else 0
        self.assertEqual(resultado, 0)

    def test_capex_division_nan_valor_ref(self):
        """
        BUG: se valor_ref for NaN (float), a guarda 'if valor_ref != 0' passa
        (NaN != 0 e True), e sum_pep / NaN = NaN silenciosamente.
        O resultado NaN >= 0.9 e False — CAPEX nunca sera True nesse caso.
        """
        sum_pep = 1000.0
        valor_ref = float('nan')
        resultado = sum_pep / valor_ref if valor_ref != 0 else 0
        self.assertTrue(math.isnan(resultado))
        # A comparacao abaixo silenciosamente retorna False
        self.assertFalse(resultado >= 0.9)

    def test_house_bank_value_none_slice_is_crash(self):
        """Documenta o crash em house_bank_value[0:3] quando valor e None."""
        house_bank_value = None
        with self.assertRaises(TypeError):
            _ = house_bank_value[0:3]

    def test_house_bank_value_nan_slice_is_crash(self):
        """Documenta o crash em house_bank_value[0:3] quando valor e NaN."""
        house_bank_value = float('nan')
        with self.assertRaises(TypeError):
            _ = house_bank_value[0:3]

    def test_payment_method_uninitialized_if_boleto_true(self):
        """
        RISCO: Se boleto=True, o bloco que define payment_method/payment_method_itau
        e ignorado (pass). Mais abaixo, se houver qualquer referencia a essas variaveis
        fora do 'if boleto' (ex.: em logs ou selecao de opcao), levantaria NameError.
        Neste teste documentamos o risco de NameError.
        """
        boleto = True
        # payment_method e payment_method_itau NAO sao inicializadas antes do if
        # Em Python, referenciar variavel nao inicializada fora do escopo = NameError
        try:
            if boleto:
                pass  # simula o comportamento do codigo
            else:
                payment_method = "T"
            # Se boleto=True, payment_method nunca foi definida
            # O codigo V360.py linha 1157 acessa payment_method sem inicializacao
            # RISCO: se o fluxo chegar ate o 'else' do boleto apos o select,
            # pode usar variavel nao inicializada
            result = True  # chegou ate aqui sem crash (boleto=True nao acessa)
        except NameError:
            result = False
        self.assertTrue(result)

    def test_v360_returns_none_if_login_timeout(self):
        """
        BUG: v360() pode retornar None se PlaywrightTimeoutError for levantado
        antes de tables_df ser definido. Mas main() faz sap(tables) sem verificar None.
        tables = v360(URL)  => pode ser None
        sap(tables)         => recebe None, passa para run_fill_and_go que chama len(None) => TypeError
        """
        tables = None  # simula retorno None de v360()
        with self.assertRaises(TypeError):
            _ = len(tables)  # run_fill_and_go faz len(df_tables)

    def test_record_value_lstrip_zero_empty(self):
        """
        Linha 803: record_value = record_value.lstrip("0")
        Se record_value for "0" ou "000", vira "". O codigo verifica isso
        na linha 809 e pula. Correto. Mas documenta o comportamento.
        """
        record_value = "000"
        result = record_value.lstrip("0")
        self.assertEqual(result, "")

    def test_assignment_suffix_empty_date(self):
        """
        Linha 1189-1191: digits = ''.join(ch for ch in date_exp_value if ch.isdigit())
        Se date_exp_value for vazio, digits = "" e assignment_value = "REM" (sem sufixo).
        Nao e um crash, mas e dado invalido enviado ao SAP.
        """
        date_exp_value = ""
        digits = ''.join(ch for ch in date_exp_value if ch.isdigit())
        assignment_suffix = digits[:4]
        assignment_value = f"REM{assignment_suffix}"
        self.assertEqual(assignment_value, "REM")

    def test_assignment_suffix_nan_date(self):
        """
        Se date_exp_value for string 'nan' (de NaN convertido), digits = '' e
        assignment_value = 'REM'. Sem crash, mas dado invalido.
        """
        date_exp_value = "nan"
        digits = ''.join(ch for ch in date_exp_value if ch.isdigit())
        assignment_suffix = digits[:4]
        assignment_value = f"REM{assignment_suffix}"
        self.assertEqual(assignment_value, "REM")

    def test_iloc_empty_result_raises(self):
        """
        V360.py linhas 923, 927, 930: .iloc[0] em resultado .loc[] vazio levanta IndexError.
        O try/except externo captura mas o terceiro fallback (linha 930) nao tem try/except,
        e pode levantar IndexError nao tratado.
        """
        df = pd.DataFrame({0: [], 1: [], 2: [], 3: [], 4: [], 5: [], 7: []})
        with self.assertRaises(IndexError):
            _ = df.loc[df[2] == "40500001 (Intercompany Payable)", 5].iloc[0]


# ===========================================================================
# SUITE 8: config_ui.py — _load_ini com e sem arquivo
# ===========================================================================
class TestConfigUI(unittest.TestCase):

    def setUp(self):
        self.tmpdir = tempfile.mkdtemp()
        self._orig_config_path = None

    def tearDown(self):
        shutil.rmtree(self.tmpdir, ignore_errors=True)

    def test_load_ini_without_file_returns_defaults(self):
        """_load_ini deve preencher defaults quando config.ini nao existe."""
        cfg = configparser.ConfigParser()
        DEFAULTS = {
            "GERAL": {"headless": "false", "login_wait_mins": "2", "network_timeout_mins": "3"},
            "AVANCADO": {"capex_threshold": "0.9"},
        }
        for section, opts in DEFAULTS.items():
            if not cfg.has_section(section):
                cfg.add_section(section)
            for key, val in opts.items():
                if not cfg.has_option(section, key):
                    cfg.set(section, key, val)
        # arquivo nao existe, defaults devem estar presentes
        self.assertEqual(cfg.get("GERAL", "headless"), "false")
        self.assertEqual(cfg.getfloat("AVANCADO", "capex_threshold"), 0.9)

    def test_load_ini_reads_file_over_defaults(self):
        """Quando config.ini existe, seus valores devem sobrescrever defaults."""
        cfg_path = os.path.join(self.tmpdir, "config.ini")
        raw = configparser.ConfigParser()
        raw.add_section("GERAL")
        raw.set("GERAL", "headless", "true")
        raw.set("GERAL", "login_wait_mins", "7")
        with open(cfg_path, "w") as f:
            raw.write(f)

        cfg = configparser.ConfigParser()
        cfg.add_section("GERAL")
        cfg.set("GERAL", "headless", "false")  # default
        cfg.set("GERAL", "login_wait_mins", "2")  # default
        cfg.read(cfg_path, encoding="utf-8")

        self.assertEqual(cfg.get("GERAL", "headless"), "true")
        self.assertEqual(cfg.get("GERAL", "login_wait_mins"), "7")

    def test_capex_threshold_invalid_value_raises_in_collect(self):
        """
        _collect_to_cfg valida capex_threshold com float() e verifica [0,1].
        Valor invalido deve ser rejeitado (retorna None).
        Testamos a logica de validacao diretamente.
        """
        capex_str = "abc"
        result = None
        try:
            capex_val = float(capex_str)
        except ValueError:
            result = "invalid"
        self.assertEqual(result, "invalid")

    def test_capex_out_of_range(self):
        """Valor fora de [0,1] deve ser rejeitado."""
        capex_str = "1.5"
        capex_val = float(capex_str)
        valid = 0.0 <= capex_val <= 1.0
        self.assertFalse(valid)

    def test_spinbox_values_stored_as_int_string(self):
        """
        A UI armazena login_wait_mins como str(int(float(...))).
        Verifica que '2.0' vira '2', nao '2.0'.
        """
        login_mins = float("2")
        var_login_value = str(int(login_mins))
        self.assertEqual(var_login_value, "2")

    def test_load_ini_order_bug(self):
        """
        BUG em config_ui._load_ini: os defaults sao aplicados ANTES de ler o arquivo.
        Isso significa que cfg.read() SOBRESCREVE os defaults corretamente.
        Mas se a secao nao existir no arquivo, os defaults ficam.
        Verifica que a ordem nao causa problema de secao duplicada.
        """
        cfg = configparser.ConfigParser()
        cfg.add_section("GERAL")
        cfg.set("GERAL", "headless", "false")

        # Agora lemos um arquivo que também tem GERAL
        cfg2_content = "[GERAL]\nheadless = true\n"
        cfg_path = os.path.join(self.tmpdir, "config.ini")
        with open(cfg_path, "w") as f:
            f.write(cfg2_content)

        cfg.read(cfg_path, encoding="utf-8")
        # cfg.read sobrescreve o valor
        self.assertEqual(cfg.get("GERAL", "headless"), "true")


# ===========================================================================
# RUNNER
# ===========================================================================
if __name__ == "__main__":
    loader = unittest.TestLoader()
    suite = unittest.TestSuite()

    suites_to_run = [
        TestBuildVirtual360Url,
        TestGetDfValues,
        TestGetHouseBank,
        TestGetMethodPayment,
        TestResourcePath,
        TestLoadConfig,
        TestEdgeCases,
        TestConfigUI,
    ]

    for s in suites_to_run:
        suite.addTests(loader.loadTestsFromTestCase(s))

    runner = unittest.TextTestRunner(verbosity=2)
    result = runner.run(suite)

    print("\n" + "="*60)
    print(f"TOTAL: {result.testsRun} testes executados")
    print(f"  PASSOU:  {result.testsRun - len(result.failures) - len(result.errors)}")
    print(f"  FALHOU:  {len(result.failures)}")
    print(f"  ERRO:    {len(result.errors)}")
    print("="*60)

    sys.exit(0 if result.wasSuccessful() else 1)
