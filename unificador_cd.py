"""
Unificador CD - Relatório de Alertas FIDC
==========================================
Descrição:
    Etapa 1: Consolida os relatórios gerenciais (aba CD) de todos os fundos
             e salva um arquivo Excel unificado.
    Etapa 2: Aplica modelo de Z-Score, identifica variações atípicas e
             envia e-mail com relatório completo.

Regra de E-mail:
    - Todos os fundos são listados em ordem alfabética.
    - Fundos com alertas exibem os valores de variação normalmente.
    - Fundos sem alertas aparecem na lista com as colunas de variação em branco.
"""

import logging
import os
import sys
import warnings
from typing import Optional

# pyrefly: ignore [missing-import]
import humanize
import numpy as np
import pandas as pd
import win32com.client as win32

import config

# ---------------------------------------------------------------------------
# Configuração global
# ---------------------------------------------------------------------------

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger(__name__)

warnings.simplefilter(action="ignore", category=FutureWarning)
pd.set_option("future.no_silent_downcasting", True)

# Garante que o idioma pt_BR seja carregado corretamente mesmo quando o script
# estiver compactado como executável (.exe) pelo PyInstaller
try:
    if getattr(sys, "frozen", False):
        _locale_path = os.path.join(sys._MEIPASS, "humanize", "locale")
        humanize.i18n.activate("pt_BR", path=_locale_path)
    else:
        humanize.i18n.activate("pt_BR")
    logger.info("Idioma pt_BR carregado com sucesso no humanize.")
except Exception as exc:
    logger.error("Erro ao ativar idioma pt_BR no humanize: %s. Usando fallback padrão.", exc)

# ---------------------------------------------------------------------------
# Constantes
# ---------------------------------------------------------------------------

USER_PROFILE = os.environ["USERPROFILE"]

PATH_CONSOLIDADO = (
    USER_PROFILE
    + r"\Carmel Capital\TECNOLOGIA - Geral\DESENVOLVIMENTO\PYTHON"
    r"\PROJETOS_EM_DESENVOLVIMENTO\UNIFICACAO_GERENCIAL\global_cd.xlsx"
)

# Colunas exportadas no arquivo consolidado
COLUNAS_EXPORTACAO = [
    "Data-Base",
    "PL Consolidado",
    "Senior (-)",
    "Mezanino (-)",
    "Patrim. Líquido - Subordinada",
    "PL Subordinada",
    "PDD - Prov. de Perdas",
    "Direitos Creditórios a Vencer",
    "Direitos Creditórios Vencidos",
    "NOME_FUNDO",
    "Obrigações a Pagar",
    "Direitos Creditórios",
    "Caixa + Over",
    "Títulos Públicos",
    "Ativo + Passivo",
    "Taxa de Gestão",
    "Taxa de Administração",
    "Taxa de Auditoria",
    "Taxa de Consultoria",
    "Taxa de Custódia",
    "Taxa de Performance",
    "COTA SUBORDINADA",
]

# Subconjunto de colunas utilizado na análise de variação
COLUNAS_ANALISE = [
    "Data-Base",
    "PL Consolidado",
    "Senior (-)",
    "Mezanino (-)",
    "Patrim. Líquido - Subordinada",
    "PL Subordinada",
    "PDD - Prov. de Perdas",
    "Direitos Creditórios a Vencer",
    "Direitos Creditórios Vencidos",
    "NOME_FUNDO",
    "Obrigações a Pagar",
    "Direitos Creditórios",
    "Caixa + Over",
    "Títulos Públicos",
    "Ativo + Passivo",
    "Taxa de Gestão",
]

# Indicadores avaliados pelo Z-Score
INDICADORES_ZSCORE = [
    "pl_dia",
    "despesas_dia",
    "subordinacao_sr_dia",
    "subordinacao_mez_dia",
]

DESTINATARIOS = (
    "lucas@carmelcapital.com.br;"
    "marcelo@carmelcapital.com.br;"
    "chaia@carmelcapital.com.br;"
    "guaraci@carmelcapital.com.br;"
    "rogerio@carmelcapital.com.br;"
    "gustavo.silva@carmelcapital.com.br;"
    "ademir@carmelcapital.com.br"
)


# ---------------------------------------------------------------------------
# Etapa 1 — Extração e Consolidação
# ---------------------------------------------------------------------------


class Gerencial:
    """Carrega e pré-processa a aba CD do relatório gerencial de um fundo."""

    _COLUNAS_FLOAT = [
        "PL Total",
        "PDD - Prov. de Perdas",
        "Direitos Creditórios a Vencer",
        "Direitos Creditórios Vencidos",
        "Obrigações a Pagar",
        "GV Cash RF DI LP",
        "NTN-B",
        "BRIT FIDC NP",
        "COTA SUBORDINADA",
    ]

    def __init__(self, fundo: str) -> None:
        self.fundo = fundo
        self.cd: Optional[pd.DataFrame] = None
        self.path = config.recuperar_path_gerencial(fundo)
        self._carregar_gerencial()

    def _carregar_gerencial(self) -> None:
        self.cd = self._carregar_aba_cd()

    # ------------------------------------------------------------------
    # Métodos de transformação (privados)
    # ------------------------------------------------------------------

    @staticmethod
    def _promover_cabecalho(df: pd.DataFrame) -> pd.DataFrame:
        """Promove a primeira linha do DataFrame como cabeçalho das colunas."""
        df.columns = df.iloc[0].to_list()
        df = df.dropna(axis=1, how="all").dropna(axis=0, how="all")
        return df[1:].reset_index(drop=True)

    @staticmethod
    def _transformar_data_excel(
        df: pd.DataFrame, col: str = "Data-Base"
    ) -> pd.DataFrame:
        """
        Converte a coluna de data tratando tanto texto ISO quanto serial numérico
        do Excel (ex.: 44927 → 01/01/2023).

        Valores numéricos fora do intervalo plausível de datas (0–100 000)
        — como CNPJs — são descartados via dropna.
        """
        if pd.api.types.is_datetime64_any_dtype(df[col]):
            return df

        numeric_vals = pd.to_numeric(df[col], errors="coerce")
        mask_data_valida = (numeric_vals > 0) & (numeric_vals < 100_000)

        try:
            df[col] = pd.to_datetime(df[col], errors="coerce")
            if mask_data_valida.any():
                df.loc[mask_data_valida, col] = pd.to_datetime(
                    numeric_vals[mask_data_valida],
                    unit="D",
                    origin="1899-12-30",
                )
        except Exception as exc:
            logger.warning("Erro ao processar coluna '%s': %s", col, exc)

        df.dropna(subset=[col], inplace=True)
        return df

    def _converter_colunas_numericas(self, df: pd.DataFrame) -> pd.DataFrame:
        """Converte colunas financeiras para float, ignorando erros de parse."""
        for col in self._COLUNAS_FLOAT:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors="coerce")
        return df

    def _carregar_aba_cd(self) -> pd.DataFrame:
        """Lê a aba 'CD' do arquivo Excel e aplica todos os tratamentos."""
        df = pd.read_excel(self.path, sheet_name="CD")
        df = self._promover_cabecalho(df)
        df.dropna(subset=["Data-Base"], inplace=True)
        df = self._transformar_data_excel(df)
        df = self._converter_colunas_numericas(df)
        return df


def consolidar_fundos(lista_fundos: list[str]) -> dict[str, pd.DataFrame]:
    """
    Carrega a aba CD de cada fundo e retorna um dicionário com os DataFrames.

    Args:
        lista_fundos: Nomes dos fundos definidos em ``config.ARQUIVO_GERENCIAL``.

    Returns:
        Dicionário ``{nome_fundo: DataFrame}`` com os dados tratados.
    """
    dict_fundo: dict[str, pd.DataFrame] = {}

    for fundo in lista_fundos:
        try:
            logger.info("Carregando fundo: %s", fundo)
            df = Gerencial(fundo).cd
            # Remove colunas duplicadas, preservando a primeira ocorrência
            df = df.loc[:, ~df.columns.duplicated()]
            df["NOME_FUNDO"] = fundo
            dict_fundo[fundo] = df
        except Exception as exc:
            logger.error("Erro ao carregar fundo '%s': %s", fundo, exc)

    return dict_fundo


def salvar_consolidado(
    dict_fundo: dict[str, pd.DataFrame],
    path_saida: str,
) -> None:
    """
    Concatena todos os DataFrames e salva o arquivo Excel consolidado.

    Args:
        dict_fundo: Retorno de :func:`consolidar_fundos`.
        path_saida: Caminho completo do arquivo ``.xlsx`` de saída.
    """
    global_gerencial = pd.concat(dict_fundo.values(), ignore_index=True)
    colunas_existentes = [
        c for c in COLUNAS_EXPORTACAO if c in global_gerencial.columns
    ]
    global_gerencial[colunas_existentes].to_excel(path_saida, index=False)
    logger.info("Consolidado salvo em: %s", path_saida)


# ---------------------------------------------------------------------------
# Etapa 2 — Análise de Variação (Z-Score)
# ---------------------------------------------------------------------------


def calcular_zscore_outliers(
    df: pd.DataFrame,
    col: str,
    threshold: float = 2.0,
) -> pd.Series:
    """
    Calcula o Z-Score de uma coluna e retorna máscara booleana dos outliers.

    Args:
        df: DataFrame que contém a coluna a ser analisada.
        col: Nome da coluna.
        threshold: Limiar de desvios padrão para classificar como outlier.

    Returns:
        Série booleana — ``True`` onde ``|z-score| > threshold``.
    """
    mean = df[col].mean()
    std = df[col].std()

    if std == 0 or pd.isna(std):
        df[f"zscore_{col}"] = 0.0
    else:
        df[f"zscore_{col}"] = (df[col] - mean) / std

    return df[f"zscore_{col}"].abs() > threshold


def _calcular_subordinacao_sr(row: pd.Series) -> float:
    """Calcula a taxa de subordinação sênior para uma linha do DataFrame."""
    try:
        pl = row["PL Consolidado"]
        return 0.0 if pl == 0 else (pl - row["Senior (-)"] * -1) / pl
    except Exception:
        return 0.0


def _calcular_subordinacao_mez(row: pd.Series) -> float:
    """Calcula a taxa de subordinação mezanino para uma linha do DataFrame."""
    try:
        pl = row["PL Consolidado"]
        return 0.0 if pl == 0 else (pl - row["Senior (-)"] - row["Mezanino (-)"]) / pl
    except Exception:
        return 0.0


def gerar_metricas(
    df: pd.DataFrame,
    dias_analisados: int = 30,
) -> pd.DataFrame:
    """
    Calcula os KPIs de variação dia-a-dia usados na análise de Z-Score.

    Os dados de entrada devem estar ordenados do mais recente ao mais antigo
    (``sort_values("Data-Base", ascending=False)``).

    Args:
        df: DataFrame com os dados financeiros do fundo.
        dias_analisados: Janela de dias a considerar.

    Returns:
        DataFrame com os KPIs calculados para os ``dias_analisados`` mais recentes.
    """
    df = df.copy()

    # Razões brutas
    df["razao_pl"] = (df["PL Consolidado"] / df["PL Consolidado"].shift(-1)) - 1
    df["razao_pl"] = (
        df["razao_pl"]
        .replace([np.inf, -np.inf], np.nan)
        .fillna(0)
        .infer_objects(copy=False)
    )

    df["carteira"] = (
        df["Direitos Creditórios a Vencer"] + df["Direitos Creditórios Vencidos"]
    )
    df["pdd/carteira"] = df["PDD - Prov. de Perdas"] / df["carteira"]
    df["despesas/pl_sub"] = (
        df["Obrigações a Pagar"] / df["Patrim. Líquido - Subordinada"]
    )
    df["oscilacao_sub"] = (
        df["Patrim. Líquido - Subordinada"]
        / df["Patrim. Líquido - Subordinada"].shift(-1)
    )
    df["subordinacao_sr"] = df.apply(_calcular_subordinacao_sr, axis=1)
    df["subordinacao_mez"] = df.apply(_calcular_subordinacao_mez, axis=1)

    # KPIs de variação dia-a-dia (razão das razões)
    kpi_cols = [
        "Data-Base",
        "razao_pl",
        "despesas/pl_sub",
        "subordinacao_sr",
        "subordinacao_mez",
        "PL Consolidado",
        "Patrim. Líquido - Subordinada",
        "oscilacao_sub",
    ]
    df_kpi = df[kpi_cols].copy()

    df_kpi["pl_dia"] = df_kpi["razao_pl"] / df_kpi["razao_pl"].shift(-1)
    df_kpi["despesas_dia"] = (
        df_kpi["despesas/pl_sub"] / df_kpi["despesas/pl_sub"].shift(-1)
    )
    df_kpi["subordinacao_sr_dia"] = (
        df_kpi["subordinacao_sr"] / df_kpi["subordinacao_sr"].shift(-1)
    )
    df_kpi["subordinacao_mez_dia"] = (
        df_kpi["subordinacao_mez"] / df_kpi["subordinacao_mez"].shift(-1)
    )

    return df_kpi[:dias_analisados]


def gerar_alertas(
    df_kpi: pd.DataFrame,
    fundo: str,
    threshold: float = 2.0,
) -> pd.DataFrame:
    """
    Identifica registros com variação estatisticamente atípica (Z-Score).

    Args:
        df_kpi: DataFrame retornado por :func:`gerar_metricas`.
        fundo: Nome do fundo (adicionado ao resultado para rastreabilidade).
        threshold: Limiar do Z-Score para disparar o alerta.

    Returns:
        DataFrame com os alertas identificados, ordenado por data decrescente,
        ou DataFrame vazio se nenhum alerta for gerado.
    """
    lista_alertas: list[dict] = []

    for indicador in INDICADORES_ZSCORE:
        df_outliers = df_kpi[calcular_zscore_outliers(df_kpi, indicador, threshold)]
        for _, row in df_outliers.iterrows():
            lista_alertas.append(
                {
                    "data": row["Data-Base"],
                    "indicador": indicador,
                    "oscilacao_diaria": round(row[indicador], 2),
                    "Patrim_Liquido_Subordinada": row["Patrim. Líquido - Subordinada"],
                    "oscilacao_sub": row["oscilacao_sub"],
                    "FUNDO": fundo,
                }
            )

    if not lista_alertas:
        logger.info("Fundo '%s': nenhum alerta gerado.", fundo)
        return pd.DataFrame(
            columns=[
                "data", "indicador", "oscilacao_diaria",
                "Patrim_Liquido_Subordinada", "oscilacao_sub", "FUNDO",
            ]
        )

    return (
        pd.DataFrame(lista_alertas)
        .sort_values(by="data", ascending=False)
        .reset_index(drop=True)
    )


def processar_relatorio_fundos(
    dict_fundo: dict[str, pd.DataFrame],
    janela_dias: int = 80,
    threshold: float = 2.0,
) -> dict[str, pd.DataFrame]:
    """
    Gera o relatório de alertas de Z-Score para todos os fundos.

    Args:
        dict_fundo: Retorno de :func:`consolidar_fundos`.
        janela_dias: Número de dias históricos usados no cálculo das métricas.
        threshold: Limiar do Z-Score.

    Returns:
        Dicionário ``{nome_fundo: DataFrame_de_alertas}``.
    """
    dict_relatorio: dict[str, pd.DataFrame] = {}

    for fundo, df_raw in dict_fundo.items():
        colunas_existentes = [c for c in COLUNAS_ANALISE if c in df_raw.columns]
        df = df_raw[colunas_existentes].copy()
        df = df.fillna(0).infer_objects(copy=False)
        df = df.sort_values(by="Data-Base", ascending=False)

        z_score = df[:janela_dias].reset_index(drop=True)

        # Garante que todas as colunas esperadas existam no slice
        for col in COLUNAS_ANALISE:
            if col not in z_score.columns:
                z_score[col] = 0

        df_kpi = gerar_metricas(z_score)
        dict_relatorio[fundo] = gerar_alertas(df_kpi, fundo, threshold)

    return dict_relatorio


# ---------------------------------------------------------------------------
# Etapa 3 — Formatação e Envio do E-mail
# ---------------------------------------------------------------------------


def formatar_pl_humano(valor) -> str:
    """
    Formata um valor numérico em representação legível com prefixo 'R$'.

    Exemplos:
        1_000_000 → "R$ 1,0 milhão"
        0         → "R$ 0,00"

    Args:
        valor: Número inteiro, float ou string conversível.

    Returns:
        String formatada.
    """
    try:
        valor_num = pd.to_numeric(valor, errors="coerce")
        if pd.isna(valor_num) or valor_num == 0:
            return "R$ 0,00"
        texto = humanize.intword(valor_num)

        # Força tradução caso o locale falhe ou retorne em inglês
        if "million" in texto:
            texto = texto.replace(" million", " milhões" if valor_num >= 2000000 or valor_num < 1000000 else " milhão")
        if "billion" in texto:
            texto = texto.replace(" billion", " bilhões" if valor_num >= 2000000000 or valor_num < 1000000000 else " bilhão")
        if "trillion" in texto:
            texto = texto.replace(" trillion", " trilhões" if valor_num >= 2000000000000 or valor_num < 1000000000000 else " trilhão")

        # Ajuste de plural para a tradução do humanize (evita erros como '26,4 milhão')
        if "milhão" in texto and (valor_num >= 2000000 or valor_num < 1000000):
            texto = texto.replace("milhão", "milhões")
        if "bilhão" in texto and (valor_num >= 2000000000 or valor_num < 1000000000):
            texto = texto.replace("bilhão", "bilhões")
        if "trilhão" in texto and (valor_num >= 2000000000000 or valor_num < 1000000000000):
            texto = texto.replace("trilhão", "trilhões")

        # Garante a vírgula como separador decimal
        parts = texto.split(" ")
        if len(parts) == 2:
            parts[0] = parts[0].replace(".", ",")
            texto = " ".join(parts)

        return f"R$ {texto}"
    except Exception as exc:
        logger.warning("Erro ao formatar valor '%s': %s", valor, exc)
        return "R$ 0,00"


def formatar_percentual(valor: object, precisao: int = 2) -> str:
    """Formata um valor numérico para percentual com vírgula decimal pt_BR."""
    try:
        val_num = pd.to_numeric(valor, errors="coerce")
        if pd.isna(val_num):
            return ""
        return f"{val_num:.{precisao}f}".replace(".", ",") + "%"
    except Exception:
        return str(valor)


def construir_tabela_email(
    dict_relatorio: dict[str, pd.DataFrame],
    data_corte: pd.Timestamp,
) -> tuple[pd.DataFrame, int, int]:
    """
    Monta a tabela unificada para o e-mail seguindo a nova regra de negócio:

    - **Todos** os fundos aparecem, em ordem alfabética.
    - Fundos **com alertas** no período exibem os valores de variação.
    - Fundos **sem alertas** exibem o nome, mas as colunas de variação ficam em branco.

    Args:
        dict_relatorio: Retorno de :func:`processar_relatorio_fundos`.
        data_corte: Data mínima — alertas anteriores a essa data são ignorados.

    Returns:
        Tupla ``(df_tabela, total_oscilacoes, fundos_com_alerta)``.
    """
    total_oscilacoes = 0
    fundos_com_alerta = 0
    fundos_com_dados: set[str] = set()
    lista_com_alerta: list[pd.DataFrame] = []

    # 1. Filtra e formata os fundos que possuem alertas após o corte
    for fundo, dados in dict_relatorio.items():
        df_temp = pd.DataFrame(dados)
        if df_temp.empty:
            continue

        df_temp["data"] = pd.to_datetime(df_temp["data"])
        df_temp = df_temp[df_temp["data"] > data_corte]

        if df_temp.empty:
            continue

        total_oscilacoes += len(df_temp)
        fundos_com_alerta += 1
        fundos_com_dados.add(fundo)

        df_temp = df_temp.fillna(0)
        df_temp["oscilacao_diaria"] = df_temp["oscilacao_diaria"].apply(
            lambda x: formatar_percentual(x, 2)
        )
        df_temp["oscilacao_sub"] = df_temp["oscilacao_sub"].apply(
            lambda x: formatar_percentual(x, 4)
        )
        lista_com_alerta.append(df_temp)

    # 2. Pivot com os fundos que têm alertas
    if lista_com_alerta:
        data_f = pd.concat(lista_com_alerta, ignore_index=True)
        df_pivot = (
            data_f
            .pivot(
                index=["data", "FUNDO", "Patrim_Liquido_Subordinada", "oscilacao_sub"],
                columns="indicador",
                values="oscilacao_diaria",
            )
            .reset_index()
            .fillna("")
        )
        df_pivot.columns.name = None

        # Garante que todas as colunas de indicadores estejam presentes
        for col in INDICADORES_ZSCORE:
            if col not in df_pivot.columns:
                df_pivot[col] = ""

        df_pivot["Patrim_Liquido_Subordinada"] = df_pivot[
            "Patrim_Liquido_Subordinada"
        ].apply(formatar_pl_humano)

    else:
        df_pivot = pd.DataFrame(
            columns=(
                ["data", "FUNDO", "Patrim_Liquido_Subordinada", "oscilacao_sub"]
                + INDICADORES_ZSCORE
            )
        )

    # 3. Linhas em branco para fundos SEM alertas no período
    todos_os_fundos = sorted(dict_relatorio.keys())
    fundos_sem_alerta = [f for f in todos_os_fundos if f not in fundos_com_dados]

    linhas_sem_alerta = pd.DataFrame(
        [
            {
                "FUNDO": fundo,
                "data": "",
                "Patrim_Liquido_Subordinada": "",
                "oscilacao_sub": "",
                **{col: "" for col in INDICADORES_ZSCORE},
            }
            for fundo in fundos_sem_alerta
        ]
    )

    # 4. Combina e ordena alfabeticamente por FUNDO
    df_final = (
        pd.concat([df_pivot, linhas_sem_alerta], ignore_index=True)
        .sort_values(by="FUNDO", kind="stable")
        .reset_index(drop=True)
    )

    return df_final, total_oscilacoes, fundos_com_alerta


def _gerar_estilo_css() -> str:
    """Retorna o bloco CSS embutido para o HTML do e-mail."""
    return """
<style>
    body { font-family: Calibri, Arial, sans-serif; color: #000; }

    .sumario {
        background-color: #f8f9fa;
        padding: 15px;
        border-left: 5px solid #04AA6D;
        margin-bottom: 20px;
        width: 59%;
    }

    .dataframe {
        border-collapse: collapse;
        width: 100%;
        max-width: 800px;
        font-size: 14px;
        text-align: center;
        table-layout: auto;
    }

    .dataframe th {
        background-color: #eee;
        color: black;
        text-align: center;
        border: 1px solid #ddd;
        font-size: 14px;
    }

    .dataframe td {
        border: 1px solid #ddd;
        font-size: 14px;
        white-space: nowrap;
    }

    h3 {
        margin-top: 2px;
        margin-bottom: 2px;
        color: #fc030b;
        font-size: 14px;
        border: none !important;
    }
</style>
"""


def construir_html_email(
    df_tabela: pd.DataFrame,
    total_oscilacoes: int,
    fundos_com_alerta: int,
    data_hoje: str,
    data_corte: pd.Timestamp,
) -> str:
    """
    Constrói o HTML completo do e-mail de alerta.

    Args:
        df_tabela: DataFrame retornado por :func:`construir_tabela_email`.
        total_oscilacoes: Total de oscilações atípicas detectadas.
        fundos_com_alerta: Quantidade de fundos com ao menos uma oscilação.
        data_hoje: Data atual em formato ``DD/MM/AAAA``.
        data_corte: Timestamp do limite inferior de datas.

    Returns:
        String HTML pronta para ser enviada como corpo do e-mail.
    """
    intro = (
        f"Olá, foram detectadas <b>{total_oscilacoes} oscilações</b> em "
        f"<b>{fundos_com_alerta} fundos</b> diferentes no dia {data_hoje}.<br>"
        f"Data de corte: {data_corte.strftime('%d/%m/%Y')}"
    )

    if df_tabela.empty:
        corpo_tabela = (
            f"<p>Nenhuma oscilação detectada após {data_corte.strftime('%d/%m/%Y')}.</p>"
        )
    else:
        corpo_tabela = f"""
        <div style="margin-top: 25px;">
            <h3 style="
                border-bottom: 2px solid #000;
                padding: 5px 0;
                width: 60%;
                background-color: #fff;
            ">
                Data: {data_hoje}
            </h3>
            {df_tabela.to_html(index=False, classes='dataframe')}
        </div>
        """

    return f"""
<html>
<head>{_gerar_estilo_css()}</head>
<body>
    <div class="sumario">
        <p style="font-size: 24px; margin: 10px; color: #666;">{intro}</p>
        <p style="color: #666;">
            Relatório detalhado por fundo com base no modelo de Z-Score.
            Fundos sem variação atípica aparecem com as colunas de alerta em branco.
        </p>
    </div>

    {corpo_tabela}

    <p style="margin-top: 30px; font-size: 11px; color: #990003;">
        <i>Este é um e-mail automático gerado pelo sistema de tecnologia - Carmel Capital.</i>
    </p>
</body>
</html>
"""


def enviar_email(
    html_body: str,
    destinatarios: str,
    data_hoje: str,
) -> None:
    """
    Envia o e-mail via Outlook com o corpo HTML fornecido.

    Args:
        html_body: Conteúdo HTML do corpo do e-mail.
        destinatarios: Endereços separados por ponto-e-vírgula.
        data_hoje: Data no formato ``DD/MM/AAAA`` — usada no assunto.
    """
    outlook = win32.Dispatch("outlook.application")
    mail = outlook.CreateItem(0)
    mail.To = destinatarios
    mail.Subject = f"Relatório de Alertas FIDC - {data_hoje}"
    mail.HTMLBody = html_body
    mail.Send()
    logger.info("E-mail enviado para: %s", destinatarios)


# ---------------------------------------------------------------------------
# Orquestração Principal
# ---------------------------------------------------------------------------


def main(
    dias_corte: int = 7,
    janela_analise: int = 80,
    zscore_threshold: float = 2.0,
    salvar_excel: bool = True,
) -> None:
    """
    Executa o pipeline completo de consolidação, análise e envio de e-mail.

    Args:
        dias_corte: Janela de dias retroativos para filtrar os alertas no e-mail.
                    Ex.: ``7`` considera apenas alertas dos últimos 7 dias.
        janela_analise: Número de linhas históricas por fundo para o Z-Score.
        zscore_threshold: Limiar de desvios padrão para classificar um ponto
                          como alerta (padrão = 2.0).
        salvar_excel: Se ``True``, salva o arquivo consolidado em disco.
    """
    # --- Etapa 1: Consolidação ---
    logger.info("=== Etapa 1: Consolidação dos Fundos ===")
    dict_fundo = consolidar_fundos(config.ARQUIVO_GERENCIAL)

    if salvar_excel:
        salvar_consolidado(dict_fundo, PATH_CONSOLIDADO)

    # --- Etapa 2: Análise de Variação ---
    logger.info("=== Etapa 2: Análise de Variação (Z-Score) ===")
    dict_relatorio = processar_relatorio_fundos(
        dict_fundo,
        janela_dias=janela_analise,
        threshold=zscore_threshold,
    )

    # --- Etapa 3: Formatação e Envio ---
    logger.info("=== Etapa 3: Formatação e Envio do E-mail ===")
    hoje_dt = pd.to_datetime("today")
    data_hoje = hoje_dt.strftime("%d/%m/%Y")
    data_corte = hoje_dt - pd.Timedelta(days=dias_corte)

    df_tabela, total_oscilacoes, fundos_com_alerta = construir_tabela_email(
        dict_relatorio, data_corte
    )
    html_final = construir_html_email(
        df_tabela,
        total_oscilacoes,
        fundos_com_alerta,
        data_hoje,
        data_corte,
    )
    enviar_email(html_final, DESTINATARIOS, data_hoje)

    logger.info("=== Pipeline concluído com sucesso. ===")


if __name__ == "__main__":
    main()
