"""
core/data_processor.py — Processador de Dados (SRP).

Responsabilidade única: carregar, pré-processar e consolidar
os relatórios gerenciais (aba CD) de cada fundo em um único
DataFrame unificado.
"""

from __future__ import annotations

import logging
import warnings
from pathlib import Path
from typing import Optional

import numpy as np
import pandas as pd

from core.config_manager import ConfigManager

logger = logging.getLogger(__name__)

warnings.simplefilter(action="ignore", category=FutureWarning)
pd.set_option("future.no_silent_downcasting", True)

# Colunas exportadas no arquivo consolidado
COLUNAS_EXPORTACAO: list[str] = [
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


class GerencialLoader:
    """
    Carrega e pré-processa a aba CD do relatório gerencial de um fundo.

    Responsabilidade única: transformar o arquivo Excel bruto em um
    DataFrame limpo e tipado, pronto para análise.
    """

    _COLUNAS_FLOAT: list[str] = [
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

    def __init__(self, fundo: str, config_manager: ConfigManager) -> None:
        """
        Inicializa o loader para um fundo específico.

        Args:
            fundo: Nome do fundo.
            config_manager: Instância de ConfigManager para resolução de paths.
        """
        self.fundo = fundo
        self._config = config_manager
        self.cd: Optional[pd.DataFrame] = None
        self._carregar()

    # ------------------------------------------------------------------
    # Interface pública
    # ------------------------------------------------------------------

    def _carregar(self) -> None:
        """Executa o pipeline completo de carga e transformação."""
        self.cd = self._carregar_aba_cd()

    # ------------------------------------------------------------------
    # Transformações privadas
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
        Converte a coluna de data tratando texto ISO e serial numérico do Excel.

        Valores numéricos fora do intervalo plausível de datas (0–100 000)
        — como CNPJs — são descartados via dropna.

        Args:
            df: DataFrame com a coluna de data.
            col: Nome da coluna de data.

        Returns:
            DataFrame com coluna de data convertida.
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
        """
        Lê a aba 'CD' do arquivo Excel e aplica todos os tratamentos.

        Returns:
            DataFrame limpo com os dados da aba CD.

        Raises:
            FileNotFoundError: Se o arquivo do fundo não for encontrado.
            ValueError: Se a aba 'CD' não existir no arquivo.
        """
        path = self._config.get_path_gerencial(self.fundo)

        if not Path(path).exists():
            raise FileNotFoundError(
                f"Arquivo gerencial não encontrado para '{self.fundo}': {path}"
            )

        try:
            df = pd.read_excel(path, sheet_name="CD")
        except Exception as exc:
            raise ValueError(
                f"Erro ao ler aba 'CD' do fundo '{self.fundo}': {exc}"
            ) from exc

        df = self._promover_cabecalho(df)
        df.dropna(subset=["Data-Base"], inplace=True)
        df = self._transformar_data_excel(df)
        df = self._converter_colunas_numericas(df)
        return df


class DataProcessor:
    """
    Orquestra o carregamento e a consolidação dos dados de todos os fundos.

    Responsabilidade única: produzir o dicionário consolidado e/ou o
    arquivo Excel a partir da lista de fundos configurada.
    """

    def __init__(self, config_manager: ConfigManager) -> None:
        """
        Args:
            config_manager: Instância de ConfigManager.
        """
        self._config = config_manager

    def consolidar(
        self,
        fundos: Optional[list[str]] = None,
    ) -> dict[str, pd.DataFrame]:
        """
        Carrega a aba CD de cada fundo e retorna um dicionário com os DataFrames.

        Args:
            fundos: Lista de nomes de fundos. Se None, usa todos os fundos
                    configurados em ``ConfigManager``.

        Returns:
            Dicionário ``{nome_fundo: DataFrame}`` com os dados tratados.
            Fundos com erro de carga são omitidos do resultado.
        """
        lista = fundos if fundos is not None else self._config.get_fundos()
        resultado: dict[str, pd.DataFrame] = {}

        for fundo in lista:
            try:
                logger.info("Carregando fundo: %s", fundo)
                loader = GerencialLoader(fundo, self._config)
                df = loader.cd
                if df is None or df.empty:
                    logger.warning("Fundo '%s': DataFrame vazio, ignorado.", fundo)
                    continue
                # Remove colunas duplicadas, preservando a primeira ocorrência
                df = df.loc[:, ~df.columns.duplicated()]
                df["NOME_FUNDO"] = fundo
                resultado[fundo] = df
            except FileNotFoundError as exc:
                logger.error("Arquivo não encontrado — fundo '%s': %s", fundo, exc)
            except ValueError as exc:
                logger.error("Erro de leitura — fundo '%s': %s", fundo, exc)
            except Exception as exc:
                logger.error("Erro inesperado — fundo '%s': %s", fundo, exc)

        logger.info(
            "Consolidação concluída: %d/%d fundos carregados.",
            len(resultado),
            len(lista),
        )
        return resultado

    def salvar(
        self,
        dados: dict[str, pd.DataFrame],
        path_saida: Path,
    ) -> None:
        """
        Concatena todos os DataFrames e salva o arquivo Excel consolidado.

        Args:
            dados: Retorno de :meth:`consolidar`.
            path_saida: Caminho completo do arquivo ``.xlsx`` de saída.

        Raises:
            ValueError: Se o dicionário de dados estiver vazio.
            OSError: Se não for possível gravar o arquivo.
        """
        if not dados:
            raise ValueError("Nenhum dado disponível para salvar.")

        try:
            global_df = pd.concat(dados.values(), ignore_index=True)
            colunas_existentes = [
                c for c in COLUNAS_EXPORTACAO if c in global_df.columns
            ]
            global_df[colunas_existentes].to_excel(path_saida, index=False)
            logger.info("Consolidado salvo em: %s", path_saida)
        except OSError as exc:
            logger.error("Erro ao salvar arquivo consolidado: %s", exc)
            raise
