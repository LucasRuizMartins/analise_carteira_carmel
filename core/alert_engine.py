"""
core/alert_engine.py — Motor de Alertas Z-Score (SRP).

Responsabilidade única: aplicar o modelo estatístico de Z-Score
sobre os KPIs calculados por fundo e retornar os alertas detectados.
"""

from __future__ import annotations

import logging

import numpy as np
import pandas as pd

logger = logging.getLogger(__name__)

# Subconjunto de colunas utilizado na análise de variação
COLUNAS_ANALISE: list[str] = [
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
INDICADORES_ZSCORE: list[str] = [
    "pl_dia",
    "despesas_dia",
    "subordinacao_sr_dia",
    "subordinacao_mez_dia",
]


class AlertEngine:
    """
    Analisa variações estatísticas em KPIs financeiros usando Z-Score.

    Responsabilidade única: receber DataFrames de fundos e devolver
    um dicionário de alertas por fundo.
    """

    def __init__(
        self,
        janela_dias: int = 80,
        threshold: float = 2.0,
    ) -> None:
        """
        Args:
            janela_dias: Número de dias históricos para o cálculo de KPIs.
            threshold: Limiar de desvios padrão para classificar como outlier.
        """
        self.janela_dias = janela_dias
        self.threshold = threshold

    # ------------------------------------------------------------------
    # Interface pública
    # ------------------------------------------------------------------

    def processar(
        self,
        dados: dict[str, pd.DataFrame],
    ) -> dict[str, pd.DataFrame]:
        """
        Gera o relatório de alertas Z-Score para todos os fundos.

        Args:
            dados: Dicionário ``{nome_fundo: DataFrame}`` retornado pelo
                   ``DataProcessor.consolidar()``.

        Returns:
            Dicionário ``{nome_fundo: DataFrame_de_alertas}``.
        """
        resultado: dict[str, pd.DataFrame] = {}

        for fundo, df_raw in dados.items():
            try:
                resultado[fundo] = self._processar_fundo(fundo, df_raw)
            except Exception as exc:
                logger.error("Erro ao processar alertas do fundo '%s': %s", fundo, exc)
                resultado[fundo] = self._df_alertas_vazio()

        return resultado

    # ------------------------------------------------------------------
    # Métodos privados
    # ------------------------------------------------------------------

    def _processar_fundo(
        self,
        fundo: str,
        df_raw: pd.DataFrame,
    ) -> pd.DataFrame:
        """Pipeline de análise para um único fundo."""
        colunas_existentes = [c for c in COLUNAS_ANALISE if c in df_raw.columns]
        df = df_raw[colunas_existentes].copy()
        df = df.fillna(0).infer_objects(copy=False)
        df = df.sort_values(by="Data-Base", ascending=False)

        janela = df[: self.janela_dias].reset_index(drop=True)

        # Garante que todas as colunas esperadas existam no slice
        for col in COLUNAS_ANALISE:
            if col not in janela.columns:
                janela[col] = 0

        df_kpi = self._calcular_metricas(janela)
        return self._gerar_alertas(df_kpi, fundo)

    @staticmethod
    def _calcular_subordinacao_sr(row: pd.Series) -> float:
        """Calcula a taxa de subordinação sênior para uma linha do DataFrame."""
        try:
            pl = row["PL Consolidado"]
            return 0.0 if pl == 0 else (pl - row["Senior (-)"] * -1) / pl
        except Exception:
            return 0.0

    @staticmethod
    def _calcular_subordinacao_mez(row: pd.Series) -> float:
        """Calcula a taxa de subordinação mezanino para uma linha do DataFrame."""
        try:
            pl = row["PL Consolidado"]
            return (
                0.0
                if pl == 0
                else (pl - row["Senior (-)"] - row["Mezanino (-)"]) / pl
            )
        except Exception:
            return 0.0

    def _calcular_metricas(
        self,
        df: pd.DataFrame,
        dias_analisados: int = 30,
    ) -> pd.DataFrame:
        """
        Calcula os KPIs de variação dia-a-dia usados na análise de Z-Score.

        Os dados de entrada devem estar ordenados do mais recente ao mais
        antigo (``sort_values("Data-Base", ascending=False)``).

        Args:
            df: DataFrame com dados financeiros do fundo.
            dias_analisados: Janela de dias a considerar.

        Returns:
            DataFrame com os KPIs calculados.
        """
        df = df.copy()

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
        df["subordinacao_sr"] = df.apply(self._calcular_subordinacao_sr, axis=1)
        df["subordinacao_mez"] = df.apply(self._calcular_subordinacao_mez, axis=1)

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

    def _calcular_zscore_outliers(
        self,
        df: pd.DataFrame,
        col: str,
    ) -> pd.Series:
        """
        Calcula o Z-Score de uma coluna e retorna máscara booleana dos outliers.

        Args:
            df: DataFrame com a coluna a ser analisada.
            col: Nome da coluna.

        Returns:
            Série booleana — ``True`` onde ``|z-score| > threshold``.
        """
        mean = df[col].mean()
        std = df[col].std()

        if std == 0 or pd.isna(std):
            df[f"zscore_{col}"] = 0.0
        else:
            df[f"zscore_{col}"] = (df[col] - mean) / std

        return df[f"zscore_{col}"].abs() > self.threshold

    def _gerar_alertas(
        self,
        df_kpi: pd.DataFrame,
        fundo: str,
    ) -> pd.DataFrame:
        """
        Identifica registros com variação estatisticamente atípica.

        Args:
            df_kpi: DataFrame retornado por :meth:`_calcular_metricas`.
            fundo: Nome do fundo.

        Returns:
            DataFrame com os alertas identificados ordenado por data
            decrescente, ou DataFrame vazio se nenhum alerta for gerado.
        """
        lista_alertas: list[dict] = []

        for indicador in INDICADORES_ZSCORE:
            mask = self._calcular_zscore_outliers(df_kpi, indicador)
            df_outliers = df_kpi[mask]
            for _, row in df_outliers.iterrows():
                lista_alertas.append(
                    {
                        "data": row["Data-Base"],
                        "indicador": indicador,
                        "oscilacao_diaria": round(row[indicador], 2),
                        "Patrim_Liquido_Subordinada": row[
                            "Patrim. Líquido - Subordinada"
                        ],
                        "oscilacao_sub": row["oscilacao_sub"],
                        "FUNDO": fundo,
                    }
                )

        if not lista_alertas:
            logger.info("Fundo '%s': nenhum alerta gerado.", fundo)
            return self._df_alertas_vazio()

        return (
            pd.DataFrame(lista_alertas)
            .sort_values(by="data", ascending=False)
            .reset_index(drop=True)
        )

    @staticmethod
    def _df_alertas_vazio() -> pd.DataFrame:
        """Retorna um DataFrame vazio com as colunas padrão de alertas."""
        return pd.DataFrame(
            columns=[
                "data",
                "indicador",
                "oscilacao_diaria",
                "Patrim_Liquido_Subordinada",
                "oscilacao_sub",
                "FUNDO",
            ]
        )
