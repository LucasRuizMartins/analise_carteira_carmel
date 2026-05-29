"""
core/email_builder.py — Construtor de HTML para E-mail (SRP).

Responsabilidade única: montar a tabela e o corpo HTML do e-mail
de alertas FIDC a partir do relatório de Z-Score.
"""

from __future__ import annotations

import logging

import humanize
import pandas as pd

from core.alert_engine import INDICADORES_ZSCORE

logger = logging.getLogger(__name__)

import os
import sys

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


class EmailBuilder:
    """
    Constrói o HTML do e-mail de alertas FIDC.

    Responsabilidade única: transformar o dicionário de alertas em
    uma representação HTML pronta para envio, sem saber quem enviará.
    """

    # ------------------------------------------------------------------
    # Interface pública
    # ------------------------------------------------------------------

    def build(
        self,
        relatorio: dict[str, pd.DataFrame],
        data_corte: pd.Timestamp,
        data_hoje: str,
    ) -> tuple[str, int, int]:
        """
        Constrói o HTML completo do e-mail.

        Args:
            relatorio: Dicionário ``{fundo: DataFrame_de_alertas}``
                       retornado pelo ``AlertEngine``.
            data_corte: Alertas anteriores a esta data são ignorados.
            data_hoje: Data atual no formato ``DD/MM/AAAA``.

        Returns:
            Tupla ``(html_str, total_oscilacoes, fundos_com_alerta)``.
        """
        df_tabela, total_oscilacoes, fundos_com_alerta = self._construir_tabela(
            relatorio, data_corte
        )
        html = self._construir_html(
            df_tabela,
            total_oscilacoes,
            fundos_com_alerta,
            data_hoje,
            data_corte,
        )
        return html, total_oscilacoes, fundos_com_alerta

    # ------------------------------------------------------------------
    # Montagem da tabela
    # ------------------------------------------------------------------

    def _construir_tabela(
        self,
        relatorio: dict[str, pd.DataFrame],
        data_corte: pd.Timestamp,
    ) -> tuple[pd.DataFrame, int, int]:
        """
        Monta a tabela unificada para o e-mail:

        - **Todos** os fundos aparecem, em ordem alfabética.
        - Fundos **com alertas** exibem os valores de variação.
        - Fundos **sem alertas** exibem o nome com colunas em branco.

        Args:
            relatorio: Dicionário de alertas por fundo.
            data_corte: Data de corte para filtragem de alertas.

        Returns:
            Tupla ``(df_tabela, total_oscilacoes, fundos_com_alerta)``.
        """
        total_oscilacoes = 0
        fundos_com_alerta = 0
        fundos_com_dados: set[str] = set()
        lista_com_alerta: list[pd.DataFrame] = []

        # 1. Filtra e formata fundos com alertas após o corte
        for fundo, dados in relatorio.items():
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
                lambda x: self._formatar_percentual(x, 2)
            )
            df_temp["oscilacao_sub"] = df_temp["oscilacao_sub"].apply(
                lambda x: self._formatar_percentual(x, 4)
            )
            lista_com_alerta.append(df_temp)

        # 2. Pivot com os fundos que têm alertas
        if lista_com_alerta:
            data_f = pd.concat(lista_com_alerta, ignore_index=True)
            df_pivot = (
                data_f.pivot(
                    index=[
                        "data",
                        "FUNDO",
                        "Patrim_Liquido_Subordinada",
                        "oscilacao_sub",
                    ],
                    columns="indicador",
                    values="oscilacao_diaria",
                )
                .reset_index()
                .fillna("")
            )
            df_pivot.columns.name = None

            # Formata data para DD/MM/AAAA (remove horário e datetime)
            df_pivot["data"] = pd.to_datetime(
                df_pivot["data"], errors="coerce"
            ).dt.strftime("%d/%m/%Y").fillna("")

            for col in INDICADORES_ZSCORE:
                if col not in df_pivot.columns:
                    df_pivot[col] = ""

            df_pivot["Patrim_Liquido_Subordinada"] = df_pivot[
                "Patrim_Liquido_Subordinada"
            ].apply(self._formatar_pl_humano)
        else:
            df_pivot = pd.DataFrame(
                columns=(
                    ["data", "FUNDO", "Patrim_Liquido_Subordinada", "oscilacao_sub"]
                    + INDICADORES_ZSCORE
                )
            )

        # 3. Linhas em branco para fundos SEM alertas
        todos_os_fundos = sorted(relatorio.keys())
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

    # ------------------------------------------------------------------
    # Construção do HTML
    # ------------------------------------------------------------------

    @staticmethod
    def _formatar_pl_humano(valor: object) -> str:
        """
        Formata um valor numérico em representação legível com prefixo 'R$'.

        Args:
            valor: Número inteiro, float ou string conversível.

        Returns:
            String formatada (ex.: ``'R$ 1,0 milhão'``).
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

    @staticmethod
    def _formatar_percentual(valor: object, precisao: int = 2) -> str:
        """Formata um valor numérico para percentual com vírgula decimal pt_BR."""
        try:
            val_num = pd.to_numeric(valor, errors="coerce")
            if pd.isna(val_num):
                return ""
            return f"{val_num:.{precisao}f}".replace(".", ",") + "%"
        except Exception:
            return str(valor)

    @staticmethod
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
        max-width: 900px;
        font-size: 13px;
        text-align: center;
        table-layout: fixed;
    }

    /* Cabeçalhos */
    .dataframe th {
        background-color: #eee;
        color: black;
        text-align: center;
        border: 1px solid #ddd;
        font-size: 13px;
        padding: 6px 8px;
        white-space: nowrap;
    }

    /* Todas as células: altura uniforme */
    .dataframe td {
        border: 1px solid #ddd;
        font-size: 13px;
        white-space: nowrap;
        overflow: hidden;
        text-overflow: ellipsis;
        height: 28px;
        padding: 4px 8px;
        vertical-align: middle;
    }

    /* Coluna de data: largura fixa e sem quebra */
    .dataframe td:nth-child(1),
    .dataframe th:nth-child(1) {
        width: 90px;
        min-width: 90px;
        max-width: 90px;
        text-align: center;
    }

    /* Coluna FUNDO: um pouco mais larga */
    .dataframe td:nth-child(2),
    .dataframe th:nth-child(2) {
        width: 180px;
        min-width: 140px;
        text-align: left;
        padding-left: 10px;
    }

    /* Linhas pares: fundo levemente diferente para legibilidade */
    .dataframe tr:nth-child(even) td {
        background-color: #fafafa;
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

    def _construir_html(
        self,
        df_tabela: pd.DataFrame,
        total_oscilacoes: int,
        fundos_com_alerta: int,
        data_hoje: str,
        data_corte: pd.Timestamp,
    ) -> str:
        """
        Constrói a string HTML completa do e-mail.

        Args:
            df_tabela: DataFrame com a tabela de alertas.
            total_oscilacoes: Total de oscilações atípicas detectadas.
            fundos_com_alerta: Quantidade de fundos com ao menos uma oscilação.
            data_hoje: Data atual formatada ``DD/MM/AAAA``.
            data_corte: Timestamp do limite inferior de datas.

        Returns:
            String HTML pronta para envio.
        """
        intro = (
            f"Olá, foram detectadas <b>{total_oscilacoes} oscilações</b> em "
            f"<b>{fundos_com_alerta} fundos</b> diferentes no dia {data_hoje}.<br>"
            f"Data de corte: {data_corte.strftime('%d/%m/%Y')}"
        )

        if df_tabela.empty:
            corpo_tabela = (
                f"<p>Nenhuma oscilação detectada após "
                f"{data_corte.strftime('%d/%m/%Y')}.</p>"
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
<head>{self._gerar_estilo_css()}</head>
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
