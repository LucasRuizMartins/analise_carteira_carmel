"""
persistence/metadata_store.py — Persistência de Metadados (SRP).

Responsabilidade única: registrar e ler o histórico de execuções
do pipeline (data da última geração, último envio de e-mail, etc.)
em um arquivo JSON local.
"""

from __future__ import annotations

import json
import logging
from datetime import datetime
from pathlib import Path
from typing import Optional

logger = logging.getLogger(__name__)

_FORMATO_ISO = "%Y-%m-%dT%H:%M:%S"
_FORMATO_BR = "%d/%m/%Y %H:%M:%S"


class MetadataStore:
    """
    Lê e grava metadados de execução em um arquivo ``metadata.json``.

    Estrutura do JSON:
    ```json
    {
        "ultima_geracao": "2026-01-15T10:30:00",
        "ultimo_envio_email": "2026-01-15T10:31:00",
        "total_alertas_ultimo": 3
    }
    ```

    Responsabilidade única: persistência — sem nenhuma lógica de negócio.
    """

    _CHAVE_GERACAO = "ultima_geracao"
    _CHAVE_EMAIL = "ultimo_envio_email"
    _CHAVE_ALERTAS = "total_alertas_ultimo"

    def __init__(self, caminho: Optional[Path] = None) -> None:
        """
        Args:
            caminho: Caminho do arquivo ``metadata.json``.
                     Se None, resolve automaticamente:
                     - Executável PyInstaller → pasta do .exe
                     - Script Python normal   → raiz do projeto
        """
        if caminho is None:
            import sys  # noqa: PLC0415
            if getattr(sys, "frozen", False):
                # Rodando como .exe — usa o diretório do executável
                base = Path(sys.executable).parent
            else:
                # Rodando como script — sobe dois níveis a partir deste módulo
                base = Path(__file__).parent.parent
            caminho = base / "metadata.json"
        self._caminho = caminho

    # ------------------------------------------------------------------
    # Escrita
    # ------------------------------------------------------------------

    def registrar_geracao(self, total_alertas: int = 0) -> None:
        """
        Registra a data/hora atual como a última geração do relatório.

        Args:
            total_alertas: Número de alertas detectados na geração.
        """
        dados = self._ler_json()
        dados[self._CHAVE_GERACAO] = datetime.now().strftime(_FORMATO_ISO)
        dados[self._CHAVE_ALERTAS] = total_alertas
        self._salvar_json(dados)
        logger.info(
            "Metadados de geração registrados: %s | alertas: %d",
            dados[self._CHAVE_GERACAO],
            total_alertas,
        )

    def registrar_envio_email(self) -> None:
        """Registra a data/hora atual como o último envio de e-mail."""
        dados = self._ler_json()
        dados[self._CHAVE_EMAIL] = datetime.now().strftime(_FORMATO_ISO)
        self._salvar_json(dados)
        logger.info(
            "Metadados de e-mail registrados: %s",
            dados[self._CHAVE_EMAIL],
        )

    # ------------------------------------------------------------------
    # Leitura
    # ------------------------------------------------------------------

    def ler_ultima_geracao(self) -> Optional[str]:
        """
        Retorna a data/hora da última geração formatada em pt-BR.

        Returns:
            String ``'DD/MM/AAAA HH:MM:SS'`` ou ``None`` se não houver registro.
        """
        return self._ler_campo_formatado(self._CHAVE_GERACAO)

    def ler_ultimo_envio_email(self) -> Optional[str]:
        """
        Retorna a data/hora do último envio de e-mail formatada em pt-BR.

        Returns:
            String ``'DD/MM/AAAA HH:MM:SS'`` ou ``None`` se não houver registro.
        """
        return self._ler_campo_formatado(self._CHAVE_EMAIL)

    def ler_total_alertas(self) -> int:
        """
        Retorna o total de alertas da última geração.

        Returns:
            Inteiro com o total de alertas, ou ``0`` se não houver registro.
        """
        dados = self._ler_json()
        return int(dados.get(self._CHAVE_ALERTAS, 0))

    def ler_todos(self) -> dict[str, object]:
        """Retorna o dicionário completo de metadados."""
        return self._ler_json()

    # ------------------------------------------------------------------
    # Helpers privados
    # ------------------------------------------------------------------

    def _ler_campo_formatado(self, chave: str) -> Optional[str]:
        """Lê um campo ISO e o converte para o formato brasileiro."""
        dados = self._ler_json()
        valor_iso = dados.get(chave)
        if not valor_iso:
            return None
        try:
            dt = datetime.strptime(str(valor_iso), _FORMATO_ISO)
            return dt.strftime(_FORMATO_BR)
        except ValueError:
            logger.warning(
                "Valor inválido para a chave '%s': %s", chave, valor_iso
            )
            return str(valor_iso)

    def _ler_json(self) -> dict[str, object]:
        """
        Lê o arquivo JSON e retorna o dicionário de metadados.

        Returns:
            Dicionário com os dados, ou vazio se o arquivo não existir.
        """
        if not self._caminho.exists():
            return {}
        try:
            with self._caminho.open("r", encoding="utf-8") as f:
                return json.load(f)
        except (json.JSONDecodeError, OSError) as exc:
            logger.error("Erro ao ler metadata.json: %s", exc)
            return {}

    def _salvar_json(self, dados: dict[str, object]) -> None:
        """
        Salva o dicionário de metadados no arquivo JSON.

        Args:
            dados: Dicionário a ser persistido.

        Raises:
            OSError: Se não for possível gravar o arquivo.
        """
        try:
            self._caminho.parent.mkdir(parents=True, exist_ok=True)
            with self._caminho.open("w", encoding="utf-8") as f:
                json.dump(dados, f, indent=2, ensure_ascii=False)
        except OSError as exc:
            logger.error("Erro ao salvar metadata.json: %s", exc)
            raise
