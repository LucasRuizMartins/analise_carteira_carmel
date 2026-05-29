"""
core/config_manager.py — Gerenciador de Configurações (SRP).

Responsabilidade única: expor de forma segura os dados de configuração
do projeto (paths, fundos disponíveis, destinatários) sem depender de
variáveis globais espalhadas pelo código.
"""

from __future__ import annotations

import json
import logging
import os
import sys
from pathlib import Path

logger = logging.getLogger(__name__)


class ConfigManager:
    """
    Provê acesso centralizado às configurações do projeto.

    Lê as configurações de um arquivo 'config.json' externo localizado
    no mesmo diretório do executável ou script principal.
    """

    def __init__(self) -> None:
        self.app_dir = self._get_app_dir()
        self.config_data = self._load_config()

    def _get_app_dir(self) -> Path:
        """
        Retorna o diretório base da aplicação.
        Suporta tanto a execução como script .py quanto como executável .exe (PyInstaller).
        """
        if getattr(sys, "frozen", False):
            # Caminho do executável .exe
            return Path(sys.executable).parent
        # Caminho do script principal (considerando que config_manager.py está em core/)
        return Path(__file__).resolve().parent.parent

    def _load_config(self) -> dict:
        """Carrega os dados do config.json."""
        # 1. Tenta primeiro o arquivo externo (ao lado do .exe ou script)
        config_path = self.app_dir / "config.json"

        # 2. Se não existir e estiver "congelado", tenta o arquivo embutido (_MEIPASS)
        if not config_path.exists() and getattr(sys, "frozen", False):
            bundled_path = Path(sys._MEIPASS) / "config.json"
            if bundled_path.exists():
                config_path = bundled_path

        if not config_path.exists():
            logger.warning("Arquivo 'config.json' não encontrado. Usando configurações padrão.")
            return {}

        try:
            with open(config_path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception as exc:
            logger.error("Erro ao ler 'config.json': %s", exc)
            return {}

    # ------------------------------------------------------------------
    # Fundos
    # ------------------------------------------------------------------

    def get_fundos(self) -> list[str]:
        """Retorna a lista ordenada de fundos disponíveis."""
        return sorted(self.config_data.get("arquivo_gerencial", {}).keys())

    def get_path_gerencial(self, fundo: str) -> str:
        """
        Retorna o caminho do arquivo gerencial de um fundo.
        """
        chave = fundo.upper()
        mapping = self.config_data.get("arquivo_gerencial", {})
        if chave not in mapping:
            logger.error("Fundo não configurado: %s", fundo)
            raise KeyError(f"Fundo '{fundo}' não encontrado no mapeamento.")

        paths = self.config_data.get("paths", {})
        root_dir = Path(paths.get("root_dir", "")).expanduser()
        relatorio_dir = root_dir / paths.get("relatorio_diario", "")
        arquivo = mapping[chave]
        return str(relatorio_dir / arquivo)

    def get_path_estoque(self, fundo: str) -> Path:
        """
        Retorna o diretório de estoque de um fundo.
        """
        chave = fundo.upper()
        laminas = self.config_data.get("laminas", {})
        if chave not in laminas:
            logger.error("Fundo não mapeado em LAMINAS: %s", fundo)
            raise KeyError(f"Fundo '{fundo}' não encontrado em LAMINAS.")

        paths = self.config_data.get("paths", {})
        root_dir = Path(paths.get("root_dir", "")).expanduser()
        estoque_dir = root_dir / paths.get("estoque", "")
        return estoque_dir / laminas[chave]

    # ------------------------------------------------------------------
    # Destinatários
    # ------------------------------------------------------------------

    def get_destinatarios(self) -> list[str]:
        """Retorna a lista de endereços de e-mail dos destinatários."""
        return list(self.config_data.get("destinatarios", []))

    def get_destinatarios_str(self) -> str:
        """
        Retorna os destinatários como string separada por ponto-e-vírgula.
        """
        return ";".join(self.get_destinatarios())

    # ------------------------------------------------------------------
    # Paths gerais
    # ------------------------------------------------------------------

    def get_path_consolidado(self) -> Path:
        """
        Retorna o path do arquivo Excel consolidado na mesma pasta do executável.
        """
        return self.app_dir / "global_cd.xlsx"

    def get_path_feriados(self) -> Path:
        """Retorna o path do arquivo de feriados/CDI."""
        paths = self.config_data.get("paths", {})
        root_dir = Path(paths.get("root_dir", "")).expanduser()
        return root_dir / paths.get("feriados", "")
