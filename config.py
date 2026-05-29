"""
config.py — Bridge para o novo ConfigManager.

Mantido para compatibilidade com partes do código que ainda importam este arquivo diretamente.
"""

from core.config_manager import ConfigManager

# Instância única para uso global
_manager = ConfigManager()

# Exporta as configurações para manter compatibilidade
PATHS = {
    "feriados": _manager.get_path_feriados()
}

ARQUIVO_GERENCIAL = _manager.config_data.get("arquivo_gerencial", {})
LAMINAS = _manager.config_data.get("laminas", {})
DESTINATARIOS = _manager.get_destinatarios()

# Funções utilitárias mantidas para compatibilidade
def recuperar_path_gerencial(fundo: str) -> str:
    return _manager.get_path_gerencial(fundo)

def recuperar_path_estoque(fundo: str) -> str:
    return str(_manager.get_path_estoque(fundo))
