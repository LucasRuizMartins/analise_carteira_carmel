import os
import sys
sys.path.append(os.getcwd())
from core.config_manager import ConfigManager

def test_config():
    cm = ConfigManager()
    print(f"App Dir: {cm.app_dir}")
    print(f"Config loaded: {bool(cm.config_data)}")
    
    try:
        fundo = cm.get_fundos()[0]
        print(f"Fundo 0: {fundo}")
        print(f"Path Gerencial for {fundo}: {cm.get_path_gerencial(fundo)}")
    except Exception as e:
        print(f"Error getting fundo: {e}")

    print(f"Path Consolidado: {cm.get_path_consolidado()}")
    print(f"Destinatários: {cm.get_destinatarios()}")

if __name__ == "__main__":
    test_config()
