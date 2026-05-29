import pandas as pd
import os

path = r"c:\Users\Lucas Martins\Carmel Capital\TECNOLOGIA - Geral\DESENVOLVIMENTO\PYTHON\PROJETOS_EM_DESENVOLVIMENTO\UNIFICACAO_GERENCIAL\global_cd.xlsx"
if os.path.exists(path):
    df = pd.read_excel(path)
    print("Columns:", df.columns.tolist())
    print("\nFirst 5 rows:\n", df.head())
else:
    print("File not found")
