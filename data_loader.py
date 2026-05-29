"""
DataLoader - Módulo de carregamento e validação de dados financeiros
Responsável por centralizar e padronizar o carregamento de dados de diferentes fontes
"""

import pandas as pd
import numpy as np
from pathlib import Path
from typing import Dict, List, Optional, Union
from dataclasses import dataclass
from datetime import datetime
import logging

# Configuração de logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)


@dataclass
class DataSourceConfig:
    """Configuração para fonte de dados"""
    path: Path
    sheet_name: Optional[str] = None
    separator: str = ";"
    encoding: str = "latin1"
    header_row: int = 0
    date_columns: List[str] = None
    required_columns: List[str] = None


class DataValidationError(Exception):
    """Exceção customizada para erros de validação de dados"""
    pass


class DataLoader:
    """
    Classe responsável por carregar e validar dados de diferentes fontes.
    
    Funcionalidades:
    - Carregamento de CSV e Excel
    - Validação de estrutura de dados
    - Conversão de tipos
    - Tratamento de erros padronizado
    """
    
    def __init__(self, config_path: Optional[Path] = None):
        """
        Inicializa o DataLoader
        
        Args:
            config_path: Caminho para arquivo de configuração (opcional)
        """
        self.config_path = config_path
        self._cache: Dict[str, pd.DataFrame] = {}
        
    def load_csv(
        self,
        path: Union[str, Path],
        separator: str = ";",
        encoding: str = "latin1",
        use_cache: bool = True,
        **kwargs
    ) -> pd.DataFrame:
        """
        Carrega arquivo CSV com tratamento de erros robusto
        
        Args:
            path: Caminho do arquivo CSV
            separator: Separador de colunas
            encoding: Codificação do arquivo
            use_cache: Se deve usar cache de dados já carregados
            **kwargs: Argumentos adicionais para pd.read_csv
            
        Returns:
            DataFrame com os dados carregados
            
        Raises:
            FileNotFoundError: Se o arquivo não existir
            DataValidationError: Se houver erro na leitura
        """
        path = Path(path)
        cache_key = str(path.absolute())
        numeric_cols = ['VALOR_PRESENTE', 'VALOR_AQUISICAO', 'VALOR_NOMINAL','VALOR_PDD', 'TAXA_CESSAO', 'TX_RECEBIVEL','VALOR_PAGO']
        date_cols = ['DATA_VENCIMENTO_ORIGINAL']
        # Verifica cache
        if use_cache and cache_key in self._cache:
            logger.info(f"Dados carregados do cache: {path.name}")
            return self._cache[cache_key].copy()
        
        # Valida existência do arquivo
        if not path.exists():
            raise FileNotFoundError(f"Arquivo não encontrado: {path}")
        
        try:
            logger.info(f"Carregando CSV: {path.name}")
            df = pd.read_csv(
                path,
                sep=separator,
                encoding=encoding,
                low_memory=False,
                **kwargs
            )
            
            # Armazena em cache
            if use_cache:
                self._cache[cache_key] = df.copy()
            
            logger.info(f"CSV carregado com sucesso: {len(df)} registros")
            df = self.convert_numeric_columns(numeric_columns=numeric_cols,df=df) 
            df = self.convert_date_columns(date_columns=date_cols,df=df,date_format='%d/%m/%Y') 
            return df
            
        except pd.errors.EmptyDataError:
            raise DataValidationError(f"Arquivo vazio: {path}")
        except Exception as e:
            logger.error(f"Erro ao carregar CSV {path}: {e}")
            raise DataValidationError(f"Erro ao processar CSV: {e}")
    
    
    
    
    def load_excel(
        self,
        path: Union[str, Path],
        sheet_name: Union[str, int] = 0,
        header_row: int = 0,
        use_cache: bool = True,
        **kwargs
    ) -> pd.DataFrame:
        """
        Carrega arquivo Excel com tratamento de erros
        
        Args:
            path: Caminho do arquivo Excel
            sheet_name: Nome ou índice da planilha
            header_row: Linha do cabeçalho
            use_cache: Se deve usar cache
            **kwargs: Argumentos adicionais para pd.read_excel
            
        Returns:
            DataFrame com os dados carregados
        """
        path = Path(path)
        cache_key = f"{path.absolute()}_{sheet_name}"
        
        if use_cache and cache_key in self._cache:
            logger.info(f"Dados carregados do cache: {path.name}[{sheet_name}]")
            return self._cache[cache_key].copy()
        
        if not path.exists():
            raise FileNotFoundError(f"Arquivo não encontrado: {path}")
        
        try:
            logger.info(f"Carregando Excel: {path.name} - Sheet: {sheet_name}")
            df = pd.read_excel(
                path,
                sheet_name=sheet_name,
                header=header_row,
                **kwargs
            )
            
            if use_cache:
                self._cache[cache_key] = df.copy()
            
            logger.info(f"Excel carregado com sucesso: {len(df)} registros")
            return df
            
        except Exception as e:
            logger.error(f"Erro ao carregar Excel {path}[{sheet_name}]: {e}")
            raise DataValidationError(f"Erro ao processar Excel: {e}")
    
    def validate_columns(
        self,
        df: pd.DataFrame,
        required_columns: List[str],
        raise_error: bool = True
    ) -> bool:
        """
        Valida se DataFrame possui colunas obrigatórias
        
        Args:
            df: DataFrame a ser validado
            required_columns: Lista de colunas obrigatórias
            raise_error: Se deve lançar exceção em caso de erro
            
        Returns:
            True se todas as colunas existem
            
        Raises:
            DataValidationError: Se colunas obrigatórias estiverem faltando
        """
        missing_columns = set(required_columns) - set(df.columns)
        
        if missing_columns:
            error_msg = f"Colunas faltando: {missing_columns}"
            logger.error(error_msg)
            if raise_error:
                raise DataValidationError(error_msg)
            return False
        
        return True
    
    def convert_date_columns(
        self,
        df: pd.DataFrame,
        date_columns: List[str],
        date_format: Optional[str] = None,
        from_excel: bool = False
    ) -> pd.DataFrame:
        """
        Converte colunas para tipo datetime
        
        Args:
            df: DataFrame com as colunas
            date_columns: Lista de colunas de data
            date_format: Formato das datas (ex: '%d/%m/%Y')
            from_excel: Se as datas vêm do Excel (formato serial)
            
        Returns:
            DataFrame com colunas convertidas
        """
        df = df.copy()
        
        for col in date_columns:
            if col not in df.columns:
                logger.warning(f"Coluna de data não encontrada: {col}")
                continue
            
            try:
                if from_excel:
                    # Converte número serial do Excel para datetime
                    df[col] = pd.to_numeric(df[col], errors='coerce')
                    df[col] = pd.to_datetime(df[col], unit='D', origin='1899-12-30')
                else:
                    # Converte string para datetime
                    df[col] = pd.to_datetime(
                        df[col],
                        format=date_format,
                        errors='coerce'
                    )
                
                # Remove registros com datas inválidas
                invalid_dates = df[col].isna().sum()
                if invalid_dates > 0:
                    logger.warning(f"Coluna {col}: {invalid_dates} datas inválidas encontradas")
                    
            except Exception as e:
                logger.error(f"Erro ao converter coluna {col}: {e}")
                raise DataValidationError(f"Erro na conversão de data: {col}")
        
        return df
    
    def convert_numeric_columns(
        self,
        df: pd.DataFrame,
        numeric_columns: List[str],
        decimal_separator: str = ',',
        thousand_separator: str = '.'
    ) -> pd.DataFrame:
        """
        Converte colunas de texto para numérico (formato brasileiro)
        
        Args:
            df: DataFrame com as colunas
            numeric_columns: Lista de colunas numéricas
            decimal_separator: Separador decimal
            thousand_separator: Separador de milhares
            
        Returns:
            DataFrame com colunas convertidas
        """
        df = df.copy()
        
        for col in numeric_columns:
            if col not in df.columns:
                logger.warning(f"Coluna numérica não encontrada: {col}")
                continue
            
            try:
                if df[col].dtype == 'object':
                    # Remove caracteres não numéricos exceto separadores
                    df[col] = (
                        df[col]
                        .astype(str)
                        .str.replace(r'[^\d,.-]', '', regex=True)
                        .str.replace(thousand_separator, '', regex=False)
                        .str.replace(decimal_separator, '.', regex=False)
                    )
                
                # Converte para float
                df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0.0)
                df[col] = df[col].astype('float64')
                
            except Exception as e:
                logger.error(f"Erro ao converter coluna {col}: {e}")
                raise DataValidationError(f"Erro na conversão numérica: {col}")
        
        return df
    
    def promote_header(
        self,
        df: pd.DataFrame,
        header_row: int = 0,
        drop_empty: bool = True
    ) -> pd.DataFrame:
        """
        Promove linha do DataFrame para cabeçalho
        
        Args:
            df: DataFrame original
            header_row: Índice da linha que será cabeçalho
            drop_empty: Se deve remover colunas/linhas vazias
            
        Returns:
            DataFrame com novo cabeçalho
        """
        df = df.copy()
        
        # Promove linha para cabeçalho
        new_header = df.iloc[header_row].tolist()
        df.columns = new_header
        
        # Remove linha do cabeçalho
        df = df.iloc[header_row + 1:].reset_index(drop=True)
        
        # Remove vazios se solicitado
        if drop_empty:
            df = df.dropna(axis=1, how='all').dropna(axis=0, how='all')
        
        return df
    
    def clean_dataframe(
        self,
        df: pd.DataFrame,
        drop_duplicates: bool = False,
        subset_columns: Optional[List[str]] = None
    ) -> pd.DataFrame:
        """
        Limpa DataFrame removendo registros problemáticos
        
        Args:
            df: DataFrame a ser limpo
            drop_duplicates: Se deve remover duplicatas
            subset_columns: Colunas para considerar na remoção de duplicatas
            
        Returns:
            DataFrame limpo
        """
        df = df.copy()
        initial_count = len(df)
        
        # Remove duplicatas se solicitado
        if drop_duplicates:
            df = df.drop_duplicates(subset=subset_columns, keep='first')
            removed = initial_count - len(df)
            if removed > 0:
                logger.info(f"Removidas {removed} linhas duplicadas")
        
        return df
    
    def clear_cache(self, path: Optional[Union[str, Path]] = None):
        """
        Limpa o cache de dados
        
        Args:
            path: Se fornecido, limpa apenas cache deste arquivo
        """
        if path:
            cache_key = str(Path(path).absolute())
            if cache_key in self._cache:
                del self._cache[cache_key]
                logger.info(f"Cache limpo para: {path}")
        else:
            self._cache.clear()
            logger.info("Cache completo limpo")


class GerencialDataLoader(DataLoader):
    """
    DataLoader especializado para arquivos gerenciais
    Estende DataLoader com métodos específicos do domínio
    """
    
    # Constantes de colunas esperadas
    COLUNAS_CD = [
        'Data-Base', 'GV Cash RF DI LP', 'NTN-B', 'BRIT FIDC NP'
    ]
    
    COLUNAS_MEC = ['DATA']
    
    COLUNAS_SIMULACAO = [
        'DATA_REFERENCIA', 'NOME_CEDENTE', 'SITUACAO_RECEBIVEL',
        'TIPO_RECEBIVEL', 'DATA_VENCIMENTO_ORIGINAL',
        'VALOR_PRESENTE', 'VALOR_AQUISICAO', 'VALOR_NOMINAL',
        'TAXA_CESSAO', 'TX_RECEBIVEL'
    ]
    
    def load_cd_data(self, path: Union[str, Path]) -> pd.DataFrame:
        """
        Carrega dados da planilha CD com validações específicas
        
        Args:
            path: Caminho do arquivo Excel
            
        Returns:
            DataFrame com dados do CD processados
        """
        logger.info("Carregando dados CD...")
        
        df = self.load_excel(path, sheet_name='CD')
        df = self.promote_header(df)
        
        # Valida colunas obrigatórias
        self.validate_columns(df, self.COLUNAS_CD)
        
        # Remove registros sem data
        df = df.dropna(subset=['Data-Base'])
        
        # Converte datas
        df = self.convert_date_columns(df, ['Data-Base'], from_excel=True)
        
        # Converte valores numéricos
        numeric_cols = ['GV Cash RF DI LP', 'NTN-B', 'BRIT FIDC NP',]
        df = self.convert_numeric_columns(df, numeric_cols)
        
        logger.info(f"Dados CD carregados: {len(df)} registros")
        return df
    
    def load_mec_data(self, path: Union[str, Path]) -> pd.DataFrame:
        """
        Carrega dados da planilha MEC
        
        Args:
            path: Caminho do arquivo Excel
            
        Returns:
            DataFrame com dados do MEC processados
        """
        logger.info("Carregando dados MEC...")
        
        df = self.load_excel(path, sheet_name='MEC')
        df = self.promote_header(df)
        
        # Valida e converte datas
        self.validate_columns(df, self.COLUNAS_MEC)
        df = df.dropna(subset=['DATA'])
        df = self.convert_date_columns(df, ['DATA'], from_excel=True)
        
        logger.info(f"Dados MEC carregados: {len(df)} registros")
        return df
    
    def load_cdi_feriados(self, path: Union[str, Path]) -> Dict[str, pd.DataFrame]:
        """
        Carrega dados de CDI e feriados
        
        Args:
            path: Caminho do arquivo Excel
            
        Returns:
            Dicionário com DataFrames 'cdi' e 'feriados'
        """
        logger.info("Carregando dados CDI e Feriados...")
        
        # Carrega feriados
        df_feriados = self.load_excel(path, sheet_name='FERIADOS')
        df_feriados = self.convert_date_columns(df_feriados, ['Data'], from_excel=True)
        
        # Carrega CDI
        df_cdi = self.load_excel(path, sheet_name='CDI')
        df_cdi = self.convert_date_columns(df_cdi, ['Data'], from_excel=True)
        
        # Carrega dias úteis
        df_dias_uteis = self.load_excel(path, sheet_name='DATAS_DIAS_UTEIS')
        
        return {
            'feriados': df_feriados,
            'cdi': df_cdi,
            'dias_uteis': df_dias_uteis
        }
    
    def load_simulacao_data(self, path: Union[str, Path]) -> pd.DataFrame:
        """
        Carrega dados de simulação de recebiveis
        
        Args:
            path: Caminho do arquivo CSV
            
        Returns:
            DataFrame com dados processados
        """
        logger.info("Carregando dados de simulação...")
        
        df = self.load_csv(path)
        
        # Valida colunas obrigatórias
        self.validate_columns(df, self.COLUNAS_SIMULACAO)
        
        # Converte datas
        date_cols = ['DATA_REFERENCIA', 'DATA_VENCIMENTO_ORIGINAL']
        df = self.convert_date_columns(df, date_cols, date_format='%d/%m/%Y')
        
        # Converte valores numéricos
        numeric_cols = [
            'VALOR_PRESENTE', 'VALOR_AQUISICAO', 'VALOR_NOMINAL',
            'VALOR_PDD', 'TAXA_CESSAO', 'TX_RECEBIVEL', 'VALOR_PAGO'
        ]
        df = self.convert_numeric_columns(df, numeric_cols)
        
        logger.info(f"Dados de simulação carregados: {len(df)} registros")
        return df
    
    
    def converter_tipos_otimizado(self,dataframe)  -> pd.DataFrame:
            COLUNAS_FLOAT = [
                'VALOR_PRESENTE', 'VALOR_AQUISICAO', 'VALOR_NOMINAL', 
                'VALOR_PDD', 'TAXA_CESSAO', 'TX_RECEBIVEL','VALOR_PAGO'
            ]
            
            for col in COLUNAS_FLOAT:
                if col not in dataframe.columns:
                    continue
                    
                if dataframe[col].dtype == 'object':
                    dataframe[col] = (
                        dataframe[col]
                        .astype(str)
                        .str.replace(r'[^\d,.-]', '', regex=True)
                        .str.replace('.', '', regex=False)
                        .str.replace(',', '.', regex=False)
                        .pipe(pd.to_numeric, errors='coerce')
                        .fillna(0.0)
                        .astype('float64')
                    )
        
            return dataframe

# # Exemplo de uso
# if __name__ == "__main__":
#     # DataLoader genérico
#     loader = DataLoader()
    
#     # DataLoader especializado
#     gerencial_loader = GerencialDataLoader()
    
#     try:
#         # Carregar dados CD
#         # df_cd = gerencial_loader.load_cd_data("caminho/arquivo.xlsx")
        
#         # Carregar dados de simulação
#         # df_sim = gerencial_loader.load_simulacao_data("caminho/dados.csv")
        
#         print("DataLoader pronto para uso!")
        
#     except DataValidationError as e:
#         print(f"Erro de validação: {e}")
#     except FileNotFoundError as e:
#         print(f"Arquivo não encontrado: {e}")



    