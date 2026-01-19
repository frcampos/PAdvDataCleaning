"""
Sistema de Limpeza e Validação de Dados Educacionais
======================================================
Toolkit profissional para garantir qualidade de dados do 1º ciclo ao ensino secundário.

Características:
- Validação configurável por coluna via config.ini
- Substituições e normalizações personalizáveis
- Imputação científica com métodos estatísticos
- Detecção e tratamento de outliers (método IQR)
- Validação de dependências lógicas bidirecionais (NOVO v3.0)
- Plugins especializados (DGAEP, Data/Idade, Unicidade)
- Relatório automático de qualidade (DOCX)
- Logs detalhados para auditoria

Autor: Sistema de Qualidade de Dados
Versão: 3.0 (com Validador de Dependências Integrado)
"""

import pandas as pd
import numpy as np
import configparser
import logging
import os
import json
import re
from datetime import datetime
from scipy import stats
from typing import Dict, List, Any, Optional, Tuple
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
import io
import warnings

# Suprimir warnings desnecessários
warnings.filterwarnings('ignore', category=UserWarning)
warnings.filterwarnings('ignore', category=FutureWarning)


# ==========================================
# 1. CONFIGURAÇÃO E LOGGING
# ==========================================

class ConfigManager:
    """Gestor de configuração centralizado"""

    def __init__(self, config_path: str = 'config.ini'):
        self.config = configparser.ConfigParser()
        self.config.read(config_path, encoding='utf-8')
        self.schema_rules = {}
        self.substitution_rules = {}
        self.imputation_rules = {}
        self.dependency_rules = []  # NOVO: regras de dependências lógicas
        self.column_mapping = {}  # Mapeia COLUNA_X -> índice real

        self._load_schema()
        self._load_substitutions()
        self._load_imputation()
        self._load_dependencies()  # NOVO

    def _load_schema(self):
        """Carrega regras de esquema do config.ini"""
        if 'SCHEMA' in self.config:
            for key, value in self.config['SCHEMA'].items():
                try:
                    schema = json.loads(value)
                    self.schema_rules[key.lower()] = schema
                except json.JSONDecodeError as e:
                    logger.error(f"Erro ao parsear schema para '{key}': {e}")

    def _load_substitutions(self):
        """Carrega regras de substituição do config.ini"""
        if 'SUBSTITUTIONS' in self.config:
            for key, value in self.config['SUBSTITUTIONS'].items():
                try:
                    # Remove espaços e quebras de linha para facilitar parsing
                    clean_value = re.sub(r'\s+', ' ', value)
                    substitutions = json.loads(clean_value)
                    self.substitution_rules[key.lower()] = substitutions
                except json.JSONDecodeError as e:
                    logger.error(f"Erro ao parsear substituições para '{key}': {e}")

    def _load_imputation(self):
        """Carrega regras de imputação personalizadas"""
        if 'IMPUTATION' in self.config:
            for key, value in self.config['IMPUTATION'].items():
                self.imputation_rules[key.lower()] = value.strip()

    def _load_dependencies(self):
        """Carrega regras de dependências lógicas"""
        if 'DEPENDENCY_VALIDATION' not in self.config:
            return

        for key in self.config['DEPENDENCY_VALIDATION']:
            if key.lower().startswith('rule_'):
                try:
                    rule_config = json.loads(self.config['DEPENDENCY_VALIDATION'][key])

                    if not all(k in rule_config for k in ['primary_column', 'dependent_columns']):
                        logger.error(f"Regra {key} mal formada: falta primary_column ou dependent_columns")
                        continue

                    rule = {
                        'name': key,
                        'primary_column': rule_config['primary_column'] - 1,
                        'dependent_columns': [col - 1 for col in rule_config['dependent_columns']],
                        'description': rule_config.get('description', f'Regra {key}')
                    }

                    self.dependency_rules.append(rule)

                except json.JSONDecodeError as e:
                    logger.error(f"Erro ao parsear regra de dependência {key}: {e}")
                except Exception as e:
                    logger.error(f"Erro ao processar regra de dependência {key}: {e}")

    def get_schema_for_column(self, col_index: int = None, col_name: str = None) -> Optional[Dict]:
        """Retorna schema para uma coluna (por índice ou nome)"""
        if col_index is not None:
            key = f"coluna_{col_index}"
            if key in self.schema_rules:
                return self.schema_rules[key]

        if col_name is not None:
            col_name_normalized = col_name.lower().strip()
            if col_name_normalized in self.schema_rules:
                return self.schema_rules[col_name_normalized]

        return None

    def get_substitutions_for_column(self, col_index: int = None, col_name: str = None) -> Optional[Dict]:
        """Retorna substituições para uma coluna"""
        if col_index is not None:
            key = f"coluna_{col_index}"
            if key in self.substitution_rules:
                return self.substitution_rules[key]

        if col_name is not None:
            col_name_normalized = col_name.lower().strip()
            if col_name_normalized in self.substitution_rules:
                return self.substitution_rules[col_name_normalized]

        return None

    def get_imputation_for_column(self, col_index: int = None, col_name: str = None) -> Optional[str]:
        """Retorna método de imputação para uma coluna"""
        if col_index is not None:
            key = f"coluna_{col_index}"
            if key in self.imputation_rules:
                return self.imputation_rules[key]

        if col_name is not None:
            col_name_normalized = col_name.lower().strip()
            if col_name_normalized in self.imputation_rules:
                return self.imputation_rules[col_name_normalized]

        return None


# Setup de Pastas e Logging
def setup_logging(output_dir: str):
    """Configura sistema de logging com captura para relatório"""
    os.makedirs(output_dir, exist_ok=True)

    log_capture_string = io.StringIO()
    ch = logging.StreamHandler(log_capture_string)
    ch.setLevel(logging.INFO)

    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(levelname)s - %(message)s',
        handlers=[
            logging.FileHandler(
                os.path.join(output_dir, 'process_log.txt'),
                encoding='utf-8',
                mode='w'
            ),
            logging.StreamHandler(),  # Console
            ch  # Capture for Report
        ]
    )

    return logging.getLogger(__name__), log_capture_string


# ==========================================
# 2. CARREGAMENTO E NORMALIZAÇÃO
# ==========================================

def load_data(filepath: str, encoding: str = 'utf-8', delimiter: str = ',') -> pd.DataFrame:
    """
    Carrega dados de CSV ou Excel com tratamento robusto de erros.

    Args:
        filepath: Caminho para o ficheiro
        encoding: Codificação do ficheiro
        delimiter: Delimitador para CSV

    Returns:
        DataFrame com os dados carregados
    """
    ext = os.path.splitext(filepath)[1].lower()

    try:
        if ext == '.csv':
            # Tenta diferentes encodings
            encodings_to_try = [encoding, 'utf-8', 'utf-16', 'latin-1', 'cp1252']

            for enc in encodings_to_try:
                try:
                    df = pd.read_csv(filepath, encoding=enc, delimiter=delimiter, na_values=[
                        '', 'NA', 'N/A', 'null', 'NULL', 'None', 'nan', 'NaN', '#N/A', '#NULL!'
                    ])
                    logger.info(
                        f"Dados carregados com encoding '{enc}': {df.shape[0]} registos, {df.shape[1]} colunas.")
                    return df
                except (UnicodeDecodeError, pd.errors.ParserError):
                    continue

            raise ValueError(f"Não foi possível carregar o ficheiro com os encodings testados.")

        elif ext in ['.xlsx', '.xls']:
            df = pd.read_excel(filepath, na_values=[
                '', 'NA', 'N/A', 'null', 'NULL', 'None', 'nan', 'NaN', '#N/A', '#NULL!'
            ])
            logger.info(f"Dados carregados: {df.shape[0]} registos, {df.shape[1]} colunas.")
            return df

        else:
            raise ValueError(f"Formato de ficheiro não suportado: {ext}")

    except Exception as e:
        logger.error(f"Erro crítico ao carregar ficheiro: {e}")
        raise


def normalize_columns(df: pd.DataFrame) -> Tuple[pd.DataFrame, Dict[str, str]]:
    """
    Normaliza nomes das colunas e cria mapeamento.

    Returns:
        Tuple com DataFrame normalizado e dicionário de mapeamento (original -> normalizado)
    """
    old_cols = df.columns.tolist()

    # Remove acentos de forma mais robusta
    def remove_accents(text):
        import unicodedata
        nfkd = unicodedata.normalize('NFKD', str(text))
        return ''.join([c for c in nfkd if not unicodedata.combining(c)])

    new_cols = []
    for col in df.columns:
        normalized = (
            remove_accents(str(col))
            .strip()
            .lower()
            .replace(' ', '_')
            .replace('-', '_')
        )
        # Remove caracteres especiais exceto underscore
        normalized = re.sub(r'[^\w]', '', normalized)
        new_cols.append(normalized)

    df.columns = new_cols

    # Cria mapeamento
    column_mapping = {old: new for old, new in zip(old_cols, new_cols)}

    logger.info(f"Normalização de colunas efetuada: {', '.join(new_cols)}")

    return df, column_mapping


# ==========================================
# 3. SUBSTITUIÇÕES CONFIGURÁVEIS
# ==========================================

def apply_substitutions(df: pd.DataFrame, config_manager: ConfigManager) -> Tuple[pd.DataFrame, Dict]:
    """
    Aplica substituições configuradas no config.ini para cada coluna.

    Returns:
        Tuple com DataFrame transformado e log de substituições
    """
    logger.info("=" * 60)
    logger.info("APLICANDO SUBSTITUIÇÕES CONFIGURADAS")
    logger.info("=" * 60)

    substitution_log = {}
    df_result = df.copy()

    for col_idx, col_name in enumerate(df.columns, start=1):
        # Busca substituições por índice e nome
        substitutions = config_manager.get_substitutions_for_column(col_idx, col_name)

        if not substitutions:
            continue

        logger.info(f"\n📋 Coluna {col_idx} ('{col_name}'): Aplicando {len(substitutions)} substituições")

        col_log = {
            'column': col_name,
            'index': col_idx,
            'replacements': []
        }

        # Aplica cada substituição
        for old_val, new_val in substitutions.items():
            # Trata valores vazios e NaN
            if old_val in ['', 'nan', 'NaN', 'null', 'NULL', 'None']:
                mask = df_result[col_name].isna() | (df_result[col_name].astype(str).str.strip() == '')
                count = mask.sum()
            else:
                # Substituição case-sensitive
                mask = df_result[col_name].astype(str) == str(old_val)
                count = mask.sum()

            if count > 0:
                # Capturar IDs dos registos afetados
                affected_indices = df_result[mask].index.tolist()
                affected_ids = []

                # Tentar obter ID da primeira coluna ou índice
                if 'id' in df_result.columns:
                    affected_ids = df_result.loc[mask, 'id'].tolist()
                elif len(df_result.columns) > 0 and 'id' in str(df_result.columns[0]).lower():
                    affected_ids = df_result.loc[mask, df_result.columns[0]].tolist()
                else:
                    affected_ids = affected_indices

                df_result.loc[mask, col_name] = new_val
                # Filtrar NaN e converter IDs
                clean_ids = []
                for x in affected_ids[:100]:
                    if pd.notna(x):  # Filtrar NaN
                        if isinstance(x, (int, np.integer)):
                            clean_ids.append(int(x))
                        elif isinstance(x, (float, np.floating)):
                            clean_ids.append(int(x))
                        else:
                            clean_ids.append(str(x))

                col_log['replacements'].append({
                    'from': old_val if old_val != '' else '<vazio>',
                    'to': new_val,
                    'count': int(count),
                    'affected_ids': clean_ids
                })

                # Log com IDs (mostrar até 10)
                ids_preview = affected_ids[:10]
                ids_str = ', '.join([str(x) for x in ids_preview])
                if len(affected_ids) > 10:
                    ids_str += f" ... (+{len(affected_ids) - 10} mais)"

                logger.info(
                    f"  ✓ '{old_val if old_val != '' else '<vazio>'}' → '{new_val}': {count} registos [IDs: {ids_str}]")

        if col_log['replacements']:
            substitution_log[col_name] = col_log

    logger.info(f"\n✅ Substituições concluídas em {len(substitution_log)} colunas")

    return df_result, substitution_log


# ==========================================
# 4. IMPUTAÇÃO CIENTÍFICA AVANÇADA
# ==========================================

def scientific_imputation(df: pd.DataFrame, config_manager: ConfigManager) -> Tuple[pd.DataFrame, Dict]:
    """
    Realiza imputação de valores em falta usando métodos científicos.
    Prioriza configurações do config.ini, depois usa lógica automática.

    Returns:
        Tuple com DataFrame imputado e log de imputações
    """
    logger.info("=" * 60)
    logger.info("IMPUTAÇÃO CIENTÍFICA DE VALORES EM FALTA")
    logger.info("=" * 60)

    imputation_log = {}
    df_result = df.copy()

    for col_idx, col in enumerate(df.columns, start=1):
        missing_count = df_result[col].isnull().sum()

        if missing_count == 0:
            continue

        logger.info(
            f"\n📊 Coluna {col_idx} ('{col}'): {missing_count} valores em falta ({missing_count / len(df) * 100:.1f}%)")

        # Capturar IDs dos registos com valores em falta
        missing_mask = df_result[col].isnull()
        missing_indices = df_result[missing_mask].index.tolist()
        missing_ids = []

        # Tentar obter ID da primeira coluna
        if 'id' in df_result.columns:
            missing_ids = df_result.loc[missing_mask, 'id'].tolist()
        elif len(df_result.columns) > 0 and 'id' in str(df_result.columns[0]).lower():
            missing_ids = df_result.loc[missing_mask, df_result.columns[0]].tolist()
        else:
            missing_ids = missing_indices

        # Mostrar IDs (até 10)
        ids_preview = missing_ids[:10]
        ids_str = ', '.join([str(x) for x in ids_preview])
        if len(missing_ids) > 10:
            ids_str += f" ... (+{len(missing_ids) - 10} mais)"
        logger.info(f"  🔍 Registos afetados [IDs: {ids_str}]")

        # Verifica método personalizado no config
        custom_method = config_manager.get_imputation_for_column(col_idx, col)

        try:
            if custom_method:
                fill_value = apply_custom_imputation(df_result[col], custom_method)
                method_used = f"{custom_method} (configurado)"
            else:
                # Lógica automática científica
                fill_value, method_used = auto_imputation_logic(df_result[col], config_manager)

            # Aplica imputação
            df_result[col] = df_result[col].fillna(fill_value)

            # Filtrar NaN dos IDs
            clean_missing_ids = []
            for x in missing_ids[:100]:
                if pd.notna(x):
                    if isinstance(x, (int, np.integer)):
                        clean_missing_ids.append(int(x))
                    elif isinstance(x, (float, np.floating)):
                        clean_missing_ids.append(int(x))
                    else:
                        clean_missing_ids.append(str(x))

            imputation_log[col] = {
                'missing_count': int(missing_count),
                'method': method_used,
                'fill_value': str(fill_value)[:100],  # Limitar tamanho
                'affected_ids': clean_missing_ids
            }

            logger.info(f"  ✓ Método: {method_used} | Valor: {str(fill_value)[:50]}")

        except Exception as e:
            logger.error(f"  ✗ ERRO ao imputar '{col}': {e}")
            logger.info(f"  → Usando fallback: moda ou 'Desconhecido'")

            # Fallback seguro
            try:
                mode_val = df_result[col].mode()
                if len(mode_val) > 0:
                    fill_value = mode_val[0]
                else:
                    fill_value = "Desconhecido" if df_result[col].dtype == 'object' else 0

                df_result[col] = df_result[col].fillna(fill_value)

                imputation_log[col] = {
                    'missing_count': int(missing_count),
                    'method': 'fallback (erro na imputação)',
                    'fill_value': str(fill_value)[:100]
                }

                logger.info(f"  ✓ Fallback: {fill_value}")
            except Exception as e2:
                logger.error(f"  ✗ Falha total: {e2}")

    logger.info(f"\n✅ Imputação concluída em {len(imputation_log)} colunas")

    return df_result, imputation_log


def apply_custom_imputation(series: pd.Series, method: str) -> Any:
    """Aplica método de imputação personalizado"""
    method = method.lower().strip()

    # Verificar se a série é numérica
    is_numeric = np.issubdtype(series.dtype, np.number)

    if method == 'mean':
        if not is_numeric:
            logger.warning(f"Tentativa de calcular média em coluna não-numérica. Usando moda.")
            mode_val = series.mode()
            return mode_val[0] if len(mode_val) > 0 else series.iloc[0]
        return series.mean()

    elif method == 'median':
        if not is_numeric:
            logger.warning(f"Tentativa de calcular mediana em coluna não-numérica. Usando moda.")
            mode_val = series.mode()
            return mode_val[0] if len(mode_val) > 0 else series.iloc[0]
        return series.median()

    elif method == 'mode':
        mode_val = series.mode()
        return mode_val[0] if len(mode_val) > 0 else (series.median() if is_numeric else series.iloc[0])

    elif method == 'zero':
        return 0

    elif method == 'forward_fill':
        filled = series.ffill()
        return filled.iloc[-1] if not filled.empty else (0 if is_numeric else "")

    elif method == 'backward_fill':
        filled = series.bfill()
        return filled.iloc[0] if not filled.empty else (0 if is_numeric else "")

    else:
        logger.warning(f"Método '{method}' desconhecido. Usando moda/mediana conforme tipo.")
        if is_numeric:
            return series.median()
        else:
            mode_val = series.mode()
            return mode_val[0] if len(mode_val) > 0 else series.iloc[0]


def auto_imputation_logic(series: pd.Series, config_manager: ConfigManager) -> Tuple[Any, str]:
    """
    Lógica automática de imputação baseada em análise estatística.

    Returns:
        Tuple com (valor_imputacao, metodo_usado)
    """
    dtype = series.dtype
    unique_vals = series.dropna().unique()
    unique_vals_str = [str(x).lower().strip() for x in unique_vals]

    # Verificar se é numérico
    is_numeric = np.issubdtype(dtype, np.number)

    # Lógica 1: Colunas Booleanas/Binárias
    if set(unique_vals_str).issubset({'0', '1', '0.0', '1.0', 'true', 'false'}):
        return 0, "zero (binário - default False)"

    # Lógica 2: Numéricos
    if is_numeric:
        n_unique = series.nunique()
        cat_threshold = int(config_manager.config['RULES']['CATEGORICAL_THRESHOLD'])

        if n_unique <= cat_threshold:
            # Categórico numérico - usar moda
            mode_val = series.mode()
            if len(mode_val) > 0:
                return mode_val[0], f"moda (categórico, {n_unique} valores únicos)"
            else:
                return series.median(), "mediana (fallback)"
        else:
            # Numérico contínuo - verificar distribuição
            skewness = series.skew()

            if abs(skewness) > 1:
                return series.median(), f"mediana (skewness={skewness:.2f})"
            else:
                fill_val = series.mean()
                if pd.api.types.is_integer_dtype(series):
                    fill_val = int(round(fill_val))
                return fill_val, f"média (distribuição normal)"

    # Lógica 3: Texto/Categórico
    else:
        # Calcular moda
        mode_val = series.mode()

        if len(mode_val) > 0:
            # Verificar se a moda é dominante (>50%)
            most_common_count = series.value_counts().iloc[0]
            total_count = len(series.dropna())

            if most_common_count > total_count * 0.5:
                return mode_val[0], f"moda ('{mode_val[0]}' é dominante - {most_common_count / total_count * 100:.1f}%)"
            else:
                # Moda não é muito dominante, mas ainda é a melhor opção
                return mode_val[0], f"moda ('{mode_val[0]}')"
        else:
            # Sem moda clara, usar valor padrão
            return "Desconhecido", "valor padrão (texto sem moda clara)"


# ==========================================
# 5. DETECÇÃO E TRATAMENTO DE OUTLIERS
# ==========================================

def handle_outliers(df: pd.DataFrame, config_manager: ConfigManager) -> Tuple[pd.DataFrame, Dict]:
    """
    Deteta e trata outliers usando método IQR (Interquartile Range).
    Também aplica limites do schema quando configurados.
    Substitui outliers pela mediana (mais robusto).

    Returns:
        Tuple com DataFrame tratado e log de outliers
    """
    logger.info("=" * 60)
    logger.info("DETEÇÃO E TRATAMENTO DE OUTLIERS (IQR + SCHEMA)")
    logger.info("=" * 60)

    multiplier = float(config_manager.config['RULES']['OUTLIER_IQR_MULTIPLIER'])
    outliers_log = {}
    df_result = df.copy()

    numeric_cols = df_result.select_dtypes(include=[np.number]).columns

    for col in numeric_cols:
        # Pula apenas IDs (começa ou termina com 'id')
        if col.startswith('id_') or col.endswith('_id') or col == 'id':
            continue

        # Encontra índice real da coluna (base 1)
        col_idx = df_result.columns.tolist().index(col) + 1

        outliers_detected = False
        total_outliers = 0

        # Método 1: Verificar limites do schema primeiro
        schema = config_manager.get_schema_for_column(col_idx, col)

        if schema and schema.get('type') in ['int', 'float']:
            lower_schema = schema.get('min', None)
            upper_schema = schema.get('max', None)

            if lower_schema is not None or upper_schema is not None:
                outliers_mask = pd.Series([False] * len(df_result), index=df_result.index)

                if lower_schema is not None:
                    outliers_mask |= df_result[col] < lower_schema
                if upper_schema is not None:
                    outliers_mask |= df_result[col] > upper_schema

                num_schema_outliers = outliers_mask.sum()

                if num_schema_outliers > 0:
                    median_val = df_result[col].median()

                    # Capturar IDs dos registos com outliers
                    outlier_indices = df_result[outliers_mask].index.tolist()
                    outlier_ids = []

                    if 'id' in df_result.columns:
                        outlier_ids = df_result.loc[outliers_mask, 'id'].tolist()
                    elif len(df_result.columns) > 0 and 'id' in str(df_result.columns[0]).lower():
                        outlier_ids = df_result.loc[outliers_mask, df_result.columns[0]].tolist()
                    else:
                        outlier_ids = outlier_indices

                    # Se mediana também está fora dos limites, usa o centro do range
                    if lower_schema is not None and upper_schema is not None:
                        if median_val < lower_schema or median_val > upper_schema:
                            median_val = (lower_schema + upper_schema) / 2
                    elif lower_schema is not None and median_val < lower_schema:
                        median_val = lower_schema
                    elif upper_schema is not None and median_val > upper_schema:
                        median_val = upper_schema

                    bounds_text = f"[{lower_schema if lower_schema is not None else '-∞'}, {upper_schema if upper_schema is not None else '+∞'}]"

                    # Filtrar NaN dos IDs
                    clean_outlier_ids = []
                    for x in outlier_ids[:100]:
                        if pd.notna(x):
                            if isinstance(x, (int, np.integer)):
                                clean_outlier_ids.append(int(x))
                            elif isinstance(x, (float, np.floating)):
                                clean_outlier_ids.append(int(x))
                            else:
                                clean_outlier_ids.append(str(x))

                    outliers_log[col] = {
                        'count': int(num_schema_outliers),
                        'percentage': float(num_schema_outliers / len(df_result) * 100),
                        'lower_bound': float(lower_schema) if lower_schema is not None else None,
                        'upper_bound': float(upper_schema) if upper_schema is not None else None,
                        'replacement_value': float(median_val),
                        'method': 'schema_limits',
                        'affected_ids': clean_outlier_ids
                    }

                    # Log com IDs
                    ids_preview = outlier_ids[:10]
                    ids_str = ', '.join([str(x) for x in ids_preview])
                    if len(outlier_ids) > 10:
                        ids_str += f" ... (+{len(outlier_ids) - 10} mais)"

                    logger.info(
                        f"\n📈 '{col}' (coluna {col_idx}): {num_schema_outliers} outliers fora dos limites do schema ({num_schema_outliers / len(df) * 100:.1f}%)")
                    logger.info(f"  Limites schema: {bounds_text} | Substituindo por: {median_val:.2f}")
                    logger.info(f"  🔍 Registos afetados [IDs: {ids_str}]")

                    df_result.loc[outliers_mask, col] = median_val
                    outliers_detected = True
                    total_outliers = num_schema_outliers

        # Método 2: IQR para colunas com alta variabilidade (se não houve correção pelo schema)
        if not outliers_detected and df_result[col].nunique() >= 5:
            Q1 = df_result[col].quantile(0.25)
            Q3 = df_result[col].quantile(0.75)
            IQR = Q3 - Q1

            lower_bound = Q1 - (multiplier * IQR)
            upper_bound = Q3 + (multiplier * IQR)

            outliers_mask = (df_result[col] < lower_bound) | (df_result[col] > upper_bound)
            num_outliers = outliers_mask.sum()

            if num_outliers > 0:
                median_val = df_result[col].median()

                # Capturar IDs dos registos com outliers
                outlier_indices = df_result[outliers_mask].index.tolist()
                outlier_ids = []

                if 'id' in df_result.columns:
                    outlier_ids = df_result.loc[outliers_mask, 'id'].tolist()
                elif len(df_result.columns) > 0 and 'id' in str(df_result.columns[0]).lower():
                    outlier_ids = df_result.loc[outliers_mask, df_result.columns[0]].tolist()
                else:
                    outlier_ids = outlier_indices

                # Filtrar NaN dos IDs
                clean_outlier_ids = []
                for x in outlier_ids[:100]:
                    if pd.notna(x):
                        if isinstance(x, (int, np.integer)):
                            clean_outlier_ids.append(int(x))
                        elif isinstance(x, (float, np.floating)):
                            clean_outlier_ids.append(int(x))
                        else:
                            clean_outlier_ids.append(str(x))

                outliers_log[col] = {
                    'count': int(num_outliers),
                    'percentage': float(num_outliers / len(df_result) * 100),
                    'lower_bound': float(lower_bound),
                    'upper_bound': float(upper_bound),
                    'replacement_value': float(median_val),
                    'method': 'IQR',
                    'affected_ids': clean_outlier_ids
                }

                # Log com IDs
                ids_preview = outlier_ids[:10]
                ids_str = ', '.join([str(x) for x in ids_preview])
                if len(outlier_ids) > 10:
                    ids_str += f" ... (+{len(outlier_ids) - 10} mais)"

                logger.info(
                    f"\n📈 '{col}': {num_outliers} outliers pelo método IQR ({num_outliers / len(df) * 100:.1f}%)")
                logger.info(
                    f"  Limites IQR: [{lower_bound:.2f}, {upper_bound:.2f}] | Substituindo por mediana: {median_val:.2f}")
                logger.info(f"  🔍 Registos afetados [IDs: {ids_str}]")

                df_result.loc[outliers_mask, col] = median_val

    if outliers_log:
        logger.info(f"\n✅ Outliers tratados em {len(outliers_log)} colunas")
    else:
        logger.info("\n✅ Nenhum outlier significativo detetado")

    return df_result, outliers_log


# ==========================================
# 6. VALIDADOR DE DEPENDÊNCIAS LÓGICAS
# ==========================================

def normalize_dependency_value(value) -> int:
    """Normaliza valores S/N/1/0 para formato binário"""
    if pd.isna(value):
        return 0

    value_str = str(value).strip().upper()

    if value_str in ['S', '1', '1.0', 'SIM', 'YES']:
        return 1
    else:
        return 0


def validate_dependency_row(row: pd.Series, row_index: int, rule: Dict) -> List[str]:
    """Valida uma linha específica contra uma regra de dependência"""
    errors = []

    try:
        primary_col_idx = rule['primary_column']
        dependent_col_indices = rule['dependent_columns']

        if primary_col_idx >= len(row):
            logger.error(f"Índice de coluna primária {primary_col_idx + 1} fora do alcance (total: {len(row)})")
            return errors

        for dep_idx in dependent_col_indices:
            if dep_idx >= len(row):
                logger.error(f"Índice de coluna dependente {dep_idx + 1} fora do alcance (total: {len(row)})")
                return errors

        primary_value = normalize_dependency_value(row.iloc[primary_col_idx])
        dependent_values = [normalize_dependency_value(row.iloc[idx]) for idx in dependent_col_indices]

        student_id = row.iloc[0] if len(row) > 0 else "N/A"

        # REGRA 1: Se coluna principal = 1 → pelo menos uma dependente = 1
        if primary_value == 1:
            if sum(dependent_values) == 0:
                error_msg = (
                    f"Linha {row_index + 2} (ID: {student_id}): "
                    f"Coluna {primary_col_idx + 1} está ativa (1), mas NENHUMA das colunas "
                    f"dependentes {[idx + 1 for idx in dependent_col_indices]} está ativa. "
                    f"[{rule['description']}]"
                )
                errors.append(error_msg)
                logger.warning(error_msg)

        # REGRA 2: Se qualquer dependente = 1 → coluna principal = 1
        if sum(dependent_values) > 0 and primary_value == 0:
            active_dependents = [dependent_col_indices[i] + 1 for i, val in enumerate(dependent_values) if val == 1]
            error_msg = (
                f"Linha {row_index + 2} (ID: {student_id}): "
                f"Coluna(s) dependente(s) {active_dependents} está(ão) ativa(s), "
                f"mas a coluna principal {primary_col_idx + 1} está INATIVA (0). "
                f"[{rule['description']}]"
            )
            errors.append(error_msg)
            logger.warning(error_msg)

    except Exception as e:
        logger.error(f"Erro ao validar linha {row_index + 2}: {e}")

    return errors


def validate_dependencies(df: pd.DataFrame, config_manager: ConfigManager) -> Tuple[pd.DataFrame, Dict]:
    """Valida dependências lógicas configuradas"""
    logger.info("\n" + "=" * 60)
    logger.info("VALIDAÇÃO DE DEPENDÊNCIAS LÓGICAS")
    logger.info("=" * 60)

    validation_rules = config_manager.dependency_rules
    all_errors = []

    if not validation_rules:
        logger.info("📌 Nenhuma regra de dependência configurada")
        return df, {'total_inconsistencies': 0, 'is_valid': True, 'rules_applied': 0}

    logger.info(f"📋 Total de regras carregadas: {len(validation_rules)}")

    for rule in validation_rules:
        logger.info(f"\n🔍 Validando {rule['name']}: {rule['description']}")
        logger.info(f"   Coluna Principal: {rule['primary_column'] + 1}")
        logger.info(f"   Colunas Dependentes: {[idx + 1 for idx in rule['dependent_columns']]}")

        rule_errors = 0

        for idx, row in df.iterrows():
            row_errors = validate_dependency_row(row, idx, rule)
            all_errors.extend(row_errors)
            rule_errors += len(row_errors)

        if rule_errors == 0:
            logger.info(f"   ✅ {rule['name']}: Todas as linhas válidas")
        else:
            logger.warning(f"   ⚠️  {rule['name']}: {rule_errors} inconsistências encontradas")

    logger.info("\n" + "=" * 60)
    if all_errors:
        logger.warning(f"⚠️  VALIDAÇÃO CONCLUÍDA: {len(all_errors)} inconsistências encontradas")
    else:
        logger.info("✅ VALIDAÇÃO CONCLUÍDA: Nenhuma inconsistência encontrada")
    logger.info("=" * 60)

    stats = {
        'total_inconsistencies': len(all_errors),
        'is_valid': len(all_errors) == 0,
        'rules_applied': len(validation_rules)
    }

    return df, stats


# ==========================================
# 7. VALIDAÇÃO POR ESQUEMA CONFIGURÁVEL
# ==========================================

def validate_with_schema(df: pd.DataFrame, config_manager: ConfigManager) -> Tuple[pd.DataFrame, List[Dict]]:
    """
    Valida dados contra esquema configurado no config.ini.

    Returns:
        Tuple com DataFrame validado e lista de erros
    """
    logger.info("=" * 60)
    logger.info("VALIDAÇÃO POR ESQUEMA CONFIGURÁVEL")
    logger.info("=" * 60)

    validation_errors = []
    df_result = df.copy()
    remove_invalid = config_manager.config.getboolean('RULES', 'REMOVE_INVALID_ROWS')

    rows_to_remove = set()

    for col_idx, col_name in enumerate(df.columns, start=1):
        schema = config_manager.get_schema_for_column(col_idx, col_name)

        if not schema:
            continue

        logger.info(f"\n🔍 Validando coluna {col_idx} ('{col_name}') contra esquema")

        # Validação de tipo
        expected_type = schema.get('type', 'str')

        try:
            if expected_type == 'int':
                df_result[col_name] = pd.to_numeric(df_result[col_name], errors='coerce').astype('Int64')
            elif expected_type == 'float':
                df_result[col_name] = pd.to_numeric(df_result[col_name], errors='coerce')
            elif expected_type == 'bool':
                df_result[col_name] = df_result[col_name].astype(bool)
            elif expected_type == 'str':
                df_result[col_name] = df_result[col_name].astype(str)
        except Exception as e:
            logger.warning(f"  ⚠️  Erro na conversão de tipo: {e}")

        # Validação de obrigatoriedade
        if schema.get('required', False):
            null_mask = df_result[col_name].isna()
            if null_mask.any():
                error_indices = df_result[null_mask].index.tolist()
                validation_errors.append({
                    'column': col_name,
                    'rule': 'required',
                    'count': int(null_mask.sum()),
                    'rows': error_indices[:10]  # Primeiras 10 linhas
                })
                logger.warning(f"  ⚠️  {null_mask.sum()} valores em falta em coluna obrigatória")

                if remove_invalid:
                    rows_to_remove.update(error_indices)

        # Validação de range (numéricos)
        if expected_type in ['int', 'float']:
            if 'min' in schema:
                min_val = schema['min']
                invalid_mask = df_result[col_name] < min_val
                if invalid_mask.any():
                    error_indices = df_result[invalid_mask].index.tolist()
                    validation_errors.append({
                        'column': col_name,
                        'rule': f'min >= {min_val}',
                        'count': int(invalid_mask.sum()),
                        'rows': error_indices[:10]
                    })
                    logger.warning(f"  ⚠️  {invalid_mask.sum()} valores abaixo do mínimo ({min_val})")

                    if remove_invalid:
                        rows_to_remove.update(error_indices)

            if 'max' in schema:
                max_val = schema['max']
                invalid_mask = df_result[col_name] > max_val
                if invalid_mask.any():
                    error_indices = df_result[invalid_mask].index.tolist()
                    validation_errors.append({
                        'column': col_name,
                        'rule': f'max <= {max_val}',
                        'count': int(invalid_mask.sum()),
                        'rows': error_indices[:10]
                    })
                    logger.warning(f"  ⚠️  {invalid_mask.sum()} valores acima do máximo ({max_val})")

                    if remove_invalid:
                        rows_to_remove.update(error_indices)

        # Validação de valores permitidos
        if 'allowed_values' in schema:
            allowed = schema['allowed_values']
            invalid_mask = ~df_result[col_name].isin(allowed)
            if invalid_mask.any():
                error_indices = df_result[invalid_mask].index.tolist()
                validation_errors.append({
                    'column': col_name,
                    'rule': f'allowed_values: {allowed}',
                    'count': int(invalid_mask.sum()),
                    'rows': error_indices[:10]
                })
                logger.warning(f"  ⚠️  {invalid_mask.sum()} valores fora da lista permitida")

                if remove_invalid:
                    rows_to_remove.update(error_indices)

    # Remove linhas inválidas se configurado
    if remove_invalid and rows_to_remove:
        logger.info(f"\n🗑️  Removendo {len(rows_to_remove)} linhas inválidas (REMOVE_INVALID_ROWS=True)")
        df_result = df_result.drop(index=list(rows_to_remove)).reset_index(drop=True)

    if validation_errors:
        logger.info(f"\n⚠️  {len(validation_errors)} tipos de erros de validação encontrados")
    else:
        logger.info("\n✅ Todos os registos passaram na validação")

    return df_result, validation_errors


# ==========================================
# 8. GERAÇÃO DE RELATÓRIO DOCX PROFISSIONAL
# ==========================================

def generate_docx_report(
        stats_summary: Dict,
        substitution_log: Dict,
        imputation_log: Dict,
        outliers_log: Dict,
        validation_errors: List[Dict],
        dependency_stats: Dict,  # NOVO
        output_path: str,
        log_capture: io.StringIO
):
    """Gera relatório profissional em formato DOCX"""

    doc = Document()

    # Título
    title = doc.add_heading('Relatório de Qualidade de Dados', 0)
    title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

    subtitle = doc.add_paragraph('Sistema de Monitorização - Dados Educacionais')
    subtitle.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    subtitle_format = subtitle.runs[0]
    subtitle_format.font.size = Pt(12)
    subtitle_format.font.color.rgb = RGBColor(100, 100, 100)

    doc.add_paragraph(f"Data de Execução: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    doc.add_paragraph("_" * 80)

    # 1. RESUMO EXECUTIVO
    doc.add_heading('1. Resumo Executivo', level=1)

    table = doc.add_table(rows=1, cols=2)
    table.style = 'Light Grid Accent 1'

    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = 'Métrica'
    hdr_cells[1].text = 'Valor'

    for key, value in stats_summary.items():
        row_cells = table.add_row().cells
        row_cells[0].text = str(key)
        row_cells[1].text = str(value)

    # 2. SUBSTITUIÇÕES APLICADAS
    doc.add_heading('2. Substituições e Normalizações', level=1)

    if substitution_log:
        doc.add_paragraph(f"Substituições aplicadas em {len(substitution_log)} colunas:")

        for col_name, col_data in substitution_log.items():
            doc.add_paragraph(f"\n• Coluna {col_data['index']} - '{col_name}':", style='List Bullet')

            for replacement in col_data['replacements']:
                # Texto principal
                text = f"  '{replacement['from']}' → '{replacement['to']}': {replacement['count']} registos"

                # Adicionar IDs se existirem
                if 'affected_ids' in replacement and replacement['affected_ids']:
                    ids_preview = replacement['affected_ids'][:10]
                    ids_str = ', '.join([str(x) for x in ids_preview])
                    if len(replacement['affected_ids']) > 10:
                        ids_str += f" ... (+{len(replacement['affected_ids']) - 10} mais)"
                    text += f"\n    IDs: {ids_str}"

                doc.add_paragraph(text, style='List Bullet 2')
    else:
        doc.add_paragraph("Nenhuma substituição configurada ou aplicada.")

    # 3. IMPUTAÇÃO
    doc.add_heading('3. Imputação de Valores em Falta', level=1)

    if imputation_log:
        doc.add_paragraph(f"Imputação realizada em {len(imputation_log)} colunas:")

        table_imp = doc.add_table(rows=1, cols=5)
        table_imp.style = 'Light Grid Accent 1'

        hdr = table_imp.rows[0].cells
        hdr[0].text = 'Coluna'
        hdr[1].text = 'Valores Faltantes'
        hdr[2].text = 'Método'
        hdr[3].text = 'Valor Usado'
        hdr[4].text = 'IDs Afetados (amostra)'

        for col, data in imputation_log.items():
            row = table_imp.add_row().cells
            row[0].text = col
            row[1].text = str(data['missing_count'])
            row[2].text = data['method']
            row[3].text = data['fill_value']

            # IDs afetados
            if 'affected_ids' in data and data['affected_ids']:
                ids_preview = data['affected_ids'][:5]
                ids_str = ', '.join([str(x) for x in ids_preview])
                if len(data['affected_ids']) > 5:
                    ids_str += f" ... (+{len(data['affected_ids']) - 5})"
                row[4].text = ids_str
            else:
                row[4].text = '-'
    else:
        doc.add_paragraph("Não foram encontrados valores em falta.")

    # 4. OUTLIERS
    doc.add_heading('4. Tratamento de Outliers (IQR)', level=1)

    if outliers_log:
        doc.add_paragraph(f"Outliers detetados e corrigidos em {len(outliers_log)} colunas:")

        table_out = doc.add_table(rows=1, cols=5)
        table_out.style = 'Light Grid Accent 1'

        hdr = table_out.rows[0].cells
        hdr[0].text = 'Coluna'
        hdr[1].text = 'Quantidade'
        hdr[2].text = 'Percentagem'
        hdr[3].text = 'Substituído por'
        hdr[4].text = 'IDs Afetados (amostra)'

        for col, data in outliers_log.items():
            row = table_out.add_row().cells
            row[0].text = col
            row[1].text = str(data['count'])
            row[2].text = f"{data['percentage']:.2f}%"
            row[3].text = f"{data['replacement_value']:.2f}"

            # IDs afetados
            if 'affected_ids' in data and data['affected_ids']:
                ids_preview = data['affected_ids'][:5]
                ids_str = ', '.join([str(x) for x in ids_preview])
                if len(data['affected_ids']) > 5:
                    ids_str += f" ... (+{len(data['affected_ids']) - 5})"
                row[4].text = ids_str
            else:
                row[4].text = '-'
    else:
        doc.add_paragraph("Nenhum outlier significativo detetado.")

    # 5. VALIDAÇÃO DE DEPENDÊNCIAS LÓGICAS (NOVO)
    doc.add_heading('5. Validação de Dependências Lógicas', level=1)
    doc.add_paragraph(f"Regras aplicadas: {dependency_stats['rules_applied']}")
    doc.add_paragraph(f"Inconsistências encontradas: {dependency_stats['total_inconsistencies']}")
    if dependency_stats['total_inconsistencies'] > 0:
        doc.add_paragraph(
            f"⚠️ Foram detetadas {dependency_stats['total_inconsistencies']} inconsistências. Consultar log detalhado.",
            style='List Bullet'
        )
    else:
        doc.add_paragraph("✅ Todas as dependências lógicas estão consistentes.", style='List Bullet')

    # 6. VALIDAÇÃO POR ESQUEMA (renumerado)
    doc.add_heading('6. Validação por Esquema', level=1)

    if validation_errors:
        doc.add_paragraph(f"{len(validation_errors)} tipos de erros encontrados:")

        for err in validation_errors[:20]:  # Primeiros 20
            doc.add_paragraph(
                f"• {err['column']}: {err['rule']} - {err['count']} registos afetados",
                style='List Bullet'
            )

        if len(validation_errors) > 20:
            doc.add_paragraph(f"... e mais {len(validation_errors) - 20} tipos de erros.")
    else:
        doc.add_paragraph("✅ Todos os registos passaram na validação de esquema.")

    # 7. LOGS DO SISTEMA (renumerado)
    doc.add_heading('7. Logs Detalhados de Execução', level=1)

    log_content = log_capture.getvalue()
    p = doc.add_paragraph(log_content)
    p.style.font.size = Pt(8)
    p.style.font.name = 'Courier New'

    # Rodapé
    doc.add_paragraph("_" * 80)
    footer = doc.add_paragraph(
        "\nRelatório gerado pelo Sistema de Qualidade de Dados v3.0 (com Validador de Dependências) - toolkit criado por Fernando Campos")
    footer.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    footer.runs[0].font.size = Pt(9)
    footer.runs[0].font.color.rgb = RGBColor(150, 150, 150)

    doc.save(output_path)
    logger.info(f"\n📄 Relatório DOCX gerado: {output_path}")


# ==========================================
# 9. SISTEMA DE PLUGINS (v2.3)
# ==========================================

# Tabela DGAEP para plugin de habilitações
TABELA_DGAEP = {
    '01': 'Sem Habilitações',
    '02': 'Básico (1º ciclo)',
    '03': 'Básico (2º ciclo)',
    '04': 'Básico (3º ciclo)',
    '05': '11º Ano',
    '06': 'Secundário',
    '07': 'Curso Tecnológico',
    '08': 'Bacharelato',
    '09': 'Licenciatura',
    '10': 'Pós-graduação',
    '11': 'Mestrado',
    '12': 'Doutoramento',
    '13': 'Curso de Especialização',
    '99': 'Formação Desconhecida'
}

MAPEAMENTO_HABILITACOES = {
    'Sem Habilitações': '01',
    'sem habilitações': '01',
    'Básico (1º ciclo)': '02',
    'básico (1º ciclo)': '02',
    '4 anos': '02',
    'Básico (2º ciclo)': '03',
    'básico (2º ciclo)': '03',
    '6 anos': '03',
    'Básico (3º ciclo)': '04',
    'básico (3º ciclo)': '04',
    '9º ano': '04',
    '9.º ano': '04',
    '11º Ano': '05',
    '11.º ano': '05',
    'Secundário': '06',
    'secundário': '06',
    '12º ano': '06',
    '12.º ano': '06',
    'Curso Tecnológico': '07',
    'Bacharelato': '08',
    'bacharelato': '08',
    'Licenciatura': '09',
    'licenciatura': '09',
    'Pós-graduação': '10',
    'pós-graduação': '10',
    'Mestrado': '11',
    'mestrado': '11',
    'Doutoramento': '12',
    'doutoramento': '12',
    'Curso de Especialização': '13',
    'Formação Desconhecida': '99',
    'formação desconhecida': '99',
    'Outra': None,  # Será imputado
}


def plugin_dgaep_habilitacoes(df: pd.DataFrame, col_names: List[str]) -> pd.DataFrame:
    """
    Plugin: Converte habilitações usando tabela DGAEP
    """
    logger.info("\n" + "=" * 60)
    logger.info("🔌 PLUGIN: HABILITAÇÕES DGAEP ATIVADO")
    logger.info("=" * 60)

    df_result = df.copy()

    for col_name in col_names:
        col_name = col_name.strip().lower()

        if col_name not in df_result.columns:
            logger.warning(f"Coluna '{col_name}' não encontrada. Pulando.")
            continue

        logger.info(f"\n📚 Processando: {col_name}")

        # Passo 1: Converter para códigos DGAEP
        def to_code(val):
            if pd.isna(val):
                return None

            val_str = str(val).strip()

            # Mapeamento direto
            if val_str in MAPEAMENTO_HABILITACOES:
                return MAPEAMENTO_HABILITACOES[val_str]

            # Mapeamento parcial (case insensitive)
            val_lower = val_str.lower()
            for key, code in MAPEAMENTO_HABILITACOES.items():
                if key.lower() in val_lower or val_lower in key.lower():
                    return code

            return None

        codes = df_result[col_name].apply(to_code)
        codes_numeric = pd.to_numeric(codes, errors='coerce')

        # Passo 2: Imputar valores em falta com moda
        missing_count = codes_numeric.isna().sum()
        if missing_count > 0:
            mode_code = codes_numeric.mode()
            if len(mode_code) > 0:
                fill_code = mode_code[0]
            else:
                fill_code = 6  # Fallback: Secundário

            logger.info(
                f"   Imputando {missing_count} valores com código {int(fill_code)} ({TABELA_DGAEP[str(int(fill_code)).zfill(2)]})")
            codes_numeric = codes_numeric.fillna(fill_code)

        # Passo 3: Reconverter para texto
        def from_code(code):
            if pd.isna(code):
                return 'Formação Desconhecida'
            code_str = str(int(code)).zfill(2)
            return TABELA_DGAEP.get(code_str, 'Formação Desconhecida')

        df_result[col_name] = codes_numeric.apply(from_code)

        logger.info(f"   ✅ Processamento concluído")
        logger.info(f"   Top 5: {dict(df_result[col_name].value_counts().head(5))}")

    return df_result


def plugin_date_age_validation(df: pd.DataFrame, date_col: str, age_col: str) -> pd.DataFrame:
    """
    Plugin: Valida e corrige coerência entre Data de Nascimento e Idade
    """
    from datetime import datetime
    from dateutil.relativedelta import relativedelta

    logger.info("\n" + "=" * 60)
    logger.info("🔌 PLUGIN: VALIDAÇÃO DATA_NASCIMENTO vs IDADE ATIVADO")
    logger.info("=" * 60)

    date_col = date_col.strip().lower()
    age_col = age_col.strip().lower()

    if date_col not in df.columns or age_col not in df.columns:
        logger.warning(f"Colunas '{date_col}' ou '{age_col}' não encontradas. Plugin desativado.")
        return df

    df_result = df.copy()
    hoje = datetime.now()
    problemas = 0
    correcoes = 0

    logger.info(f"\n📅 Validando '{date_col}' vs '{age_col}'")

    for idx, row in df_result.iterrows():
        data_nasc = row[date_col]
        idade_registada = row[age_col]

        if pd.isna(data_nasc) or pd.isna(idade_registada):
            continue

        # Converter string para datetime se necessário
        if isinstance(data_nasc, str):
            try:
                data_nasc = pd.to_datetime(data_nasc)
            except:
                continue

        # Calcular idade real
        idade_calculada = relativedelta(hoje, data_nasc).years

        # Verificar coerência
        if abs(idade_calculada - idade_registada) > 0:
            problemas += 1

            # Recalcular data com base na idade (mais confiável)
            nova_data = hoje - relativedelta(years=int(idade_registada))
            df_result.at[idx, date_col] = nova_data
            correcoes += 1

    if problemas > 0:
        logger.info(f"   ⚠️  {problemas} inconsistências encontradas")
        logger.info(f"   ✅ {correcoes} datas corrigidas com base no campo '{age_col}'")
    else:
        logger.info(f"   ✅ Todas as datas estão coerentes")

    return df_result


def plugin_unique_column_check(df: pd.DataFrame, unique_cols: List[str]) -> pd.DataFrame:
    """
    Plugin: Verifica e remove duplicados em colunas que devem ser únicas
    """
    logger.info("\n" + "=" * 60)
    logger.info("🔌 PLUGIN: VERIFICAÇÃO DE UNICIDADE ATIVADO")
    logger.info("=" * 60)

    df_result = df.copy()

    for col_name in unique_cols:
        col_name = col_name.strip().lower()

        if col_name not in df_result.columns:
            logger.warning(f"Coluna '{col_name}' não encontrada. Pulando.")
            continue

        logger.info(f"\n🔍 Verificando unicidade: {col_name}")

        duplicados = df_result[col_name].duplicated(keep=False)
        num_duplicados = duplicados.sum()

        if num_duplicados > 0:
            logger.warning(f"   ⚠️  {num_duplicados} registos com '{col_name}' duplicado")

            # Listar valores duplicados
            valores_dup = df_result[duplicados][col_name].unique()
            logger.info(f"   Valores duplicados: {list(valores_dup)[:5]}")

            # Manter primeiro registo, remover duplicados
            df_result = df_result.drop_duplicates(subset=col_name, keep='first')
            removidos = len(df) - len(df_result)

            logger.info(f"   ✅ Removidos {removidos} registos duplicados")
        else:
            logger.info(f"   ✅ Todos os valores são únicos")

    return df_result


def apply_plugins(df: pd.DataFrame, config_manager: ConfigManager) -> pd.DataFrame:
    """
    Aplica plugins configurados no config.ini
    """
    if 'PLUGINS' not in config_manager.config:
        logger.info("\n📌 Nenhum plugin configurado (secção [PLUGINS] não encontrada)")
        return df

    logger.info("\n" + "=" * 60)
    logger.info("🔌 APLICANDO PLUGINS CONFIGURADOS")
    logger.info("=" * 60)

    df_result = df.copy()
    plugins_config = config_manager.config['PLUGINS']

    # Plugin 1: Habilitações DGAEP
    if plugins_config.getboolean('ENABLE_DGAEP_HABILITACOES', fallback=False):
        cols = [c.strip() for c in plugins_config.get('DGAEP_COLUMNS', '').split(',') if c.strip()]
        if cols:
            df_result = plugin_dgaep_habilitacoes(df_result, cols)

    # Plugin 2: Validação Data vs Idade
    if plugins_config.getboolean('ENABLE_DATE_AGE_VALIDATION', fallback=False):
        date_col = plugins_config.get('DATE_COLUMN', '')
        age_col = plugins_config.get('AGE_COLUMN', '')
        if date_col and age_col:
            df_result = plugin_date_age_validation(df_result, date_col, age_col)

    # Plugin 3: Unicidade de colunas
    if plugins_config.getboolean('ENABLE_UNIQUE_COLUMN_CHECK', fallback=False):
        cols = [c.strip() for c in plugins_config.get('UNIQUE_COLUMNS', '').split(',') if c.strip()]
        if cols:
            df_result = plugin_unique_column_check(df_result, cols)

    return df_result


def main():
    """Função principal de execução do pipeline"""

    print("\n" + "=" * 80)
    print("SISTEMA DE LIMPEZA E VALIDAÇÃO DE DADOS EDUCACIONAIS v3.0")
    print("(com Validador de Dependências Lógicas Integrado)")
    print("=" * 80 + "\n")

    try:
        # 1. Carregar configuração
        config_manager = ConfigManager('config.ini')

        # 2. Setup de logging
        global logger
        logger, log_capture_string = setup_logging(config_manager.config['IO']['OUTPUT_DIR'])

        logger.info("🚀 Iniciando processamento de dados...")

        input_file = config_manager.config['IO']['INPUT_FILE']

        # Verificar se ficheiro existe
        if not os.path.exists(input_file):
            raise FileNotFoundError(f"Ficheiro de entrada não encontrado: {input_file}")

        # 3. Carregar dados
        df = load_data(
            input_file,
            config_manager.config['IO']['INPUT_ENCODING'],
            config_manager.config['IO']['CSV_DELIMITER']
        )

        initial_count = len(df)
        initial_cols = df.shape[1]

        # 4. Normalizar colunas
        df, column_mapping = normalize_columns(df)

        # 5. Remover duplicados
        duplicates = df.duplicated().sum()
        if duplicates > 0:
            logger.info(f"\n🗑️  Removendo {duplicates} linhas duplicadas")
            df = df.drop_duplicates().reset_index(drop=True)

        # 6. Aplicar substituições configuradas
        df_substituted, substitution_log = apply_substitutions(df, config_manager)

        # 6.5. Aplicar plugins (se configurados)
        df_with_plugins = apply_plugins(df_substituted, config_manager)

        # 6.7. VALIDAÇÃO DE DEPENDÊNCIAS LÓGICAS (NOVO)
        df_validated_deps, dependency_stats = validate_dependencies(df_with_plugins, config_manager)

        # 7. Imputação científica (renumerado)
        df_imputed, imputation_log = scientific_imputation(df_validated_deps, config_manager)

        # 8. Tratamento de outliers (renumerado)
        df_no_outliers, outliers_log = handle_outliers(df_imputed, config_manager)

        # 9. Validação por esquema (renumerado)
        df_validated, validation_errors = validate_with_schema(df_no_outliers, config_manager)

        final_count = len(df_validated)

        # 10. Exportação
        logger.info("\n" + "=" * 60)
        logger.info("EXPORTAÇÃO DE DADOS LIMPOS")
        logger.info("=" * 60)

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        base_name = f"dataset_limpo_{timestamp}"

        exported_files = []

        if config_manager.config.getboolean('EXPORT', 'EXPORT_CSV'):
            out_csv = os.path.join(config_manager.config['IO']['OUTPUT_DIR'], f"{base_name}.csv")
            df_validated.to_csv(out_csv, index=False, encoding='utf-8-sig', sep=';')
            exported_files.append(out_csv)
            logger.info(f"✅ CSV exportado: {out_csv}")

        if config_manager.config.getboolean('EXPORT', 'EXPORT_XLSX'):
            out_xlsx = os.path.join(config_manager.config['IO']['OUTPUT_DIR'], f"{base_name}.xlsx")
            df_validated.to_excel(out_xlsx, index=False, engine='openpyxl')
            exported_files.append(out_xlsx)
            logger.info(f"✅ Excel exportado: {out_xlsx}")

        # 11. Geração de relatório
        if config_manager.config.getboolean('REPORTING', 'GENERATE_DOCX'):
            stats_summary = {
                "Registos Iniciais": initial_count,
                "Registos Finais": final_count,
                "Registos Removidos": initial_count - final_count,
                "Duplicados Removidos": int(duplicates),
                "Colunas Processadas": initial_cols,
                "Substituições Aplicadas": sum(len(v['replacements']) for v in substitution_log.values()),
                "Imputações Realizadas": len(imputation_log),
                "Outliers Corrigidos": sum(v['count'] for v in outliers_log.values()),
                "Inconsistências de Dependências": dependency_stats['total_inconsistencies'],  # NOVO
                "Regras de Dependência Aplicadas": dependency_stats['rules_applied'],  # NOVO
                "Erros de Validação": len(validation_errors)
            }

            report_path = os.path.join(
                config_manager.config['IO']['OUTPUT_DIR'],
                config_manager.config['REPORTING']['REPORT_FILENAME']
            )

            generate_docx_report(
                stats_summary,
                substitution_log,
                imputation_log,
                outliers_log,
                validation_errors,
                dependency_stats,  # NOVO
                report_path,
                log_capture_string
            )

        # Sumário final
        logger.info("\n" + "=" * 80)
        logger.info("✅ PROCESSAMENTO CONCLUÍDO COM SUCESSO")
        logger.info("=" * 80)
        logger.info(f"\n📊 Resumo:")
        logger.info(f"  • Registos processados: {initial_count} → {final_count}")
        logger.info(f"  • Taxa de retenção: {final_count / initial_count * 100:.1f}%")
        logger.info(f"  • Ficheiros gerados: {len(exported_files) + 1}")
        logger.info(f"\n📁 Ficheiros de saída:")
        for file in exported_files:
            logger.info(f"  • {file}")
        if config_manager.config.getboolean('REPORTING', 'GENERATE_DOCX'):
            logger.info(f"  • {report_path}")

        print("\n✅ Processamento concluído! Verifique os ficheiros de saída.")

    except FileNotFoundError as e:
        logger.error(f"\n❌ ERRO: {e}")
        print(f"\n❌ ERRO: Ficheiro não encontrado - {e}")

    except Exception as e:
        logger.critical(f"\n❌ ERRO CRÍTICO: {e}", exc_info=True)
        print(f"\n❌ ERRO CRÍTICO: {e}")
        raise


if __name__ == "__main__":
    main()