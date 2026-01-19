"""
Validador de Dependências Lógicas entre Colunas
Sistema de validação para regras bidirecionais em datasets educacionais

Autor: Sistema de Qualidade de Dados Educacionais
Versão: 1.0
"""

import pandas as pd
import logging
from typing import Dict, List, Tuple
import json

logger = logging.getLogger(__name__)


class DependencyValidator:
    """
    Valida dependências lógicas bidirecionais entre colunas.

    Regras suportadas:
    - Se coluna principal = 1/S → pelo menos uma coluna dependente = 1/S
    - Se qualquer coluna dependente = 1/S → coluna principal = 1/S
    """

    def __init__(self, config):
        """
        Inicializa o validador com configuração do config.ini

        Args:
            config: ConfigParser object com seção [DEPENDENCY_VALIDATION]
        """
        self.config = config
        self.validation_rules = self._load_validation_rules()
        self.inconsistencies = []

    def _load_validation_rules(self) -> List[Dict]:
        """
        Carrega regras de validação do config.ini

        Returns:
            Lista de dicionários com regras de validação
        """
        rules = []

        if not self.config.has_section('DEPENDENCY_VALIDATION'):
            logger.warning("Seção [DEPENDENCY_VALIDATION] não encontrada no config.ini")
            return rules

        # Iterar sobre todas as regras definidas
        for key in self.config['DEPENDENCY_VALIDATION']:
            # ConfigParser converte keys para minúsculas, então aceitar rule_ ou RULE_
            if key.lower().startswith('rule_'):
                try:
                    rule_config = json.loads(self.config['DEPENDENCY_VALIDATION'][key])

                    # Validar estrutura da regra
                    if not all(k in rule_config for k in ['primary_column', 'dependent_columns']):
                        logger.error(f"Regra {key} mal formada: falta primary_column ou dependent_columns")
                        continue

                    # Converter índices de coluna para inteiros (base-1 para base-0)
                    rule = {
                        'name': key,
                        'primary_column': rule_config['primary_column'] - 1,  # Converter para índice 0-based
                        'dependent_columns': [col - 1 for col in rule_config['dependent_columns']],
                        'description': rule_config.get('description', f'Regra {key}')
                    }

                    rules.append(rule)
                    logger.info(
                        f"Regra {key} carregada: Coluna {rule_config['primary_column']} → Colunas {rule_config['dependent_columns']}")

                except json.JSONDecodeError as e:
                    logger.error(f"Erro ao parsear regra {key}: {e}")
                except Exception as e:
                    logger.error(f"Erro ao processar regra {key}: {e}")

        if not rules:
            logger.warning("Nenhuma regra de dependência configurada")
        else:
            logger.info(f"Total de {len(rules)} regras de dependência carregadas")

        return rules

    def _normalize_value(self, value) -> int:
        """
        Normaliza valores S/N/1/0 para formato binário

        Args:
            value: Valor a normalizar

        Returns:
            0 ou 1
        """
        if pd.isna(value):
            return 0

        value_str = str(value).strip().upper()

        if value_str in ['S', '1', '1.0', 'SIM', 'YES']:
            return 1
        else:
            return 0

    def validate_row(self, row: pd.Series, row_index: int, rule: Dict) -> List[str]:
        """
        Valida uma linha específica contra uma regra de dependência

        Args:
            row: Série pandas representando a linha
            row_index: Índice da linha (para logging)
            rule: Dicionário com a regra de validação

        Returns:
            Lista de mensagens de erro (vazia se válido)
        """
        errors = []

        try:
            # Obter valores normalizados
            primary_col_idx = rule['primary_column']
            dependent_col_indices = rule['dependent_columns']

            # Verificar se os índices são válidos
            if primary_col_idx >= len(row):
                logger.error(f"Índice de coluna primária {primary_col_idx + 1} fora do alcance (total: {len(row)})")
                return errors

            for dep_idx in dependent_col_indices:
                if dep_idx >= len(row):
                    logger.error(f"Índice de coluna dependente {dep_idx + 1} fora do alcance (total: {len(row)})")
                    return errors

            primary_value = self._normalize_value(row.iloc[primary_col_idx])
            dependent_values = [self._normalize_value(row.iloc[idx]) for idx in dependent_col_indices]

            # Obter ID do aluno se existir (primeira coluna tipicamente)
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

    def validate_dataframe(self, df: pd.DataFrame) -> Tuple[bool, List[str]]:
        """
        Valida todo o DataFrame contra todas as regras configuradas

        Args:
            df: DataFrame a validar

        Returns:
            Tupla (is_valid, list_of_errors)
        """
        logger.info("=" * 80)
        logger.info("INICIANDO VALIDAÇÃO DE DEPENDÊNCIAS LÓGICAS")
        logger.info("=" * 80)

        all_errors = []

        if not self.validation_rules:
            logger.info("Nenhuma regra de dependência configurada. Validação ignorada.")
            return True, []

        # Validar cada regra
        for rule in self.validation_rules:
            logger.info(f"\nValidando {rule['name']}: {rule['description']}")
            logger.info(f"  Coluna Principal: {rule['primary_column'] + 1}")
            logger.info(f"  Colunas Dependentes: {[idx + 1 for idx in rule['dependent_columns']]}")

            rule_errors = 0

            # Validar cada linha
            for idx, row in df.iterrows():
                row_errors = self.validate_row(row, idx, rule)
                all_errors.extend(row_errors)
                rule_errors += len(row_errors)

            if rule_errors == 0:
                logger.info(f"  ✓ {rule['name']}: Todas as linhas válidas")
            else:
                logger.warning(f"  ✗ {rule['name']}: {rule_errors} inconsistências encontradas")

        # Resumo final
        logger.info("=" * 80)
        if all_errors:
            logger.warning(f"VALIDAÇÃO CONCLUÍDA: {len(all_errors)} inconsistências encontradas")
            logger.warning("Detalhes registados no log acima")
        else:
            logger.info("VALIDAÇÃO CONCLUÍDA: Nenhuma inconsistência encontrada")
        logger.info("=" * 80)

        return len(all_errors) == 0, all_errors


def validate_dependencies(df: pd.DataFrame, config) -> Tuple[pd.DataFrame, Dict]:
    """
    Função principal para validação de dependências

    Args:
        df: DataFrame a validar
        config: ConfigParser object

    Returns:
        Tupla (DataFrame, dict_with_stats)
    """
    validator = DependencyValidator(config)
    is_valid, errors = validator.validate_dataframe(df)

    stats = {
        'total_inconsistencies': len(errors),
        'is_valid': is_valid,
        'rules_applied': len(validator.validation_rules)
    }

    return df, stats


# Teste standalone
if __name__ == "__main__":
    import configparser

    # Configurar logging para teste
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(levelname)s - %(message)s'
    )

    # Criar config de teste
    config = configparser.ConfigParser()
    config.read('config.ini')

    # Criar DataFrame de teste
    test_data = {
        'id': [1, 2, 3, 4, 5],
        'col_15': [1, 0, 1, 0, 1],
        'col_16': [1, 0, 0, 1, 0],
        'col_17': [0, 0, 0, 0, 0],
        'col_18': [0, 0, 1, 0, 0],
    }

    df_test = pd.DataFrame(test_data)

    print("\nDataFrame de Teste:")
    print(df_test)

    # Executar validação
    df_result, stats = validate_dependencies(df_test, config)

    print(f"\nEstatísticas: {stats}")