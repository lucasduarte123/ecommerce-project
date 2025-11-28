import pandas as pd
import numpy as np
import os
from config import OUTPUT_SPLIT_PREFIX, CSV_DELIMITER

# =================================================================
# LÓGICA DO SEPARADOR DE ARQUIVOS
# =================================================================

def split_excel_file(input_name, max_rows):
    """Lê um arquivo Excel/CSV e o divide em vários arquivos CSV menores.
    Retorna uma mensagem de sucesso ou um erro.
    """

    if not os.path.exists(input_name):
        return f"ERRO: Arquivo '{input_name}' não encontrado."

    try:
        # Tenta ler o arquivo como Excel
        df = pd.read_excel(input_name, engine='openpyxl')
    except Exception:
        # Se falhar, tenta ler como CSV, assumindo o delimitador padrão
        try:
            df = pd.read_csv(input_name, sep=CSV_DELIMITER, encoding='utf-8')
        except Exception as e:
            return f"ERRO CRÍTICO ao ler o arquivo: {e}"

    df.dropna(how='all', inplace=True)
    total_rows = len(df)
    if total_rows == 0:
        return "Arquivo lido está vazio após a remoção de linhas vazias."

    try:
        max_rows = int(max_rows)
        if max_rows <= 0:
            return "ERRO: O limite máximo de linhas deve ser um número positivo maior que zero."
    except ValueError:
        return "ERRO: O limite de linhas inserido não é um número válido."


    num_files = (total_rows + max_rows - 1) // max_rows

    if num_files == 1:
        return f"O arquivo tem {total_rows} linhas e o limite é {max_rows}. Não é necessário separar, apenas 1 arquivo será criado."

    list_of_dfs = np.array_split(df, num_files)
    output_dir = os.path.dirname(input_name)
    base_name_no_ext = os.path.splitext(os.path.basename(input_name))[0]
    
    output_files = []
    for i, df_chunk in enumerate(list_of_dfs):
        file_number = i + 1
        # Usa o prefixo definido em config
        output_name = f"{base_name_no_ext}_{OUTPUT_SPLIT_PREFIX}_parte_{file_number}_de_{num_files}.csv"
        full_output_path = os.path.join(output_dir, output_name)
        df_chunk.to_csv(full_output_path, index=False, sep=CSV_DELIMITER, encoding='utf-8')
        output_files.append(output_name)

    success_msg = f"PROCESSO CONCLUÍDO!\n\n"
    success_msg += f"Total de linhas lidas: {total_rows}\n"
    success_msg += f"Arquivos criados: {num_files}\n"
    success_msg += f"Local: {output_dir}\n\n"
    success_msg += "Arquivos gerados:\n"
    success_msg += "\n".join([f"- {name}" for name in output_files])

    return success_msg