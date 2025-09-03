import pandas as pd
import re
import os

# --- INÍCIO DA FUNÇÃO DE PROCESSAMENTO ---
def processar_fatura(caminho_arquivo_entrada, caminho_arquivo_saida):
    """
    Lê um arquivo de fatura (CSV ou Excel), aplica um tratamento completo e salva como CSV.

    Args:
        caminho_arquivo_entrada (str): Caminho completo para o arquivo a ser processado.
        caminho_arquivo_saida (str): Caminho completo onde o arquivo tratado será salvo.
    """
    try:
        # Tenta ler o arquivo como Excel, que é mais flexível
        # O número de linhas a pular (skiprows) pode precisar de ajuste dependendo do arquivo
        df = pd.read_excel(caminho_arquivo_entrada, skiprows=25)
    except Exception as e_excel:
        # Se falhar, tenta ler como CSV (útil para arquivos como o original)
        try:
            df = pd.read_csv(caminho_arquivo_entrada, skiprows=25)
        except Exception as e_csv:
            print(f"Erro ao ler o arquivo {os.path.basename(caminho_arquivo_entrada)}: {e_excel} | {e_csv}")
            return # Pula para o próximo arquivo se não conseguir ler

    # 1. Limpa colunas e linhas completamente vazias
    df.dropna(axis=1, how='all', inplace=True)
    df.dropna(axis=0, how='all', inplace=True)

    # 2. Renomeia as colunas de forma robusta
    # Remove a coluna 'Coluna1' se ela existir e estiver vazia
    if 'Coluna1' in df.columns and df['Coluna1'].isnull().all():
        df = df.drop(columns=['Coluna1'])
        
    colunas_esperadas = ['Data', 'Descricao', 'Valor', 'Tipo_compra', 'Codigo_autorizacao', 'Final_Cartao']
    if len(df.columns) == len(colunas_esperadas):
        df.columns = colunas_esperadas
    else:
        print(f"AVISO: O arquivo {os.path.basename(caminho_arquivo_entrada)} possui uma estrutura de colunas inesperada e pode não ser processado corretamente.")
        return

    # 3. Extrai as parcelas da descrição
    def extrair_parcelas(descricao):
        if isinstance(descricao, str):
            match = re.search(r'\((\d+)/(\d+)\)', descricao)
            if match:
                return pd.Series([int(match.group(1)), int(match.group(2))])
        return pd.Series([None, None], dtype='float64') # Garante o tipo de dado

    df[['parcela_atual', 'total_parcelas']] = df['Descricao'].apply(extrair_parcelas)
    df['Descricao'] = df['Descricao'].str.replace(r'\s*\(\d+/\d+\)', '', regex=True).str.strip()

    # 4. Formata a data para dd/MM/yyyy
    df['Data'] = pd.to_datetime(df['Data'], errors='coerce').dt.strftime('%d/%m/%Y')

    # 5. Remove registros do cartão final "9647"
    df['Final_Cartao'] = df['Final_Cartao'].astype(str)
    df = df[~df['Final_Cartao'].str.contains('9647', na=False)]

    # 6. Formata a coluna de valor para número decimal
    if df['Valor'].dtype == 'object':
        df['Valor'] = df['Valor'].str.replace(r'[^\d,]', '', regex=True).str.replace(',', '.', regex=False)
    
    df['Valor'] = pd.to_numeric(df['Valor'], errors='coerce')
    df.dropna(subset=['Valor'], inplace=True) # Remove linhas onde o valor não pôde ser convertido

    # Salva o arquivo tratado
    df.to_csv(caminho_arquivo_saida, index=False, sep=';', decimal=',')
    print(f"Arquivo '{os.path.basename(caminho_arquivo_entrada)}' processado e salvo em '{caminho_arquivo_saida}'")

# --- FIM DA FUNÇÃO DE PROCESSAMENTO ---


# --- SCRIPT PRINCIPAL ---
# 1. Define as pastas de entrada e saída
pasta_dados = 'data'
pasta_saida = 'output'

# 2. Cria as pastas se não existirem
os.makedirs(pasta_dados, exist_ok=True)
os.makedirs(pasta_saida, exist_ok=True)

# 3. Percorre a pasta de dados e processa os arquivos
arquivos_na_pasta = os.listdir(pasta_dados)
arquivos_excel = [f for f in arquivos_na_pasta if f.endswith('.xlsx')]

if not arquivos_excel:
    print(f"Nenhum arquivo .xlsx encontrado na pasta '{pasta_dados}'.")
    print("Por favor, adicione seus arquivos de fatura nesta pasta para que o script possa processá-los.")
else:
    for nome_arquivo in arquivos_excel:
        caminho_completo_entrada = os.path.join(pasta_dados, nome_arquivo)
        
        # Cria o nome do arquivo de saída
        nome_base, _ = os.path.splitext(nome_arquivo)
        nome_arquivo_saida = f"{nome_base}_tratado.csv"
        caminho_completo_saida = os.path.join(pasta_saida, nome_arquivo_saida)

        # Chama a função para processar o arquivo
        processar_fatura(caminho_completo_entrada, caminho_completo_saida)

print("\nProcessamento concluído!")