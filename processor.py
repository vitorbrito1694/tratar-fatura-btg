import os
import re
import pandas as pd
import warnings
from crypto_utils import obter_stream_ou_caminho

warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')


def processar_fatura(caminho_arquivo_entrada, caminho_arquivo_saida, root_parent=None):
    """
    Lê um arquivo de fatura (CSV ou Excel), aplica um tratamento completo e salva como CSV/TSV.

    Args:
        caminho_arquivo_entrada (str): Caminho completo para o arquivo a ser processado.
        caminho_arquivo_saida (str): Caminho completo onde o arquivo tratado será salvo.
        root_parent: Janela pai para diálogos modais do Tkinter.

    Returns:
        tuple: (df_out, num_registros) ou (None, 0) em caso de erro/cancelamento.
    """
    fonte = obter_stream_ou_caminho(caminho_arquivo_entrada, root_parent=root_parent)
    if fonte is None:
        return None, 0

    try:
        # Tenta ler o arquivo como Excel (linha 26 vira o cabeçalho)
        df = pd.read_excel(fonte, skiprows=25)
    except Exception as e_excel:
        # Se falhar, tenta ler como CSV
        try:
            df = pd.read_csv(caminho_arquivo_entrada, skiprows=25)
        except Exception as e_csv:
            raise RuntimeError(f"Erro ao ler o arquivo {os.path.basename(caminho_arquivo_entrada)}: {e_excel} | {e_csv}")

    # 1. Limpa colunas e linhas completamente vazias
    df.dropna(axis=1, how='all', inplace=True)
    df.dropna(axis=0, how='all', inplace=True)

    # 2. Ajusta para identificar a região da tabela a partir da coluna B (linha 26)
    if len(df.columns) > 0 and (str(df.columns[0]).startswith('Unnamed:') or df.iloc[:, 0].isnull().all()):
        df = df.iloc[:, 1:]

    # 3. Renomeia as colunas de forma robusta
    if 'Coluna1' in df.columns and df['Coluna1'].isnull().all():
        df = df.drop(columns=['Coluna1'])
        
    colunas_esperadas = ['Data', 'Descricao', 'Valor', 'Tipo_compra', 'Codigo_autorizacao', 'Final_Cartao']
    
    if len(df.columns) >= len(colunas_esperadas):
        df = df.iloc[:, :len(colunas_esperadas)]
        df.columns = colunas_esperadas
    else:
        raise ValueError(f"Estrutura de colunas inesperada ({len(df.columns)} colunas encontradas). Esperadas: 6 colunas.")

    # 4. Extrai as parcelas da descrição
    def extrair_parcelas(descricao):
        if isinstance(descricao, str):
            match = re.search(r'\((\d+)/(\d+)\)', descricao)
            if match:
                return pd.Series([int(match.group(1)), int(match.group(2))])
        return pd.Series([None, None], dtype='float64')

    df[['parcela_atual', 'total_parcelas']] = df['Descricao'].apply(extrair_parcelas)
    df['Descricao'] = df['Descricao'].str.replace(r'\s*\(\d+/\d+\)', '', regex=True).str.strip()

    # 5. Formata a data para dd/MM/yyyy
    df['Data'] = pd.to_datetime(df['Data'], errors='coerce').dt.strftime('%d/%m/%Y')

    # 6. Remove registros do cartão final "9647"
    df['Final_Cartao'] = df['Final_Cartao'].astype(str)
    df = df[~df['Final_Cartao'].str.contains('9647', na=False)]

    # 7. Filtra apenas registros criados nesta fatura (parcela_atual == 1 ou compra à vista)
    df = df[df['parcela_atual'].isnull() | (df['parcela_atual'] == 1)]

    # 8. Formata a coluna de valor para número decimal
    if df['Valor'].dtype == 'object':
        df['Valor'] = df['Valor'].str.replace(r'[^\d,]', '', regex=True).str.replace(',', '.', regex=False)
    
    df['Valor'] = pd.to_numeric(df['Valor'], errors='coerce')
    df.dropna(subset=['Valor'], inplace=True)  # Remove linhas onde o valor não pôde ser convertido

    # 9. Monta a estrutura final das colunas para automação e Google Sheets:
    # Descrição, Tipo, Valor, Forma, Parcelas, Status, Data, Classe, Frequencia, Etiqueta
    def obter_total_parcelas(row):
        if pd.notnull(row['total_parcelas']):
            return int(row['total_parcelas'])
        return 1

    df_out = pd.DataFrame({
        'Descrição': df['Descricao'],
        'Tipo': "",
        'Valor': df['Valor'],
        'Forma': "BTG",
        'Parcelas': df.apply(obter_total_parcelas, axis=1),
        'Status': "Pendente",
        'Data': df['Data'],
        'Classe': "",
        'Frequencia': "",
        'Etiqueta': ""
    })

    # Salva o arquivo de saída em formato TSV com vírgula decimal
    os.makedirs(os.path.dirname(caminho_arquivo_saida), exist_ok=True)
    df_out.to_csv(caminho_arquivo_saida, index=False, sep='\t', decimal=',', lineterminator='\n')
    
    return df_out, len(df_out)
