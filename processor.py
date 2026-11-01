import os
import re
import pandas as pd
import warnings
from crypto_utils import obter_stream_ou_caminho

warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')


import sys


def obter_diretorios_base():
    """
    Retorna os diretórios base onde a aplicação pode buscar recursos
    (config, data, output), priorizando o ambiente do executável e a raiz do projeto.
    """
    dirs = []
    
    # 1. Se estiver rodando como executável PyInstaller (frozen)
    if getattr(sys, 'frozen', False):
        exe_dir = os.path.dirname(os.path.abspath(sys.executable))
        if exe_dir not in dirs:
            dirs.append(exe_dir)
        
        # Diretório pai do executável (caso o executável esteja na pasta 'dist')
        parent_exe_dir = os.path.dirname(exe_dir)
        if parent_exe_dir and parent_exe_dir not in dirs:
            dirs.append(parent_exe_dir)

    # 2. Diretório do script Python (__file__)
    try:
        script_dir = os.path.dirname(os.path.abspath(__file__))
        if script_dir not in dirs:
            dirs.append(script_dir)
        parent_script_dir = os.path.dirname(script_dir)
        if parent_script_dir and parent_script_dir not in dirs:
            dirs.append(parent_script_dir)
    except NameError:
        pass

    # 3. Diretório de trabalho atual (CWD)
    cwd = os.path.abspath(os.getcwd())
    if cwd not in dirs:
        dirs.append(cwd)
        
    return dirs


def obter_caminho_config():
    """
    Localiza o arquivo config.csv procurando nos diretórios base.
    Primeiro busca arquivos externos nos diretórios base (permitindo customização).
    Se não encontrar, busca dentro do pacote empacotado pelo PyInstaller (_MEIPASS).
    Retorna o caminho absoluto do arquivo ou None.
    """
    for base_dir in obter_diretorios_base():
        # Ignora _MEIPASS no primeiro passo para dar prioridade ao arquivo externo
        if getattr(sys, '_MEIPASS', None) and base_dir == sys._MEIPASS:
            continue
        candidatos = [
            os.path.join(base_dir, 'config', 'config.csv'),
            os.path.join(base_dir, 'config.csv')
        ]
        for c in candidatos:
            if os.path.isfile(c):
                return os.path.abspath(c)

    # Se não encontrou externamente, verifica se existe empacotado no _MEIPASS
    meipass = getattr(sys, '_MEIPASS', None)
    if meipass:
        candidatos = [
            os.path.join(meipass, 'config', 'config.csv'),
            os.path.join(meipass, 'config.csv')
        ]
        for c in candidatos:
            if os.path.isfile(c):
                return os.path.abspath(c)

    return None


def obter_diretorio_dados():
    """
    Localiza a pasta 'data' nos diretórios base conhecidos.
    """
    for base_dir in obter_diretorios_base():
        if getattr(sys, '_MEIPASS', None) and base_dir == sys._MEIPASS:
            continue
        pasta = os.path.join(base_dir, 'data')
        if os.path.isdir(pasta):
            return os.path.abspath(pasta)
    return None


def obter_diretorio_saida():
    """
    Localiza ou cria a pasta 'output'.
    Prioriza uma pasta 'output' já existente na raiz do projeto ou no diretório base.
    """
    for base_dir in obter_diretorios_base():
        if getattr(sys, '_MEIPASS', None) and base_dir == sys._MEIPASS:
            continue
        pasta = os.path.join(base_dir, 'output')
        if os.path.isdir(pasta):
            return os.path.abspath(pasta)

    for base_dir in obter_diretorios_base():
        if getattr(sys, '_MEIPASS', None) and base_dir == sys._MEIPASS:
            continue
        # Se estiver dentro de dist ou bin, prefere a pasta pai (raiz do projeto)
        if os.path.basename(base_dir).lower() in ['dist', 'bin']:
            base_dir = os.path.dirname(base_dir)
        pasta = os.path.join(base_dir, 'output')
        os.makedirs(pasta, exist_ok=True)
        return os.path.abspath(pasta)

    pasta = os.path.abspath('output')
    os.makedirs(pasta, exist_ok=True)
    return pasta


def carregar_configuracao():
    """
    Carrega o arquivo config.csv procurando nos diretórios base da aplicação.
    Retorna o DataFrame de configuração com nomes de colunas normalizados ou None.
    """
    caminho = obter_caminho_config()
    if not caminho:
        return None
        
    for enc in ['utf-8-sig', 'latin1', 'utf-8', 'cp1252']:
        try:
            df_cfg = pd.read_csv(caminho, sep=';', encoding=enc)
            df_cfg.columns = [str(c).strip().lower() for c in df_cfg.columns]
            if 'descricao' in df_cfg.columns:
                return df_cfg
        except Exception:
            continue
    return None


def obter_info_configuracao():
    """
    Retorna uma tupla (caminho_arquivo, total_regras) para exibição na UI ou logs.
    """
    caminho = obter_caminho_config()
    df_cfg = carregar_configuracao()
    total = len(df_cfg) if df_cfg is not None else 0
    return caminho, total



def aplicar_depara_config(df_out):
    """
    Aplica as regras de substituição de descrição e preenchimento de colunas
    com base no mapeamento do arquivo config.csv.
    """
    df_cfg = carregar_configuracao()
    if df_cfg is None or df_cfg.empty:
        return df_out

    # Garante que as colunas esperadas do config existam
    colunas_mapa = ['nova_descricao', 'tipo', 'classe', 'frequencia', 'etiqueta']
    for col in colunas_mapa:
        if col not in df_cfg.columns:
            df_cfg[col] = ""

    df_cfg = df_cfg.fillna("")

    for _, cfg_row in df_cfg.iterrows():
        padrao = str(cfg_row['descricao']).strip()
        if not padrao:
            continue

        # Localiza linhas onde a descrição contém o padrão (case insensitive)
        mask = df_out['Descrição'].astype(str).str.contains(padrao, case=False, regex=False, na=False)

        if not mask.any():
            continue

        # Substitui a descrição por nova_descricao se fornecida
        nova_desc = str(cfg_row['nova_descricao']).strip()
        if nova_desc:
            df_out.loc[mask, 'Descrição'] = nova_desc

        # Preenche as colunas de categorização se fornecidas no config
        mapeamento_colunas = [
            ('tipo', 'Tipo'),
            ('classe', 'Classe'),
            ('frequencia', 'Frequencia'),
            ('etiqueta', 'Etiqueta')
        ]
        for col_orig, col_dest in mapeamento_colunas:
            val_cfg = str(cfg_row[col_orig]).strip()
            if val_cfg:
                df_out.loc[mask, col_dest] = val_cfg

    return df_out


def isolar_tabela_compras(raw):
    """
    Localiza o cabeçalho da tabela de compras (linha com 'Data' e 'Tipo de compra') e
    retorna apenas as linhas abaixo dele, usando essa linha como nomes das colunas.
    A posição varia conforme as seções da fatura (ex.: créditos recebidos). Se o
    cabeçalho não for encontrado, assume a linha 26 como nas faturas anteriores.
    """
    idx_cab = 25
    for i in range(len(raw)):
        celulas = [str(v).strip().lower() for v in raw.iloc[i] if pd.notnull(v)]
        if 'data' in celulas and any(c.startswith('tipo de compra') for c in celulas):
            idx_cab = i
            break

    nomes = [f'Unnamed: {n}' if pd.isnull(v) else str(v) for n, v in enumerate(raw.iloc[idx_cab])]
    df = raw.iloc[idx_cab + 1:].copy()
    df.columns = nomes
    return df


def processar_fatura(caminho_arquivo_entrada, caminho_arquivo_saida=None, root_parent=None):
    """
    Lê um arquivo de fatura (CSV ou Excel), aplica um tratamento completo e salva como CSV/TSV.

    Args:
        caminho_arquivo_entrada (str): Caminho completo para o arquivo a ser processado.
        caminho_arquivo_saida (str, opcional): Caminho completo onde o arquivo tratado será salvo.
                                              Se None, usa a pasta 'output' resolvida automaticamente.
        root_parent: Janela pai para diálogos modais do Tkinter.

    Returns:
        tuple: (df_out, num_registros) ou (None, 0) em caso de erro/cancelamento.
    """
    if not caminho_arquivo_saida:
        nome_arquivo = os.path.basename(caminho_arquivo_entrada)
        nome_base, _ = os.path.splitext(nome_arquivo)
        pasta_saida = obter_diretorio_saida()
        caminho_arquivo_saida = os.path.join(pasta_saida, f"{nome_base}_tratado.csv")

    fonte = obter_stream_ou_caminho(caminho_arquivo_entrada, root_parent=root_parent)
    if fonte is None:
        return None, 0

    try:
        # Tenta ler o arquivo como Excel, sem cabeçalho (a posição da tabela varia entre faturas)
        df = pd.read_excel(fonte, header=None)
    except Exception as e_excel:
        # Se falhar, tenta ler como CSV
        try:
            df = pd.read_csv(caminho_arquivo_entrada, header=None)
        except Exception as e_csv:
            raise RuntimeError(f"Erro ao ler o arquivo {os.path.basename(caminho_arquivo_entrada)}: {e_excel} | {e_csv}")

    df = isolar_tabela_compras(df)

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

    # 8. Formata a coluna de valor para número decimal e calcula o preço total para compras parceladas
    # Converte apenas textos; valores já numéricos são preservados
    df['Valor'] = df['Valor'].apply(
        lambda v: re.sub(r'[^\d,]', '', v).replace(',', '.') if isinstance(v, str) else v
    )

    df['Valor'] = pd.to_numeric(df['Valor'], errors='coerce')
    df.dropna(subset=['Valor'], inplace=True)  # Remove linhas onde o valor não pôde ser convertido

    def calcular_valor_total(row):
        if pd.notnull(row['total_parcelas']) and row['total_parcelas'] > 1:
            return round(row['Valor'] * row['total_parcelas'], 2)
        return row['Valor']

    # 9. Monta a estrutura final das colunas para automação e Google Sheets:
    # Descrição, Tipo, Valor, Forma, Parcelas, Status, Data, Classe, Frequencia, Etiqueta
    def obter_total_parcelas(row):
        if pd.notnull(row['total_parcelas']):
            return int(row['total_parcelas'])
        return 1

    df_out = pd.DataFrame({
        'Descrição': df['Descricao'],
        'Tipo': "",
        'Valor': df.apply(calcular_valor_total, axis=1),
        'Forma': "BTG",
        'Parcelas': df.apply(obter_total_parcelas, axis=1),
        'Status': "Pendente",
        'Data': df['Data'],
        'Classe': "",
        'Frequencia': "",
        'Etiqueta': ""
    })

    # 10. Aplica as regras de De/Para e categorização do config.csv
    df_out = aplicar_depara_config(df_out)

    # Salva o arquivo de saída em formato TSV com vírgula decimal
    os.makedirs(os.path.dirname(caminho_arquivo_saida), exist_ok=True)
    df_out.to_csv(caminho_arquivo_saida, index=False, sep='\t', decimal=',', lineterminator='\n')
    
    return df_out, len(df_out)
