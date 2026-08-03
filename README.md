# Tratador de Fatura BTG Pactual

Aplicação em Python com Interface Gráfica (GUI) para leitura, tratamento, categorização automática e formatação de faturas em cartão de crédito exportadas pelo banco BTG Pactual.

---

## 🚀 Funcionalidades

- **Leitura de Arquivos Protegidos**: Suporte automático a arquivos Excel (`.xlsx`) protegidos por senha via pop-up com descriptografia segura em memória.
- **Identificação Automática da Tabela**: Localização e leitura dos lançamentos a partir da **Linha 26, Coluna B** da fatura.
- **Filtragem Inteligente de Parcelas**:
  - Filtra apenas registros originados na fatura atual (**1ª Parcela `1/N`** ou **Compras à vista `1/1`**).
  - Remove automaticamente cobranças de parcelas anteriores (ex: 2ª parcela em diante).
- **Cálculo do Valor Total**: Para compras parceladas, multiplica automaticamente o valor da parcela pelo número total de parcelas, registrando o valor total da compra.
- **Categorização e De/Para Automático (`config.csv`)**:
  - Lê o arquivo `config/config.csv` para renomear estabelecimentos (`nova_descricao`) e preencher automaticamente as colunas `Tipo`, `Classe`, `Frequencia` e `Etiqueta`.
- **Interface Gráfica e Cópia para Google Sheets**:
  - Seleção de arquivos via Explorador do Windows.
  - Botão de **1-Clique para Copiar para o Google Sheets** (sem cabeçalho e sem linhas em branco duplas).

---

## 📁 Estrutura do Projeto

```
tratar-fatura-btg/
├── config/
│   └── config.csv             # Arquivo de regras De/Para e categorização automática
├── data/                      # Pasta para colocar as faturas (.xlsx / .csv)
├── output/                    # Pasta onde os arquivos CSV/TSV tratados são salvos
├── dist/
│   └── TratadorFaturaBTG.exe  # Executável autônomo para Windows
├── crypto_utils.py            # Módulo de descriptografia e segurança do Excel
├── processor.py               # Módulo de regras de negócio e tratamento de dados
├── ui.py                      # Módulo da interface gráfica (Tkinter)
├── main.py                    # Ponto de entrada principal
└── pyproject.toml             # Configurações de dependências (uv)
```

---

## 📋 Como Executar via Código (Desenvolvimento)

Caso tenha o Python e o `uv` instalados na sua máquina:

```bash
# Executa a aplicação diretamente
uv run main.py
```

---

## 🛠️ Passo a Passo para Gerar o Arquivo Executável (`.exe`) Atualizado

Para compilar o código em um arquivo executável autônomo (que roda em qualquer computador sem precisar do Python instalado):

### 1. Certifique-se de que o PyInstaller está instalado no ambiente
```bash
uv add --dev pyinstaller
```

### 2. Execute o comando de compilação
```bash
uv run pyinstaller --noconsole --onefile --name "TratadorFaturaBTG" main.py
```

- `--noconsole`: Oculta a janela preta de terminal do Windows.
- `--onefile`: Junta a aplicação inteira em um único arquivo executável.
- `--name "TratadorFaturaBTG"`: Define o nome do executável.

### 3. Localização do arquivo compilado
O novo arquivo gerado estará disponível na pasta:
```
dist/TratadorFaturaBTG.exe
```

---

## ⚙️ Mapeamento Personalizado (`config/config.csv`)

O arquivo `config/config.csv` utiliza o separador ponto e vírgula (`;`) com as seguintes colunas:

```csv
descricao;nova_descricao;tipo;classe;frequencia;etiqueta
Drogasil;Farmacia;Saúde;Essencial;Recorrente;
```

Sempre que uma compra contiver `Drogasil` no nome, o sistema substituirá a descrição por `Farmacia` e preencherá automaticamente as colunas `Tipo`, `Classe` e `Frequencia`.
