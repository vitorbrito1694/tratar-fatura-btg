import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from processor import processar_fatura


class AppFaturaBTG(tk.Tk):
    """
    Interface gráfica principal em Tkinter para tratamento de faturas BTG.
    """
    def __init__(self):
        super().__init__()
        self.title("Extrator de Faturas BTG")
        self.geometry("560x370")
        self.resizable(False, False)

        # Configura tema e estilo
        self.style = ttk.Style(self)
        self.style.theme_use('clam')
        
        bg_color = "#f5f6f8"
        self.configure(bg=bg_color)
        
        self.conteudo_tsv_copia = None
        
        self._criar_widgets()
        self._buscar_arquivo_padrao()

    def _criar_widgets(self):
        # Frame Principal
        main_frame = ttk.Frame(self, padding="20 20 20 20")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # Título
        lbl_titulo = ttk.Label(
            main_frame, 
            text="Tratador de Faturas BTG", 
            font=("Segoe UI", 16, "bold")
        )
        lbl_titulo.pack(anchor="w", pady=(0, 5))

        lbl_subtitulo = ttk.Label(
            main_frame, 
            text="Selecione o arquivo da fatura para extrair as despesas formatadas.",
            font=("Segoe UI", 9)
        )
        lbl_subtitulo.pack(anchor="w", pady=(0, 20))

        # Seção Seleção de Arquivo
        lbl_arquivo = ttk.Label(main_frame, text="Arquivo de Fatura:", font=("Segoe UI", 9, "bold"))
        lbl_arquivo.pack(anchor="w", pady=(0, 5))

        file_frame = ttk.Frame(main_frame)
        file_frame.pack(fill=tk.X, pady=(0, 15))

        self.ent_caminho = ttk.Entry(file_frame, font=("Segoe UI", 9))
        self.ent_caminho.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))

        btn_procurar = ttk.Button(file_frame, text="Procurar...", command=self._selecionar_arquivo)
        btn_procurar.pack(side=tk.RIGHT)

        # Botão Extrair
        self.btn_extrair = ttk.Button(
            main_frame, 
            text="⚡ Extrair novas despesas", 
            command=self._extrair_despesas
        )
        self.btn_extrair.pack(fill=tk.X, ipady=5, pady=(0, 15))

        # Status
        self.lbl_status = ttk.Label(
            main_frame, 
            text="Aguardando seleção de arquivo...", 
            font=("Segoe UI", 9, "italic"),
            foreground="#555555"
        )
        self.lbl_status.pack(anchor="w", pady=(0, 15))

        # Separador
        ttk.Separator(main_frame, orient="horizontal").pack(fill=tk.X, pady=(0, 15))

        # Botão Copiar para Google Sheets
        self.btn_copiar = ttk.Button(
            main_frame, 
            text="📋 Copiar para GoogleSheets", 
            command=self._copiar_google_sheets,
            state=tk.DISABLED
        )
        self.btn_copiar.pack(fill=tk.X, ipady=5)

    def _buscar_arquivo_padrao(self):
        """Preenche o campo se houver arquivo na pasta 'data'."""
        pasta_dados = 'data'
        if os.path.exists(pasta_dados):
            arquivos = [os.path.join(pasta_dados, f) for f in os.listdir(pasta_dados) if f.endswith(('.xlsx', '.csv'))]
            if arquivos:
                self.ent_caminho.insert(0, os.path.abspath(arquivos[0]))
                self.lbl_status.config(text="Arquivo detectado na pasta 'data'. Clique em 'Extrair novas despesas'.")

    def _selecionar_arquivo(self):
        caminho = filedialog.askopenfilename(
            title="Selecionar Fatura BTG",
            filetypes=[("Arquivos Excel / CSV", "*.xlsx *.xls *.csv"), ("Todos os arquivos", "*.*")]
        )
        if caminho:
            self.ent_caminho.delete(0, tk.END)
            self.ent_caminho.insert(0, caminho)
            self.lbl_status.config(text="Arquivo selecionado. Clique em 'Extrair novas despesas'.")
            self.btn_copiar.config(state=tk.DISABLED)

    def _extrair_despesas(self):
        caminho_entrada = self.ent_caminho.get().strip()
        if not caminho_entrada or not os.path.exists(caminho_entrada):
            messagebox.showwarning("Arquivo Inválido", "Por favor, selecione um arquivo de fatura válido.")
            return

        self.lbl_status.config(text="Processando fatura...", foreground="#0055aa")
        self.update_idletasks()

        nome_arquivo = os.path.basename(caminho_entrada)
        nome_base, _ = os.path.splitext(nome_arquivo)
        caminho_saida = os.path.join('output', f"{nome_base}_tratado.csv")

        try:
            df_out, total = processar_fatura(caminho_entrada, caminho_saida, root_parent=self)
            if df_out is None:
                self.lbl_status.config(text="Processamento cancelado.", foreground="#cc0000")
                return

            # Gera string TSV para cópia no clipboard (sem cabeçalho, com quebra de linha \n normalizada)
            self.conteudo_tsv_copia = df_out.to_csv(index=False, header=False, sep='\t', decimal=',', lineterminator='\n')
            
            self.lbl_status.config(
                text=f"✔ Sucesso! {total} despesas extraídas e salvas em 'output/'.", 
                foreground="#008800"
            )
            self.btn_copiar.config(state=tk.NORMAL)
            messagebox.showinfo("Sucesso", f"Processamento concluído com sucesso!\n\n{total} novas despesas foram extraídas.")

        except Exception as e:
            self.lbl_status.config(text="Erro ao processar arquivo.", foreground="#cc0000")
            messagebox.showerror("Erro", f"Ocorreu um erro ao processar o arquivo:\n\n{e}")

    def _copiar_google_sheets(self):
        if not self.conteudo_tsv_copia:
            messagebox.showwarning("Aviso", "Nenhum dado processado disponível para cópia.")
            return

        try:
            # Normaliza as quebras de linha para evitar que o Tkinter adicione \r\n duplicados no Windows Clipboard
            texto_limpo = self.conteudo_tsv_copia.replace('\r\n', '\n')
            
            self.clipboard_clear()
            self.clipboard_append(texto_limpo)
            self.update()
            
            self.lbl_status.config(
                text="✔ Dados copiados! Vá para o Google Sheets e pressione Ctrl+V.", 
                foreground="#008800"
            )
            messagebox.showinfo(
                "Copiado com Sucesso!", 
                "Os dados foram copiados para a área de transferência!\n\nAbra o Google Sheets na célula desejada e pressione Ctrl+V."
            )
        except Exception as e:
            messagebox.showerror("Erro de Cópia", f"Não foi possível copiar os dados: {e}")
