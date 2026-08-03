import os
import io
import msoffcrypto
from tkinter import simpledialog, messagebox


def obter_stream_ou_caminho(caminho_arquivo, root_parent=None):
    """
    Verifica se o arquivo Excel está protegido por senha.
    Se estiver, exibe uma interface gráfica para solicitar a senha do usuário
    e retorna um BytesIO com o conteúdo descriptografado.
    """
    if not caminho_arquivo.lower().endswith(('.xlsx', '.xls')):
        return caminho_arquivo

    try:
        f = open(caminho_arquivo, "rb")
        office_file = msoffcrypto.OfficeFile(f)
        
        if not office_file.is_encrypted():
            f.close()
            return caminho_arquivo
        
        nome_arquivo = os.path.basename(caminho_arquivo)
        
        while True:
            senha = simpledialog.askstring(
                title="Arquivo Protegido por Senha",
                prompt=f"O arquivo '{nome_arquivo}' está protegido por senha.\nPor favor, digite a senha:",
                show="*",
                parent=root_parent
            )
            
            if senha is None:
                f.close()
                return None
            
            try:
                decrypted_stream = io.BytesIO()
                office_file.load_key(password=senha)
                office_file.decrypt(decrypted_stream)
                decrypted_stream.seek(0)
                f.close()
                return decrypted_stream
            except msoffcrypto.exceptions.InvalidPasswordError:
                messagebox.showerror(
                    title="Senha Incorreta",
                    message="A senha digitada está incorreta. Tente novamente.",
                    parent=root_parent
                )
            except Exception as err:
                messagebox.showerror(
                    title="Erro ao Descriptografar",
                    message=f"Erro ao descriptografar o arquivo: {err}",
                    parent=root_parent
                )
                f.close()
                return None
    except Exception:
        return caminho_arquivo
