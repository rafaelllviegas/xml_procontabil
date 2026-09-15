# funcoes/utilitarios.py
import webbrowser
from openpyxl.styles import Font
import customtkinter as ctk
from config import *

tema_escuro = False


def sanitizar_nome_arquivo(nome):
    """Remove caracteres invalidos para nomes de arquivo no Windows."""
    if not nome:
        return "EMPRESA_DESCONHECIDA"
    caracteres_invalidos = '<>:"/\|?*'
    for ch in caracteres_invalidos:
        nome = nome.replace(ch, "")
    nome = "".join(c for c in nome if ord(c) >= 32)
    nome = nome.strip().strip(".")
    return nome if nome else "EMPRESA_DESCONHECIDA"


# ----------------------- Rodapé -----------------------
def rodape(wb, ws, caminho_excel):
    for ws in wb.worksheets:
        ultima = ws.max_row + 2
        ws[f"A{ultima}"] = "Desenvolvido por Rafael Viegas"
        ws[f"A{ultima}"].font = Font(bold=True, color="0000FF", underline="single")
        ws[f"A{ultima}"].hyperlink = "https://www.instagram.com/rafaellviegas/?hl=pt-br"
        ws[f"A{ultima+1}"] = f"Versão {versao}"
        ws[f"A{ultima+1}"].font = Font(bold=True)
    wb.save(caminho_excel)

# ----------------------- Tema -----------------------
def alternar_tema(botao=None):
    global tema_escuro
    tema_escuro = not tema_escuro
    modo = "dark" if tema_escuro else "light"
    ctk.set_appearance_mode(modo)

    if botao:
        # Força a atualização da UI antes de trocar o ícone
        botao.after(100, lambda: botao.configure(
            image=icone_moon if tema_escuro else icone_sun
        ))

# ----------------------- Instagram -----------------------
def abrir_instagram(event=None):
    webbrowser.open_new("https://www.instagram.com/rafaellviegas")
