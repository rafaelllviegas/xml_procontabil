# config.py
from PIL import Image
import customtkinter as ctk
import sys, os

versao = "2.4.5"

#--------------------------------------------------

def resource_path(relative_path):
    """Retorna o caminho absoluto, mesmo dentro do .exe"""
    try:
        base_path = sys._MEIPASS  # usado pelo PyInstaller
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

# ---------- Carregar ícones ----------
icone_inicio = ctk.CTkImage(
    light_image=Image.open(resource_path("assets/icons/house.png")),
    dark_image=Image.open(resource_path("assets/icons/house.png")),
    size=(20, 20)
)

icone_difal = ctk.CTkImage(
    light_image=Image.open(resource_path("assets/icons/analytics.png")),
    dark_image=Image.open(resource_path("assets/icons/analytics.png")),
    size=(20, 20)
) 

icone_mtc = ctk.CTkImage(
    light_image=Image.open(resource_path("assets/icons/folder.png")),
    dark_image=Image.open(resource_path("assets/icons/folder.png")),
    size=(20, 20)
)

icone_relatorio = ctk.CTkImage(
    light_image=Image.open(resource_path("assets/icons/report.png")),
    dark_image=Image.open(resource_path("assets/icons/report.png")),
    size=(20, 20)
)

icone_moon = ctk.CTkImage(
        light_image=Image.open(resource_path("assets/icons/moon.png")),
        dark_image=Image.open(resource_path("assets/icons/moon.png")),
        size=(20, 20)
)
icone_sun = ctk.CTkImage(
        light_image=Image.open(resource_path("assets/icons/sun.png")),
        dark_image=Image.open(resource_path("assets/icons/sun.png")),
        size=(20, 20)
)

# ---------- Ícones Tema ----------
icone_tema = ctk.CTkImage(
    light_image=Image.open(resource_path("assets/icons/sun.png")), 
    dark_image=Image.open(resource_path("assets/icons/moon.png")), 
    size=(24, 24)
)

# ---------- Ícone do Menu ----------
icone_bars = ctk.CTkImage(
    light_image=Image.open(resource_path("assets/icons/bars.png")),
    dark_image=Image.open(resource_path("assets/icons/bars.png")),
    size=(24, 24)  # tamanho do ícone no botão
)