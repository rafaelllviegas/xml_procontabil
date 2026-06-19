# main.py
import customtkinter as ctk
from funcoes.progresso import processar_com_spinner
from funcoes.processamento_difal import selecionar_pasta
from funcoes.processamento_mtc import mapeamento_tributario
from funcoes.processamento_relatorio_xml import extrair_relatorio_xml
from funcoes.processamento_segregacao import executar_segregacao
from funcoes.utilitarios import alternar_tema, abrir_instagram
from funcoes.ui_componentes import (
    criar_botao_menu,
    configurar_menu_animado,
    adicionar_rodape,
)
from config import *

# ---------- Configuração inicial ----------
ctk.set_appearance_mode("light")
ctk.set_default_color_theme("green")

janela = ctk.CTk()
janela.title("Conversor de XML para Excel")
janela.iconbitmap(resource_path("assets/icons/icon.ico"))

largura_janela = 700
altura_janela = 480
janela.geometry(f"{largura_janela}x{altura_janela}")
janela.resizable(False, False)

largura_tela = janela.winfo_screenwidth()
altura_tela = janela.winfo_screenheight()
pos_x = int((largura_tela / 2) - (largura_janela / 2))
pos_y = int((altura_tela / 2) - (altura_janela / 2))
janela.geometry(f"{largura_janela}x{altura_janela}+{pos_x}+{pos_y}")

# ---------- Frames principais ----------
topo_frame = ctk.CTkFrame(janela, height=50, fg_color="transparent")
topo_frame.pack(side="top", fill="x")

main_frame = ctk.CTkFrame(janela, fg_color="transparent")
main_frame.pack(fill="both", expand=True)

# ---------- Botão menu ----------
btn_hamburger = ctk.CTkButton(
    topo_frame,
    text="",
    image=icone_bars,
    width=40,
    height=40,
    fg_color="transparent",
    hover_color=("#b7ceb1", "#2b2b2b"),
    command=lambda: alternar_menu(),
)
btn_hamburger.pack(side="left", padx=(10, 5), pady=5)

titulo_app = ctk.CTkLabel(
    topo_frame, text="Conversor de XML para Excel", font=("Arial", 18, "bold")
)
titulo_app.pack(side="left", padx=5, pady=5)

# ---------- Menu lateral ----------
menu_lateral = ctk.CTkFrame(main_frame, width=200, fg_color=("#f0f0f0", "#393939"))
borda_menu = ctk.CTkFrame(main_frame, width=1, fg_color="#C0C0C0")

conteudo_frame = ctk.CTkFrame(main_frame, fg_color="transparent")
conteudo_frame.place(relwidth=1, relheight=1)

titulo_menu = ctk.CTkLabel(
    menu_lateral, text_color="black", text="Menu", font=("Arial", 16, "bold")
)
titulo_menu.pack(pady=10)

ctk.CTkFrame(menu_lateral, height=1, fg_color=("gray70", "gray30")).pack(
    fill="x", padx=10, pady=(0, 10)
)

# ---------- Abas ----------
aba_inicio = ctk.CTkFrame(conteudo_frame)
ctk.CTkLabel(
    aba_inicio,
    text="Bem-vindo ao Conversor de XML para Excel!",
    font=("Arial", 18, "bold"),
).pack(expand=True)

# DIFAL
aba_xml = ctk.CTkFrame(conteudo_frame)
ctk.CTkLabel(aba_xml, text="Selecione a pasta para o cálculo de DIFAL.", font=("Arial", 16, "bold"), pady=20).pack()
botao_xml = ctk.CTkButton(
    aba_xml, text="Selecionar Pasta", height=45, width=180,
    font=("Arial", 16, "bold"), fg_color="#1f6f3c", corner_radius=20,
    command=lambda: processar_com_spinner(botao_xml, selecionar_pasta),
)
botao_xml.place(relx=0.5, rely=0.5, anchor="center")

# MTC
aba_extra = ctk.CTkFrame(conteudo_frame)
ctk.CTkLabel(aba_extra, text="Selecione a pasta para o Mapeamento Tributário das Compras.", font=("Arial", 16, "bold"), pady=20).pack()
botao_extra = ctk.CTkButton(
    aba_extra, text="Selecionar Pasta", height=45, width=180,
    font=("Arial", 16, "bold"), fg_color="#1f6f3c", corner_radius=20,
    command=lambda: processar_com_spinner(botao_extra, mapeamento_tributario),
)
botao_extra.place(relx=0.5, rely=0.5, anchor="center")

# RELATÓRIO XML
aba_relatorio = ctk.CTkFrame(conteudo_frame)
ctk.CTkLabel(aba_relatorio, text="Gerar Relatório a partir do XML da NF-e.", font=("Arial", 16, "bold"), pady=20).pack()
botao_relatorio = ctk.CTkButton(
    aba_relatorio, text="Selecionar Pasta", height=45, width=180,
    font=("Arial", 16, "bold"), fg_color="#1f6f3c", corner_radius=20,
    command=lambda: processar_com_spinner(botao_relatorio, extrair_relatorio_xml),
)
botao_relatorio.place(relx=0.5, rely=0.5, anchor="center")

# ═══════════════════════════════════════════════════════════════
# NOVA ABA — SEGREGAÇÃO
# ═══════════════════════════════════════════════════════════════
aba_segregacao = ctk.CTkFrame(conteudo_frame)

# ── Título ──────────────────────────────────────────────────────
ctk.CTkLabel(
    aba_segregacao,
    text="Segregação de XMLs",
    font=("Arial", 16, "bold"),
).pack(pady=(12, 2))

ctk.CTkLabel(
    aba_segregacao,
    text="Selecione os critérios para remoção de XMLs da pasta:",
    font=("Arial", 12),
    text_color=("gray40", "gray70"),
).pack(pady=(0, 8))

# ── Separador ───────────────────────────────────────────────────
ctk.CTkFrame(aba_segregacao, height=1, fg_color=("gray80", "gray30")).pack(fill="x", padx=30, pady=(0, 10))

# ── Variáveis de controle ────────────────────────────────────────
var_nao_autorizada = ctk.BooleanVar(value=False)
var_sem_ie         = ctk.BooleanVar(value=False)
var_com_ie         = ctk.BooleanVar(value=False)

# ── Frame das opções ─────────────────────────────────────────────
frame_opcoes = ctk.CTkFrame(aba_segregacao, fg_color="transparent")
frame_opcoes.pack(padx=40, fill="x")


def criar_linha_opcao(parent, texto, descricao, variavel):
    frame_linha = ctk.CTkFrame(parent, fg_color=("gray95", "gray20"), corner_radius=8)
    frame_linha.pack(fill="x", pady=3)

    frame_interno = ctk.CTkFrame(frame_linha, fg_color="transparent")
    frame_interno.pack(fill="x", padx=12, pady=6)

    cb = ctk.CTkCheckBox(
        frame_interno,
        text=texto,
        variable=variavel,
        font=("Arial", 13, "bold"),
        checkbox_width=20,
        checkbox_height=20,
        fg_color="#1f6f3c",
        hover_color="#2d9e57",
    )
    cb.pack(anchor="w")

    ctk.CTkLabel(
        frame_interno,
        text=descricao,
        font=("Arial", 11),
        text_color=("gray45", "gray65"),
        wraplength=500,
        justify="left",
    ).pack(anchor="w", padx=28)


criar_linha_opcao(
    frame_opcoes,
    "Remover notas NÃO autorizadas",
    "Remove XMLs cuja coluna 'Status' não contém 'Autorizacao de uso da NF-e'.",
    var_nao_autorizada,
)
criar_linha_opcao(
    frame_opcoes,
    "Remover notas SEM Inscrição Estadual",
    "Remove XMLs cuja coluna 'IE Dest' (coluna G) estiver vazia.",
    var_sem_ie,
)
criar_linha_opcao(
    frame_opcoes,
    "Remover notas COM Inscrição Estadual",
    "Remove XMLs cuja coluna 'IE Dest' (coluna G) estiver preenchida.",
    var_com_ie,
)

# ── Separador ───────────────────────────────────────────────────
ctk.CTkFrame(aba_segregacao, height=1, fg_color=("gray80", "gray30")).pack(fill="x", padx=30, pady=(10, 8))

# ── Botão executar (via place igual às outras abas) ──────────────
def iniciar_segregacao():
    if not any([var_nao_autorizada.get(), var_sem_ie.get(), var_com_ie.get()]):
        from tkinter import messagebox as mb
        mb.showwarning("Atenção", "Selecione pelo menos uma opção antes de continuar.")
        return

    if var_sem_ie.get() and var_com_ie.get():
        from tkinter import messagebox as mb
        mb.showwarning(
            "Atenção",
            "Você marcou 'Remover SEM IE' e 'Remover COM IE' ao mesmo tempo.\n"
            "Isso removeria todas as notas. Desmarque uma das opções.",
        )
        return

    from tkinter import filedialog as fd
    caminho_excel = fd.askopenfilename(
        title="Selecione o arquivo Excel (Relatório XML)",
        filetypes=[("Arquivos Excel", "*.xlsx *.xls")],
    )
    if not caminho_excel:
        return

    pasta_xmls = fd.askdirectory(title="Selecione a pasta com os arquivos XML")
    if not pasta_xmls:
        return

    def _executar(atualizar_progresso=None):
        executar_segregacao(
            remover_nao_autorizadas=var_nao_autorizada.get(),
            remover_sem_ie=var_sem_ie.get(),
            remover_com_ie=var_com_ie.get(),
            caminho_excel=caminho_excel,
            pasta_xmls=pasta_xmls,
            atualizar_progresso=atualizar_progresso,
        )

    processar_com_spinner(botao_segregacao, _executar)

# ── Frame posicionador — igual ao padrão das outras abas ─────────
frame_btn_seg = ctk.CTkFrame(aba_segregacao, fg_color="transparent")
frame_btn_seg.pack(fill="x", expand=True)

botao_segregacao = ctk.CTkButton(
    frame_btn_seg,
    text="Selecionar Excel e Pasta de XMLs",
    height=42,
    width=260,
    font=("Arial", 14, "bold"),
    fg_color="#1f6f3c",
    corner_radius=20,
    command=iniciar_segregacao,
)
botao_segregacao.place(relx=0.5, rely=0.5, anchor="center")
# ═══════════════════════════════════════════════════════════════


# ---------- Controle de botões ----------
botao_ativo = None


def destacar_botao(ativo):
    global botao_ativo
    modo = ctk.get_appearance_mode()
    cor_fundo_ativo = "black" if modo == "light" else "#1f6f3c"

    for btn in [botao_inicio, botao_difal, botao_mtc, botao_relatorio_menu, botao_segregacao_menu]:
        btn.configure(fg_color="transparent", text_color=("black", "white"))

    ativo.configure(fg_color=cor_fundo_ativo, text_color="white")
    botao_ativo = ativo


def mostrar_aba(aba, botao):
    for widget in conteudo_frame.winfo_children():
        widget.place_forget()
    aba.place(relwidth=1, relheight=1)
    destacar_botao(botao)


def atualizar_cores_menu():
    modo = ctk.get_appearance_mode()
    cor_fundo_ativo = "black" if modo == "light" else "#1f6f3c"

    for btn in [botao_inicio, botao_difal, botao_mtc, botao_relatorio_menu, botao_segregacao_menu]:
        if btn != botao_ativo:
            btn.configure(fg_color="transparent", text_color=("black", "white"))

    if botao_ativo:
        botao_ativo.configure(fg_color=cor_fundo_ativo, text_color="#ffffff")

    titulo_menu.configure(text_color=("black", "white"))


# ---------- Tema ----------
from PIL import Image


def animar_icone(botao, imagem_ctk):
    imagem_pil = imagem_ctk._light_image
    tamanho = imagem_ctk._size

    def girar_passo(passo=0):
        if passo < 10:
            img_rot = imagem_pil.rotate(36 * passo)
            img_temp = ctk.CTkImage(light_image=img_rot, size=tamanho)
            botao.configure(image=img_temp)
            botao.after(20, lambda: girar_passo(passo + 1))

    girar_passo()


def alternar_tema_custom():
    modo_atual = ctk.get_appearance_mode()
    tema_escuro = modo_atual == "dark"
    imagem_base = icone_sun if not tema_escuro else icone_moon
    animar_icone(botao_tema, imagem_base)
    botao_tema.after(200, lambda: alternar_tema(botao_tema))
    botao_tema.after(400, atualizar_cores_menu)


botao_tema = ctk.CTkButton(
    topo_frame,
    image=icone_moon if ctk.get_appearance_mode() == "light" else icone_sun,
    text="",
    width=40,
    height=40,
    command=alternar_tema_custom,
    fg_color="transparent",
    hover_color=("#b7ceb1", "#2b2b2b"),
)
botao_tema.pack(side="right", padx=10, pady=5)

# ---------- Botões menu ----------
botao_inicio = criar_botao_menu(
    menu_lateral, "Início", lambda: mostrar_aba(aba_inicio, botao_inicio), ""
)
botao_inicio.configure(image=icone_inicio, compound="left")
botao_inicio.pack(pady=3, fill="x", padx=10)

botao_difal = criar_botao_menu(
    menu_lateral, "Cálculo DIFAL", lambda: mostrar_aba(aba_xml, botao_difal), ""
)
botao_difal.configure(image=icone_difal, compound="left")
botao_difal.pack(pady=3, fill="x", padx=10)

botao_mtc = criar_botao_menu(
    menu_lateral, "Mapeamento Tributário", lambda: mostrar_aba(aba_extra, botao_mtc), ""
)
botao_mtc.configure(image=icone_mtc, compound="left")
botao_mtc.pack(pady=3, fill="x", padx=10)

botao_relatorio_menu = criar_botao_menu(
    menu_lateral, "Relatório XML",
    lambda: mostrar_aba(aba_relatorio, botao_relatorio_menu), ""
)
botao_relatorio_menu.configure(image=icone_relatorio, compound="left")
botao_relatorio_menu.pack(pady=3, fill="x", padx=10)

# ── Novo botão Segregação ────────────────────────────────────────
botao_segregacao_menu = criar_botao_menu(
    menu_lateral, "Segregação",
    lambda: mostrar_aba(aba_segregacao, botao_segregacao_menu), ""
)
botao_segregacao_menu.configure(image=icone_relatorio, compound="left")  # reutiliza ícone report; troque se tiver outro
botao_segregacao_menu.pack(pady=3, fill="x", padx=10)
# ────────────────────────────────────────────────────────────────

ctk.CTkFrame(menu_lateral, height=1, fg_color=("gray70", "gray30")).pack(
    fill="x", padx=10, pady=10
)

ctk.CTkLabel(menu_lateral, text=f"Versão {versao}", font=("Arial", 10)).pack(
    side="bottom", pady=10
)

# ---------- Menu animado ----------
alternar_menu = configurar_menu_animado(janela, menu_lateral, borda_menu)


def fechar_menu_fora(event):
    if menu_lateral.winfo_ismapped():
        x, y = event.x_root, event.y_root
        mx1 = menu_lateral.winfo_rootx()
        my1 = menu_lateral.winfo_rooty()
        mx2 = mx1 + menu_lateral.winfo_width()
        my2 = my1 + menu_lateral.winfo_height()
        if not (mx1 <= x <= mx2 and my1 <= y <= my2):
            bx1 = btn_hamburger.winfo_rootx()
            by1 = btn_hamburger.winfo_rooty()
            bx2 = bx1 + btn_hamburger.winfo_width()
            by2 = by1 + btn_hamburger.winfo_height()
            if not (bx1 <= x <= bx2 and by1 <= y <= by2):
                alternar_menu()


janela.bind("<Button-1>", fechar_menu_fora)

# ---------- Rodapé ----------
for aba in [aba_inicio, aba_xml, aba_extra, aba_relatorio, aba_segregacao]:
    adicionar_rodape(aba, abrir_instagram)

# ---------- Execução ----------
mostrar_aba(aba_inicio, botao_inicio)
atualizar_cores_menu()
janela.mainloop()