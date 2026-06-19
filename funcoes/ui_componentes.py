# funcoes/ui_componentes.py
import customtkinter as ctk

# ---------- Função para criar botões do menu ----------
def criar_botao_menu(menu_lateral, texto, comando, emoji):
    modo = ctk.get_appearance_mode()
    # Define cor do texto inicial
    cor_texto = "#1f6f3c" if modo == "light" else "#ffffff"
    return ctk.CTkButton(
        menu_lateral,
        text=f"{emoji}  {texto}",
        command=comando,
        fg_color="transparent",          # fundo transparente inicialmente
        hover_color=("#b7ceb1", "#2b2b2b"),
        anchor="w",
        corner_radius=8,
        height=35,
        font=("Arial", 13, "bold"),
        text_color=cor_texto
    )

# ---------- Funções do menu animado ----------
def configurar_menu_animado(janela, menu_lateral, borda_menu):
    estado = {"menu_visivel": False, "menu_atual": 0, "animando": False}
    menu_largura = 200

    def deslizar_menu(atual, alvo, passo):
        if (passo > 0 and atual >= alvo) or (passo < 0 and atual <= alvo):
            estado["menu_atual"] = alvo
            if alvo == 0:
                menu_lateral.place_forget()
                borda_menu.place_forget()
                estado["menu_visivel"] = False
            else:
                estado["menu_visivel"] = True
            estado["animando"] = False
            return
        estado["menu_atual"] = atual + passo
        menu_lateral.configure(width=estado["menu_atual"])
        borda_menu.configure(width=1 if estado["menu_atual"] > 0 else 0)
        janela.after(10, lambda: deslizar_menu(estado["menu_atual"], alvo, passo))

    def alternar_menu():
        if estado["animando"]:
            return
        estado["animando"] = True
        if estado["menu_visivel"]:
            deslizar_menu(estado["menu_atual"], 0, -20)
        else:
            menu_lateral.place(x=0, y=0, relheight=1)
            borda_menu.place(x=0, y=0, relheight=1)
            menu_lateral.tkraise()
            borda_menu.tkraise()
            deslizar_menu(estado["menu_atual"], menu_largura, 20)

    return alternar_menu

# ---------- Função de adicionar rodapé ----------
def adicionar_rodape(aba, abrir_instagram):
    rodape_frame = ctk.CTkFrame(aba, fg_color="transparent")
    rodape_frame.pack(side="bottom", fill="x", pady=10)

    rodape_central = ctk.CTkFrame(rodape_frame, fg_color="transparent")
    rodape_central.pack(expand=True)

    ctk.CTkLabel(rodape_central, text="Desenvolvido por ", font=("Arial", 12), fg_color="transparent").pack(side="left")
    label_link = ctk.CTkLabel(
        rodape_central,
        text="Rafael Viegas",
        font=("Arial", 12, "bold"),
        cursor="hand2",
        fg_color="transparent",
        text_color=("black", "white")  # cor do link no tema claro
    )
    label_link.pack(side="left")
    label_link.bind("<Button-1>", abrir_instagram)
