# funcoes/progresso.py
from tkinter import filedialog
import customtkinter as ctk
import threading

def processar_com_spinner(botao, funcao_processamento, *args):
    botao.place_forget()

    frame_barra = ctk.CTkFrame(botao.master, fg_color="transparent")
    frame_barra.place(x=botao.winfo_x(), y=botao.winfo_y())

    barra = ctk.CTkProgressBar(frame_barra, mode="determinate", width=botao.winfo_width() - 50)
    barra.pack(side="left", fill="x", expand=True)

    label_pct = ctk.CTkLabel(frame_barra, text="0%", font=("Arial", 12, "bold"))
    label_pct.pack(side="left", padx=(10, 0))

    if funcao_processamento.__name__ == "selecionar_pasta" or funcao_processamento.__name__ == "mapeamento_tributario":
        pasta = filedialog.askdirectory()
        if not pasta:
            frame_barra.destroy()
            botao.place(x=botao.winfo_x(), y=botao.winfo_y())
            return
        args = (pasta,)

    def worker():
        total = 100
        def atualizar_progresso(atual, total_local):
            progresso = min(1.0, atual / total_local)
            barra.set(progresso)
            label_pct.configure(text=f"{int(progresso * 100)}%")
            barra.update()

        try:
            funcao_processamento(*args, atualizar_progresso=atualizar_progresso)
        finally:
            barra.set(1.0)
            label_pct.configure(text="100%")
            frame_barra.destroy()
            botao.place(x=botao.winfo_x(), y=botao.winfo_y())

    threading.Thread(target=worker).start()