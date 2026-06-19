# XMLparaExcel9.py
import os
import xml.etree.ElementTree as ET
import pandas as pd
from tkinter import filedialog, messagebox
from datetime import datetime
import webbrowser
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
import customtkinter as ctk
import threading
import time

versao = "2.2.004"

#----------------------Logs----------------------
def registrar_log(pasta, erros, tipo_processamento, nome_empresa_xml, total_xmls=0, total_produtos=0):
    agora = datetime.now().strftime("%d-%m-%Y %H-%M")
    sucesso = total_xmls - len(erros) if total_xmls else "N/D"

    nome_log = f"{tipo_processamento} - {nome_empresa_xml} {agora}.txt"
    caminho_log = os.path.join(pasta, nome_log)

    with open(caminho_log, "w", encoding="utf-8") as log:
        log.write("===========================================\n")
        log.write(f"📅 Log de processamento - {agora}\n")
        log.write(f"🧩 Versão do sistema: {versao}\n")
        log.write("===========================================\n\n")
        log.write(f"🏢 Empresa: {nome_empresa_xml}\n\n")
        log.write(f"📦 Total de XMLs processados: {total_xmls}\n")
        log.write(f"✅ Sucesso: {sucesso}\n")
        log.write(f"❌ Erros: {len(erros)}\n\n")
        log.write(f"🛒 Total de produtos processados: {total_produtos}\n\n")
        if erros:
            log.write("⚠️  Lista de arquivos com erro:\n")
            for erro in erros:
                log.write(f"   - {erro}\n")
        else:
            log.write("✅ Nenhum erro encontrado nos XMLs.\n")

    return caminho_log

#------------------BARRA DE PROGRESSO------------------

def processar_com_spinner(botao, funcao_processamento, *args):
    botao.place_forget()

    frame_barra = ctk.CTkFrame(botao.master, fg_color="transparent")
    frame_barra.place(x=botao.winfo_x(), y=botao.winfo_y())

    barra = ctk.CTkProgressBar(frame_barra, mode="determinate", width=botao.winfo_width() - 50)
    barra.pack(side="left", fill="x", expand=True)

    label_pct = ctk.CTkLabel(frame_barra, text="0%", font=("Arial", 12, "bold"))
    label_pct.pack(side="left", padx=(10, 0))

    # --- MOVA O SELECIONAR PASTA PARA AQUI ---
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

# ----------------------- FUNÇÃO 1: Cálculo DIFAL -----------------------
def selecionar_pasta(pasta, atualizar_progresso=None):


    xml_files = [f for f in os.listdir(pasta) if f.lower().endswith(".xml")]
    erros = []
    if not xml_files:
        messagebox.showwarning("Aviso", "Nenhum arquivo XML encontrado na pasta selecionada.")
        return

    dados = []
    nome_empresa_xml = None

    for i, xml_file in enumerate(xml_files, start=1):
        caminho = os.path.join(pasta, xml_file)
        try:
            tree = ET.parse(caminho)
            root = tree.getroot()
            ns = {'ns': 'http://www.portalfiscal.inf.br/nfe'}

            if not nome_empresa_xml:
                nome_empresa_xml = root.findtext(".//ns:dest/ns:xNome", namespaces=ns)
                if not nome_empresa_xml:
                    nome_empresa_xml = "EMPRESA_DESCONHECIDA"

            nNF = root.findtext(".//ns:nNF", namespaces=ns)
            dhEmi = root.findtext(".//ns:dhEmi", namespaces=ns)
            try:
                if dhEmi:
                    dh_parsed = datetime.fromisoformat(dhEmi)
                    dhEmi = dh_parsed.strftime("%d-%m-%Y %H:%M")
            except Exception:
                pass

            uf_emit = root.findtext(".//ns:emit/ns:enderEmit/ns:UF", namespaces=ns)

            for det in root.findall(".//ns:det", namespaces=ns):
                cEAN = det.findtext(".//ns:prod/ns:cEAN", namespaces=ns)
                xProd = det.findtext(".//ns:prod/ns:xProd", namespaces=ns)
                NCM = det.findtext(".//ns:prod/ns:NCM", namespaces=ns)
                CFOP = det.findtext(".//ns:prod/ns:CFOP", namespaces=ns)
                CST = det.findtext(".//ns:imposto//ns:ICMS//ns:CST", namespaces=ns)
                if not CST:
                    csosn_elem = det.find(".//ns:imposto//ns:ICMS/*/ns:CSOSN", namespaces=ns)
                    if csosn_elem is not None:
                        CST = csosn_elem.text
                uCom = det.findtext(".//ns:prod/ns:uCom", namespaces=ns)
                qCom = det.findtext(".//ns:prod/ns:qCom", namespaces=ns)
                vUnCom = det.findtext(".//ns:prod/ns:vUnCom", namespaces=ns)
                vProd = det.findtext(".//ns:prod/ns:vProd", namespaces=ns)

                dados.append({
                    "Numero NF": nNF,
                    "Data da Emissão": dhEmi,
                    "UF Emitente": uf_emit,
                    "Código de Barras": cEAN,
                    "Descrição do Produto": xProd,
                    "NCM": NCM,
                    "CFOP": CFOP,
                    "CST/CSOSN": CST,
                    "Unidade": uCom,
                    "Quantidade": qCom,
                    "Valor Unitário": vUnCom,
                    "Valor Total Produto": vProd,
                    "Arquivo XML": xml_file
                })

        except Exception as e:
            erros.append(f"❌ Erro ao processar {xml_file}: {e}")


        # Atualiza a barra de progresso
        if atualizar_progresso:
            atualizar_progresso(i, len(xml_files))


    if not dados:
        messagebox.showwarning("Aviso", "Nenhum dado válido encontrado nos arquivos XML.")
        return

    df = pd.DataFrame(dados)
    for col in ["Valor Unitário", "Valor Total Produto", "Quantidade"]:
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip().str.replace(",", ".", regex=False)
            df[col] = pd.to_numeric(df[col], errors="coerce")

    prefixo = "DIFAL"
    agora = datetime.now().strftime("%d-%m-%Y %H-%M")
    caminho_excel = os.path.join(pasta, f"{prefixo} - {nome_empresa_xml} {agora}.xlsx")

    df.to_excel(caminho_excel, index=False)

    wb = load_workbook(caminho_excel)
    ws = wb.active
    ws.insert_rows(1, 2)
    ws["K1"] = "=SUBTOTAL(109,K4:K1048576)"
    ws["L1"] = "=SUBTOTAL(109,L4:L1048576)"
    wb.save(caminho_excel)
    
    # ----------------------- ESTILOS -----------------------
    # Cores de preenchimento
    amarelo = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    azul_claro = PatternFill(start_color="A3DBFF", end_color="A3DBFF", fill_type="solid")
    vermelho_claro = PatternFill(start_color="F8CBAD", end_color="F8CBAD", fill_type="solid")
    verde_claro = PatternFill(start_color="A9D08E", end_color="A9D08E", fill_type="solid")

    # Fonte e alinhamento padrão
    negrito_central = Font(bold=True)
    alinhado_centro = Alignment(horizontal="center", vertical="center")

    # Borda padrão
    borda_padrao = Border(
        left=Side(border_style="thin", color="000000"),
        right=Side(border_style="thin", color="000000"),
        top=Side(border_style="thin", color="000000"),
        bottom=Side(border_style="thin", color="000000")
    )

    # ----------------------- 1. Linha 3 da coluna A até M = Amarelo -----------------------
    for col in range(1, 14):  # A=1 até M=13
        celula = ws.cell(row=3, column=col)
        celula.fill = amarelo
        celula.border = borda_padrao

    # ----------------------- 3. Células com #A3DBFF -----------------------
    for cel in ["K1", "L1"]:
        c = ws[cel]
        c.fill = azul_claro
        c.font = negrito_central
        c.alignment = alinhado_centro
        c.border = borda_padrao

    rodape(wb, ws, caminho_excel)
    log_path = registrar_log(pasta, erros, "LOG - DIFAL", nome_empresa_xml, total_xmls=len(xml_files), total_produtos = len(dados)
)

    if erros:
        messagebox.showwarning("Aviso", f"Foram encontrados erros em alguns XMLs.\nVerifique o log:\n{log_path}")
    else:
        janela.after(0, lambda: messagebox.showinfo("Sucesso", f"Mapeamento concluído sem erros!\nArquivo de log gerado em:\n{log_path}"))

# ----------------------- FUNÇÃO 2: Mapeamento Tributário Compras -----------------------
def mapeamento_tributario(pasta, atualizar_progresso=None):


    xml_files = [f for f in os.listdir(pasta) if f.lower().endswith(".xml")]
    erros = []
    if not xml_files:
        messagebox.showwarning("Aviso", "Nenhum arquivo XML encontrado na pasta selecionada.")
        return

    dados = []
    nome_empresa_xml = None

    for idx, xml_file in enumerate(xml_files, start=1):
        caminho = os.path.join(pasta, xml_file)
        try:
            tree = ET.parse(caminho)
            root = tree.getroot()
            ns = {'ns': 'http://www.portalfiscal.inf.br/nfe'}
            
                    # ----------------------- INFORMAÇÕES DO EMITENTE -----------------------
            cnpj_emit = root.findtext(".//ns:emit/ns:CNPJ", namespaces=ns)
            nome_emit = root.findtext(".//ns:emit/ns:xNome", namespaces=ns)
            uf_emit = root.findtext(".//ns:emit/ns:enderEmit/ns:UF", namespaces=ns)
            ie_emit = root.findtext(".//ns:emit/ns:IE", namespaces=ns)


            if not nome_empresa_xml:
                nome_empresa_xml = root.findtext(".//ns:dest/ns:xNome", namespaces=ns)
                if not nome_empresa_xml:
                    nome_empresa_xml = "EMPRESA_DESCONHECIDA"

            nNF = root.findtext(".//ns:nNF", namespaces=ns)
            dhEmi = root.findtext(".//ns:dhEmi", namespaces=ns)
            try:
                if dhEmi:
                    dh_parsed = datetime.fromisoformat(dhEmi)
                    dhEmi = dh_parsed.strftime("%d-%m-%Y %H:%M")
            except Exception:
                pass

            for i, det in enumerate(root.findall(".//ns:det", namespaces=ns), start=1):
                cEAN = det.findtext(".//ns:prod/ns:cEAN", namespaces=ns)
                xProd = det.findtext(".//ns:prod/ns:xProd", namespaces=ns)
                NCM = det.findtext(".//ns:prod/ns:NCM", namespaces=ns)
                CFOP = det.findtext(".//ns:prod/ns:CFOP", namespaces=ns)
                uCom = det.findtext(".//ns:prod/ns:uCom", namespaces=ns)
                qCom = det.findtext(".//ns:prod/ns:qCom", namespaces=ns)
                vUnCom = det.findtext(".//ns:prod/ns:vUnCom", namespaces=ns)
                vProd = det.findtext(".//ns:prod/ns:vProd", namespaces=ns)
                vDesc = det.findtext(".//ns:prod/ns:vDesc", namespaces=ns)
                CST = det.findtext(".//ns:imposto//ns:ICMS//ns:CST", namespaces=ns)
                if not CST:
                    csosn_elem = det.find(".//ns:imposto//ns:ICMS/*/ns:CSOSN", namespaces=ns)
                    if csosn_elem is not None:
                        CST = csosn_elem.text
                vBC = det.findtext(".//ns:imposto//ns:ICMS//ns:vBC", namespaces=ns)
                pICMS = det.findtext(".//ns:imposto//ns:ICMS//ns:pICMS", namespaces=ns)
                vICMS = det.findtext(".//ns:imposto//ns:ICMS//ns:vICMS", namespaces=ns)

                for var_name in ["qCom", "vUnCom", "vProd", "vDesc", "vBC", "pICMS", "vICMS"]:
                    val = locals()[var_name]
                    if val:
                        locals()[var_name] = val.replace(".", ",")

                dados.append({
                    "CNPJ Emitente": cnpj_emit,
                    "Nome Emitente": nome_emit,
                    "UF Emitente": uf_emit,
                    "Inscrição Estadual Emitente": ie_emit,
                    "Numero da NF": nNF,
                    "Data da Emissão": dhEmi,
                    "Número do Item": i,
                    "Código de Barras": cEAN,
                    "Descrição do Produto": xProd,
                    "NCM": NCM,
                    "CFOP": CFOP,
                    "Unidade": uCom,
                    "Quantidade": qCom,
                    "Valor Unitário": vUnCom,
                    "Valor Total Produto": vProd,
                    "Valor Desconto": vDesc,
                    "CST/CSOSN": CST,
                    "ICMS Valor da BC": vBC,
                    "ICMS Alíquota": pICMS,
                    "ICMS Valor": vICMS
                })

        except Exception as e:
            erros.append(f"❌ Erro ao processar {xml_file}: {e}")


        # Atualiza a barra de progresso em porcentagem
        if atualizar_progresso:
            atualizar_progresso(idx, len(xml_files))

    if not dados:
        messagebox.showwarning("Aviso", "Nenhum dado válido encontrado nos arquivos XML.")
        return

    df = pd.DataFrame(dados)
    prefixo = "MTC"
    agora = datetime.now().strftime("%d-%m-%Y %H-%M")
    caminho_excel = os.path.join(pasta, f"{prefixo} - {nome_empresa_xml} {agora}.xlsx")

    df.to_excel(caminho_excel, index=False, startrow=7)

    wb = load_workbook(caminho_excel)
    ws = wb.active

    ws.insert_cols(8, 2)
    ws.merge_cells("H7:I7")
    ws["H7"] = "Tributação"
    ws["H7"].alignment = Alignment(horizontal="center")
    ws["H8"] = "Pis/Cofins"
    ws["I8"] = "ICMS ST"
    ws["H7"].font = Font(bold=True)
    ws["H8"].font = Font(bold=True)
    ws["I7"].font = Font(bold=True)
    ws["I8"].font = Font(bold=True)

    # Cabeçalhos e fórmulas adicionais
    ws["J1"] = "( % )"
    ws["J2"] = "( 100% )"
    ws["J3"] = "=M3/$M$2"
    ws["J4"] = "=M4/$M$2"
    ws["J5"] = "=M5/$M$2"
    ws["J6"] = "=M6/$M$2"

    ws.merge_cells("K1:M1")
    ws["K1"] = "Segregação das Compras"
    ws.merge_cells("K2:L2"); ws["K2"] = "Total de Compras ==> "
    ws.merge_cells("K3:L3"); ws["K3"] = "Compras TI ==> "
    ws.merge_cells("K4:L4"); ws["K4"] = "Somente Monofásico ==> "
    ws.merge_cells("K5:L5"); ws["K5"] = "Somente ICMS-ST ==> "
    ws.merge_cells("K6:L6"); ws["K6"] = "ICMS-ST + Monofásico ==> "

    ws["M2"] = "=SOMA(Q9:Q1048576)"
    # ws["M3"] = '=SOMASES(Q9:Q1048576;H9:H1048576;"TI";I9:I1048576;"TI")' 
    ws["BA1"] = "="
    ws["BA2"] = "SOMASES(Q9:Q1048576;H9:H1048576;\"TI\";I9:I1048576;\"TI\")"
    ws["BA3"] = "=CONCAT(BA1,BA2)"
    ws["M3"] = ws["BA3"].value 
    # ws["M4"] = "=SOMASES(Q9:Q1048576;H9:H1048576;\"MONOFÁSICO\";I9:I1048576;\"TI\")"
    ws["BA5"] = "="
    ws["BA6"] = "SOMASES(Q9:Q1048576;H9:H1048576;\"MONOFÁSICO\";I9:I1048576;\"TI\")"
    ws["BA7"] = "=CONCAT(BA5,BA6)"
    ws["M4"] = ws["BA7"].value 
    # ws["M5"] = '=SOMASES(Q9:Q1048576;H9:H1048576;"NÃO MONOFÁSICO";I9:I1048576;"ST")'
    ws["BA9"] = "="
    ws["BA10"] = "SOMASES(Q9:Q1048576;H9:H1048576;\"NÃO MONOFÁSICO\";I9:I1048576;\"ST\")"
    ws["BA11"] = "=CONCAT(BA9,BA10)"
    ws["M5"] = ws["BA11"].value     
    # ws["M6"] = '=SOMASES(Q9:Q1048576;H9:H1048576;"TI";I9:I1048576;"TI")'
    ws["BA13"] = "="
    ws["BA14"] = "SOMASES(Q9:Q1048576;H9:H1048576;\"MONOFÁSICO\";I9:I1048576;\"ST\")"
    ws["BA15"] = "=CONCAT(BA13,BA14)"
    ws["M6"] = ws["BA15"].value 

    ws["N1"] = "ICMS"
    # ws["N2"] = '=SOMASES(V9:V1048576;H9:H1048576;"TI";I9:I1048576;"TI")'
    ws["BA17"] = "="
    ws["BA18"] = "SOMASES(V9:V1048576;H9:H1048576;\"TI\";I9:I1048576;\"TI\")"
    ws["BA19"] = "=CONCAT(BA17,BA18)"
    ws["N2"] = ws["BA19"].value     
    ws["N3"] = "PIS"
    ws["N4"] = "=M3"
    ws["N5"] = "COFINS"
    ws["N6"] = "=M3"

    ws["O1"] = "( % )"
    ws["O2"] = "=N2/M2"
    ws["O3"] = "1,65%"
    ws["O4"] = "=N4*O3"
    ws["O5"] = "7,60%"
    ws["O6"] = "=N6*O5"

    ws["P3"] = "( % ) - Efetivo"
    ws["P4"] = "=O4/M2"
    ws["P5"] = "( % ) - Efetivo"
    ws["P6"] = "=O6/M2"

    # Substituir pontos por vírgulas nas colunas específicas a partir da linha 9
    colunas_para_substituir = ["J", "K", "L", "M", "N", "O", "P", "Q", "R"]
    for col_letra in colunas_para_substituir:
        for row in range(9, ws.max_row + 1):
            celula = ws[f"{col_letra}{row}"]
            if celula.value is not None:
                celula.value = str(celula.value).replace(".", ",")

# ----------------------- ESTILOS -----------------------
    # Cores de preenchimento
    amarelo = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    azul_claro = PatternFill(start_color="A3DBFF", end_color="A3DBFF", fill_type="solid")
    vermelho_claro = PatternFill(start_color="F8CBAD", end_color="F8CBAD", fill_type="solid")
    verde_claro = PatternFill(start_color="A9D08E", end_color="A9D08E", fill_type="solid")

    # Fonte e alinhamento padrão
    negrito_central = Font(bold=True)
    alinhado_centro = Alignment(horizontal="center", vertical="center")

    # Borda padrão
    borda_padrao = Border(
        left=Side(border_style="thin", color="000000"),
        right=Side(border_style="thin", color="000000"),
        top=Side(border_style="thin", color="000000"),
        bottom=Side(border_style="thin", color="000000")
    )

    # ----------------------- 1. Linha 8 da coluna A até R = Amarelo -----------------------
    for col in range(1, 23):  # A=1 até R=18
        celula = ws.cell(row=8, column=col)
        celula.fill = amarelo
        celula.border = borda_padrao

    # ----------------------- 2. Linha 7 da coluna H = Amarelo -----------------------
    ws["H7"].fill = amarelo
    ws["H7"].border = borda_padrao

    # ----------------------- 3. Células com #A3DBFF -----------------------
    for cel in ["J1", "K1", "N3", "O3", "P3"]:
        c = ws[cel]
        c.fill = azul_claro
        c.font = negrito_central
        c.alignment = alinhado_centro
        c.border = borda_padrao

    # ----------------------- 4. Células com #F8CBAD -----------------------
    for cel in ["N1", "O1"]:
        c = ws[cel]
        c.fill = vermelho_claro
        c.font = negrito_central
        c.alignment = alinhado_centro
        c.border = borda_padrao

    # ----------------------- 5. Células com #A9D08E -----------------------
    for cel in ["N5", "O5", "P5"]:
        c = ws[cel]
        c.fill = verde_claro
        c.font = negrito_central
        c.alignment = alinhado_centro
        c.border = borda_padrao

    # ----------------------- 6. Células apenas com borda -----------------------
    celulas_com_borda = [
        "H7", "H8",
        "I7", "I8",
        "J1", "J2", "J3", "J4", "J5", "J6",
        "K1", "K2", "K3", "K4", "K5", "K6",
        "L1", "L2", "L3", "L4", "L5", "L6",
        "M1", "M2", "M3", "M4", "M5", "M6",
        "N1", "N2", "N3", "N4", "N5", "N6",
        "O1", "O2", "O3", "O4", "O5", "O6",
        "P3", "P4", "P5", "P6"
    ]
    for cel in celulas_com_borda:
        ws[cel].border = borda_padrao

    rodape(wb, ws, caminho_excel)
    log_path = registrar_log(pasta, erros, "LOG - MTC", nome_empresa_xml, total_xmls=len(xml_files),total_produtos = len(dados)
)
    if erros:
        messagebox.showwarning("Aviso", f"Foram encontrados erros em alguns XMLs.\nVerifique o log:\n{log_path}")
    else:
        janela.after(0, lambda: messagebox.showinfo("Sucesso", f"Mapeamento concluído sem erros!\nArquivo de log gerado em:\n{log_path}"))

# ----------------------- Rodapé -----------------------
def rodape(wb, ws, caminho_excel):
    for ws in wb.worksheets:
        ultima_linha = ws.max_row + 2
        ws[f"A{ultima_linha}"] = "Desenvolvido por Rafael Viegas"
        ws[f"A{ultima_linha}"].font = Font(bold=True, color="0000FF", underline="single")
        ws[f"A{ultima_linha}"].hyperlink = "https://www.instagram.com/rafaellviegas/?hl=pt-br"
        ws[f"A{ultima_linha+1}"] = f"Versão {versao}"
        ws[f"A{ultima_linha+1}"].font = Font(bold=True)
    wb.save(caminho_excel)

# ----------------------- Tema e Instagram -----------------------
tema_escuro = False
def alternar_tema():
    global tema_escuro
    tema_escuro = not tema_escuro
    if tema_escuro:
        ctk.set_appearance_mode("dark")
        botao_tema.configure(text="☀", text_color="yellow", hover_color="#444444")
        botao_tema2.configure(text="☀", text_color="yellow", hover_color="#444444")
    else:
        ctk.set_appearance_mode("light")
        botao_tema.configure(text="🌙", text_color="black", hover_color="#c9c2c2")
        botao_tema2.configure(text="🌙", text_color="black", hover_color="#c9c2c2")


def abrir_instagram(event):
    webbrowser.open_new("https://www.instagram.com/rafaellviegas")


# ----------------------- Interface Principal -----------------------
ctk.set_appearance_mode("light")
ctk.set_default_color_theme("green")

janela = ctk.CTk()
janela.title("Conversor de XML para Excel")
import os
import sys, os
from PIL import Image
import customtkinter as ctk

if getattr(sys, 'frozen', False):
    caminho_base = sys._MEIPASS
else:
    caminho_base = os.path.dirname(__file__)


janela = ctk.CTk()
janela.title("Conversor de XML para Excel")


largura_janela, altura_janela = 700, 350
largura_tela = janela.winfo_screenwidth()
altura_tela = janela.winfo_screenheight()
pos_x = (largura_tela // 2) - (largura_janela // 2)
pos_y = (altura_tela // 2) - (altura_janela // 2)
janela.geometry(f"{largura_janela}x{altura_janela}+{pos_x}+{pos_y}")
janela.resizable(False, False)

abas = ctk.CTkTabview(janela)
abas.pack(expand=True, fill="both", padx=10, pady=10)
aba_xml = abas.add("Cálculo DIFAL")
aba_extra = abas.add("Mapeamento Tributário Compras")

ctk.CTkLabel(aba_xml, text="Selecione a pasta para o cálculo de DIFAL.", font=("Arial", 16), pady=20).pack()
botao_xml = ctk.CTkButton(aba_xml, text="Selecionar Pasta",  command=lambda: processar_com_spinner(botao_xml, selecionar_pasta),
                          corner_radius=25, fg_color="#45a659", width=150, height=45,
                          text_color="white", font=("Arial", 15, "bold"))
botao_xml.place(relx=0.5, rely=0.5, anchor="center")

botao_tema = ctk.CTkButton(aba_xml, text="🌙", text_color="#000000", font=("Arial", 12),
                           width=40, height=30, command=alternar_tema,
                           fg_color="transparent", hover_color="#c9c2c2")
botao_tema.place(x=largura_janela-100, y=10)

ctk.CTkLabel(aba_extra, text="Selecione a pasta para o Mapeamento Tributário das Compras.",
             font=("Arial", 16), pady=20).pack()
botao_extra = ctk.CTkButton(aba_extra, text="Selecionar Pasta", command=lambda: processar_com_spinner(botao_extra, mapeamento_tributario),
                            corner_radius=25, fg_color="#45a659", width=150, height=45,
                            text_color="white", font=("Arial", 15, "bold"))
botao_extra.place(relx=0.5, rely=0.5, anchor="center")

botao_tema2 = ctk.CTkButton(aba_extra, text="🌙", text_color="#000000", font=("Arial", 12),
                             width=40, height=30, command=alternar_tema,
                             fg_color="transparent", hover_color="#c9c2c2")
botao_tema2.place(x=largura_janela-100, y=10)


def adicionar_rodape(aba):
    rodape_frame = ctk.CTkFrame(aba, fg_color="transparent")
    rodape_frame.pack(side="bottom", fill="x", pady=10)

    rodape_central = ctk.CTkFrame(rodape_frame, fg_color="transparent")
    rodape_central.pack(expand=True)

    ctk.CTkLabel(rodape_central, text="Desenvolvido por ", font=("Arial", 12), fg_color="transparent").pack(side="left")
    label_link = ctk.CTkLabel(rodape_central, text="Rafael Viegas", font=("Arial", 12, "bold"),
                              cursor="hand2", fg_color="transparent")
    label_link.pack(side="left")
    label_link.bind("<Button-1>", abrir_instagram)

    label_versao = ctk.CTkLabel(rodape_frame, text=f"Versão {versao}", font=("Arial", 11), fg_color="transparent")
    label_versao.pack(side="right", padx=10)

adicionar_rodape(aba_xml)
adicionar_rodape(aba_extra)

janela.mainloop()
