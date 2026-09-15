# funcoes/processamento_difal.py
import os
import xml.etree.ElementTree as ET
import pandas as pd
from tkinter import messagebox
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from funcoes.logs import registrar_log
from funcoes.utilitarios import sanitizar_nome_arquivo


def selecionar_pasta(pasta, atualizar_progresso=None):

    xml_files = [f for f in os.listdir(pasta) if f.lower().endswith(".xml")]
    erros = []
    if not xml_files:
        messagebox.showwarning(
            "Aviso", "Nenhum arquivo XML encontrado na pasta selecionada."
        )
        return

    dados = []
    nome_empresa_xml = None

    for i, xml_file in enumerate(xml_files, start=1):
        caminho = os.path.join(pasta, xml_file)
        try:
            tree = ET.parse(caminho)
            root = tree.getroot()
            ns = {"ns": "http://www.portalfiscal.inf.br/nfe"}

            if not nome_empresa_xml:
                nome_empresa_xml = root.findtext(".//ns:dest/ns:xNome", namespaces=ns)
                nome_empresa_xml = sanitizar_nome_arquivo(nome_empresa_xml)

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

                # PRODUTO
                cEAN = det.findtext(".//ns:prod/ns:cEAN", namespaces=ns)
                xProd = det.findtext(".//ns:prod/ns:xProd", namespaces=ns)
                NCM = det.findtext(".//ns:prod/ns:NCM", namespaces=ns)
                CFOP = det.findtext(".//ns:prod/ns:CFOP", namespaces=ns)
                CST = det.findtext(".//ns:imposto//ns:ICMS//ns:CST", namespaces=ns)

                if not CST:
                    csosn_elem = det.find(
                        ".//ns:imposto//ns:ICMS/*/ns:CSOSN", namespaces=ns
                    )
                    if csosn_elem is not None:
                        CST = csosn_elem.text

                uCom = det.findtext(".//ns:prod/ns:uCom", namespaces=ns)
                qCom = det.findtext(".//ns:prod/ns:qCom", namespaces=ns)
                vUnCom = det.findtext(".//ns:prod/ns:vUnCom", namespaces=ns)
                vProd = det.findtext(".//ns:prod/ns:vProd", namespaces=ns)

                # -------------------------------
                # NOVOS CAMPOS
                # -------------------------------

                # ICMS
                pICMS = det.findtext(".//ns:ICMS//ns:pICMS", namespaces=ns)
                vICMS = det.findtext(".//ns:ICMS//ns:vICMS", namespaces=ns)

                # PIS
                pis_cst = det.findtext(".//ns:PIS/*/ns:CST", namespaces=ns)
                pPIS = det.findtext(".//ns:PIS/*/ns:pPIS", namespaces=ns)
                vPIS = det.findtext(".//ns:PIS/*/ns:vPIS", namespaces=ns)

                # COFINS
                cofins_cst = det.findtext(".//ns:COFINS/*/ns:CST", namespaces=ns)
                pCOFINS = det.findtext(".//ns:COFINS/*/ns:pCOFINS", namespaces=ns)
                vCOFINS = det.findtext(".//ns:COFINS/*/ns:vCOFINS", namespaces=ns)

                # -------------------------------

                dados.append(
                    {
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
                        "Alíquota ICMS (%)": pICMS,
                        "Valor ICMS": vICMS,
                        "CST PIS": pis_cst,
                        "Alíquota PIS (%)": pPIS,
                        "Valor PIS": vPIS,
                        "CST COFINS": cofins_cst,
                        "Alíquota COFINS (%)": pCOFINS,
                        "Valor COFINS": vCOFINS,
                        "Arquivo XML": xml_file,
                    }
                )

        except Exception as e:
            erros.append(f"❌ Erro ao processar {xml_file}: {e}")

        if atualizar_progresso:
            atualizar_progresso(i, len(xml_files))

    if not dados:
        messagebox.showwarning(
            "Aviso", "Nenhum dado válido encontrado nos arquivos XML."
        )
        return

    df = pd.DataFrame(dados)

    # Normalizações numéricas
    for col in [
        "Valor Unitário",
        "Valor Total Produto",
        "Quantidade",
        "Alíquota ICMS (%)",
        "Valor ICMS",
        "Alíquota PIS (%)",
        "Valor PIS",
        "Alíquota COFINS (%)",
        "Valor COFINS",
    ]:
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

    amarelo = PatternFill(
        start_color="FFFFFF00", end_color="FFFFFF00", fill_type="solid"
    )
    azul_claro = PatternFill(
        start_color="FFA3DBFF", end_color="FFA3DBFF", fill_type="solid"
    )
    negrito_central = Font(bold=True)
    alinhado_centro = Alignment(horizontal="center", vertical="center")

    borda_padrao = Border(
        left=Side(border_style="thin", color="000000"),
        right=Side(border_style="thin", color="000000"),
        top=Side(border_style="thin", color="000000"),
        bottom=Side(border_style="thin", color="000000"),
    )

    # Cabeçalho linha 3
    for col in range(1, ws.max_column + 1):
        celula = ws.cell(row=3, column=col)
        celula.fill = amarelo
        celula.border = borda_padrao

    # K1 e L1
    for cel in ["K1", "L1"]:
        c = ws[cel]
        c.fill = azul_claro
        c.font = negrito_central
        c.alignment = alinhado_centro
        c.border = borda_padrao

    wb.save(caminho_excel)

    # Atualiza progresso para 100%
    if atualizar_progresso:
        atualizar_progresso(len(xml_files), len(xml_files))

    # AVISO DE CONCLUSÃO
    messagebox.showinfo("Concluído", "Processamento finalizado com sucesso! 🎉")

    registrar_log(
        pasta=pasta,
        erros=erros,
        tipo_processamento="DIFAL",
        nome_empresa_xml=nome_empresa_xml,
        total_xmls=len(xml_files),
        total_produtos=len(dados),
    )
