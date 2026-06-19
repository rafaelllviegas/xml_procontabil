# funcoes/processamento_mtc.py
import os, sys
import xml.etree.ElementTree as ET
import pandas as pd
from tkinter import messagebox
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from funcoes.logs import registrar_log

sys.path.append(os.path.dirname(os.path.abspath(__file__)))


def mapeamento_tributario(pasta, atualizar_progresso=None):

    xml_files = [f for f in os.listdir(pasta) if f.lower().endswith(".xml")]
    erros = []
    if not xml_files:
        messagebox.showwarning(
            "Aviso", "Nenhum arquivo XML encontrado na pasta selecionada."
        )
        return

    dados = []
    nome_empresa_xml = None

    for idx, xml_file in enumerate(xml_files, start=1):
        caminho = os.path.join(pasta, xml_file)
        try:
            tree = ET.parse(caminho)
            root = tree.getroot()
            ns = {"ns": "http://www.portalfiscal.inf.br/nfe"}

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
                    csosn_elem = det.find(
                        ".//ns:imposto//ns:ICMS/*/ns:CSOSN", namespaces=ns
                    )
                    if csosn_elem is not None:
                        CST = csosn_elem.text
                vBC = det.findtext(".//ns:imposto//ns:ICMS//ns:vBC", namespaces=ns)
                pICMS = det.findtext(".//ns:imposto//ns:ICMS//ns:pICMS", namespaces=ns)
                vICMS = det.findtext(".//ns:imposto//ns:ICMS//ns:vICMS", namespaces=ns)
                pis_cst = det.findtext(".//ns:PIS/*/ns:CST", namespaces=ns)
                pPIS = det.findtext(".//ns:PIS/*/ns:pPIS", namespaces=ns)
                vPIS = det.findtext(".//ns:PIS/*/ns:vPIS", namespaces=ns)
                cofins_cst = det.findtext(".//ns:COFINS/*/ns:CST", namespaces=ns)
                pCOFINS = det.findtext(".//ns:COFINS/*/ns:pCOFINS", namespaces=ns)
                vCOFINS = det.findtext(".//ns:COFINS/*/ns:vCOFINS", namespaces=ns)
                for var_name in [
                    "qCom",
                    "vUnCom",
                    "vProd",
                    "vDesc",
                    "vBC",
                    "pICMS",
                    "vICMS",
                    "pPIS",
                    "vPIS",
                    "pCOFINS",
                    "vCOFINS",
                ]:
                    val = locals()[var_name]
                    if val:
                        locals()[var_name] = val.replace(".", ",")

                for var_name in [
                    "qCom",
                    "vUnCom",
                    "vProd",
                    "vDesc",
                    "vBC",
                    "pICMS",
                    "vICMS",
                ]:
                    val = locals()[var_name]
                    if val:
                        locals()[var_name] = val.replace(".", ",")

                dados.append(
                    {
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
                        "ICMS Valor": vICMS,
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

        # Atualiza a barra de progresso em porcentagem
        if atualizar_progresso:
            atualizar_progresso(idx, len(xml_files))

    if not dados:
        messagebox.showwarning(
            "Aviso", "Nenhum dado válido encontrado nos arquivos XML."
        )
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
    ws.merge_cells("K2:L2")
    ws["K2"] = "Total de Compras ==> "
    ws.merge_cells("K3:L3")
    ws["K3"] = "Compras TI ==> "
    ws.merge_cells("K4:L4")
    ws["K4"] = "Somente Monofásico ==> "
    ws.merge_cells("K5:L5")
    ws["K5"] = "Somente ICMS-ST ==> "
    ws.merge_cells("K6:L6")
    ws["K6"] = "ICMS-ST + Monofásico ==> "

    ws["M2"] = "=SOMA(Q9:Q1048576)"
    # ws["M3"] = '=SOMASES(Q9:Q1048576;H9:H1048576;"TI";I9:I1048576;"TI")'
    ws["BA1"] = "="
    ws["BA2"] = 'SOMASES(Q9:Q1048576;H9:H1048576;"TI";I9:I1048576;"TI")'
    ws["BA3"] = "=CONCAT(BA1,BA2)"
    ws["M3"] = ws["BA3"].value
    # ws["M4"] = "=SOMASES(Q9:Q1048576;H9:H1048576;\"MONOFÁSICO\";I9:I1048576;\"TI\")"
    ws["BA5"] = "="
    ws["BA6"] = 'SOMASES(Q9:Q1048576;H9:H1048576;"MONOFÁSICO";I9:I1048576;"TI")'
    ws["BA7"] = "=CONCAT(BA5,BA6)"
    ws["M4"] = ws["BA7"].value
    # ws["M5"] = '=SOMASES(Q9:Q1048576;H9:H1048576;"NÃO MONOFÁSICO";I9:I1048576;"ST")'
    ws["BA9"] = "="
    ws["BA10"] = 'SOMASES(Q9:Q1048576;H9:H1048576;"NÃO MONOFÁSICO";I9:I1048576;"ST")'
    ws["BA11"] = "=CONCAT(BA9,BA10)"
    ws["M5"] = ws["BA11"].value
    # ws["M6"] = '=SOMASES(Q9:Q1048576;H9:H1048576;"TI";I9:I1048576;"TI")'
    ws["BA13"] = "="
    ws["BA14"] = 'SOMASES(Q9:Q1048576;H9:H1048576;"MONOFÁSICO";I9:I1048576;"ST")'
    ws["BA15"] = "=CONCAT(BA13,BA14)"
    ws["M6"] = ws["BA15"].value

    ws["N1"] = "ICMS"
    # ws["N2"] = '=SOMASES(V9:V1048576;H9:H1048576;"TI";I9:I1048576;"TI")'
    ws["BA17"] = "="
    ws["BA18"] = 'SOMASES(V9:V1048576;H9:H1048576;"TI";I9:I1048576;"TI")'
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
    colunas_para_substituir = ["O", "P", "Q", "R", "S", "T", "U", "V", "X", "Y", "AA", "AB"]
    for col_letra in colunas_para_substituir:
        for row in range(9, ws.max_row + 1):
            celula = ws[f"{col_letra}{row}"]
            if celula.value is not None:
                celula.value = str(celula.value).replace(".", ",")

    # ----------------------- ESTILOS -----------------------
    # Cores de preenchimento
    amarelo = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    azul_claro = PatternFill(
        start_color="A3DBFF", end_color="A3DBFF", fill_type="solid"
    )
    vermelho_claro = PatternFill(
        start_color="F8CBAD", end_color="F8CBAD", fill_type="solid"
    )
    verde_claro = PatternFill(
        start_color="A9D08E", end_color="A9D08E", fill_type="solid"
    )

    # Fonte e alinhamento padrão
    negrito_central = Font(bold=True)
    alinhado_centro = Alignment(horizontal="center", vertical="center")

    # Borda padrão
    borda_padrao = Border(
        left=Side(border_style="thin", color="000000"),
        right=Side(border_style="thin", color="000000"),
        top=Side(border_style="thin", color="000000"),
        bottom=Side(border_style="thin", color="000000"),
    )

    # ----------------------- 1. Linha 8 da coluna A até R = Amarelo -----------------------
    for col in range(1, 30):  # A=1 até W=23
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
        "H7",
        "H8",
        "I7",
        "I8",
        "J1",
        "J2",
        "J3",
        "J4",
        "J5",
        "J6",
        "K1",
        "K2",
        "K3",
        "K4",
        "K5",
        "K6",
        "L1",
        "L2",
        "L3",
        "L4",
        "L5",
        "L6",
        "M1",
        "M2",
        "M3",
        "M4",
        "M5",
        "M6",
        "N1",
        "N2",
        "N3",
        "N4",
        "N5",
        "N6",
        "O1",
        "O2",
        "O3",
        "O4",
        "O5",
        "O6",
        "P3",
        "P4",
        "P5",
        "P6",
    ]
    for cel in celulas_com_borda:
        ws[cel].border = borda_padrao

    wb.save(caminho_excel)

    registrar_log(
        pasta=pasta,
        erros=erros,
        tipo_processamento="MTC",
        nome_empresa_xml=nome_empresa_xml,
        total_xmls=len(xml_files),
        total_produtos=len(dados),
    )

    pass
