# funcoes/processamento_relatorio_xml.py
import xml.etree.ElementTree as ET
from datetime import datetime
from tkinter import filedialog, messagebox
import os
import pandas as pd
from funcoes.logs import registrar_log


def formatar_data(data_xml):
    if not data_xml:
        return ""
    try:
        data = datetime.fromisoformat(data_xml.replace("Z", ""))
        return data.strftime("%d-%m-%Y %H:%M")
    except:
        return data_xml


def extrair_relatorio_xml(pasta=None, atualizar_progresso=None, log_callback=None):

    pasta = filedialog.askdirectory(
        title="Selecione a pasta com os arquivos XML"
    )

    if not pasta:
        if log_callback:
            log_callback("❌ Operação cancelada pelo usuário.")
        return

    xml_files = [f for f in os.listdir(pasta) if f.lower().endswith(".xml")]

    if not xml_files:
        messagebox.showwarning("Aviso", "Nenhum XML encontrado na pasta selecionada.")
        if log_callback:
            log_callback("⚠️ Nenhum XML encontrado.")
        return

    if log_callback:
        log_callback(f"📂 Pasta selecionada: {pasta}")
        log_callback(f"🔎 {len(xml_files)} XML encontrados.")
        log_callback("🚀 Iniciando leitura dos XML...")

    ns = {"nfe": "http://www.portalfiscal.inf.br/nfe"}

    resultados = []
    erros = []
    nome_empresa_xml = None

    for idx, xml_file in enumerate(xml_files, start=1):

        caminho = os.path.join(pasta, xml_file)

        try:
            tree = ET.parse(caminho)
            root = tree.getroot()

            if not nome_empresa_xml:
                nome_empresa_xml = root.findtext(".//nfe:dest/nfe:xNome", namespaces=ns)
                if not nome_empresa_xml:
                    nome_empresa_xml = "EMPRESA_DESCONHECIDA"

            dados = {}

            dados["Numero NF"] = root.findtext(".//nfe:nNF", namespaces=ns)

            dhEmi = root.findtext(".//nfe:dhEmi", namespaces=ns)
            dados["Data Emissão"] = formatar_data(dhEmi)

            dados["CNPJ Emitente"] = root.findtext(".//nfe:emit/nfe:CNPJ", namespaces=ns)
            dados["Nome Emitente"] = root.findtext(".//nfe:emit/nfe:xNome", namespaces=ns)

            dados["CNPJ Destinatário"] = root.findtext(".//nfe:dest/nfe:CNPJ", namespaces=ns)
            dados["Nome Destinatário"] = root.findtext(".//nfe:dest/nfe:xNome", namespaces=ns)

            dados["Valor Produtos"] = root.findtext(
                ".//nfe:total/nfe:ICMSTot/nfe:vProd", namespaces=ns
            )

            dados["Valor ICMS"] = root.findtext(
                ".//nfe:total/nfe:ICMSTot/nfe:vICMS", namespaces=ns
            )

            dados["Valor Nota"] = root.findtext(
                ".//nfe:total/nfe:ICMSTot/nfe:vNF", namespaces=ns
            )

            dados["Arquivo XML"] = xml_file

            resultados.append(dados)

            if log_callback:
                log_callback(f"✔ Processado: {xml_file}")

        except Exception as e:
            erros.append(f"❌ Erro ao processar {xml_file}: {e}")

            if log_callback:
                log_callback(f"❌ Erro no XML: {xml_file}")

        if atualizar_progresso:
            atualizar_progresso(idx, len(xml_files))

    if not resultados:
        messagebox.showwarning("Aviso", "Nenhum dado válido encontrado nos XML.")
        return

    if log_callback:
        log_callback("📊 Gerando planilha Excel...")

    df = pd.DataFrame(resultados)

    # Converter valores numéricos
    for col in ["Valor Produtos", "Valor ICMS", "Valor Nota"]:
        if col in df.columns:
            df[col] = df[col].astype(str).str.replace(",", ".", regex=False)
            df[col] = pd.to_numeric(df[col], errors="coerce")

    prefixo = "RELATORIO_XML"
    agora = datetime.now().strftime("%d-%m-%Y %H-%M")

    caminho_excel = os.path.join(
        pasta, f"{prefixo} - {nome_empresa_xml} {agora}.xlsx"
    )

    df.to_excel(caminho_excel, index=False)

    if atualizar_progresso:
        atualizar_progresso(len(xml_files), len(xml_files))

    if log_callback:
        log_callback("📊 Processamento finalizado.")
        log_callback(f"✔ {len(resultados)} XML processados com sucesso.")
        log_callback(f"💾 Arquivo Excel salvo em:")
        log_callback(caminho_excel)

    # Mensagem de conclusão
    messagebox.showinfo(
        "Concluído",
        f"Processamento finalizado com sucesso! 🎉\n\nArquivo salvo em:\n{caminho_excel}",
    )

    registrar_log(
        pasta=pasta,
        erros=erros,
        tipo_processamento="RELATORIO_XML",
        nome_empresa_xml=nome_empresa_xml,
        total_xmls=len(xml_files),
        total_produtos=len(resultados),
    )