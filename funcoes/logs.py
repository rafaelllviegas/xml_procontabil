import os
from datetime import datetime
from config import versao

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
