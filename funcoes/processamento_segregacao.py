# funcoes/processamento_segregacao.py
import os
import shutil
import pandas as pd
from tkinter import filedialog, messagebox


def executar_segregacao(
    remover_nao_autorizadas: bool,
    remover_sem_ie: bool,
    remover_com_ie: bool,
    caminho_excel: str,
    pasta_xmls: str,
    atualizar_progresso=None,
):
    """
    Fluxo principal da segregação:
      1. Usuário escolhe o arquivo Excel gerado pelo Relatório XML.
      2. Usuário escolhe a pasta com os XMLs.
      3. Com base nas opções marcadas, COPIA os XMLs filtrados para uma
         nova subpasta chamada "Segregados" — os originais não são tocados.
    """

    # ── 3. Ler o Excel ───────────────────────────────────────────────────────
    try:
        df = pd.read_excel(caminho_excel, dtype=str)
    except Exception as e:
        messagebox.showerror("Erro", f"Não foi possível ler o Excel:\n{e}")
        return

    # Normaliza nomes de colunas (remove espaços extras)
    df.columns = df.columns.str.strip()

    # Verifica colunas obrigatórias
    colunas_necessarias = {"Status", "Chave NFe"}
    faltando = colunas_necessarias - set(df.columns)
    if faltando:
        mapa = {c.lower(): c for c in df.columns}
        for col in list(faltando):
            if col.lower() in mapa:
                df.rename(columns={mapa[col.lower()]: col}, inplace=True)
                faltando.discard(col)

    if faltando:
        messagebox.showerror(
            "Erro",
            f"Colunas não encontradas no Excel: {', '.join(faltando)}\n\n"
            f"Colunas disponíveis: {', '.join(df.columns.tolist())}",
        )
        return

    # Coluna IE Dest (coluna G — pode variar o nome)
    col_ie = None
    for candidato in ["IE Dest", "IE DEST", "ie dest", "IEDEST", "IE_DEST"]:
        if candidato in df.columns:
            col_ie = candidato
            break
    if col_ie is None:
        if len(df.columns) >= 7:
            col_ie = df.columns[6]
        else:
            if remover_sem_ie or remover_com_ie:
                messagebox.showerror(
                    "Erro",
                    "Coluna 'IE Dest' não encontrada no Excel.\n"
                    "As opções de IE não poderão ser aplicadas.",
                )
                remover_sem_ie = False
                remover_com_ie = False

    # ── 4. Construir conjunto de Chaves NFe a filtrar ────────────────────────
    chaves_filtrar: set[str] = set()

    def extrair_chave(valor) -> str:
        if pd.isna(valor):
            return ""
        return "".join(c for c in str(valor) if c.isdigit())

    df["_chave_num"] = df["Chave NFe"].apply(extrair_chave)

    # 4a. Notas NÃO autorizadas
    if remover_nao_autorizadas:
        mask_nao_auth = ~df["Status"].str.contains(
            "Autorizacao de uso da NF-e", case=False, na=True
        )
        chaves_filtrar.update(df.loc[mask_nao_auth, "_chave_num"].tolist())

    # 4b. Notas SEM Inscrição Estadual
    if remover_sem_ie and col_ie:
        mask_sem_ie = df[col_ie].isna() | (df[col_ie].str.strip() == "")
        chaves_filtrar.update(df.loc[mask_sem_ie, "_chave_num"].tolist())

    # 4c. Notas COM Inscrição Estadual
    if remover_com_ie and col_ie:
        mask_com_ie = df[col_ie].notna() & (df[col_ie].str.strip() != "")
        chaves_filtrar.update(df.loc[mask_com_ie, "_chave_num"].tolist())

    # Remove chaves vazias
    chaves_filtrar.discard("")

    if not chaves_filtrar:
        messagebox.showinfo(
            "Segregação",
            "Nenhuma nota corresponde aos critérios selecionados.\nNenhum XML foi separado.",
        )
        return

    # ── 5. Mapear arquivos XML na pasta ──────────────────────────────────────
    xml_files = [f for f in os.listdir(pasta_xmls) if f.lower().endswith(".xml")]

    if not xml_files:
        messagebox.showwarning(
            "Aviso", "Nenhum arquivo XML encontrado na pasta selecionada."
        )
        return

    # ── 6. Criar pasta de destino "Segregados" ───────────────────────────────
    pasta_destino = os.path.join(pasta_xmls, "Segregados")
    os.makedirs(pasta_destino, exist_ok=True)

    # ── 7. Copiar XMLs filtrados para a nova pasta ───────────────────────────
    copiados = []

    total = len(xml_files)
    for i, arquivo in enumerate(xml_files, start=1):
        nome_sem_ext = os.path.splitext(arquivo)[0]
        digitos_nome = "".join(c for c in nome_sem_ext if c.isdigit())

        # Copia apenas os XMLs que NÃO estão na lista de remoção
        deve_remover = any(chave and chave in digitos_nome for chave in chaves_filtrar)

        if not deve_remover:
            origem = os.path.join(pasta_xmls, arquivo)
            destino = os.path.join(pasta_destino, arquivo)
            try:
                shutil.copy2(origem, destino)
                copiados.append(arquivo)
            except Exception as e:
                copiados.append(f"ERRO ao copiar {arquivo}: {e}")

        if atualizar_progresso:
            atualizar_progresso(i, total)

    # ── 8. Resultado ─────────────────────────────────────────────────────────
    qtd = len(copiados)
    if qtd == 0:
        messagebox.showinfo(
            "Segregação concluída",
            f"Nenhum XML encontrado na pasta que correspondesse às chaves do Excel.\n\n"
            f"Chaves identificadas para filtro: {len(chaves_filtrar)}\n"
            f"XMLs na pasta: {total}",
        )
    else:
        lista = "\n".join(f"  • {r}" for r in copiados[:20])
        sufixo = f"\n  ... e mais {qtd - 20} arquivo(s)." if qtd > 20 else ""
        messagebox.showinfo(
            "Segregação concluída",
            f"✅ {qtd} arquivo(s) XML copiado(s) para a pasta:\n"
            f"📁 {pasta_destino}\n\n"
            f"{lista}{sufixo}\n\n"
            f"Os arquivos originais não foram alterados.",
        )
