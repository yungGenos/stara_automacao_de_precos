from datetime import datetime
from pathlib import Path
import re
import sys

import pandas as pd
import unidecode


PASTA_TRABALHO = Path(__file__).resolve().parent
PASTA_SAIDA_CONFERENCIA = Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\SAIDA_POSSIVEIS_PARALELOS_PROCV")
# arquivo de saída da própria Movimentação/Estoque do THOMAZ (não tem aba GERAL, por isso usa os caminhos padrão do THOMAZ definidos abaixo)
PADRAO_CONFIG_TESTE = PASTA_TRABALHO / "Geracão_veleti" / "saida_paralelo" / "POSSIVEIS_PARALELOS_THOMAZ MAQUINAS.xlsx"
caminho_lista_pecas = globals().get("caminho_lista_pecas", r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Listas de Preços 2026\Listas de Preços 2026\Julho - Completa F-321 - V2\Listas configuradas Julho\STARA+DSH\F-321-Lista de Preços de Peças STARA+DSH - RS - JULHO 2026 - V2.xlsx")
caminho_estoque = globals().get("caminho_estoque", r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\AUDITORIA - THOMAZ MAQUINAS DOM PEDRITO - 2026\Itens em Estoque (Sem Custo Ref-Preço) (1).csv")
caminho_mov = globals().get("caminho_mov", r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\AUDITORIA - THOMAZ MAQUINAS DOM PEDRITO - 2026\Movimentação dos Itens (1) (1).csv")
CAMINHO_MOV_THOMAZ = Path(caminho_mov)
CAMINHO_ESTOQUE_THOMAZ = Path(caminho_estoque)

def normalizar_coluna(valor):
    texto = unidecode.unidecode(str(valor)).lower().strip()
    return re.sub(r"[^a-z0-9]", "", texto)


def normalizar_codigo(valor):
    if pd.isna(valor):
        return ""
    texto = unidecode.unidecode(str(valor)).strip()
    formula = re.fullmatch(r'=\(?"(.*)"\)?', texto)
    if formula:
        texto = formula.group(1)
    texto = re.sub(r"\.0+$", "", texto)
    texto = re.sub(r'[\s\-\._"=()]', "", texto)
    return texto.upper()


def limpar_texto(valor):
    if pd.isna(valor):
        return ""
    texto = unidecode.unidecode(str(valor)).lower()
    return re.sub(r"\s+", " ", texto).strip()


def encontrar_coluna(df, palavras):
    colunas = [(coluna, normalizar_coluna(coluna)) for coluna in df.columns]
    palavras_norm = [normalizar_coluna(palavra) for palavra in palavras]
    for palavra in palavras_norm:
        for coluna, coluna_norm in colunas:
            if palavra and coluna_norm == palavra:
                return coluna
    for palavra in palavras_norm:
        for coluna, coluna_norm in colunas:
            if palavra and (palavra in coluna_norm or coluna_norm in palavra):
                return coluna
    return None


def ler_excel_flexivel(caminho):
    bruto = pd.read_excel(caminho, header=None, dtype=object, keep_default_na=False)
    palavras = ("material", "codigo", "descricao", "denominacao", "produto", "data", "nf")
    for indice in range(min(len(bruto), 200)):
        valores = bruto.iloc[indice].tolist()
        nomes = [normalizar_coluna(valor) for valor in valores]
        acertos = sum(any(palavra in nome for palavra in palavras) for nome in nomes if nome)
        if acertos >= 2:
            dados = bruto.iloc[indice + 1:].copy()
            dados.columns = [
                str(valor).strip() if str(valor).strip() else f"Unnamed_{posicao}"
                for posicao, valor in enumerate(valores)
            ]
            return dados.reset_index(drop=True)
    return pd.read_excel(caminho, dtype=object, keep_default_na=False)


def ler_tabela(caminho):
    caminho = Path(caminho)
    if caminho.suffix.lower() in {".csv", ".txt", ".tsv"}:
        ultimo_erro = None
        for encoding in ("latin1", "utf-8-sig", "cp1252", "utf-8"):
            for separador in (";", ",", "\t", "|"):
                try:
                    tabela = pd.read_csv(
                        caminho,
                        encoding=encoding,
                        sep=separador,
                        dtype=object,
                        engine="python",
                        on_bad_lines="skip",
                    )
                    if len(tabela.columns) > 1:
                        return tabela
                except Exception as erro:
                    ultimo_erro = erro
        raise ultimo_erro
    return ler_excel_flexivel(caminho)


def ler_config(caminho):
    config = pd.read_excel(caminho, sheet_name="GERAL", dtype=object)
    if not {"Chave", "Valor"}.issubset(config.columns):
        raise ValueError("O CONFIG deve ter as colunas 'Chave' e 'Valor'.")
    return {
        str(chave).strip(): str(valor).strip()
        for chave, valor in zip(config["Chave"], config["Valor"])
        if pd.notna(chave) and pd.notna(valor) and str(valor).strip()
    }


def escolher_config():
    if len(sys.argv) > 1:
        return Path(sys.argv[1]).expanduser()
    config_padrao = Path(PADRAO_CONFIG_TESTE).expanduser()
    if not config_padrao.exists():
        raise FileNotFoundError(
            f"Arquivo de configuracao nao encontrado: {config_padrao}\n"
            "Informe o caminho do CONFIG como primeiro argumento ou atualize PADRAO_CONFIG_TESTE."
        )
    return config_padrao


def preparar_execucao(caminho_padrao):
    """Aceita tanto um CONFIG com aba GERAL quanto uma tabela Excel direta."""
    try:
        return caminho_padrao, ler_config(caminho_padrao), caminho_padrao.parent
    except ValueError as erro:
        if "Worksheet named 'GERAL' not found" not in str(erro):
            raise

    referencias = {}
    universais = sorted(PASTA_TRABALHO.rglob("F-348*.xlsx"))
    if universais:
        referencias["Lista_Universal"] = str(universais[0])

    referencias["Lista_Pecas"] = caminho_lista_pecas

    return caminho_padrao, referencias, caminho_padrao.parent


def resolver_caminho(valor, base):
    caminho = Path(valor).expanduser()
    return caminho if caminho.is_absolute() else base / caminho


def preparar_referencia(nome, caminho):
    tabela = ler_tabela(caminho)
    coluna_codigo = encontrar_coluna(
        tabela, ("material", "codigo do produto", "codigo", "cod stara", "cod")
    )
    if not coluna_codigo:
        raise ValueError(f"Nao encontrei a coluna de codigo na referencia '{caminho}'.")
    coluna_descricao = encontrar_coluna(
        tabela, ("denominacao", "descricao do produto", "descricao", "produto", "nome")
    )
    tabela = tabela.copy()
    tabela["__codigo_norm__"] = tabela[coluna_codigo].map(normalizar_codigo)
    tabela = tabela[tabela["__codigo_norm__"] != ""].copy()
    tabela["__descricao_ref__"] = (
        tabela[coluna_descricao].fillna("").astype(str) if coluna_descricao else ""
    )
    duplicados = tabela[tabela["__codigo_norm__"].duplicated(keep=False)].copy()
    mapa = tabela.drop_duplicates("__codigo_norm__", keep="first").set_index("__codigo_norm__")
    return {
        "nome": nome,
        "caminho": str(caminho),
        "coluna_codigo": str(coluna_codigo),
        "mapa": mapa,
        "duplicados": duplicados,
    }


def main():
    config_path = escolher_config()
    entrada_padrao, config, base_config = preparar_execucao(config_path)

    entrada_valor = config.get("Arquivo_Auditoria") or config.get("Arquivo_Saida") or config.get("Arquivo_Entrada")
    entrada = resolver_caminho(entrada_valor, base_config) if entrada_valor else entrada_padrao
    if not entrada.exists():
        raise FileNotFoundError(f"Tabela a conferir nao encontrada: {entrada}")

    referencias = []
    avisos = []
    caminhos_referencias = set()
    for chave, valor in config.items():
        if not (chave.lower().startswith("lista_") or chave.lower().startswith("tabela_referencia")):
            continue
        caminho = resolver_caminho(valor, base_config)
        if not caminho.exists():
            avisos.append(f"Referencia ausente: {caminho}")
            continue
        nome = re.sub(r"[^A-Za-z0-9]+", "_", chave).strip("_").upper()
        referencias.append(preparar_referencia(nome, caminho))
        caminhos_referencias.add(caminho.resolve())

    entradas_thomaz = (
        ("MOV_THOMAZ", config.get("Arquivo_Movimentacao", CAMINHO_MOV_THOMAZ)),
        ("ESTOQUE_THOMAZ", config.get("Arquivo_Estoque", CAMINHO_ESTOQUE_THOMAZ)),
        ("LISTA_PECAS", config.get("Arquivo_Lista_Pecas", caminho_lista_pecas)),
    )
    for nome, valor in entradas_thomaz:
        caminho = resolver_caminho(valor, base_config)
        caminho_resolvido = caminho.resolve()
        if caminho_resolvido in caminhos_referencias:
            continue
        if not caminho.exists():
            avisos.append(f"Referencia ausente: {caminho}")
            continue
        referencias.append(preparar_referencia(nome, caminho))
        caminhos_referencias.add(caminho_resolvido)
    if not referencias:
        raise FileNotFoundError(
            "Nenhuma referencia existente foi encontrada no CONFIG. "
            "Confira Lista_Universal/Lista_Pecas ou acrescente Tabela_Referencia_1, Tabela_Referencia_2."
        )

    conferida = ler_tabela(entrada).copy()
    coluna_codigo = encontrar_coluna(
        conferida, ("codigo produto", "codigo_produto", "material", "codigo", "cod stara", "cod")
    )
    if not coluna_codigo:
        raise ValueError(f"Nao encontrei a coluna de codigo na tabela a conferir: {entrada}")
    coluna_descricao = encontrar_coluna(conferida, ("descricao produto", "descricao", "denominacao", "produto"))
    conferida["__codigo_norm__"] = conferida[coluna_codigo].map(normalizar_codigo)
    conferida["Codigo_normalizado"] = conferida["__codigo_norm__"]

    status = pd.Series("NAO_ENCONTRADO", index=conferida.index)
    status[conferida["__codigo_norm__"] == ""] = "SEM_CODIGO"
    duplicidades = []
    for referencia in referencias:
        prefixo = referencia["nome"]
        mapa = referencia["mapa"]
        encontrado = conferida["__codigo_norm__"].map(mapa.index.to_series()).notna()
        status[encontrado] = "ENCONTRADO_EM_REFERENCIA"
        conferida[f"PROCV_{prefixo}"] = conferida["__codigo_norm__"].map(mapa.index.to_series())
        conferida[f"CODIGO_{prefixo}"] = conferida["__codigo_norm__"].map(mapa.index.to_series())
        conferida[f"DESCRICAO_{prefixo}"] = conferida["__codigo_norm__"].map(mapa["__descricao_ref__"])
        conferida[f"DESCRICAO_{prefixo}"] = conferida[f"DESCRICAO_{prefixo}"].fillna("")
        if not referencia["duplicados"].empty:
            duplicidades.append(referencia["duplicados"].assign(Referencia=prefixo))

    conferida["Status_Conferencia"] = status
    conferida["Quantidade_Referencias"] = 0
    for referencia in referencias:
        coluna = f"PROCV_{referencia['nome']}"
        conferida["Quantidade_Referencias"] += conferida[coluna].notna().astype(int)
    conferida = conferida.drop(columns=["__codigo_norm__"])

    agora = datetime.now().strftime("%Y-%m-%d_%Hh%Mm%S")
    PASTA_SAIDA_CONFERENCIA.mkdir(parents=True, exist_ok=True)
    saida = PASTA_SAIDA_CONFERENCIA / f"CONFERENCIA_PROCV_{agora}.xlsx"
    resumo = pd.DataFrame([
        {"Item": "Arquivo CONFIG", "Valor": str(config_path.resolve())},
        {"Item": "Tabela conferida", "Valor": str(entrada.resolve())},
        {"Item": "Coluna usada como chave", "Valor": str(coluna_codigo)},
        {"Item": "Linhas conferidas", "Valor": len(conferida)},
        {"Item": "Encontrados em alguma referencia", "Valor": int((status == "ENCONTRADO_EM_REFERENCIA").sum())},
        {"Item": "Nao encontrados", "Valor": int((status == "NAO_ENCONTRADO").sum())},
        {"Item": "Sem codigo", "Valor": int((status == "SEM_CODIGO").sum())},
        {"Item": "Referencias carregadas", "Valor": len(referencias)},
        {"Item": "Avisos", "Valor": " | ".join(avisos) if avisos else "Nenhum"},
    ])
    referencias_resumo = pd.DataFrame([
        {"Referencia": ref["nome"], "Arquivo": ref["caminho"], "Coluna_codigo": ref["coluna_codigo"], "Linhas_unicas": len(ref["mapa"])}
        for ref in referencias
    ])
    duplicidades_saida = pd.concat(duplicidades, ignore_index=True) if duplicidades else pd.DataFrame()
    saida.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(saida, engine="openpyxl") as escritor:
        conferida.to_excel(escritor, sheet_name="CONFERENCIA", index=False)
        resumo.to_excel(escritor, sheet_name="RESUMO", index=False)
        referencias_resumo.to_excel(escritor, sheet_name="REFERENCIAS", index=False)
        duplicidades_saida.to_excel(escritor, sheet_name="DUPLICIDADES_REF", index=False)
    print(f"[OK] Conferencia PROCV gerada: {saida}")
    print(f"[OK] Linhas: {len(conferida)} | Encontradas: {(status == 'ENCONTRADO_EM_REFERENCIA').sum()} | Nao encontradas: {(status == 'NAO_ENCONTRADO').sum()}")
    for aviso in avisos:
        print(f"[AVISO] {aviso}")


if __name__ == "__main__":
    main()