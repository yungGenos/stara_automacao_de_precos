"""
Confere, via PROCV independente, se os dados gerados pelo MELHORIAS-09-09-2025DEBUG-PREÇO-SOLUTION.py
(batidos contra as tabelas de referência) realmente batem com as regras do processo.

Para cada linha da AUDITORIA e dos EXCLUIDOS, este script refaz o PROCV nas tabelas de
referência (lista universal, lista de lojas, clientes TOP 10, bicos de pulverização e
listas de preços por período) e compara o resultado com o que foi gravado no arquivo final.
"""

import re
import unicodedata
from datetime import datetime
from pathlib import Path

import pandas as pd

# ================================
# Pastas e caminhos (mesmos usados no MELHORIAS-09-09-2025DEBUG-PREÇO-SOLUTION.py)
# ================================
PASTA_REFERENCIAS = Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara")
PASTA_MELHORIA = Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Geracão_veleti\saida_melhoria2026")
PASTA_RESULTADOS = Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\SAIDA_CONFERECIA_PROCV_2025")

CAMINHO_AUDITORIA = PASTA_MELHORIA / "AUDITORIA__PREÇOS_   PEÇAS ROSSATO IJUI  - 2025.xlsx"
CAMINHO_EXCLUIDOS = PASTA_MELHORIA / "EXCLUIDOS-PREÇOS_   PEÇAS ROSSATO IJUI  - 2025.xlsx"
#QUANDO NÃO OUVER CAMINHO_AUDITORIA 
CAMINHO_MOVIMENTAÇÃO = Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\AUDITORIA - ROSSATO TUPANCIRETA - 2026\ROSSATO TUPANCIRETÃ - movimentacao_itens_mod3_27-10-2026_09h09m13s099ms.csv")

DATA_FIM_TOP10 = pd.Timestamp("2026-02-15")
TOL = 1e-9
# Mesmos CNPJs da própria STARA usados como motivo de exclusão "CNPJ STARA" nos scripts de geração
CNPJS_STARA_EXCLUIR = {"91495499000100", "91495499000615"}


def _norm_doc(s: pd.Series) -> pd.Series:
    # remove o ".0" que o Excel adiciona quando a coluna vem como número (float) antes de tirar os não-dígitos
    documentos = s.astype('string').str.replace(r"\.0$", "", regex=True).str.replace(r"\D", "", regex=True).str.strip()
    documentos = documentos.mask(documentos.str.len().eq(10), documentos.str.zfill(11))
    return documentos.mask(documentos.str.len().eq(13), documentos.str.zfill(14))


def _cnpj_valido(s: pd.Series) -> pd.Series:
    s_norm = _norm_doc(s)
    return (
        s_norm.notna()
        & s_norm.str.len().isin([11, 14])
        & (~s_norm.str.fullmatch(r"0+"))
    )


def normalizar_codigo(valor) -> str:
    if pd.isna(valor):
        return ""
    texto = str(valor).strip()
    texto = re.sub(r"\.0+$", "", texto)  # remove ".0" que o Excel adiciona em códigos numéricos
    texto = re.sub(r"[\s\-\._]", "", texto)
    return texto.upper()


def _resolve_lista_caminho(*parts: str) -> Path:
    candidatos = [
        PASTA_REFERENCIAS.joinpath(*parts),
        PASTA_REFERENCIAS.joinpath("Listas de Preços 2026", "Listas de Preços 2026", *parts),
        PASTA_REFERENCIAS.joinpath("Listas de Preços 2025", "Listas de Preços 2025", *parts),
    ]
    for c in candidatos:
        if c.exists():
            return c
    return candidatos[0]


# ================================
# 1) Carregar tabelas de referência
# ================================
def carregar_referencias():
    lista_universal = pd.read_excel(
        PASTA_REFERENCIAS / "F-348_LISTA DE MATERIAIS UNIVERSAIS_REV 13 (29.06.2026).xlsx",
        header=1,
    )
    universal_codigos = set(lista_universal["Material"].map(normalizar_codigo)) - {""}

    lista_lojas = pd.read_excel(PASTA_REFERENCIAS / "arquvios excel melhorias" / "Lista_de_lojas_stara.xlsx")
    lista_lojas.columns = lista_lojas.columns.str.strip()
    lojas_validas = set(_norm_doc(lista_lojas.rename(columns={"CNPJ": "CPF_CNPJ"})["CPF_CNPJ"])) - {""}

    clientes_top10 = pd.read_excel(
        PASTA_REFERENCIAS / "arquvios excel melhorias" / "CLIENTES TOP 10 STARA 2025.xlsx"
    )
    clientes_top10.columns = clientes_top10.columns.astype(str).str.strip()
    if "CPF/CNPJ" not in clientes_top10.columns:
        raise ValueError("Não foi possível localizar a coluna de CPF/CNPJ na planilha TOP 10.")
    top10_validos = set(_norm_doc(clientes_top10["CPF/CNPJ"])) - {""}

    bicos = pd.read_excel(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\arquvios excel melhorias\Bicos de Pulverização.xlsx")
    bicos_codigos = set(bicos.rename(columns={"Código": "CÓD"})["CÓD"].map(normalizar_codigo)) - {""}

    listas_precos = [
        {
            "caminho": PASTA_REFERENCIAS / "Lista de Preços 2025" / "lista dezembro" / "Dezembro - Atualização F-376 - Envio 03_12_24" / "F-376- Atualização da Lista de Preços de Peças - RS - DEZEMBRO.xlsx",
            "data_inicio": "2024-12-18",
            "data_fim": "2025-01-19",
        },
        {
            "caminho": _resolve_lista_caminho(
                "Lista de Preços 2025", "Listas de Preços 2025", "Fevereiro - Atualização F-376 - Envio 27_02_25",
                "F-376- Atualização da Lista de Preços de Peças - RS - FEVEREIRO.xlsx",
            ),
            "data_inicio": "2025-02-04",
            "data_fim": "2025-04-08",
        },
        {
            "caminho": _resolve_lista_caminho(
                "Lista de Preços 2025", "Listas de Preços 2025", "Abril - Completa F-321 - Envio - 09_04_25",
                "F-321-Lista de Preços de Peças - RS - ABRIL 2025.xlsx",
            ),
            "data_inicio": "2025-04-24",
            "data_fim": "2025-07-06",
        },
        {
            "caminho": _resolve_lista_caminho(
                "Lista de Preços 2025", "Listas de Preços 2025", "Julho - Completa F-321 - Envio 07_07_25",
                "F-321-Lista de Preços de Peças - RS - JULHO 2025.xlsx",
            ),
            "data_inicio": "2025-07-22",
            "data_fim": "2025-09-08",
        },
        {
            "caminho": _resolve_lista_caminho(
                "Lista de Preços 2025", "Listas de Preços 2025", "Setembro - Atualização F-376",
                "F-376- Atualização da Lista de Preços de Peças - RS - SETEMBRO.xlsx",
            ),
            "data_inicio": "2025-09-24",
            "data_fim": "2025-10-23",
        },
        {
            "caminho": _resolve_lista_caminho(
                "Lista de Preços 2025", "Listas de Preços 2025", "Outubro - Completa F-321", "STARA",
                "F-321-Lista de Preços de Peças STARA - RS - OUTUBRO 2025.xlsx",
            ),
            "data_inicio": "2025-11-08",
            "data_fim": "2025-11-19",
        },
        {
            "caminho": _resolve_lista_caminho(
                "Lista de Preços 2025", "Listas de Preços 2025", "Dezembro - Atualização F-376", "STARA+DSH - V2",
                "F-376- Atualização da Lista de Preços de Peças STARA+DSH - RS - DEZEMBRO 2025.xlsx",
            ),
            "data_inicio": "2025-12-19",
            "data_fim": "2025-12-31",
        },
    ]

    precos_por_periodo = {}
    periodos_lista = []
    for lista in listas_precos:
        caminho = Path(lista["caminho"])
        if not caminho.exists():
            print(f"[AVISO] Lista de preço não encontrada, ignorando: {caminho}")
            continue
        tabela = pd.read_excel(caminho, header=1)
        tabela.columns = tabela.columns.str.strip()
        tabela = tabela.rename(columns={"Material": "Código_Produto", "Preço Sugerido De Venda": "Preco_Sugerido_Stara"})
        tabela["__codigo_norm__"] = tabela["Código_Produto"].map(normalizar_codigo)
        tabela = tabela[tabela["__codigo_norm__"] != ""]
        mapa = tabela.drop_duplicates("__codigo_norm__", keep="first").set_index("__codigo_norm__")["Preco_Sugerido_Stara"]
        data_inicio = pd.to_datetime(lista["data_inicio"])
        data_fim = pd.to_datetime(lista["data_fim"])
        periodo_chave = f"{data_inicio.date()} a {data_fim.date()}"
        precos_por_periodo[periodo_chave] = mapa
        periodos_lista.append({"chave": periodo_chave, "data_inicio": data_inicio, "data_fim": data_fim, "mapa": mapa})

    return {
        "universal_codigos": universal_codigos,
        "lojas_validas": lojas_validas,
        "top10_validos": top10_validos,
        "bicos_codigos": bicos_codigos,
        "precos_por_periodo": precos_por_periodo,
        "periodos_lista": periodos_lista,
    }


# ================================
# 2) PROCV independente + comparação linha a linha
# ================================
def _sim_nao(valor) -> str:
    if pd.isna(valor):
        return "N/D"
    return "SIM" if bool(valor) else "NÃO"


NOME_TABELA_EXTENSO = {
    "AUDITORIA": "Tabela de Auditoria de Preços",
    "EXCLUIDOS": "Tabela de Itens Excluídos",
    "MOVIMENTACAO": "Relatório de Movimentação dos Itens",
}

# Mapeamento de colunas do relatório bruto de Movimentação (usado apenas quando
# CAMINHO_AUDITORIA não existir, para conferir a Movimentação junto com os EXCLUIDOS)
MAPEAMENTO_MOVIMENTACAO = {
    "Códg Mestre": "Código_Produto",
    "Cdg Mestre": "Código_Produto",
    "Data de Emissão": "Data_Emissao",
    "CNPJ / CPF": "CPF_CNPJ",
    "CNPJ*": "CPF_CNPJ",
    "Preço Unitário": "Preco_Unitario",
    "Código do produto": "Código_Produto",
    "Data de emissão": "Data_Emissao",
    "CPF/CNPJ do fornecedor/cliente": "CPF_CNPJ",
    "Preço unitário": "Preco_Unitario",
}

NOME_REFERENCIA_EXTENSO = {
    "Universal": "Lista Universal de Materiais (F-348)",
    "Loja": "Lista de Lojas/Concessionárias Stara",
    "Top10": "Lista de Clientes TOP 10",
    "Bico": "Lista de Bicos de Pulverização",
    "Preco_Sugerido": "Lista de Preços de Peças (por período)",    "CNPJ_Stara": "CNPJ da própria STARA",}


def _procv_preco_sugerido(row, precos_por_periodo):
    mapa = precos_por_periodo.get(row.get("Periodo_Lista"))
    if mapa is None:
        return pd.NA
    return mapa.get(row["__codigo_norm__"], pd.NA)


def _to_num(serie: pd.Series) -> pd.Series:
    s = (
        serie.astype(str)
        .str.replace("R$", "", regex=False)
        .str.replace(r"\.(?=.*,)", "", regex=True)  # remove milhar quando há vírgula decimal
        .str.replace(",", ".", regex=False)
        .str.strip()
    )
    return pd.to_numeric(s, errors="coerce")


def _achar_periodo(data_emissao, periodos_lista) -> str | float:
    if pd.isna(data_emissao):
        return pd.NA
    for periodo in periodos_lista:
        if periodo["data_inicio"] <= data_emissao <= periodo["data_fim"]:
            return periodo["chave"]
    return pd.NA


def _chaves_coluna(nome: str) -> set[str]:
    """Chaves de comparação do cabeçalho: sem acento e com os caracteres não-ASCII simplesmente removidos
    (o que acontece quando o CSV foi exportado com acentos corrompidos)."""
    nome = unicodedata.normalize("NFC", str(nome)).lower()
    sem_acento = unicodedata.normalize("NFKD", nome).encode("ascii", "ignore").decode()
    sem_nao_ascii = nome.encode("ascii", "ignore").decode()
    return {re.sub(r"[^a-z0-9]", "", t) for t in (sem_acento, sem_nao_ascii)}


def carregar_movimentacao(caminho: Path) -> pd.DataFrame:
    """Lê o relatório de movimentação em Excel ou CSV e padroniza as colunas."""
    if caminho.suffix.lower() in {".xlsx", ".xls", ".xlsm"}:
        df = pd.read_excel(caminho)
    else:
        df = pd.read_csv(caminho, encoding="iso-8859-1", sep=";")
    df.columns = df.columns.astype(str).str.strip()

    # Reconhece cabeçalhos com acento, sem acento ou com acentos corrompidos ("Pre�o unit�rio")
    chaves_mapa = {}
    for orig, novo in MAPEAMENTO_MOVIMENTACAO.items():
        for chave in _chaves_coluna(orig):
            chaves_mapa.setdefault(chave, novo)
    renomear = {}
    for coluna in df.columns:
        for chave in _chaves_coluna(coluna):
            if chave in chaves_mapa:
                renomear[coluna] = chaves_mapa[chave]
                break
    df = df.rename(columns=renomear)

    obrigatorias = {"Código_Produto", "Data_Emissao", "CPF_CNPJ", "Preco_Unitario"}
    ausentes = obrigatorias.difference(df.columns)
    if ausentes:
        raise KeyError(f"Colunas obrigatórias ausentes na Movimentação dos Itens: {sorted(ausentes)}")

    df["Data_Emissao"] = pd.to_datetime(df["Data_Emissao"], errors="coerce", dayfirst=True)
    df["Preco_Unitario"] = _to_num(df["Preco_Unitario"])
    return df


def conferir_movimentacao(caminho: Path, refs: dict) -> pd.DataFrame | None:
    """Confere a Movimentação dos Itens (usada no lugar da AUDITORIA quando ela não existir):
    PROCV de Universal/Loja/Top10/Bico + comparação do Preço Unitário praticado com o Preço
    Sugerido recalculado a partir da lista de preços vigente na Data_Emissao."""
    if not caminho.exists():
        print(f"[AVISO] Movimentação dos Itens não encontrada, pulando: {caminho}")
        return None

    df = carregar_movimentacao(caminho)
    df["__codigo_norm__"] = df["Código_Produto"].map(normalizar_codigo)

    df["PROCV_Universal"] = df["__codigo_norm__"].isin(refs["universal_codigos"])
    df["PROCV_Bico"] = df["__codigo_norm__"].isin(refs["bicos_codigos"])

    cpf_norm = _norm_doc(df["CPF_CNPJ"])
    df["PROCV_Loja"] = cpf_norm.isin(refs["lojas_validas"])
    df["PROCV_Top10"] = (df["Data_Emissao"] <= DATA_FIM_TOP10) & cpf_norm.isin(refs["top10_validos"])

    df["Periodo_Lista"] = df["Data_Emissao"].map(lambda d: _achar_periodo(d, refs["periodos_lista"]))
    df["PROCV_Preco_Sugerido"] = df.apply(lambda r: _procv_preco_sugerido(r, refs["precos_por_periodo"]), axis=1)

    praticado = pd.to_numeric(df["Preco_Unitario"], errors="coerce")
    recalculado = pd.to_numeric(df["PROCV_Preco_Sugerido"], errors="coerce")
    df["Bate_Preco_Sugerido"] = (praticado - recalculado).abs().le(TOL) | (praticado.isna() & recalculado.isna())

    nome_tabela_extenso = NOME_TABELA_EXTENSO["MOVIMENTACAO"]

    df["Resultado_PROCV"] = [
        (
            f"{NOME_REFERENCIA_EXTENSO['Universal']}={_sim_nao(row['PROCV_Universal'])}; "
            f"{NOME_REFERENCIA_EXTENSO['Loja']}={_sim_nao(row['PROCV_Loja'])}; "
            f"{NOME_REFERENCIA_EXTENSO['Top10']}={_sim_nao(row['PROCV_Top10'])}; "
            f"{NOME_REFERENCIA_EXTENSO['Bico']}={_sim_nao(row['PROCV_Bico'])}; "
            f"{NOME_REFERENCIA_EXTENSO['Preco_Sugerido']}="
            f"{'N/D' if pd.isna(row['PROCV_Preco_Sugerido']) else row['PROCV_Preco_Sugerido']}"
        )
        for _, row in df.iterrows()
    ]

    observacoes = []
    for _, row in df.iterrows():
        if pd.notna(row["Bate_Preco_Sugerido"]) and not bool(row["Bate_Preco_Sugerido"]):
            observacoes.append(
                f"{nome_tabela_extenso}: {NOME_REFERENCIA_EXTENSO['Preco_Sugerido']} preço unitário praticado="
                f"{row['Preco_Unitario'] if pd.notna(row['Preco_Unitario']) else 'N/D'} x PROCV="
                f"{row['PROCV_Preco_Sugerido'] if pd.notna(row['PROCV_Preco_Sugerido']) else 'N/D'} "
                f"(período {row.get('Periodo_Lista', 'N/D')})"
            )
        else:
            observacoes.append("")
    df["Observacao_Conferencia"] = observacoes

    df["Bate_Tudo"] = df["Bate_Preco_Sugerido"].fillna(True)
    df["Tabela_Origem_Extenso"] = nome_tabela_extenso

    return df.drop(columns=["__codigo_norm__"])


def conferir_tabela(caminho: Path, nome_tabela: str, refs: dict) -> pd.DataFrame | None:
    if not caminho.exists():
        print(f"[AVISO] Tabela a conferir não encontrada, pulando: {caminho}")
        return None

    df = pd.read_excel(caminho)
    df["Data_Emissao"] = pd.to_datetime(df["Data_Emissao"], errors="coerce")
    df["__codigo_norm__"] = df["Código_Produto"].map(normalizar_codigo)

    # ---- PROCV independente das flags gravadas no arquivo final ----
    df["PROCV_Universal"] = df["__codigo_norm__"].isin(refs["universal_codigos"])
    df["PROCV_Bico"] = df["__codigo_norm__"].isin(refs["bicos_codigos"])

    cpf_norm = _norm_doc(df["CPF_CNPJ"])
    df["PROCV_Loja"] = cpf_norm.isin(refs["lojas_validas"])
    df["PROCV_Top10"] = (df["Data_Emissao"] <= DATA_FIM_TOP10) & cpf_norm.isin(refs["top10_validos"])
    df["PROCV_CNPJ_Stara"] = cpf_norm.isin(CNPJS_STARA_EXCLUIR)

    df["PROCV_Preco_Sugerido"] = df.apply(lambda r: _procv_preco_sugerido(r, refs["precos_por_periodo"]), axis=1)

    # ---- Comparação: preço sugerido gravado x preço sugerido recalculado ----
    if "Preco_Sugerido_Stara" in df.columns:
        gravado = pd.to_numeric(df["Preco_Sugerido_Stara"], errors="coerce")
        recalculado = pd.to_numeric(df["PROCV_Preco_Sugerido"], errors="coerce")
        df["Bate_Preco_Sugerido"] = (gravado - recalculado).abs().le(TOL) | (gravado.isna() & recalculado.isna())
    else:
        df["Bate_Preco_Sugerido"] = pd.NA

    desconto = pd.to_numeric(df.get("Desconto_%"), errors="coerce")
    ajuste = pd.to_numeric(df.get("Ajuste_%"), errors="coerce")
    desconto_ate_20 = ajuste.lt(-TOL) & desconto.le(20 + TOL)
    deveria_ser_excluida = (
        df["PROCV_Universal"]
        | df["PROCV_Loja"]
        | df["PROCV_CNPJ_Stara"]
        | (df["PROCV_Bico"] & desconto_ate_20)
        | (df["PROCV_Top10"] & desconto_ate_20)
    )

    nome_tabela_extenso = NOME_TABELA_EXTENSO.get(nome_tabela, nome_tabela)

    if nome_tabela == "AUDITORIA":
        # Nenhuma linha da auditoria deveria bater com motivo de exclusão
        df["Bate_Situacao"] = ~deveria_ser_excluida
        mensagem_situacao = (
            f"{nome_tabela_extenso}: PROCV indica motivo de exclusão "
            f"({NOME_REFERENCIA_EXTENSO['Universal']}/{NOME_REFERENCIA_EXTENSO['Loja']}/"
            f"{NOME_REFERENCIA_EXTENSO['Top10']}/{NOME_REFERENCIA_EXTENSO['Bico']}/"
            f"{NOME_REFERENCIA_EXTENSO['CNPJ_Stara']}) que não foi respeitado"
        )
    else:  # EXCLUIDOS
        # Toda linha excluída deveria ter pelo menos um motivo confirmado pelo PROCV
        df["Bate_Situacao"] = deveria_ser_excluida
        mensagem_situacao = (
            f"{nome_tabela_extenso}: linha foi excluída mas o PROCV não confirma nenhum motivo de exclusão "
            f"em nenhuma das listas de referência"
        )

    # ---- Coluna com o resultado literal do PROCV, com o nome por extenso de cada tabela de referência ----
    df["Resultado_PROCV"] = [
        (
            f"{NOME_REFERENCIA_EXTENSO['Universal']}={_sim_nao(row['PROCV_Universal'])}; "
            f"{NOME_REFERENCIA_EXTENSO['Loja']}={_sim_nao(row['PROCV_Loja'])}; "
            f"{NOME_REFERENCIA_EXTENSO['Top10']}={_sim_nao(row['PROCV_Top10'])}; "
            f"{NOME_REFERENCIA_EXTENSO['Bico']}={_sim_nao(row['PROCV_Bico'])}; "
            f"{NOME_REFERENCIA_EXTENSO['CNPJ_Stara']}={_sim_nao(row['PROCV_CNPJ_Stara'])}; "
            f"{NOME_REFERENCIA_EXTENSO['Preco_Sugerido']}="
            f"{'N/D' if pd.isna(row['PROCV_Preco_Sugerido']) else row['PROCV_Preco_Sugerido']}"
        )
        for _, row in df.iterrows()
    ]

    # ---- Observação detalhada por linha, com o nome por extenso da tabela e os valores encontrados no PROCV ----
    observacoes = []
    for idx, row in df.iterrows():
        partes = []
        if not row["Bate_Situacao"]:
            partes.append(mensagem_situacao)
        bate_preco = row["Bate_Preco_Sugerido"]
        if pd.notna(bate_preco) and not bool(bate_preco):
            gravado_val = row.get("Preco_Sugerido_Stara", pd.NA)
            procv_val = row["PROCV_Preco_Sugerido"]
            partes.append(
                f"{nome_tabela_extenso}: {NOME_REFERENCIA_EXTENSO['Preco_Sugerido']} gravado="
                f"{gravado_val if pd.notna(gravado_val) else 'N/D'} x PROCV="
                f"{procv_val if pd.notna(procv_val) else 'N/D'} (período {row.get('Periodo_Lista', 'N/D')})"
            )
        observacoes.append(" | ".join(partes))
    df["Observacao_Conferencia"] = observacoes

    df["Bate_Tudo"] = df["Bate_Situacao"] & df["Bate_Preco_Sugerido"].fillna(True)
    df["Tabela_Origem_Extenso"] = nome_tabela_extenso

    return df.drop(columns=["__codigo_norm__"])


def _formatar_para_excel(df: pd.DataFrame) -> pd.DataFrame:
    """Converte as colunas booleanas de PROCV/Bate para SIM/NÃO, deixando a planilha legível."""
    df = df.copy()
    colunas_booleanas = [c for c in df.columns if c.startswith("PROCV_") or c.startswith("Bate_")]
    for coluna in colunas_booleanas:
        if coluna == "PROCV_Preco_Sugerido":
            continue
        df[coluna] = df[coluna].map(_sim_nao)
    return df


# ================================
# 3) Execução principal
# ================================
def main():
    refs = carregar_referencias()

    # Path("") vira "." e Path(".").exists() é True, então checamos explicitamente se o caminho foi preenchido
    caminho_auditoria_definido = bool(str(CAMINHO_AUDITORIA).strip(". "))
    if caminho_auditoria_definido and CAMINHO_AUDITORIA.exists():
        df_auditoria = conferir_tabela(CAMINHO_AUDITORIA, "AUDITORIA", refs)
        df_movimentacao = None
    else:
        print(
            f"[AVISO] CAMINHO_AUDITORIA não encontrado ({CAMINHO_AUDITORIA}); "
            "conferindo EXCLUIDOS junto com a Movimentação dos Itens no lugar da AUDITORIA."
        )
        df_auditoria = None
        df_movimentacao = conferir_movimentacao(CAMINHO_MOVIMENTAÇÃO, refs)

    df_excluidos = conferir_tabela(CAMINHO_EXCLUIDOS, "EXCLUIDOS", refs)

    linhas_resumo = []
    divergencias = []
    for nome, df in (("AUDITORIA", df_auditoria), ("EXCLUIDOS", df_excluidos), ("MOVIMENTACAO", df_movimentacao)):
        if df is None:
            continue
        total = len(df)
        ok = int(df["Bate_Tudo"].sum())
        linhas_resumo.append({
            "Tabela": NOME_TABELA_EXTENSO.get(nome, nome),
            "Linhas_Conferidas": total,
            "Batem": ok,
            "Nao_Batem": total - ok,
        })
        div = df[~df["Bate_Tudo"]].copy()
        if not div.empty:
            div.insert(0, "Tabela_Origem", NOME_TABELA_EXTENSO.get(nome, nome))
            divergencias.append(div)

    df_resumo = pd.DataFrame(linhas_resumo)
    df_divergencias = pd.concat(divergencias, ignore_index=True) if divergencias else pd.DataFrame()

    timestamp = datetime.now().strftime("%Y-%m-%d_%Hh%Mm")
    caminho_saida = PASTA_RESULTADOS / f"CONFERENCIA_PROCV_{timestamp}.xlsx"
    PASTA_RESULTADOS.mkdir(exist_ok=True)
    with pd.ExcelWriter(caminho_saida, engine="openpyxl") as xls:
        df_resumo.to_excel(xls, sheet_name="RESUMO", index=False)
        if df_auditoria is not None:
            _formatar_para_excel(df_auditoria).to_excel(xls, sheet_name="AUDITORIA_CONFERIDA", index=False)
        if df_excluidos is not None:
            _formatar_para_excel(df_excluidos).to_excel(xls, sheet_name="EXCLUIDOS_CONFERIDA", index=False)
        if df_movimentacao is not None:
            _formatar_para_excel(df_movimentacao).to_excel(xls, sheet_name="MOVIMENTACAO_CONFERIDA", index=False)
        _formatar_para_excel(df_divergencias).to_excel(xls, sheet_name="DIVERGENCIAS", index=False)

    print(f"[OK] Conferência PROCV salva em: {caminho_saida}")
    for linha in linhas_resumo:
        print(f"[OK] {linha['Tabela']}: {linha['Batem']}/{linha['Linhas_Conferidas']} batem, {linha['Nao_Batem']} divergentes")
    if df_divergencias.empty:
        print("[OK] Nenhuma divergência encontrada entre os dados gerados e o PROCV nas tabelas de referência.")
    else:
        print(f"[ATENÇÃO] {len(df_divergencias)} linha(s) divergente(s). Ver aba DIVERGENCIAS em {caminho_saida}")


if __name__ == "__main__":
    main()
