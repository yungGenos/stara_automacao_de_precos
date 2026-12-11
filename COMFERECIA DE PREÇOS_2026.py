"""
Confere, via PROCV independente, se os dados gerados pelo MELHORIAS-2026-PREÇOS-SOLUTION.py
(batidos contra as tabelas de referência) realmente batem com as regras do processo.

Para cada linha da AUDITORIA e dos EXCLUIDOS, este script refaz o PROCV nas tabelas de
referência (lista universal, lista de lojas, clientes TOP 15, bicos de pulverização e
listas de preços por período) e compara o resultado com o que foi gravado no arquivo final.
"""

import re
from datetime import datetime
from pathlib import Path

import pandas as pd

# ================================
# Pastas e caminhos (mesmos usados no MELHORIAS-2026-PREÇOS-SOLUTION.py)
# ================================
PASTA_REFERENCIAS = Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara")
PASTA_MELHORIA = Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Geracão_veleti\saida_melhoria2026")
PASTA_RESULTADOS = Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\SAIDA_CONFERECIA_PROCV")

CAMINHO_AUDITORIA = Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\saida_melhoria_2026\AUDITORIA_PREÇOS__ARROZEIRA MARINA CACHOEIRA DO SUL - 2026.xlsx")
CAMINHO_EXCLUIDOS = Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\saida_melhoria_2026\EXCLUIDOS- ARROZEIRA MARINA CACHOEIRA DO SUL - 2026.xlsx")

DATA_INICIO_TOP15 = pd.Timestamp("2026-02-16")
DATA_INICIO_EXCLUSAO_20 = pd.Timestamp("2026-05-11")
DATA_FIM_EXCLUSAO_20 = pd.Timestamp("2026-05-15")
PRECO_UNITARIO_MINIMO = 5.00
TOL = 1e-9


def _norm_doc(s: pd.Series) -> pd.Series:
    return s.astype(str).str.replace(r"\D", "", regex=True).str.strip()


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

    clientes_top15 = pd.read_excel(
        PASTA_REFERENCIAS / "arquvios excel melhorias" / "F340 TOP 15 CLIENTES EXCEL ALTERADA - LEM (1).xlsx",
        sheet_name="F-340",
        header=9,
    )
    clientes_top15.columns = clientes_top15.columns.astype(str).str.strip()
    col_cpf = next(
        (c for c in clientes_top15.columns if c.strip().lower() in {"cpf/cnpj", "cpf_cnpj", "cnpj", "cpf/cnpj do cliente"}),
        None,
    )
    if col_cpf is None:
        raise ValueError("Não foi possível localizar a coluna de CPF/CNPJ na planilha TOP 15.")
    top15_validos = set(_norm_doc(clientes_top15[col_cpf])) - {""}

    bicos = pd.read_excel(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\arquvios excel melhorias\Bicos de Pulverização.xlsx")
    bicos_codigos = set(bicos.rename(columns={"Código": "CÓD"})["CÓD"].map(normalizar_codigo)) - {""}

    listas_precos = [
        {
            "caminho": PASTA_REFERENCIAS / "Lista de Preços 2025" / "Listas de Preços 2025" / "Dezembro - Atualização F-376" / "STARA+DSH - V2" / "F-376- Atualização da Lista de Preços de Peças STARA+DSH - RS - DEZEMBRO 2025.xlsx",
            "data_inicio": "2026-01-01",
            "data_fim": "2026-01-25",
        },
        {
            "caminho": _resolve_lista_caminho(
                "Fevereiro - Completa F-321", "Listas configuradas Fevereiro", "STARA+DSH",
                r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Listas de Preços 2026\Listas de Preços 2026\Fevereiro - Completa F-321\Listas configuradas Fevereiro\STARA+DSH\F-321-Lista de Preços de Peças STARA+DSH - RS - FEVEREIRO 2026.xlsx",
            ),
            "data_inicio": "2026-01-31",
            "data_fim": "2026-03-23",
        },
        {
            "caminho": _resolve_lista_caminho(
                "Abril - Completa F-321", "Listas configuradas Abril", "STARA+DSH",
                r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Listas de Preços 2026\Listas de Preços 2026\Abril - Completa F-321\Listas configuradas Abril\STARA+DSH\F-321-Lista de Preços de Peças STARA+DSH - RS - ABRIL 2026.xlsx",
            ),
            "data_inicio": "2026-03-29",
            "data_fim": "2026-05-21",
        },
        {
            "caminho": _resolve_lista_caminho(
                "Junho - Completa F-321", "Homologadas", "Listas configuradas Junho", "STARA+DSH",
                r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Listas de Preços 2026\Listas de Preços 2026\Junho - Completa F-321\Homologadas\Listas configuradas Junho\STARA+DSH\F-321-Lista de Preços de Peças STARA+DSH - RS - JUNHO 2026.xlsx",
            ),
            "data_inicio": "2026-05-27",
            "data_fim": "2026-06-14",
        },
        {
            "caminho": _resolve_lista_caminho(
                "Julho - Atualização F-376", "Homologadas", "Listas configuradas Julho", "STARA+DSH",
                r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Listas de Preços 2026\Listas de Preços 2026\Julho - Completa F-321\Homologadas\Listas configuradas Julho\STARA+DSH\F-321-Lista de Preços de Peças STARA+DSH - RS - JULHO 2026.xlsx",
            ),
            "data_inicio": "2026-07-05",
            "data_fim": "2026-07-30",
        },
        {
            "caminho": _resolve_lista_caminho(
                "Julho - Completa F-321 - V2", "Listas configuradas Julho", "STARA+DSH",
                r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Listas de Preços 2026\Listas de Preços 2026\Julho - Completa F-321 - V2\Listas configuradas Julho\STARA+DSH\F-321-Lista de Preços de Peças STARA+DSH - RS - JULHO 2026 - V2.xlsx",
            ),
            "data_inicio": "2026-08-05",
            "data_fim": "2026-08-16",
        },
    ]

    precos_por_periodo = {}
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
        periodo_chave = f"{pd.to_datetime(lista['data_inicio']).date()} a {pd.to_datetime(lista['data_fim']).date()}"
        precos_por_periodo[periodo_chave] = mapa

    return {
        "universal_codigos": universal_codigos,
        "lojas_validas": lojas_validas,
        "top15_validos": top15_validos,
        "bicos_codigos": bicos_codigos,
        "precos_por_periodo": precos_por_periodo,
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
}

NOME_REFERENCIA_EXTENSO = {
    "Universal": "Lista Universal de Materiais (F-348)",
    "Loja": "Lista de Lojas/Concessionárias Stara",
    "Top15": "Lista de Clientes TOP 15",
    "Bico": "Lista de Bicos de Pulverização",
    "Preco_Sugerido": "Lista de Preços de Peças (por período)",
}


def _procv_preco_sugerido(row, precos_por_periodo):
    mapa = precos_por_periodo.get(row.get("Periodo_Lista"))
    if mapa is None:
        return pd.NA
    return mapa.get(row["__codigo_norm__"], pd.NA)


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

    cnpj_valido = _cnpj_valido(df["CPF_CNPJ"])
    cpf_norm = _norm_doc(df["CPF_CNPJ"])
    df["PROCV_Loja"] = cnpj_valido & cpf_norm.isin(refs["lojas_validas"])
    df["PROCV_Top15"] = (df["Data_Emissao"] >= DATA_INICIO_TOP15) & cnpj_valido & cpf_norm.isin(refs["top15_validos"])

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
    preco_unitario = pd.to_numeric(df.get("Preco_Unitario"), errors="coerce")

    deveria_ser_excluida = (
        df["PROCV_Universal"]
        | df["PROCV_Loja"]
        | (df["PROCV_Top15"] & desconto_ate_20)
        | (df["PROCV_Bico"] & desconto_ate_20)
        | preco_unitario.lt(PRECO_UNITARIO_MINIMO)
    )

    nome_tabela_extenso = NOME_TABELA_EXTENSO.get(nome_tabela, nome_tabela)

    if nome_tabela == "AUDITORIA":
        # Nenhuma linha da auditoria deveria bater com motivo de exclusão
        df["Bate_Situacao"] = ~deveria_ser_excluida
        mensagem_situacao = (
            f"{nome_tabela_extenso}: PROCV indica motivo de exclusão "
            f"({NOME_REFERENCIA_EXTENSO['Universal']}/{NOME_REFERENCIA_EXTENSO['Loja']}/"
            f"{NOME_REFERENCIA_EXTENSO['Top15']}/{NOME_REFERENCIA_EXTENSO['Bico']}/preço mínimo) que não foi respeitado"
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
            f"{NOME_REFERENCIA_EXTENSO['Top15']}={_sim_nao(row['PROCV_Top15'])}; "
            f"{NOME_REFERENCIA_EXTENSO['Bico']}={_sim_nao(row['PROCV_Bico'])}; "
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

    df_auditoria = conferir_tabela(CAMINHO_AUDITORIA, "AUDITORIA", refs)
    df_excluidos = conferir_tabela(CAMINHO_EXCLUIDOS, "EXCLUIDOS", refs)

    linhas_resumo = []
    divergencias = []
    for nome, df in (("AUDITORIA", df_auditoria), ("EXCLUIDOS", df_excluidos)):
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
