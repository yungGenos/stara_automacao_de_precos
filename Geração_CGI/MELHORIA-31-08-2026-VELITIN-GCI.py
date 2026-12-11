import pandas as pd
from pathlib import Path
import numpy as np

# ================================
# Pastas
# ================================
PASTA_DADOS = Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\AUDITORIA-PIONEIRA COMERCIO CAMAQUA-2026")
PASTA_REFERENCIAS = Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara")
PASTA_RESULTADOS = Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Geração_CGI\MELHORIA_2026")
PASTA_TESTES = Path(r"C:\Desenvolvimento_Stara\TESTES")
caminho_mov = Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\AUDITORIA-PIONEIRA COMERCIO CAMAQUA-2026\movimentaçãoCamaquã.csv")
caminho_aud = PASTA_RESULTADOS / "AUDITORIA_PREÇOS__GCI_AUDITORIA -  PIONEIRA COMERCIO CAMAQUA- 2026.xlsx"  # permanece relativo à PASTA_RESULTADOS (agora igual a PASTA_DADOS)
caminho_exc = PASTA_RESULTADOS / "EXCLUIDOS-GCI_AUDITORIA -  PIONEIRA COMERCIO CAMAQUA- 2026.xlsx"  # permanece relativo à PASTA_RESULTADOS
caminho_qa  = PASTA_RESULTADOS / "QA-GCI_AUDITORIA -  PIONEIRA COMERCIO CAMAQUA- 2026.xlsx"  # permanece relativo à PASTA_RESULTADOS
caminho_discos_excluir = PASTA_REFERENCIAS / "arquvios excel melhorias" / "Discos remover da lista de preço.xlsx"
PASTA_RESULTADOS.mkdir(parents=True, exist_ok=True)

# ================================
# Mapeamento de colunas por DMS (este script roda APENAS para Solution)
# ================================
mapeamento_colunas = {
    "GCI": {
        "COD. STARA": "Código_Produto",
        "DESCRICAO DO PRODUTO": "Descricao_Produto",
        "DATA EMISSAO": "Data_Emissao",
        "DATA MOVIMENTACAO": "Data_Movimentacao",
        "CPF - CNPJ": "CPF_CNPJ",
        "PRECO UNT. PRATICADO": "Preco_Unitario",
        "NUMERO DO DOCUMENTO": "Numero_NF",
        "DESCRICAO DO MOVIMENTO": "Natureza_Operação",
        "RAZAO SOCIAL MOVIMENTO": "Razão_Social",
        "DESCONTO PRATICADO": "Desconto_Praticado",
        "QTD MOVIMENTADA": "Quantidade",
        "Classificação de movimento": "Classificação de Movimento",
    },
    "Velit": {
        "Códg Mestre": "Código_Produto",
        "Descrição": "Descricao_Produto",
        "Data de Emissão": "Data_Emissao",
        "CNPJ / CPF": "CPF_CNPJ",
        "CNPJ*": "CPF_CNPJ",
        "Preço Unitário": "Preco_Unitario",
        "Número NF": "Numero_NF",
        "Descrição Movimento": "Natureza_Operação",
        "Natureza da Operação": "Natureza_Operação",
        "Razão Social": "Razão_Social",
        "Desconto Unitário": "Desconto_Praticado",
        "Desconto_Praticado": "Desconto_Praticado",
        "Quantidade movimentada": "Quantidade",
        "Qtdade Movimentada": "Quantidade",
        "Classificação de Movimento": "Classificação de Movimento",
        "Classificação de Movimentação": "Classificação de Movimento",
    }
}

def detectar_dms(df: pd.DataFrame) -> str:
    colunas = set(df.columns.astype(str).str.strip())
    assinaturas = {
        "GCI": {"COD. STARA", "PRECO UNT. PRATICADO", "NUMERO DO DOCUMENTO"},
        "Velit": {"Códg Mestre", "Preço Unitário", "Data de Emissão"},
    }
    for dms, assinatura in assinaturas.items():
        if assinatura.issubset(colunas):
            return dms
    raise ValueError(
        "Não foi possível identificar o DMS do relatório. "
        "Cabeçalhos esperados: GCI ou Velit."
    )

def padronizar_colunas(df: pd.DataFrame, dms: str) -> pd.DataFrame:
    df.columns = df.columns.astype(str).str.strip()
    mapping = mapeamento_colunas[dms]
    df = df.rename(columns={orig: mapping[orig] for orig in mapping if orig in df.columns})
    if dms == "GCI" and "Data_Emissao" not in df.columns and "Data_Movimentacao" in df.columns:
        df["Data_Emissao"] = df["Data_Movimentacao"]
    if dms == "Velit" and "Descricao_Produto" not in df.columns and "Natureza_Operação" in df.columns:
        df["Descricao_Produto"] = df["Natureza_Operação"]
    if "Quantidade" not in df.columns:
        df["Quantidade"] = 1.0
    if "Classificação de Movimento" not in df.columns:
        quantidade = _to_num(df["Quantidade"])
        if dms == "GCI" and "Natureza_Operação" in df.columns:
            movimento = (
                df["Natureza_Operação"].astype('string')
                .str.normalize('NFKD')
                .str.encode('ascii', 'ignore')
                .str.decode('ascii')
                .str.upper()
            )
            df["Classificação de Movimento"] = np.where(
                movimento.str.contains(r"VENDA|SAIDA", regex=True, na=False),
                "SAÍDA",
                pd.NA,
            )
        else:
            df["Classificação de Movimento"] = np.select(
                [quantidade.lt(0), quantidade.gt(0)],
                ["SAÍDA", "ENTRADA"],
                default=pd.NA,
            )

    obrigatorias = {"Código_Produto", "Data_Emissao", "Preco_Unitario"}
    ausentes = obrigatorias.difference(df.columns)
    if ausentes:
        raise KeyError(f"Colunas obrigatórias ausentes após padronização ({dms}): {sorted(ausentes)}")
    return df

def ler_movimentacao(caminho: Path) -> pd.DataFrame:
    if caminho.suffix.lower() in {'.xls', '.xlsx', '.xlsm'}:
        return pd.read_excel(caminho)
    # CSV Velit/GCI com ; e possivelmente latin-1
    return pd.read_csv(
        caminho,
        encoding='iso-8859-1',
        sep=';',
        on_bad_lines='warn',
    )

def _norm_doc(s: pd.Series) -> pd.Series:
    return s.astype(str).str.replace(r'\D', '', regex=True).str.strip()

CNPJS_STARA_EXCLUIR = {"91495499000100", "91495499000615"}

def _to_num(serie: pd.Series) -> pd.Series:
    s = (
        serie.astype(str)
             .str.replace('R$', '', regex=False)
             .str.replace(r'\.(?=.*,)', '', regex=True)  # remove milhar quando há vírgula decimal
             .str.replace(',', '.', regex=False)
             .str.strip()
    )
    return pd.to_numeric(s, errors='coerce')

def _norm_codigo(serie: pd.Series) -> pd.Series:
    return (
        serie.astype('string')
             .str.strip()
             .str.replace(r'\.0$', '', regex=True)
    )

def _normalizar_codigo_exclusao(serie: pd.Series) -> pd.Series:
    return (
        serie.astype('string')
             .str.strip()
             .str.replace(r'\.0+$', '', regex=True)
             .str.replace(r'[^A-Za-z0-9]', '', regex=True)
             .str.upper()
             .fillna('')
    )

def _cnpj_valido(s: pd.Series) -> pd.Series:
    """Valida se o documento é preenchido, tem tamanho EXATO de CPF (11) ou CNPJ (14)
    e não é um placeholder zerado (ex.: '00000000000000')."""
    s_norm = _norm_doc(s)
    return (
        s_norm.notna()
        & (s_norm.astype(str).str.len().isin([11, 14]))          # <-- CORRIGIDO: antes aceitava 11..14 (incl. 12/13)
        & (~s_norm.astype(str).str.fullmatch(r'0+'))
    )

# ================================
# 1) Ler relatório de movimentação
# ================================
#TESTECAMINHOcaminho_mov = PASTA_DADOS / "movimentacao_itens_mod3_13-10-2025_10h34m20s066ms.csv"
rel_mov = ler_movimentacao(caminho_mov)
dms_origem = detectar_dms(rel_mov)
print(f"[INFO] DMS detectado: {dms_origem}")

rel_mov = padronizar_colunas(rel_mov, dms_origem)
rel_mov['Data_Emissao'] = pd.to_datetime(rel_mov['Data_Emissao'], errors='coerce', dayfirst=True)

# Mantém o CNPJ/CPF original do relatório como dado fiel da loja e usa uma chave
# normalizada apenas para comparação com listas de referência.
if 'CPF_CNPJ' in rel_mov.columns:
    rel_mov['CPF_CNPJ_ORIGINAL'] = rel_mov['CPF_CNPJ'].copy()
    rel_mov['CPF_CNPJ_CHAVE'] = _norm_doc(rel_mov['CPF_CNPJ'])
    rel_mov['CPF_CNPJ'] = rel_mov['CPF_CNPJ_ORIGINAL']

# ================================
# 2) Listas de referência
# ================================
lista_universal = pd.read_excel(
    PASTA_REFERENCIAS / "F-348_LISTA DE MATERIAIS UNIVERSAIS_REV 13 (29.06.2026).xlsx",
    header=1,
)
lista_universal = lista_universal[['Material']].drop_duplicates()
lista_universal['Material_Chave'] = _norm_codigo(lista_universal['Material'])

lista_lojas = pd.read_excel(PASTA_REFERENCIAS / "arquvios excel melhorias" / "Lista_de_lojas_stara.xlsx")
lista_lojas.columns = lista_lojas.columns.str.strip()
lista_lojas = lista_lojas.rename(columns={'CNPJ': 'CPF_CNPJ'})[['CPF_CNPJ']].drop_duplicates()
lista_lojas['CPF_CNPJ'] = _norm_doc(lista_lojas['CPF_CNPJ'])
# Remove placeholders e documentos inválidos; deduplica a lista final para não replicar o mesmo CNPJ
lista_lojas = lista_lojas[_cnpj_valido(lista_lojas['CPF_CNPJ'])].drop_duplicates().reset_index(drop=True)

clientes_top15 = pd.read_excel(
    PASTA_REFERENCIAS / "arquvios excel melhorias" / "F340 TOP 15 CLIENTES EXCEL ALTERADA - LEM (1).xlsx",
    sheet_name="F-340",
    header=9,
)
clientes_top15.columns = clientes_top15.columns.astype(str).str.strip()

# A planilha TOP 15 pode vir em outra aba/nomes de coluna conforme a versão do arquivo.
col_cpf = None
for nome in clientes_top15.columns:
    chave = nome.strip().lower()
    if chave in {'cpf/cnpj', 'cpf_cnpj', 'cnpj', 'cpf/cnpj do cliente'}:
        col_cpf = nome
        break

if col_cpf is None:
    raise ValueError("Não foi possível localizar a coluna de CPF/CNPJ na planilha TOP 15.")

clientes_top15 = clientes_top15.rename(columns={col_cpf: 'CPF_CNPJ'})[['CPF_CNPJ']].drop_duplicates()
clientes_top15['CPF_CNPJ'] = _norm_doc(clientes_top15['CPF_CNPJ'])
# Remove placeholders e mantém apenas documentos válidos e únicos para evitar replicação do mesmo cliente
clientes_top15 = clientes_top15[_cnpj_valido(clientes_top15['CPF_CNPJ'])].drop_duplicates().reset_index(drop=True)

bicos_pulverizacao = pd.read_excel(PASTA_REFERENCIAS / "arquvios excel melhorias" / "Bicos de Pulverização.xlsx")
bicos_pulverizacao = bicos_pulverizacao.rename(columns={'Código': 'CÓD'})[['CÓD']].drop_duplicates()
bicos_pulverizacao['CÓD_Chave'] = _norm_codigo(bicos_pulverizacao['CÓD'])

discos_para_remover = pd.read_excel(caminho_discos_excluir, usecols=['Código'])
codigos_discos_remover = set(_normalizar_codigo_exclusao(discos_para_remover['Código'])) - {''}
mask_discos_remover = _normalizar_codigo_exclusao(rel_mov['Código_Produto']).isin(codigos_discos_remover)
quantidade_discos_removidos = int(mask_discos_remover.sum())
rel_mov = rel_mov.loc[~mask_discos_remover].copy()
print(
    f"[INFO] Movimentações dos códigos da lista de discos removidas: "
    f"{quantidade_discos_removidos} linhas ({len(codigos_discos_remover)} códigos carregados)."
)

# CORRIGIDO: os sets de CNPJ válidos são montados UMA VEZ aqui fora do loop de períodos,
# em vez de serem recriados a cada iteração (antes eram recalculados a cada período, sem necessidade,
# já que lista_lojas/clientes_top15 não mudam dentro do loop).
lista_lojas_validas = set(lista_lojas['CPF_CNPJ'].dropna().tolist())
clientes_top15_validos = set(clientes_top15['CPF_CNPJ'].dropna().tolist())
DATA_INICIO_TOP15 = pd.Timestamp("2026-02-16")

# ================================
# 3) Listas de preços (com períodos)
# ================================
def _resolve_lista_caminho(*parts: str) -> Path:
    """Resolve o caminho real das listas de preço no workspace, aceitando a estrutura de pastas 2026/2025."""
    candidatos = [
        PASTA_REFERENCIAS.joinpath(*parts),
        PASTA_REFERENCIAS.joinpath("Listas de Preços 2026", "Listas de Preços 2026", *parts),
        PASTA_REFERENCIAS.joinpath("Listas de Preços 2025", "Listas de Preços 2025", *parts),
    ]
    for c in candidatos:
        if c.exists():
            return c
    return candidatos[0]

listas_precos = [
    # DEZEMBRO 2025 / JANEIRO 2026
    {
        "caminho": _resolve_lista_caminho(
            "Dezembro - Atualização F-376",
            "STARA+DSH - V2",
            r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Lista de Preços 2025\Listas de Preços 2025\Dezembro - Atualização F-376\STARA+DSH - V2\F-376- Atualização da Lista de Preços de Peças STARA+DSH - RS - DEZEMBRO 2025.xlsx",
        ),
        "data_inicio": "2026-01-01",
        "data_fim": "2026-01-25",
    },

    # FEVEREIRO / ABRIL 2026
    {
        "caminho": _resolve_lista_caminho(
            "Fevereiro - Completa F-321",
            "Listas configuradas Fevereiro",
            "STARA+DSH",
            r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Listas de Preços 2026\Listas de Preços 2026\Fevereiro - Completa F-321\Listas configuradas Fevereiro\STARA+DSH\F-321-Lista de Preços de Peças STARA+DSH - RS - FEVEREIRO 2026.xlsx",
        ),
        "data_inicio": "2026-01-31",
        "data_fim": "2026-03-23",
    },

    # ABRIL / JULHO 2026
    {
        "caminho": _resolve_lista_caminho(
            "Abril - Completa F-321",
            "Listas configuradas Abril",
            "STARA+DSH",
            r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Listas de Preços 2026\Listas de Preços 2026\Abril - Completa F-321\Listas configuradas Abril\STARA+DSH\F-321-Lista de Preços de Peças STARA+DSH - RS - ABRIL 2026.xlsx",
        ),
        "data_inicio": "2026-03-29",
        "data_fim": "2026-05-21",
    },

    # JUNHO 2026
    {
        "caminho": _resolve_lista_caminho(
            "Junho - Completa F-321",
            "Homologadas",
            "Listas configuradas Junho",
            "STARA+DSH",
            r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Listas de Preços 2026\Listas de Preços 2026\Junho - Completa F-321\Homologadas\Listas configuradas Junho\STARA+DSH\F-321-Lista de Preços de Peças STARA+DSH - RS - JUNHO 2026.xlsx",
        ),
        "data_inicio": "2026-05-27",
        "data_fim": "2026-06-14",
    },

    # JULHO 2026 (se existir no workspace)
    {
        "caminho": _resolve_lista_caminho(
            "Julho - Atualização F-376",
            "Homologadas",
            "Listas configuradas Julho",
            "STARA+DSH",
            r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Listas de Preços 2026\Listas de Preços 2026\Julho - Completa F-321\Homologadas\Listas configuradas Julho\STARA+DSH\F-321-Lista de Preços de Peças STARA+DSH - RS - JULHO 2026.xlsx",
        ),
        "data_inicio": "2026-07-05",
        "data_fim": "2026-07-30",
    },

    # JULHOv2 2026 (se existir no workspace)
    {
        "caminho": _resolve_lista_caminho(
            "Julho - Completa F-321 - V2",
            "Listas configuradas Julho",
            "STARA+DSH",
            r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Listas de Preços 2026\Listas de Preços 2026\Julho - Completa F-321 - V2\Listas configuradas Julho\STARA+DSH\F-321-Lista de Preços de Peças STARA+DSH - RS - JULHO 2026 - V2.xlsx"
        ),
        "data_inicio": "2026-08-05",
        "data_fim": "2026-08-16",
    },
]

# ================================
# Regras de desconto
# ================================
RULES_DESCONTO = [
    { 'id': 'prospeccao_feira', 'descricao': 'Prospecção (Feira): até 30 dias antes', 'tipo': 'Revisão manual', 'modo': 'conditional', 'valor': None, 'condicao': '_flag_prospeccao_feirao' },
    { 'id': 'prazo_f39', 'descricao': 'Prazo envio F-39: 5 dias úteis após o prazo de inserção de pedidos', 'tipo': 'Revisão manual', 'modo': 'conditional', 'valor': None, 'condicao': '_flag_f39' },
    { 'id': 'campanhas_stara', 'descricao': 'Desconto em Campanhas: padrão 15%', 'tipo': 'Padrão obrigatório', 'modo': 'exact', 'valor': 15, 'condicao': '_flag_campanha' },
    { 'id': 'estoque_obsoleto', 'descricao': 'Obsoleto: qualquer percentual', 'tipo': 'Exceção', 'modo': 'any', 'valor': None, 'condicao': '_flag_obsoleto' },
    { 'id': 'entre_concessionarias', 'descricao': 'Venda entre Concessionárias/Revendas Stara: conceder desconto de 10% ou mais; a compradora pode revender com até 5% acima do preço sugerido e cobrar frete comprovado', 'tipo': 'Revisão manual', 'modo': 'conditional', 'valor': None, 'condicao': '_flag_loja' },
]


def avaliar_regras_desconto(row: dict) -> dict:
    resultado = {'max': None, 'min': 0.0, 'obrigatorios_exatos': [], 'ilimitado': False, 'mensagens': []}

    for regra in RULES_DESCONTO:
        rid = regra['id']
        modo = regra.get('modo')
        val = regra.get('valor')

        aplicavel = False
        regra_valor = val

        if rid == 'prospeccao_feira':
            aplicavel = bool(row.get('_flag_prospeccao_feirao'))
        elif rid == 'prazo_f39':
            aplicavel = bool(row.get('_flag_f39'))
        elif rid == 'estoque_obsoleto':
            aplicavel = bool(row.get('_flag_obsoleto'))
        elif rid == 'entre_concessionarias':
            aplicavel = bool(row.get('_flag_loja'))
        elif rid == 'campanhas_stara':
            aplicavel = bool(row.get('_flag_campanha'))
        if not aplicavel:
            continue

        if modo == 'exact' and regra_valor is not None:
            resultado['obrigatorios_exatos'].append(regra_valor)
            resultado['mensagens'].append(f"Regra obrigatória: {regra['descricao']} -> {regra_valor}%")
            resultado['max'] = float(regra_valor)
        elif modo == 'any':
            resultado['ilimitado'] = True
            resultado['max'] = None
            resultado['mensagens'].append(f"Regra (exceção): {regra['descricao']} -> permitido qualquer percentual")
        elif modo == 'conditional':
            resultado['mensagens'].append(f"Regra condicional: {regra['descricao']} -> validar itens/condições específicas")

    return resultado


def _aplicar_regras_desconto(df: pd.DataFrame) -> pd.DataFrame:
    avaliacoes = df.apply(lambda r: avaliar_regras_desconto(r.to_dict()), axis=1)
    df['Desconto_Ilimitado_Regra'] = avaliacoes.apply(lambda r: bool(r['ilimitado']))
    df['Desconto_Obrigatorio_Regra_%'] = avaliacoes.apply(
        lambda r: '; '.join(str(v) for v in r['obrigatorios_exatos']) if r['obrigatorios_exatos'] else ''
    )
    df['Regras_Aplicadas'] = avaliacoes.apply(lambda r: ' | '.join(r['mensagens']) if r['mensagens'] else '')
    return df


def _checar_conformidade_regra(df: pd.DataFrame) -> pd.DataFrame:
    def _classificar(row):
        tipo_ajuste = row.get('Tipo_Ajuste')
        desconto = row.get('Desconto_%')
        if pd.isna(tipo_ajuste) or tipo_ajuste != 'Desconto' or pd.isna(desconto):
            return 'N/A (sem desconto)'
        ilimitado = row.get('Desconto_Ilimitado_Regra')
        if pd.notna(ilimitado) and bool(ilimitado):
            return 'OK (exceção sem limite)'
        obrig_raw = row.get('Desconto_Obrigatorio_Regra_%', '')
        if pd.notna(obrig_raw) and str(obrig_raw).strip():
            valores = [float(v) for v in str(obrig_raw).split('; ') if v != '']
            if any(abs(desconto - v) <= TOL for v in valores):
                return 'OK (percentual obrigatório)'
            return f"DIVERGENTE (obrigatório {obrig_raw}%, praticado {desconto:.2f}%)"
        return 'OK (sem limite de preço)'

    df['Conformidade_Desconto_Regra'] = df.apply(_classificar, axis=1)
    return df


# ================================
# 4) Processar listas — com motivos, revisita e QA
# ================================
TOL = 1e-9
DATA_INICIO_FEIRAO = pd.Timestamp("2026-05-11")
DATA_FIM_FEIRAO = pd.Timestamp("2026-05-15")
PRECO_UNITARIO_MINIMO = 5.0
DESCONTO_MAXIMO_EXCLUSAO = 10.0

resultados_auditoria = []
resultados_excluidos = []
resultados_qa = []

def _build_motivos(df):
    is_desconto = df['Ajuste_%'] < -TOL
    flag_feirao_20 = (
        df['Data_Emissao'].between(DATA_INICIO_FEIRAO, DATA_FIM_FEIRAO, inclusive='both')
        & is_desconto
        & (df['Desconto_%'].sub(20).abs() <= TOL)
    )
    flag_preco_baixo = df['Preco_Unitario'] < PRECO_UNITARIO_MINIMO
    motivos_cols = []
    motivos_cols.append(np.where(df['_flag_universal'], 'Lista universal', ''))
    motivos_cols.append(np.where(df['_flag_loja'], 'Transação entre lojas', ''))
    motivos_cols.append(np.where(df['_flag_cnpj_stara'], 'CNPJ STARA', ''))
    motivos_cols.append(
        np.where(df['_flag_top15'] & is_desconto & (df['Desconto_%'] <= 20 + TOL),
                 'Cliente TOP 15 com desconto ≤ 20%', '')
    )
    motivos_cols.append(
        np.where(df['_flag_bico'] & is_desconto & (df['Desconto_%'] <= 20 + TOL),
                 'Bico de pulverização com desconto ≤ 20%', '')
    )
    motivos_cols.append(
        np.where(is_desconto & (df['Desconto_%'] <= DESCONTO_MAXIMO_EXCLUSAO + TOL),
                 'Desconto de até 10%', '')
    )
    motivos_cols.append(
        np.where(flag_feirao_20,
                 'Feirão de peças: emissão de 11/05/2026 a 15/05/2026 com desconto exato de 20%', '')
    )
    motivos_cols.append(
        np.where(flag_preco_baixo, 'Preço unitário menor que R$ 5,00', '')
    )
    mtx = np.column_stack(motivos_cols)
    return pd.Series([
        '; '.join([m for m in row if m]) if any(row) else ''
        for row in mtx
    ], index=df.index)

def _revisita_motivos(df):
    original = df['Motivos_Exclusao'].fillna('')
    listas = original.str.split(r';\s*').apply(lambda xs: [x for x in xs if x])

    def _cleanup_row(row, motivos_list):
        changed = False
        is_desconto = (row['Ajuste_%'] < -TOL)

        if 'Cliente TOP 15 com desconto ≤ 20%' in motivos_list:
            if not (row['_flag_top15'] and is_desconto and row['Desconto_%'] <= 20 + TOL):
                motivos_list = [m for m in motivos_list if m != 'Cliente TOP 15 com desconto ≤ 20%']
                changed = True

        if 'Bico de pulverização com desconto ≤ 20%' in motivos_list:
            if not (row['_flag_bico'] and is_desconto and row['Desconto_%'] <= 20 + TOL):
                motivos_list = [m for m in motivos_list if m != 'Bico de pulverização com desconto ≤ 20%']
                changed = True

        if 'Desconto de até 10%' in motivos_list:
            if not (is_desconto and row['Desconto_%'] <= DESCONTO_MAXIMO_EXCLUSAO + TOL):
                motivos_list = [m for m in motivos_list if m != 'Desconto de até 10%']
                changed = True

        motivo_feirao = 'Feirão de peças: emissão de 11/05/2026 a 15/05/2026 com desconto exato de 20%'
        if motivo_feirao in motivos_list:
            flag_feirao_20 = (
                DATA_INICIO_FEIRAO <= row['Data_Emissao'] <= DATA_FIM_FEIRAO
                and is_desconto
                and abs(row['Desconto_%'] - 20) <= TOL
            )
            if not flag_feirao_20:
                motivos_list = [m for m in motivos_list if m != motivo_feirao]
                changed = True

        if 'Preço unitário menor que R$ 5,00' in motivos_list:
            if not (row['Preco_Unitario'] < PRECO_UNITARIO_MINIMO):
                motivos_list = [m for m in motivos_list if m != 'Preço unitário menor que R$ 5,00']
                changed = True

        if 'Lista universal' in motivos_list and not row['_flag_universal']:
            motivos_list = [m for m in motivos_list if m != 'Lista universal']
            changed = True

        if 'Transação entre lojas' in motivos_list and not row['_flag_loja']:
            motivos_list = [m for m in motivos_list if m != 'Transação entre lojas']
            changed = True

        if 'CNPJ STARA' in motivos_list and not row['_flag_cnpj_stara']:
            motivos_list = [m for m in motivos_list if m != 'CNPJ STARA']
            changed = True

        return motivos_list, changed

    revisados = []
    status = []
    for idx, motivos_list in listas.items():
        novos, changed = _cleanup_row(df.loc[idx], motivos_list)
        if not novos:
            status.append('sem_motivo')
            revisados.append('')
        else:
            status.append('alterado' if changed else 'mantido')
            revisados.append('; '.join(novos))

    df['Motivos_Exclusao'] = revisados
    df['Revisita_Status'] = status
    df['_tem_motivo_exclusor'] = df['Motivos_Exclusao'].str.contains(
        r'(Lista universal|Transação entre lojas|CNPJ STARA|Cliente TOP 15 com desconto ≤ 20%|Bico de pulverização com desconto ≤ 20%|Desconto de até 10%|Feirão de peças: emissão de 11/05/2026 a 15/05/2026 com desconto exato de 20%|Preço unitário menor que R\$ 5,00)',
        regex=True, na=False
    )
    base_valida = df['Preco_Sugerido_Stara'] > 0
    df.loc[(df['Motivos_Exclusao'] == '') & base_valida, 'Motivos_Exclusao'] = 'motivo não encontrado'
    return df

def _norm_txt(s: pd.Series) -> pd.Series:
    return (s.astype('string')
              .str.normalize('NFKD')
              .str.encode('ascii', 'ignore')
              .str.decode('ascii')
              .str.upper()
              .str.strip())

for lista in listas_precos:
    caminho_lista = Path(lista["caminho"])
    if not caminho_lista.exists():
        print(f"[WARN] Lista de preço não encontrada; ignorando período {lista['data_inicio']} a {lista['data_fim']}: {caminho_lista}")
        continue

    data_inicio = pd.to_datetime(lista["data_inicio"])
    data_fim = pd.to_datetime(lista["data_fim"])

    mov_periodo = rel_mov[
        (rel_mov['Data_Emissao'] >= data_inicio) &
        (rel_mov['Data_Emissao'] <= data_fim)
    ].copy()
    if mov_periodo.empty:
        continue

    try:
        print(f"[INFO] Lendo arquivo de preços: {caminho_lista.name}")
        lista_precos = pd.read_excel(caminho_lista, header=1)
        lista_precos.columns = lista_precos.columns.str.strip()
        lista_precos = lista_precos.rename(columns={
            "Material": "Código_Produto",
            "Preço Sugerido De Venda": "Preco_Sugerido_Stara"
        })[['Código_Produto', 'Preco_Sugerido_Stara']]
    except KeyboardInterrupt:
        print(f"[ERRO] Arquivo de preços interrompido (pode estar corrompido): {caminho_lista}")
        continue
    except Exception as e:
        print(f"[ERRO] Falha ao ler arquivo de preços: {caminho_lista}")
        print(f"       Detalhes: {type(e).__name__}: {str(e)[:100]}")
        continue

    mov_periodo['Código_Produto_Chave'] = _norm_codigo(mov_periodo['Código_Produto'])
    lista_precos['Código_Produto_Chave'] = _norm_codigo(lista_precos['Código_Produto'])
    lista_precos = lista_precos.drop(columns=['Código_Produto']).drop_duplicates('Código_Produto_Chave')
    df = pd.merge(mov_periodo, lista_precos, on='Código_Produto_Chave', how='left')

    for col in ['Preco_Sugerido_Stara', 'Preco_Unitario', 'Desconto_Praticado', 'Quantidade']:
        if col in df.columns:
            df[col] = _to_num(df[col])

    if 'Quantidade' not in df.columns:
        df['Quantidade'] = 1.0
    if 'Desconto_Praticado' not in df.columns:
        df['Desconto_Praticado'] = 0.0

    if dms_origem == 'Velit':
        if 'Natureza_Operação' in df.columns:
            natureza_normalizada = (
                df['Natureza_Operação'].astype(str)
                .str.normalize('NFKD')
                .str.encode('ascii', 'ignore')
                .str.decode('ascii')
                .str.upper()
            )
            mask_saida_natureza = natureza_normalizada.str.contains(
                r'SAIDA|VENDA VAREJO', na=False, regex=True
            )
            df.loc[mask_saida_natureza, 'Classificação de Movimento'] = 'SAÍDA'
            df.loc[natureza_normalizada.str.contains('ENTRADA', na=False), 'Classificação de Movimento'] = 'ENTRADA'
        classificacao_vazia = df['Classificação de Movimento'].isna() | (
            df['Classificação de Movimento'].astype(str).str.strip() == ''
        )
        df.loc[classificacao_vazia & (df['Quantidade'] < 0), 'Classificação de Movimento'] = 'SAÍDA'
        df.loc[classificacao_vazia & (df['Quantidade'] > 0), 'Classificação de Movimento'] = 'ENTRADA'

    if dms_origem == 'GCI':
        df['Preco_Praticado'] = df['Preco_Unitario'].round(6)
    elif dms_origem == 'Velit':
        df['Preco_Praticado'] = (df['Preco_Unitario'] - df['Desconto_Praticado']).round(6)
    else:
        cond_qtd_valida = df['Quantidade'].notna() & (df['Quantidade'] > 0)
        desconto_por_unidade = df['Desconto_Praticado'].where(
            ~cond_qtd_valida,
            df['Desconto_Praticado'] / df['Quantidade'],
        )
        df['Preco_Praticado'] = (df['Preco_Unitario'] - desconto_por_unidade).round(6)

    base_valida = df['Preco_Sugerido_Stara'] > 0
    df['Ajuste_%'] = ((df['Preco_Praticado'] - df['Preco_Sugerido_Stara']) / df['Preco_Sugerido_Stara'] * 100).where(base_valida)
    df['Ajuste_%'] = df['Ajuste_%'].round(2)

    df['Tipo_Ajuste'] = pd.NA
    df.loc[df['Ajuste_%'] < 0, 'Tipo_Ajuste'] = 'Desconto'
    df.loc[df['Ajuste_%'] > 0, 'Tipo_Ajuste'] = 'Markup'
    df.loc[df['Ajuste_%'].eq(0), 'Tipo_Ajuste'] = 'Sem ajuste'
    df['Desconto_%'] = (-df['Ajuste_%']).clip(lower=0)

    # ===== Flags =====
    # Usa a chave normalizada somente para comparação com as bases referenciais.
    # O campo CPF_CNPJ exibido na auditoria continua sendo o valor original do relatório.
    df['CPF_CNPJ_ORIGINAL'] = df.get('CPF_CNPJ_ORIGINAL', df['CPF_CNPJ'])
    df['CPF_CNPJ_CHAVE'] = _norm_doc(df['CPF_CNPJ'])
    df['CPF_CNPJ'] = df['CPF_CNPJ_ORIGINAL']
    df['_flag_cnpj_stara'] = df['CPF_CNPJ_CHAVE'].isin(CNPJS_STARA_EXCLUIR)

    df['_flag_universal'] = df['Código_Produto_Chave'].isin(lista_universal['Material_Chave'])
    # CORRIGIDO: usa os sets pré-calculados fora do loop (lista_lojas_validas / clientes_top15_validos)
    df['_flag_loja']      = _cnpj_valido(df['CPF_CNPJ_CHAVE']) & df['CPF_CNPJ_CHAVE'].isin(lista_lojas_validas)
    df['_flag_top15']     = (
        (df['Data_Emissao'] >= DATA_INICIO_TOP15)
        & _cnpj_valido(df['CPF_CNPJ_CHAVE'])
        & df['CPF_CNPJ_CHAVE'].isin(clientes_top15_validos)
    )
    df['_flag_bico']      = df['Código_Produto_Chave'].isin(bicos_pulverizacao['CÓD_Chave'])

    df = _aplicar_regras_desconto(df)
    df = _checar_conformidade_regra(df)

    df['Motivos_Exclusao'] = _build_motivos(df)
    df = _revisita_motivos(df)

    df['Periodo_Lista'] = f"{data_inicio.date()} a {data_fim.date()}"

    if 'Classificação de Movimento' in df.columns:
        mask_saida_aud = _norm_txt(df['Classificação de Movimento']).eq('SAIDA')
    else:
        print("[WARN] Coluna 'Classificação de Movimento' não encontrada; auditoria NÃO foi filtrada para SAÍDA.")
        mask_saida_aud = pd.Series(True, index=df.index)

    mask_materialidade_aud = df['Ajuste_%'].notna() & (df['Ajuste_%'].abs() > TOL)

    df_auditoria = df[base_valida & (~df['_tem_motivo_exclusor']) & mask_saida_aud & mask_materialidade_aud].copy()
    df_excluidos = df[base_valida & (df['_tem_motivo_exclusor'])].copy()

    qa_top15_desc_alto = df_excluidos[
        df_excluidos['_flag_top15'] & (df_excluidos['Ajuste_%'] < -TOL) & (df_excluidos['Desconto_%'] > 20 + TOL)
    ].copy()
    if not qa_top15_desc_alto.empty:
        qa_top15_desc_alto['Observacao_QA'] = 'TOP 15 com desconto > 20% foi excluído (não deveria).'
        resultados_qa.append(qa_top15_desc_alto)

    qa_markup_excluido = df_excluidos[
        (df_excluidos['Ajuste_%'] >= -TOL) &
        (
            df_excluidos['Motivos_Exclusao'].str.contains('Cliente TOP 15 com desconto ≤ 20%') |
            df_excluidos['Motivos_Exclusao'].str.contains('Bico de pulverização com desconto ≤ 20%')
        )
    ].copy()
    if not qa_markup_excluido.empty:
        qa_markup_excluido['Observacao_QA'] = 'Markup excluído por TOP 15/Bico (não deveria).'
        resultados_qa.append(qa_markup_excluido)

    qa_regra_it113 = df[
        df['Conformidade_Desconto_Regra'].str.startswith('DIVERGENTE', na=False)
    ].copy()
    if not qa_regra_it113.empty:
        qa_regra_it113['Observacao_QA'] = qa_regra_it113['Conformidade_Desconto_Regra']
        resultados_qa.append(qa_regra_it113)

    if not df_auditoria.empty:
        resultados_auditoria.append(df_auditoria)
    if not df_excluidos.empty:
        resultados_excluidos.append(df_excluidos)

# ================================
# 5) Concatenar e salvar
# ================================
if resultados_auditoria or resultados_excluidos or resultados_qa:
    df_auditoria_final = pd.concat(resultados_auditoria, ignore_index=True) if resultados_auditoria else pd.DataFrame()
    df_excluidos_final = pd.concat(resultados_excluidos, ignore_index=True) if resultados_excluidos else pd.DataFrame()
    df_qa_final        = pd.concat(resultados_qa, ignore_index=True)         if resultados_qa else pd.DataFrame()

    base_cols = [
        'Numero_NF', 'Código_Produto', 'Descricao_Produto',
        'Natureza_Operação', 'Razão_Social', 'Desconto_Praticado',
        'Quantidade', 'Data_Emissao', 'CPF_CNPJ',
        'Preco_Unitario', 'Preco_Praticado',
        'Preco_Sugerido_Stara', 'Ajuste_%', 'Desconto_%', 'Tipo_Ajuste',
        'Periodo_Lista', 'Classificação de Movimento'
    ]

    if not df_auditoria_final.empty:
        cols_aud = [c for c in base_cols if c in df_auditoria_final.columns]
        df_auditoria_final = df_auditoria_final[cols_aud].sort_values(by=['Data_Emissao', 'Numero_NF'], na_position='last')
    else:
        print("[INFO] Auditoria vazia após aplicar SAÍDA + divergência de preço.")

    if not df_excluidos_final.empty:
        cols_exc = base_cols + ['Motivos_Exclusao', 'Revisita_Status']
        cols_exc = [c for c in cols_exc if c in df_excluidos_final.columns]
        df_excluidos_final = df_excluidos_final[cols_exc].sort_values(by=['Data_Emissao', 'Numero_NF'], na_position='last')

    if not df_qa_final.empty:
        cols_qa = base_cols + [
            'Motivos_Exclusao', 'Revisita_Status', 'Observacao_QA',
            'Desconto_Obrigatorio_Regra_%',
            'Conformidade_Desconto_Regra', 'Regras_Aplicadas'
        ]
        cols_qa = [c for c in cols_qa if c in df_qa_final.columns]
        df_qa_final = df_qa_final[cols_qa].sort_values(by=['Data_Emissao', 'Numero_NF'], na_position='last')

    PASTA_RESULTADOS.mkdir(exist_ok=True)

    if not df_auditoria_final.empty:
        df_auditoria_final.to_excel(caminho_aud, index=False)
        print(f"[OK] Relatório de auditoria: {caminho_aud}")
    else:
        print("[INFO] Auditoria vazia.")

    if not df_excluidos_final.empty:
        df_excluidos_final.to_excel(caminho_exc, index=False)
        print(f"[OK] Excluídos (com motivo + revisita): {caminho_exc}")
    else:
        print("[INFO] Nenhuma exclusão registrada.")

    if not df_qa_final.empty:
        df_qa_final.to_excel(caminho_qa, index=False)
        print(f"[ATENÇÃO] QA encontrou casos suspeitos: {caminho_qa}")
    else:
        print("[OK] QA sem inconsistências (TOP 15 com desconto > 20% e markups não foram excluídos).")

else:
    print("Nenhum dado a analisar nos períodos informados.")
from datetime import datetime

def _periodos_usados(*dfs):
    usados = set()
    for f in dfs:
        if isinstance(f, pd.DataFrame) and not f.empty and 'Periodo_Lista' in f.columns:
            usados.update(f['Periodo_Lista'].dropna().astype(str).unique().tolist())
    return usados

_periodo_para_caminho = {}
for lp in listas_precos:
    ini = pd.to_datetime(lp['data_inicio']).date()
    fim = pd.to_datetime(lp['data_fim']).date()
    chave = f"{ini} a {fim}"
    _periodo_para_caminho[chave] = str(lp['caminho'])

_usados = _periodos_usados(
    locals().get('df_auditoria_final', pd.DataFrame()),
    locals().get('df_excluidos_final', pd.DataFrame()),
    locals().get('df_qa_final', pd.DataFrame())
)

linhas_listas_usadas = []
for periodo in sorted(_usados):
    if periodo in _periodo_para_caminho:
        ini, fim = periodo.split(' a ')
        linhas_listas_usadas.append({
            "Periodo_Inicio": ini,
            "Periodo_Fim": fim,
            "Caminho_Lista_Preco": _periodo_para_caminho[periodo]
        })

df_listas_usadas = pd.DataFrame(linhas_listas_usadas) if linhas_listas_usadas else pd.DataFrame(
    columns=["Periodo_Inicio", "Periodo_Fim", "Caminho_Lista_Preco"]
)

LOJA = Path(PASTA_DADOS).name

resumo_geral = {
    "Loja": LOJA,
    "DMS_detectado": dms_origem,
    "Caminho_Movimentacao": str(Path(caminho_mov).resolve()),
    "PASTA_DADOS": str(Path(PASTA_DADOS).resolve()),
    "PASTA_REFERENCIAS": str(Path(PASTA_REFERENCIAS).resolve()),
    "PASTA_RESULTADOS": str(Path(PASTA_RESULTADOS).resolve()),
    "Arquivo_Auditoria": str(caminho_aud.resolve()),
    "Arquivo_Excluidos": str(caminho_exc.resolve()),
    "Arquivo_QA": str(caminho_qa.resolve()),
    "Linhas_Auditoria": int(locals().get('df_auditoria_final', pd.DataFrame()).shape[0]) if 'df_auditoria_final' in locals() else 0,
    "Linhas_Excluidos": int(locals().get('df_excluidos_final', pd.DataFrame()).shape[0]) if 'df_excluidos_final' in locals() else 0,
    "Linhas_QA": int(locals().get('df_qa_final', pd.DataFrame()).shape[0]) if 'df_qa_final' in locals() else 0,
}

df_resumo = pd.DataFrame(list(resumo_geral.items()), columns=["Chave", "Valor"])

timestamp = datetime.now().strftime("%Y-%m-%d_%Hh%Mm")
config_path = PASTA_RESULTADOS / f"CONFIG_{LOJA}_{timestamp}.xlsx"
with pd.ExcelWriter(config_path, engine="openpyxl") as xls:
    df_resumo.to_excel(xls, sheet_name="GERAL", index=False)
    df_listas_usadas.to_excel(xls, sheet_name="LISTAS_PRECO_USADAS", index=False)

print(f"[OK] Log de configuração salvo em: {config_path}")