import pandas as pd
from pathlib import Path
import numpy as np

# ================================
# Pastas
# ================================
PASTA_DADOS = Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\AUDITORIA-PIONEIRA COMERCIO CAMAQUA-2026")
PASTA_REFERENCIAS = Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara")
PASTA_RESULTADOS = PASTA_REFERENCIAS / "Geração_CGI" / "MELHORIA_2025"
PASTA_TESTES = Path(r"C:\Desenvolvimento_Stara\TESTES")
caminho_mov = Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\AUDITORIA-PIONEIRA COMERCIO CAMAQUA-2026\movimentaçãoCamaquã.csv")
caminho_aud = PASTA_RESULTADOS / "AUDITORIA_PREÇOS__GCI_AUDITORIA -  PIONEIRA COMERCIO CAMAQUA- 2025.xlsx"
caminho_exc = PASTA_RESULTADOS / "EXCLUIDOS-GCI_AUDITORIA -  PIONEIRA COMERCIO CAMAQUA- 2025.xlsx"
caminho_qa  = PASTA_RESULTADOS / "QA-GCI_AUDITORIA -  PIONEIRA COMERCIO CAMAQUA- 2025.xlsx"

# ================================
# Mapeamento de colunas por DMS (este script aceita apenas GCI e Velit)
# ================================
mapeamento_colunas = {
    "GCI": {
        "COD. STARA": "Código_Produto",
        "DESCRICAO DO PRODUTO": "Descricao_Produto",
        "DATA EMISSAO": "Data_Emissao",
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
    raise ValueError("Não foi possível identificar o DMS. Este script aceita apenas GCI ou Velit.")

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
            df["Classificação de Movimento"] = pd.NA
    obrigatorias = {"Código_Produto", "Data_Emissao", "Preco_Unitario"}
    ausentes = obrigatorias.difference(df.columns)
    if ausentes:
        raise KeyError(f"Colunas obrigatórias ausentes após padronização ({dms}): {sorted(ausentes)}")
    return df

def ler_movimentacao(caminho: Path) -> pd.DataFrame:
    if caminho.suffix.lower() in {'.xls', '.xlsx', '.xlsm'}:
        return pd.read_excel(caminho)
    # CSV GCI/Velit com ; e possivelmente latin-1
    return pd.read_csv(caminho, encoding='iso-8859-1', sep=';', on_bad_lines='warn')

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
    return serie.astype('string').str.strip().str.replace(r'\.0$', '', regex=True)

# ================================
# 1) Ler relatório de movimentação
# ================================
#TESTECAMINHOcaminho_mov = PASTA_DADOS / "movimentacao_itens_mod3_13-10-2025_10h34m20s066ms.csv"
rel_mov = ler_movimentacao(caminho_mov)
dms_origem = detectar_dms(rel_mov)
print(f"[INFO] DMS detectado: {dms_origem}")

rel_mov = padronizar_colunas(rel_mov, dms_origem)
rel_mov['Data_Emissao'] = pd.to_datetime(rel_mov['Data_Emissao'], errors='coerce', dayfirst=True)

# Normaliza CPF/CNPJ no relatório
if 'CPF_CNPJ' in rel_mov.columns:
    rel_mov['CPF_CNPJ'] = _norm_doc(rel_mov['CPF_CNPJ'])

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

clientes_top10 = pd.read_excel(PASTA_REFERENCIAS / "arquvios excel melhorias" / "CLIENTES TOP 10 STARA 2025.xlsx")
clientes_top10.columns = clientes_top10.columns.str.strip()
clientes_top10 = clientes_top10.rename(columns={'CPF/CNPJ': 'CPF_CNPJ'})[['CPF_CNPJ']].drop_duplicates()
clientes_top10['CPF_CNPJ'] = _norm_doc(clientes_top10['CPF_CNPJ'])
DATA_FIM_TOP10 = pd.Timestamp("2026-02-15")

bicos_pulverizacao = pd.read_excel(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\arquvios excel melhorias\Bicos de Pulverização.xlsx")
bicos_pulverizacao = bicos_pulverizacao.rename(columns={'Código': 'CÓD'})[['CÓD']].drop_duplicates()
bicos_pulverizacao['CÓD_Chave'] = _norm_codigo(bicos_pulverizacao['CÓD'])

# ================================
# 3) Listas de preços (com períodos)
# ================================
listas_precos = [
    # DEZEMBRO 2024 / JANEIRO 2025
    {
        "caminho": Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Lista de Preços 2025\lista dezembro\Dezembro - Atualização F-376 - Envio 03_12_24\F-376- Atualização da Lista de Preços de Peças - RS - DEZEMBRO.xlsx"),
        "data_inicio": "2024-12-18",
        "data_fim": "2025-01-19",
    },

    # FEVEREIRO / ABRIL 2025
    {
        "caminho": Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Lista de Preços 2025\Listas de Preços 2025\Fevereiro - Atualização F-376 - Envio 27_02_25\F-376- Atualização da Lista de Preços de Peças - RS - FEVEREIRO.xlsx"),
        "data_inicio": "2025-02-04",
        "data_fim": "2025-04-08",
    },

    # ABRIL / JULHO 2025
    {
        "caminho": Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Lista de Preços 2025\Listas de Preços 2025\Abril - Completa F-321 - Envio - 09_04_25\F-321-Lista de Preços de Peças - RS - ABRIL 2025.xlsx"),
        "data_inicio": "2025-04-24",
        "data_fim": "2025-07-06",
    },

    # JULHO / OUTUBRO 2025
    {
        "caminho": Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Lista de Preços 2025\Listas de Preços 2025\Julho - Completa F-321 - Envio 07_07_25\F-321-Lista de Preços de Peças - RS - JULHO 2025.xlsx"),
        "data_inicio": "2025-07-22",
        "data_fim": "2025-09-08",
    },


    # SETEMBRO / OUTUBRO 2025
    {
        "caminho": Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Lista de Preços 2025\Listas de Preços 2025\Setembro - Atualização F-376\F-376- Atualização da Lista de Preços de Peças - RS - SETEMBRO.xlsx"),
        "data_inicio": "2025-09-24",
        "data_fim": "2025-10-23",
    },

    # OUTUBRO 2025
    {
        "caminho": Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Lista de Preços 2025\Listas de Preços 2025\Outubro - Completa F-321\STARA\F-321-Lista de Preços de Peças STARA - RS - OUTUBRO 2025.xlsx"),
        "data_inicio": "2025-11-08",
        "data_fim": "2025-11-19",
    },
    # DEZEMBRO 2025
    {
        "caminho": Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Lista de Preços 2025\Listas de Preços 2025\Dezembro - Atualização F-376\STARA+DSH - V2\F-376- Atualização da Lista de Preços de Peças STARA+DSH - RS - DEZEMBRO 2025.xlsx"),
        "data_inicio": "2025-12-19",
        "data_fim": "2025-12-31",
    },
]

# ================================
# Regras de desconto
# ================================
# Cada regra possui: id, descricao, tipo (Obrigatório/Exceção/Restrição/Limite máximo/Padrão obrigatório),
# modo: 'exact'|'max'|'any'|'conditional', valor: percentual aplicável (quando pertinente),
# condicao: descrição/flag que indica quando a regra se aplica.
RULES_DESCONTO = [
    { 'id': 'clientes_top10', 'descricao': 'Clientes TOP 10: desconto máximo', 'tipo': 'Limite máximo', 'modo': 'override_max', 'valor': 20, 'condicao': '_flag_top10' },
    { 'id': 'prospeccao_feirao', 'descricao': 'Prospecção de Feira: até 60 dias antes', 'tipo': 'Revisão manual', 'modo': 'conditional', 'valor': None, 'condicao': '_flag_prospeccao_feirao' },
    { 'id': 'campanhas_stara', 'descricao': 'Desconto em Campanhas Stara', 'tipo': 'Padrão obrigatório', 'modo': 'exact', 'valor': 15, 'condicao': '_flag_campanha' },
    { 'id': 'acoes_starPes', 'descricao': 'Ações mensais StarPeS', 'tipo': 'Limite máximo', 'modo': 'max', 'valor': 10, 'condicao': '_flag_starPes' },
    { 'id': 'estoque_obsoleto', 'descricao': 'Estoque Obsoleto: qualquer percentual', 'tipo': 'Exceção', 'modo': 'any', 'valor': None, 'condicao': '_flag_obsoleto' },
    { 'id': 'maquina_parada', 'descricao': 'Motivo Máquina Parada: sem desconto adicional', 'tipo': 'Restrição', 'modo': 'max', 'valor': 0, 'condicao': "motivo_compra and 'máquina parada' in motivo_compra.lower()" },
    { 'id': 'entre_concessionarias', 'descricao': 'Venda entre Concessionárias: validar preço de lista e frete', 'tipo': 'Revisão manual', 'modo': 'conditional', 'valor': None, 'condicao': '_flag_loja' },
]

def avaliar_regras_desconto(row: dict) -> dict:
    """Avalia as regras para uma linha de venda e retorna permissões/limites.

    Retorna um dicionário com chaves:
      - max: percentual máximo permitido (None significa sem limite)
      - min: percentual mínimo permitido (normalmente 0)
      - obrigatorios_exatos: lista de percentuais exigidos exatamente (ex.: [20])
      - ilimitado: bool, True se regra permite qualquer percentual (exceção)
      - mensagens: lista de explicações aplicáveis
    """
    resultado = {'max': None, 'min': 0.0, 'obrigatorios_exatos': [], 'ilimitado': False, 'mensagens': []}

    # valores auxiliares esperados nas linhas (flags e campos que o script já preenche em etapas anteriores)
    motivo_compra = str(row.get('Motivo_Compra', '') or '')

    for regra in RULES_DESCONTO:
        rid = regra['id']
        modo = regra.get('modo')
        val = regra.get('valor')

        aplicavel = False
        # Avaliar condições conhecidas por id para ser robusto (evita execução de strings)
        if rid == 'clientes_top10':
            aplicavel = bool(row.get('_flag_top10'))
        elif rid == 'prospeccao_feirao':
            aplicavel = bool(row.get('_flag_prospeccao_feirao'))
        elif rid == 'estoque_obsoleto':
            aplicavel = bool(row.get('_flag_obsoleto'))
        elif rid == 'entre_concessionarias':
            aplicavel = bool(row.get('_flag_loja'))
        elif rid == 'maquina_parada':
            aplicavel = 'máquina parada' in motivo_compra.lower()
        elif rid == 'campanhas_stara':
            aplicavel = bool(row.get('_flag_campanha'))
        elif rid == 'acoes_starPes':
            aplicavel = bool(row.get('_flag_starPes'))

        if not aplicavel:
            continue

        # aplicar regra
        if modo == 'exact' and val is not None:
            resultado['obrigatorios_exatos'].append(val)
            resultado['mensagens'].append(f"Regra obrigatória: {regra['descricao']} -> {val}%")
            # exact should override max when present
            resultado['max'] = float(val)
        elif modo in ('max', 'override_max') and val is not None:
            # se já existe ilimitado, mantem ilimitado
            if not resultado['ilimitado']:
                if modo == 'override_max':
                    resultado['max'] = float(val)
                else:
                    resultado['max'] = min(resultado['max'], float(val)) if resultado['max'] is not None else float(val)
            resultado['mensagens'].append(f"Regra (limite máximo): {regra['descricao']} -> até {val}%")
        elif modo == 'any':
            resultado['ilimitado'] = True
            resultado['max'] = None
            resultado['mensagens'].append(f"Regra (exceção): {regra['descricao']} -> permitido qualquer percentual")
        elif modo == 'conditional':
            # regra condicional: normalmente exige verificação de lista/itens definidos
            # marcar como restrição e indicar necessidade de validação manual
            resultado['mensagens'].append(f"Regra condicional: {regra['descricao']} -> validar itens/condições específicas")

    return resultado


def _aplicar_regras_desconto(df: pd.DataFrame) -> pd.DataFrame:
    """
    LIGAÇÃO com RULES_DESCONTO/avaliar_regras_desconto():
    roda a avaliação linha a linha e grava o resultado (limite máximo permitido,
    se é exceção sem limite, se há percentual obrigatório e quais regras bateram)
    em novas colunas do DataFrame, para poder cruzar com o Desconto_% praticado.
    """
    avaliacoes = df.apply(lambda r: avaliar_regras_desconto(r.to_dict()), axis=1)
    df['Limite_Desconto_Permitido_%'] = avaliacoes.apply(lambda r: np.nan if r['ilimitado'] else r['max'])
    df['Desconto_Ilimitado_Regra'] = avaliacoes.apply(lambda r: bool(r['ilimitado']))
    df['Desconto_Obrigatorio_Regra_%'] = avaliacoes.apply(
        lambda r: '; '.join(str(v) for v in r['obrigatorios_exatos']) if r['obrigatorios_exatos'] else ''
    )
    df['Regras_Aplicadas'] = avaliacoes.apply(lambda r: ' | '.join(r['mensagens']) if r['mensagens'] else '')
    return df


def _checar_conformidade_regra(df: pd.DataFrame) -> pd.DataFrame:
    """
    Compara o Desconto_% efetivamente praticado (já calculado antes, a partir de
    Preco_Praticado x Preco_Sugerido_Stara) com o limite/obrigatoriedade apurados
    por _aplicar_regras_desconto(), classificando cada linha conforme a IT-113.
    """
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
        limite = row.get('Limite_Desconto_Permitido_%')
        if pd.isna(limite):
            return 'SEM LIMITE DEFINIDO (revisar regra)'
        if desconto <= limite + TOL:
            return 'OK'
        return f"ACIMA DO LIMITE (máx {limite:.2f}%, praticado {desconto:.2f}%)"

    df['Conformidade_Desconto_Regra'] = df.apply(_classificar, axis=1)
    return df


# ================================
# 4) Processar listas — com motivos, revisita e QA
# (sem filtros ±5% e sem filtrar naturezas para EXCLUÍDOS/QA; filtros só no AUDITORIA)
# ================================
TOL = 1e-9

resultados_auditoria = []
resultados_excluidos = []
resultados_qa = []

def _build_motivos(df):
    """
        Regras de exclusão:
            - Lista universal
            - Transação entre lojas
      - Cliente Top10 com DESCONTO <= 20% (apenas se Ajuste_% < 0)
      - Bico de pulverização com DESCONTO <= 20% (apenas se Ajuste_% < 0)
    """
    is_desconto = df['Ajuste_%'] < -TOL  # garante que é desconto de fato
    motivos_cols = []
    motivos_cols.append(np.where(df['_flag_universal'], 'Lista universal', ''))
    motivos_cols.append(np.where(df['_flag_loja'], 'Transação entre lojas', ''))
    motivos_cols.append(np.where(df['_flag_cnpj_stara'], 'CNPJ STARA', ''))
    motivos_cols.append(
        np.where(df['_flag_top10'] & is_desconto & (df['Desconto_%'] <= 20 + TOL),
                 'Cliente Top10 com desconto ≤ 20%', '')
    )
    motivos_cols.append(
        np.where(df['_flag_bico'] & is_desconto & (df['Desconto_%'] <= 20 + TOL),
                 'Bico de pulverização com desconto ≤ 20%', '')
    )
    mtx = np.column_stack(motivos_cols)
    return pd.Series([
        '; '.join([m for m in row if m]) if any(row) else ''
        for row in mtx
    ], index=df.index)

def _revisita_motivos(df):
    """
    Revalida motivos de exclusão linha a linha (tipo try/check).
    Remove motivos inconsistentes e recalcula decisão final.
    """
    original = df['Motivos_Exclusao'].fillna('')
    listas = original.str.split(r';\s*').apply(lambda xs: [x for x in xs if x])

    def _cleanup_row(row, motivos_list):
        changed = False
        is_desconto = (row['Ajuste_%'] < -TOL)

        # Top10
        if 'Cliente Top10 com desconto ≤ 20%' in motivos_list:
            if not (row['_flag_top10'] and is_desconto and row['Desconto_%'] <= 20 + TOL):
                motivos_list = [m for m in motivos_list if m != 'Cliente Top10 com desconto ≤ 20%']
                changed = True

        # Bico
        if 'Bico de pulverização com desconto ≤ 20%' in motivos_list:
            if not (row['_flag_bico'] and is_desconto and row['Desconto_%'] <= 20 + TOL):
                motivos_list = [m for m in motivos_list if m != 'Bico de pulverização com desconto ≤ 20%']
                changed = True

        # Universal
        if 'Lista universal' in motivos_list and not row['_flag_universal']:
            motivos_list = [m for m in motivos_list if m != 'Lista universal']
            changed = True

        # Entre lojas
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
        r'(Lista universal|Transação entre lojas|CNPJ STARA|Cliente Top10 com desconto ≤ 20%|Bico de pulverização com desconto ≤ 20%)',
        regex=True, na=False
    )
    # Informação: se é base válida e não ficou motivo, marca "motivo não encontrado"
    base_valida = df['Preco_Sugerido_Stara'] > 0
    df.loc[(df['Motivos_Exclusao'] == '') & base_valida, 'Motivos_Exclusao'] = 'motivo não encontrado'
    return df

# ---- helper de normalização p/ filtro SAÍDA (usado só no AUDITORIA) ----
def _norm_txt(s: pd.Series) -> pd.Series:
    return (s.astype('string')
              .str.normalize('NFKD')
              .str.encode('ascii', 'ignore')
              .str.decode('ascii')
              .str.upper()
              .str.strip())

for lista in listas_precos:
    data_inicio = pd.to_datetime(lista["data_inicio"])
    data_fim = pd.to_datetime(lista["data_fim"])

    mov_periodo = rel_mov[
        (rel_mov['Data_Emissao'] >= data_inicio) &
        (rel_mov['Data_Emissao'] <= data_fim)
    ].copy()
    if mov_periodo.empty:
        continue

    # Preços sugeridos
    lista_precos = pd.read_excel(lista["caminho"], header=1)
    lista_precos.columns = lista_precos.columns.str.strip()
    lista_precos = lista_precos.rename(columns={
        "Material": "Código_Produto",
        "Preço Sugerido De Venda": "Preco_Sugerido_Stara"
    })[['Código_Produto', 'Preco_Sugerido_Stara']]

    mov_periodo['Código_Produto_Chave'] = _norm_codigo(mov_periodo['Código_Produto'])
    lista_precos['Código_Produto_Chave'] = _norm_codigo(lista_precos['Código_Produto'])
    lista_precos = lista_precos.drop(columns=['Código_Produto']).drop_duplicates('Código_Produto_Chave')
    df = pd.merge(mov_periodo, lista_precos, on='Código_Produto_Chave', how='left')

    # Conversões numéricas
    for col in ['Preco_Sugerido_Stara', 'Preco_Unitario', 'Desconto_Praticado', 'Quantidade']:
        if col in df.columns:
            df[col] = _to_num(df[col])

    # No GCI, PRECO UNT. PRATICADO já é o valor líquido unitário da movimentação.
    df['Preco_Praticado'] = df['Preco_Unitario'].round(6)

    # ===== Ajuste_% =====
    base_valida = df['Preco_Sugerido_Stara'] > 0
    df['Ajuste_%'] = ((df['Preco_Praticado'] - df['Preco_Sugerido_Stara']) / df['Preco_Sugerido_Stara'] * 100).where(base_valida)
    df['Ajuste_%'] = df['Ajuste_%'].round(2)

    df['Tipo_Ajuste'] = pd.NA
    df.loc[df['Ajuste_%'] < 0, 'Tipo_Ajuste'] = 'Desconto'
    df.loc[df['Ajuste_%'] > 0, 'Tipo_Ajuste'] = 'Markup'
    df.loc[df['Ajuste_%'].eq(0), 'Tipo_Ajuste'] = 'Sem ajuste'
    df['Desconto_%'] = (-df['Ajuste_%']).clip(lower=0)

    # ===== Flags =====
    df['_flag_universal'] = df['Código_Produto_Chave'].isin(lista_universal['Material_Chave'])
    df['_flag_loja']      = df['CPF_CNPJ'].isin(lista_lojas['CPF_CNPJ'])
    df['_flag_cnpj_stara'] = df['CPF_CNPJ'].isin(CNPJS_STARA_EXCLUIR)
    df['_flag_top10']     = (df['Data_Emissao'] <= DATA_FIM_TOP10) & df['CPF_CNPJ'].isin(clientes_top10['CPF_CNPJ'])
    df['_flag_bico']      = df['Código_Produto_Chave'].isin(bicos_pulverizacao['CÓD_Chave'])

    # ===== Regras de desconto da IT-113 (RULES_DESCONTO / avaliar_regras_desconto) =====
    # Ligação com a função já existente: calcula, linha a linha, o limite permitido
    # (ou exceção ilimitada / percentual obrigatório) e compara com o Desconto_% praticado.
    df = _aplicar_regras_desconto(df)
    df = _checar_conformidade_regra(df)

    # ===== Motivos iniciais (Top10/Bico só quando for DESCONTO <= 20%) =====
    df['Motivos_Exclusao'] = _build_motivos(df)

    # ===== Revisita (try/check) — garante que markup NÃO exclui por Top10/Bico =====
    df = _revisita_motivos(df)

    df['Periodo_Lista'] = f"{data_inicio.date()} a {data_fim.date()}"

    # -------------------------------------------------------------
    # >>> FILTROS *APENAS* PARA O RELATÓRIO PRINCIPAL (AUDITORIA)
    # -------------------------------------------------------------
    if 'Classificação de Movimento' in df.columns:
        mask_saida_aud = _norm_txt(df['Classificação de Movimento']).eq('SAIDA')
    else:
        print("[WARN] Coluna 'Classificação de Movimento' não encontrada; auditoria NÃO foi filtrada para SAÍDA.")
        mask_saida_aud = pd.Series(True, index=df.index)

    # Cortes de materialidade para AUDITORIA:
    # - Markup com Ajuste_% >= 5,01
    # - Desconto com Desconto_% >= 5,01
    mask_markup_ok_aud   = (df['Tipo_Ajuste'] == 'Markup')   & (df['Ajuste_%']   >= 5.01)
    mask_desconto_ok_aud = (df['Tipo_Ajuste'] == 'Desconto') & (df['Desconto_%'] >= 5.01)
    mask_materialidade_aud = (mask_markup_ok_aud | mask_desconto_ok_aud)

    # -------------------------------------------------------------
    # Decide auditoria vs excluídos (AUDITORIA aplica SAÍDA + materialidade)
    # Excluídos e QA permanecem com a lógica original (sem esses filtros).
    # -------------------------------------------------------------
    df_auditoria = df[base_valida & (~df['_tem_motivo_exclusor']) & mask_saida_aud & mask_materialidade_aud].copy()
    df_excluidos = df[base_valida & (df['_tem_motivo_exclusor'])].copy()

    # ===== QA =====
    # 1) Top10 com DESCONTO > 20% excluído (não deveria)
    qa_top10_desc_alto = df_excluidos[
        df_excluidos['_flag_top10'] & (df_excluidos['Ajuste_%'] < -TOL) & (df_excluidos['Desconto_%'] > 20 + TOL)
    ].copy()
    if not qa_top10_desc_alto.empty:
        qa_top10_desc_alto['Observacao_QA'] = 'Top10 com desconto > 20% foi excluído (não deveria).'
        resultados_qa.append(qa_top10_desc_alto)

    # 2) Markup excluído por Top10/Bico (não deveria)
    qa_markup_excluido = df_excluidos[
        (df_excluidos['Ajuste_%'] >= -TOL) &
        (
            df_excluidos['Motivos_Exclusao'].str.contains('Cliente Top10 com desconto ≤ 20%') |
            df_excluidos['Motivos_Exclusao'].str.contains('Bico de pulverização com desconto ≤ 20%')
        )
    ].copy()
    if not qa_markup_excluido.empty:
        qa_markup_excluido['Observacao_QA'] = 'Markup excluído por Top10/Bico (não deveria).'
        resultados_qa.append(qa_markup_excluido)

    # 3) Desconto acima do limite (ou divergente do percentual obrigatório) segundo
    # as regras da IT-113 (RULES_DESCONTO). Roda sobre TODO o período, não só sobre
    # df_excluidos, pois o objetivo é achar descontos fora da política mesmo quando
    # nenhum dos 4 motivos de exclusão "clássicos" (universal/loja/top10/bico) bateu.
    qa_regra_it113 = df[
        df['Conformidade_Desconto_Regra'].str.startswith(('ACIMA DO LIMITE', 'DIVERGENTE'), na=False)
    ].copy()
    if not qa_regra_it113.empty:
        qa_regra_it113['Observacao_QA'] = qa_regra_it113['Conformidade_Desconto_Regra']
        resultados_qa.append(qa_regra_it113)

    # Armazena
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

    # Auditoria
    if not df_auditoria_final.empty:
        cols_aud = [c for c in base_cols if c in df_auditoria_final.columns]
        df_auditoria_final = df_auditoria_final[cols_aud].sort_values(by=['Data_Emissao', 'Numero_NF'], na_position='last')
    else:
        print("[INFO] Auditoria vazia após aplicar SAÍDA + materialidade (Markup/Desconto ≥ 5,01%).")

    # Excluídos (todos motivos + status da revisita)
    if not df_excluidos_final.empty:
        cols_exc = base_cols + ['Motivos_Exclusao', 'Revisita_Status']
        cols_exc = [c for c in cols_exc if c in df_excluidos_final.columns]
        df_excluidos_final = df_excluidos_final[cols_exc].sort_values(by=['Data_Emissao', 'Numero_NF'], na_position='last')

    # QA
    if not df_qa_final.empty:
        cols_qa = base_cols + [
            'Motivos_Exclusao', 'Revisita_Status', 'Observacao_QA',
            'Limite_Desconto_Permitido_%', 'Desconto_Obrigatorio_Regra_%',
            'Conformidade_Desconto_Regra', 'Regras_Aplicadas'
        ]
        cols_qa = [c for c in cols_qa if c in df_qa_final.columns]
        df_qa_final = df_qa_final[cols_qa].sort_values(by=['Data_Emissao', 'Numero_NF'], na_position='last')

    # Salvar
    PASTA_RESULTADOS.mkdir(parents=True, exist_ok=True)
    '''TESTECAMINHOcaminho_aud = PASTA_RESULTADOS / "AUDITORIA_PREÇOS_TECNOMAAC PONTA PORA.xlsx"
    caminho_exc = PASTA_RESULTADOS / "EXCLUIDOS-PREÇOS_TECNOMAAC PONTA PORA.xlsx"
    caminho_qa  = PASTA_RESULTADOS / "QA-PREÇOS_TECNOMAAC PONTA PORA.xlsx"'''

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
        print("[OK] QA sem inconsistências (Top10 com desconto > 20% e/ou markups não foram excluídos).")

else:
    print("Nenhum dado a analisar nos períodos informados.")
from datetime import datetime

# Helper: coleta os períodos que realmente apareceram nas saídas finais
def _periodos_usados(*dfs):
    usados = set()
    for f in dfs:
        if isinstance(f, pd.DataFrame) and not f.empty and 'Periodo_Lista' in f.columns:
            usados.update(f['Periodo_Lista'].dropna().astype(str).unique().tolist())
    return usados

# Mapa período -> caminho da lista (a partir de 'listas_precos' já definida)
_periodo_para_caminho = {}
for lp in listas_precos:
    ini = pd.to_datetime(lp['data_inicio']).date()
    fim = pd.to_datetime(lp['data_fim']).date()
    chave = f"{ini} a {fim}"
    _periodo_para_caminho[chave] = str(lp['caminho'])

# Períodos presentes nos DataFrames finais
_usados = _periodos_usados(
    locals().get('df_auditoria_final', pd.DataFrame()),
    locals().get('df_excluidos_final', pd.DataFrame()),
    locals().get('df_qa_final', pd.DataFrame())
)

# Monta a tabela de listas efetivamente utilizadas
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

# Identifica a loja pela pasta de dados
LOJA = Path(PASTA_DADOS).name

# Resumo geral (sem referências fixas)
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

# Salva o log de configuração
timestamp = datetime.now().strftime("%Y-%m-%d_%Hh%Mm")
config_path = PASTA_RESULTADOS / f"CONFIG_{LOJA}_{timestamp}.xlsx"
with pd.ExcelWriter(config_path, engine="openpyxl") as xls:
    df_resumo.to_excel(xls, sheet_name="GERAL", index=False)
    df_listas_usadas.to_excel(xls, sheet_name="LISTAS_PRECO_USADAS", index=False)

print(f"[OK] Log de configuração salvo em: {config_path}")