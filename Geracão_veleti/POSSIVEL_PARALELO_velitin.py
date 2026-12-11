import pandas as pd
import unidecode
import re
import numpy as np
from pathlib import Path

# ============================
# CONFIGURAÇÃO
# ============================
caminho_mov = r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\AUDITORIA - AGRITERRA Lucas do Rio Verde - 2026\Movimentação dos Itens 18 11 2025 a 06 08 2026.csv"
caminho_lista = r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\F-348_LISTA DE MATERIAIS UNIVERSAIS_REV 13 (29.06.2026).xlsx"
caminho_lista_pecas = r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Listas de Preços 2026\Listas de Preços 2026\Julho - Completa F-321 - V2\Listas configuradas Julho\STARA+DSH\F-321-Lista de Preços de Peças STARA+DSH - MT - JULHO 2026 - V2.xlsx"
caminho_estoque = r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\AUDITORIA - AGRITERRA Lucas do Rio Verde - 2026\Itens em Estoque (Sem Custo Ref-Preço) 18 11 2025 a 06 08 2026.csv"
pasta_saida = r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Geracão_veleti\saida_paralelo"
caminho_saida = str(Path(pasta_saida) / "POSSIVEIS_PARALELOS.xlsx")

# ========= LISTA =========
if "palavras_excluir" not in globals():
    palavras_excluir = ["abracadeira", "abrac", "abacadeira", "abac", "bone", "boné", "blusa", "tinta", "spray",
    "camiseta", "baralho", "chapeu", "chapéu", "cuia", "cobertor", "jaqueta", "lubrificante", "bucha", "estopa", "porca",
    "limpa contato", "mochila", "fita isolante", "parafuso", "p/fuso", "paraf.", "ACUCAR 5 KG", "ADESIVO CPVC","ADESIVO EPOXI PEGATANKE BRANCO 46,0G","ADESIVO EPOXI PEGATANKE PRETO 46,0G","ADITIVO RADIADOR",
    "AGENDA","AGUA","AGUA MINERAL","AGUA SANITARIA","AGUARRAS","ALCOOL LIQUIDO","ALFACE","ALGODAO","ALHO","ALICATE","ALICATE","ALICATE MULT-FUNCIONAL","ALICATE PRESSAO",
    "AMACIANTE","AMENDOIN","AR LI - M12 BC (80645102)","ARAME 18","ARAME DE ACO 0,60MM","AREIA","ARGAMASSA","ARGOLA","ARMARIO","AROMATIZANTE","ARROZ","ARRUELA",
    "ARRUELA LISA 3/8","ARRUELA LISA ZINCADA 1/4","ARVORE DE NATAL","AZEITE","AZEITONA","BABY LOOK PRETA","BACIA ICASA","BACON","BALANCA DIGITAL 10 KG","BALANCA DIGITAL 50KG COM FITA METRICA",
    "BALAO","BALCAO","BALDE MEDIDOR","BAMBU","BANDEJA","BANHEIRA PARA OLEO","BANQUETA","BARRIL DE CHOPP","BASE DO RESERVATORIO","BATATA PALHA",
    "BEBIDAS (SUCOS, REFRIGERANTES, AGUA)","BISCOITO BELVITA 25G","BISCOITOS","BOLA FESTAO","BOLO","BOLSA TERMICA","BOMBA DE COLETA","BOMBINHA AGUA LAV. CARRO","BORRACHA",
    "BOTINA - EPI","BOTINA PLUMA","BOTINA STARA","BRITA","BROA DE SAL","CAFE","CAFE 500 GG","CAFETEIRA ELETRICA CADENCE 110V","CAIXA CORREIO","CAIXA CORRESPONDENCIA","CAIXA DE SOM",
    "CAIXA FERRAMENTAS","CAIXA FERRAMENTAS 5 GAV 07","CALCA UNIFORME","CALIBRADOR DE PNEUS GRANDE","CAMISA","CAMISA MOTOR","CAMISA SOCIAL","CANECA","CANETA","CANETA COMPACTOR","CANETA DETECTOR","CANETA POLARIDADE","CARIMBO COMUM",
    "CARNES","CARREGADOR BATERIA","CARRETA GRANELEIRA MODELO REBOKE","CARRETA GRANELEIRA MODELO REBOKE NINJA","CARRETA HIDRAULICA","CARTAO DE MEMORIA","CARVAO","CASTANHA",
    "CAVALETE STALO FLIP CHART COMPACLINE 8412/8845","CEBOLA","CENOURA VERMELHA","CERA LIQUIDA BRILHO FACIL INCOLOR 750ML","CERA PROTETORA","CEREAL","CERVEJA",
    "CESTA PRESENTE","CHA MATE","CHAVE","CHAVE ALLEN","CHAVE CANHAO 8MM","CHAVE GERAL MANUAL","CHAVE MANDRIL S2","CHAVETA","CHICLETE","CHOCOLATE","CHOCOMIL","CHUVEIRO","CIMENTO","CIMENTO",
    "COADOR DE CAFE","COCA COLA","COLA","COLA ADESIVO AMAZONAS 200G","COLHER ARROZ","COLHER REF 50 UNI. CRISTAL","COMISSOES","CONTRA FILE","CONTROLE","COPO BC 200 ML TR 2500 UC","COPO DESC.ZANATA CRIST.200ML","COPO DESCARTAVEL",
    "COPO DESCARTAVEL 200 ML","COPO DESCARTAVEL 300ML","CRACHA ACP","CRACHA C/ PRESILHA","CREME DE LEITE","DESCARBONIZANTE","DESENGRAXANTE DX-100 50L","DESENGRAXANTE HEAVY CLEAN D95 BLACK PRIME 500ML","DESENGRIPANTE D98 BLACK PRIME 300ML","DESINFETANTE","DESINFETANTE PINHO BRIL LAVANDA",
    "DILUENTE","DISTRIBUIDOR CENTRIFUGO MODELO TORNADO 1300 HIDR","DISTRIBUIDOR CENTRIFUGO MODELO TWISTER 1500","DISTRIBUIDOR CENTRIFUGO MODELO TWISTER 1500 TAXA FIXA","DISTRIBUIDOR CENTRIFUGO MODELO TWISTER CONTROLADOR BLUETOOTH","DISTRIBUIDOR DE CORRETIVOS E SEMENTES MODELO BRUTTUS","DISTRIBUIDOR PNEUMATICO",
    "DOCE DE LEITE","DOCE GOIABA","ENGRAXADEIRA","ESCOVA DE DENTE","ESCOVA P/ LAVAR ROUPA","ESMALTE","ESMALTE SINT","ESPONJA DE ACO BOMBRIL","ESPONJA P/ LIMPEZA","ESTILETE","ESTOPA BRANCA",
    "ESTOPA MISTA","FARBEN ESM.","FARBEN THINNER COMUM GALAO","FARINHA DE MANDIOCA","FARINHA DE TRIGO","FEIJAO","FITA CREPE","FITA CREPE 24X50 ADERE","FITA CREPE 48X50 ADERE","FITA CREPE ADELBRAS 18X50",
    "FITA DEMARCANTE","FITA DUPLA FACE","FITA DUPLA FACE 12MMX10M","FITA DUPLA FACE 3M  19(3/4 ) X 20 METROS","FITA VEDA","FITILHO 50M","FLOR","FRALDINHA BOVINA","FRANGO",
    "FRASCO","FRUTAS/VERDURAS","GAS 13 KG","GAS HELIO","GAS LIQUEFEITO","GASOLINA","GASOLINA ADITIVADA","GASOLINA COMUM","GELO","GESSO","GRADE ARADORA","GRAMA","GRAMPO",
    "GRANITO VERDE","GUARANA","GUARDANAPO","IOGURTE","JALECO","JALECO MANGA LONGA","JOGO CHAVE","JOGO SACA PINO","LA ACO","LACO","LACRE","LAPIS","LAVA LOUCA","LAVA ROUPA","LEITE CONDENSADO",
    "LEITE DE COCO","LEITE EM PO","LIMA CHATA P/ ENXADA","LIMAO","LIMPA BICO CUBA ULTRA SOM","LIMPA PARA-BRISA L15 BLACK PRIME 100ML","LIMPA PEDRAS","LIMPA TUDO","LIMPADOR PERFUMADO","LIMPADOR PERFUMADO 500M",
    "LIMPADOR Q. BR RADEX","LINGUICA CALABRESA","LIXA DAGUA","LOCTITE","LUMINARIA","LUSTRA MOVEIS","LUVA","LUVA SIMPLES ESG DN100","LUVA SIMPLES ESGOTO 150MM TIGRE","LUVA SOLD 40","LUVA SOLD CORRER 40MM E6","LUVA VAQUETA","LUVAS",
    "MACACO GARRAFA 12T GARANTIA FABRICANTE 06 MESES","MACACO HIDRAULICO","MACARRAO","MAIONESE","MANDIOCA","MAO DE OBRA","MARGARINA QUALY","MARRETA","MARRETA","MARTELO","MASSA CORRIDA",
    "MASSA POLIR 500G","MASSA RAPIDA","MAZA ESMALTE","MDF","MICROCOMPUTADOR PORTATIL DELL INSPIRON 15 3520","MICROONDAS","MILHO","MISTURA PARA BOLO","PALITOS","PANOS PARA LIMPEZA",
    "PAO DE ALHO","PAO DE QUEIJO","PAO DE SAL","PAO SOVADO","PAPEL CRIATIVO","PAPEL FILME","PAPEL FOTOGRAFICO","PAPEL HIGIENICO","PAPEL INTF. BCO LUXO 23X21 1000 F","PAPEL SULFITE A4 C/ 500","PAPEL TOALHA",
    "PAQUIMETRO DIGITAL ZAAS","PASTA","PASTA DENTAL","PELICULA","PELICULA PARA VIDRO DE VEICULOS","PEN DRIVE","PENTE","PIMENTAO","PISO","PLANTADORA ADUBADORA DE ARRASTO MODELO CINDERELA","PLANTADORA ADUBADORA PRINCESA",
    "PLANTADORA MODELO CINDERELA","PLANTADORA/ADUBADORA","PLANTADORA/ADUBADORA DE ARRASTO MODELO EVA","PLASTEEL 3:1 CERAMICO PINTAVEL AZUL 5,28KG - QUIMATIC","PLATAFORMA DE MILHO BRAVA","PLATAFORMA DE MILHO USADA",
    "PLUG","PNEU","PO SX MA 8 A. TRAV","POLO FEMININA","POLO MASCULINA","POLO PRETRA INFANTIL","PORTA BICO","PORTA CANETAS/ CLIPS/ LEMBRETES","PORTA CHAVES","PORTA FUSIVEL",
    "PORTA PAPEL","POTES","PRATELEIRA","PRATO","PRATO PLASTICO","PREGO","PRESILIA PINO BATEADOR","PRESTACAO DE SERVICOS","PRESUNTO","PRIMER","PRIMER ACABAMENTO","PRIMER INDUSTRIA HS CINZA PRONTO P/USO","PRIMER UNIVERSAL CINZA GEIII LITRO",
    "PROJETOR","PUFF","PULV. AUTOPROP. GLADIADOR 2700 STARA",
    "PULVERIZADOR","PULVERIZADOR 3000 CHASSI 00/0398",
    "PULVERIZADOR AUT. MODELO IMP. 4000 ELETRONICO SERIE CS-10884","PULVERIZADOR AUTOPROPELIDO","PULVERIZADOR AUTOPROPELIDO IMPERADOR 2500","PULVERIZADOR AUTOPROPELIDO SERIE 000449MOD.GLADIADOR 2700CJ","PULVERIZADOR AUTOPROPELIDO, MODE 84244900 020 5102 MQ 1 1.43",
    "PULVERIZADOR GLADIADOR 2700","PULVERIZADOR IMPERADOR","PULVERIZADOR IMPERADOR 2000","PULVERIZADOR IMPERADOR 3000","PURIFICADOR AR","QUADRO DIS","QUEIJO","QUEIJO MUSSARELA",
    "QUEROSENE","REFEICAO/ALIMENTACAO","REFRESCO FRESH 10GR","REFRIGERANTE","REGISTRO ESFERA","REGISTRO GAS","REPARO","REPARO BOMBA JP150","REPARO BRACO TENSOR DIAM FURO 21","REPARO PISTAO","REPARO REGULAGEM ALAVANCA FREIO",
    "REPOLHO VERDE","REQUEIJAO","RESINA POLIESTER INSATURADA","REVISTAS","RODO","ROSQUINHA","SABAO EM BARRA","SACA PINO","SACO ALVEJADO","SACO DE LIXO","SACO LIXO",
    "SACO PLASTICO","SACO POLIETILENO BD","SACOLA","SAL GROSSO","SAL REFINADO","SALAME","SALGADO ASSADO","SALGADOS","SALSA","SANDUICHE","SAPATA DE FREIO","SELADOR","SELANTE PU 310ML CINZA AFIX","SELLAMOTOR PEGATANKE 85G","SEM SOJA","SEMEADORA",
    "SEMEADORA ADUBADORA","SEMEADORA ADUBADORA MODELO CERES","SEMEADORA ADUBADORA MODELO ESTRELA","SEMEADORA ADUBADORA MODELO NINJA 24000, SERIE RNJ-CD12592","SEMEADORA ADUBADORA REBOCADA MODELO HERCULES 10000","SEMEADORA ADUBADORA REBOCADA MODELO HERCULES 10000 INOX",
    "SERRA","SERRA COPO","SERVICO DE COMUNICACAO","SERVIÃ‡OS DIVERSOS","SHAMPOO","SILICONE","SILICONE NEUTRO HT S99 BLACK PRIME PRETO 60G","SOLUCAO LIMPADORA TIGRE","SOPRADOR TERMICO",
    "SOQUETE","SOQUETE 28MM 1/2","SUCO DEL VALLE","TAPETE","TAPIOCA","TELA DE ARAME PARA ALAMBRADO","TELEFONE SEM FIO","TEMPERO","TENDA","TESOURA","THINNER",
    "TIJOLO","TIRA TRAS FIXACAO BORRACHA 1010/12 4,75","TOALHA","TOMADA","TOMATE EXTRA","TONER","TOPPER 4500","TOPPER 5500","TORNEIRA","TORNEIRA ESFERADA C/BICO PESADA 3/4X1/2",
    "TRATOR","TRAVESSA","TRENA","UVA PASSA","VARAL","VASO","VASSOURA","VASSOURA DE PALHA","VEDA ROSCA","VEDACAO","VEJA","VEJA MULT USO  500ML","VENENO","VERNIZ","VINAGRE", '25X62X17', '22,22X52X25', '25X52X16,25', '60X85X17', '30X62X17,25', '15X35X11','20X47X15,25','55X78X16','20X47X14','25X52X15',
    '65X100X23','55X90X18','30X62X16','25X62X17','50X90X24','35X72X17','35X72X17','65X100X23','40X80X18', '40X80X19,7','20X42X12', '45X85X43',
    '40X80X18','50X90X20','35X72X18','40X80X24','31,7X72X37,9',
    "ETANOL HIDRATADO", "DIESEL S10", "ODORIZADOR DE VEICULO",
    "FRICCAO","DISCO FLAP","DESENGRAXANTE","ROCADEIRA","VALETADEIRA","EXTRATORA","BOTINA","CARRETEL","CARRETA","PLATAFORMA",
    "TATU","REBOQUE","MODELO","NIVELADORA","EMENDA","ESPAGUETE","ARADORA","BOVINO","PERFURADOR","SOLO",
    "GRAXEIRA","BROCA","ARRASTO","CIVEMASA","VERTICAL","CUPILHA","TRITURADOR","MISTURADOR","CARRETEL","BALBINOT",
    "SECA","CANHAO","FEMININA","PLANTADORA","CRUZETA","RAPIDO","MARTELOS","OSCILANTE","ENCOSTO","MEPEL",
    "PREMIUM","SEPARADOR","PATIM","COPO","QUEBRA","GRANELEIRA","TUBULAR","ABSOLUTA","MICROLOGIC","INTERIOR",
    "MASSA","EMBOLSADORA","GRÃOS","RACAO","TERRACEADOR","REMOVEDOR","GUINCHO","VALETADEIRA","ROÇADEIRAS","CREMALHEIRA",
    "DESENGRIPANTE","BASCULANTE","MULTITAREFA","EQUIPAMENTO","SERVIÇO DE TERCEIROS","DUPLICADOR","PROGRAMADA","DESLOCAMENTOS"
    ]
palavras_excluir = [unidecode.unidecode(str(p)).lower() for p in palavras_excluir]

# Filtro de data (inclusive) — usar Data da movimentação; fallback para emissão se faltar
DATA_LIMITE = pd.to_datetime("2025-05-21", errors="coerce")

# ============================
# FUNÇÕES
# ============================
def norm_colname(c):
    c = unidecode.unidecode(str(c)).strip().lower()
    c = re.sub(r'[^\w\s]', ' ', c)
    c = re.sub(r'\s+', '', c)
    return c


def looks_like_valid_move_header(columns):
    norm_cols = [norm_colname(c) for c in columns]
    keywords = [
        'empresa', 'filial', 'procedencia', 'codigodoproduto', 'descricaodoproduto',
        'datadamovimentacao', 'numerodanf', 'razaosocial', 'natureza', 'operacao',
        'classificacao', 'movimentacao', 'codigo', 'descricao', 'produto'
    ]
    for col in norm_cols:
        if any(kw in col for kw in keywords):
            return True
    return False


def repair_missing_headers(df):
    if df is None or df.empty:
        return df
    if looks_like_valid_move_header(df.columns):
        return df

    for i in range(min(5, len(df))):
        row = df.iloc[i].fillna('')
        score = 0
        for v in row:
            s = norm_colname(v)
            if not s or s.isdigit():
                continue
            if any(k in s for k in ['empresa', 'filial', 'procedencia', 'codigo', 'produto', 'descricao', 'data', 'nf', 'natureza', 'operacao', 'razao', 'classificacao', 'usuario', 'unidade', 'marca']):
                score += 1
        if score >= max(3, min(5, len(row) // 2)):
            new_df = df.iloc[i + 1:].copy().reset_index(drop=True)
            new_df.columns = [str(v) if pd.notna(v) else f'Unnamed_{j}' for j, v in enumerate(row)]
            return new_df
    return df


def read_csv_robust(path):
    encodings = ["latin1", "iso-8859-1", "utf-8-sig", "cp1252", "utf-8"]
    seps = [None, ",", ";", "\t", "|"]
    last_exc = None
    for enc in encodings:
        for sep in seps:
            try:
                df = pd.read_csv(path, encoding=enc, sep=sep, engine="python")
                return repair_missing_headers(df)
            except Exception as e:
                last_exc = e
    raise last_exc


def read_excel_flexible(path):
    # Enxerga planilhas exportadas com títulos/branding antes do cabeçalho real.
    # Procura a primeira linha que realmente contém nomes de campos (Material, Código,
    # Descrição, Data, NF, Razão etc.) em qualquer ponto da planilha, não apenas nas primeiras linhas.
    keyword_tokens = ['material', 'codigo', 'cod', 'descricao', 'denom', 'denominacao', 'produto', 'data', 'nf', 'razao', 'natureza', 'operacao', 'classificacao', 'unidade', 'marca']

    try:
        raw = pd.read_excel(path, header=None, dtype=str, keep_default_na=False)
    except Exception:
        raw = None

    if raw is not None:
        max_rows = min(len(raw), 200)
        for row_idx in range(max_rows):
            row = raw.iloc[row_idx].fillna('')
            values = [str(v).strip() for v in row]
            # IMPORTANTE: linhas de título/timbre (ex.: "Data envio: 31/07/2026",
            # "F-321 Rev.: 03 ... Classificação Pública") contêm dígitos e, por
            # coincidência de substring, "batiam" com palavras-chave como 'data'
            # ou 'classificacao', fazendo o script escolher essa linha de título
            # como se fosse o cabeçalho de verdade (foi exatamente isso que
            # aconteceu com o arquivo de Lista de Peças e a Lista Universal).
            # Por isso, células que contêm dígitos são ignoradas na contagem de
            # acertos: cabeçalho de coluna real (Material, Descrição, Data da
            # Movimentação etc.) não tem números junto do nome do campo.
            row_norm = [
                norm_colname(v) for v in values
                if str(v).strip() and not re.search(r'\d', str(v))
            ]
            hits = [c for c in row_norm if any(tok in c for tok in keyword_tokens)]
            # precisa ter pelo menos 2 nomes de campos “reais” para evitar confundir com títulos
            if len(hits) >= 2:
                df = raw.iloc[row_idx + 1:].copy()
                df.columns = [str(v) if str(v).strip() else f'Unnamed_{j}' for j, v in enumerate(values)]
                return df

    # Fallbacks: tenta novamente com skiprows diferentes e com leitura normal.
    for skip in range(0, 21):
        try:
            alt = pd.read_excel(path, skiprows=skip, dtype=str, keep_default_na=False)
            cols = [norm_colname(str(c)) for c in alt.columns]
            if sum(1 for c in cols if any(tok in c for tok in keyword_tokens)) >= 2:
                return alt
        except Exception:
            pass

    df = pd.read_excel(path, dtype=str, keep_default_na=False)
    return repair_missing_headers(df)

def find_col_robusto(df, keywords):
    def nb(s):
        s = unidecode.unidecode(str(s)).strip().lower()
        s = re.sub(r'[^\w\s]', ' ', s)
        s = re.sub(r'\s+', '', s)
        return s
    def only_letters(s): return re.sub(r'[^a-zA-Z]+', '', s)
    def is_valid_header_name(name):
        if pd.isna(name):
            return False
        s = str(name).strip()
        if not s:
            return False
        if re.fullmatch(r'[0-9]+', s):
            return False
        if re.fullmatch(r'[^A-Za-z]+', unidecode.unidecode(s)):
            return False
        return True

    cols = df.columns.tolist()
    cols_norm = [nb(c) for c in cols]
    cols_letters = [only_letters(cn) for cn in cols_norm]
    kws_norm = [nb(k) for k in keywords]
    kws_letters = [only_letters(k) for k in kws_norm]

    candidates = []
    for orig, cn, cl in zip(cols, cols_norm, cols_letters):
        if not is_valid_header_name(orig):
            continue
        candidates.append((orig, cn, cl))

    for kw in kws_norm:
        for orig, cn, _ in candidates:
            if kw and (kw in cn or cn in kw):
                return orig
    for kw in kws_letters:
        for orig, _, cl in candidates:
            if kw and (kw in cl or cl in kw):
                return orig
    return None

def normalize_code(x):
    if pd.isna(x): return ""
    s = unidecode.unidecode(str(x)).strip()
    # Remove artefato de fórmula do Excel usado para forçar texto (preservar zeros à esquerda):
    # ex.: ="000123" ou =("000123") -> 000123
    m = re.match(r'^=\(?"(.*)"\)?$', s)
    if m:
        s = m.group(1)
    s = re.sub(r'\.0+$', '', s)
    s = re.sub(r'[\s\-\._"=()]', '', s)
    return s.upper()

def is_parallel_code(code):
    return '/' in str(code)

def clean_desc(t):
    if pd.isna(t): return ""
    s = unidecode.unidecode(str(t)).lower()
    s = re.sub(r'[^\w\s]', ' ', s)
    s = re.sub(r'\s+', ' ', s).strip()
    return s

def to_datetime_robusto(s): # padrão BR
    return pd.to_datetime(s, errors='coerce', dayfirst=True)

def col_or_blank(df, col):
    if col and col in df.columns:
        return df[col]
    return pd.Series([""] * len(df), index=df.index)

# ============================
# LEITURA
# ============================

def read_auto(path):
    path = str(path)
    suffix = Path(path).suffix.lower()
    if suffix in {".xlsx", ".xls", ".xlsm", ".xlsb"}:
        return read_excel_flexible(path)
    if suffix in {".csv", ".txt", ".tsv", ".dat"}:
        return read_csv_robust(path)
    # fallback: tenta Excel primeiro para arquivos do tipo .xlsx/xls e CSV para os demais
    if suffix:
        try:
            return read_excel_flexible(path)
        except Exception:
            return read_csv_robust(path)
    return read_csv_robust(path)

print("Lendo arquivos...")
df_mov = read_auto(caminho_mov)
if df_mov is None or df_mov.empty:
    raise RuntimeError(f"[ERRO] Arquivo de movimentação vazio ou inexistente: {caminho_mov}\nVerifique se o caminho está apontando para o CSV/XLSX correto do relatório de movimentação.")

# Se o arquivo atual for uma tabela de mapeamento/ajuste e não um relatório de movimentação,
# ele geralmente terá colunas numéricas ou genéricas. Isso impede que o script gere zero registros.
if df_mov.shape[1] <= 5 and all(str(c).strip().isdigit() or not re.search(r'[A-Za-z]', unidecode.unidecode(str(c))) for c in df_mov.columns):
    raise RuntimeError(
        f"[ERRO] O arquivo atual de movimentação não parece ser o relatório correto: {caminho_mov}\n"
        "Ele parece ser uma tabela auxiliar/mapeamento (colunas numéricas ou sem nomes reais de campos).\n"
        "Use um CSV/XLSX com colunas como Código do produto, Descrição do produto, NF, Data da movimentação e Razão social."
    )

df_lista   = read_excel_flexible(caminho_lista)
df_pecas   = read_excel_flexible(caminho_lista_pecas)
df_estoque = read_auto(caminho_estoque) 

# Normaliza headers
df_mov.columns = [norm_colname(c) for c in df_mov.columns]
df_lista.columns = [norm_colname(c) for c in df_lista.columns]
df_pecas.columns = [norm_colname(c) for c in df_pecas.columns]
df_estoque.columns = [norm_colname(c) for c in df_estoque.columns]

# ============================
# DETECÇÃO DE COLUNAS (movimentação)
# ============================
codigo_keywords = ['material','codigodoproduto','cod. stara','Códg Mestre', 'codg mestre','codigo','cod','codigo_do_produto','productcode','product_code']
desc_keywords = ['descricaodoproduto','Descrição','denom','denominacao','descricao','descrição','descricao_do_produto','desc','nome']
nf_keywords = ['numerodanf','Número NF', 'numero nf','numero_nf','numeronf','num_nf','numnf','nfdocumento','numero_dodocumento',
                   'numerodocumento','numero_nf_e','nf','nota','nota_fiscal','num_nota','nronf','nr_nf','nrnota',
                   'numero_nota','chave_nf','numero_doc_fiscal','docfiscal','nf_e','nfe']
class_keywords = ['classificacao de movimento','Classificação de Movimento', 'classificação do movimento','classificacao_domovimento']

mov_date_keywords = ['datadamovimentacao','data do movimento','datadomovimento','data_movimentacao','data_da_movimentacao','datamov',
                      'movimentacao_data','datamovto','movto_data','data','dtmov','data_operacao','dt_operacao',
                      'data_lancamento','dt_lanc']
emit_date_keywords = ['datadeemissao','dataemissao','data_emissao','emissao','datadaemissao','data_da_emissao',
                      'data_documento','data_doc','data_nf','dt_emissao','dtemissao']
cpf_cnpj_keywords = ['cpfcnpjdofornecedorcliente','cnpj / cpf','cpfcnpj','cpf_cnpj','cpfcnpj_do_fornecedorcliente',
                      'cpfcnpjfornecedorcliente','cpf','cnpj','cpfcnpj_do_cliente','cpfcnpjdocliente',
                      'cpf_cnpj_fornecedor','cpf_cnpj_cliente','cnpjfornecedor','cnpj_cliente',
                      'cpf_cliente','cpf_fornecedor','doc_fornecedor','doc_cliente','cnpj_cpf',
                      'cpf_cnpj_fornecedor_cliente']
razao_keywords = ['razaosocial','razao_social','razaosocial_cliente','razaosocialdocliente',
                      'nomecliente','nome_do_cliente','cliente','razao',
                      'razao_social_fornecedor','razao_social_cliente','nome_fornecedor','fornecedor',
                      'nome_razao','razaosocial_fornecedor']

mov_code_col = find_col_robusto(df_mov, codigo_keywords)
mov_desc_col = find_col_robusto(df_mov, desc_keywords)
mov_nf_col = find_col_robusto(df_mov, nf_keywords)
mov_class_col = find_col_robusto(df_mov, class_keywords)
mov_qtd_col = find_col_robusto(df_mov, ['qtdade movimentada', 'quantidade movimentada'])
mov_movdate_col = find_col_robusto(df_mov, mov_date_keywords)
mov_emit_col = find_col_robusto(df_mov, emit_date_keywords)
mov_cpf_col = find_col_robusto(df_mov, cpf_cnpj_keywords)
mov_razao_col = find_col_robusto(df_mov, razao_keywords)

if mov_razao_col and mov_razao_col in df_mov.columns:
    sem_razao_mask = df_mov[mov_razao_col].isna() | (df_mov[mov_razao_col].astype(str).str.strip() == '')
    df_mov_sem_razao = df_mov.loc[sem_razao_mask].copy()
    print(f"Linhas sem Razão social na movimentação: {len(df_mov_sem_razao)}/{len(df_mov)}")
else:
    df_mov_sem_razao = pd.DataFrame(columns=df_mov.columns)
    print("[AVISO] Não foi possível localizar a coluna de Razão social para análise.")

if mov_code_col is None:
    raise RuntimeError(
        f"[ERRO] Não encontrei coluna de código no relatório de movimentação.\n"
        f"Arquivo atual: {caminho_mov}\n"
        f"Colunas encontradas: {list(df_mov.columns)}\n"
        "Verifique se o caminho 'caminho_mov' aponta para o arquivo real de movimentação (CSV/XLSX) e não para uma tabela de mapeamento/auxílio."
    )
if mov_desc_col is None:
    raise RuntimeError(
        f"[ERRO] Não encontrei coluna de descrição no relatório de movimentação.\n"
        f"Arquivo atual: {caminho_mov}\n"
        f"Colunas encontradas: {list(df_mov.columns)}\n"
        "Verifique se o caminho 'caminho_mov' aponta para o arquivo real de movimentação (CSV/XLSX)."
    )

mov_date_col = mov_movdate_col or mov_emit_col
print(f"Movimentação -> código: {mov_code_col}, descrição: {mov_desc_col}, NF: {mov_nf_col}, classificação: {mov_class_col}, data_mov: {mov_movdate_col}, data_emissao(fallback): {mov_emit_col}")

def classificacao_movimento_saida(df):
    if mov_qtd_col and mov_qtd_col in df.columns and 'codgmestre' in df_mov.columns:
        quantidade = pd.to_numeric(
            df[mov_qtd_col].astype(str).str.replace(',', '.', regex=False), errors='coerce'
        )
        classificacao = pd.Series("", index=df.index)
        classificacao.loc[quantidade < 0] = 'SAÍDA'
        classificacao.loc[quantidade > 0] = 'ENTRADA'
        return classificacao
    return col_or_blank(df, mov_class_col)

# ============================
# DETECÇÃO (listas oficiais)
# ============================
lista_code_col = find_col_robusto(df_lista, ['material','codigo','cod','codigostara'])
lista_denom_col = find_col_robusto(df_lista, ['denom','denominacao','descricao','descricaodoproduto'])
pecas_code_col = find_col_robusto(df_pecas, ['material','codigo','cod','codigostara'])
pecas_denom_col = find_col_robusto(df_pecas, ['denom','denominacao','descricao','descricaodoproduto'])

if lista_code_col is None:
    raise RuntimeError(f"[ERRO] Não encontrei coluna de código na lista universal.\nColunas: {list(df_lista.columns)}")
if pecas_code_col is None:
    raise RuntimeError(f"[ERRO] Não encontrei coluna de código na lista de peças Stara.\nColunas: {list(df_pecas.columns)}")

print(f"Lista universal -> código: {lista_code_col}, denom: {lista_denom_col}")
print(f"Peças Stara -> código: {pecas_code_col}, denom: {pecas_denom_col}")

# ============================
# DETECÇÃO (ESTOQUE)
# ============================
estoque_codigo_keywords = ['material','cod. stara','Pro Codg Mestre','codigo','cod','codigodoproduto','codigo_do_produto','produto','produt','codproduto','cod_produto']
estoque_loc_keywords = ['Prateleira 1','Locacao','locações','locacoes',' ALOCACAO', 'alocacao','prateleira 1','prateleira1','localizacao','localização','endereco','endereco_prateleira','enderecoestoque','endereco_estoque','posicao','posicao_estoque','outrasprateleiras']
estoque_code_col = find_col_robusto(df_estoque, estoque_codigo_keywords)
estoque_loc_col = find_col_robusto(df_estoque, estoque_loc_keywords)
if estoque_code_col is None:
    raise RuntimeError(f"[ERRO] Não encontrei coluna de código no estoque.\nColunas: {list(df_estoque.columns)}")
if estoque_loc_col is None:
    print("[AVISO] Não encontrei coluna de prateleira/localização no estoque. A coluna 'Localização' ficará vazia.")
print(f"Estoque -> código: {estoque_code_col}, localização(prateleira): {estoque_loc_col}")

# ============================
# NORMALIZAÇÃO + DATA
# ============================
df_mov['codigo_norm'] = df_mov[mov_code_col].apply(normalize_code)
df_mov['desc_limpa'] = df_mov[mov_desc_col].apply(clean_desc)
df_mov['eh_codigo_paralelo'] = df_mov[mov_code_col].apply(is_parallel_code)

df_mov_all = df_mov.copy() # snapshot p/ auditoria dos excluídos


def _is_internal_movement(value):
    if pd.isna(value):
        return False
    s = unidecode.unidecode(str(value)).strip().upper()
    s = re.sub(r'\s+', ' ', s)
    return s == 'INTERNO'

if mov_class_col and mov_class_col in df_mov.columns:
    df_mov['eh_movimento_interno'] = df_mov[mov_class_col].apply(_is_internal_movement)
    df_mov_all['eh_movimento_interno'] = df_mov_all[mov_class_col].apply(_is_internal_movement)
else:
    df_mov['eh_movimento_interno'] = False
    df_mov_all['eh_movimento_interno'] = False

if mov_date_col:
    df_mov['data_mov_norm'] = to_datetime_robusto(df_mov[mov_date_col])
    df_mov_all['data_mov_norm'] = to_datetime_robusto(df_mov_all[mov_date_col])
else:
    print("[AVISO] Nenhuma coluna de data encontrada (nem movimentação, nem emissão). O filtro por DATA_LIMITE NÃO será aplicado.")

# Normalização listas oficiais
df_lista['codigo_norm'] = df_lista[lista_code_col].apply(normalize_code)
df_pecas['codigo_norm'] = df_pecas[pecas_code_col].apply(normalize_code)
codigos_universais = set(df_lista['codigo_norm'].dropna().astype(str))
codigos_pecas_stara = set(df_pecas['codigo_norm'].dropna().astype(str))

# Normalização estoque
df_estoque['codigo_norm'] = df_estoque[estoque_code_col].apply(normalize_code)
df_estoque['localizacao'] = df_estoque[estoque_loc_col].astype(str) if estoque_loc_col else ""

print(f"Total códigos lista universal: {len(codigos_universais)}")
print(f"Total códigos peças Stara: {len(codigos_pecas_stara)}")

# ============================
# MARCAÇÕES PRINCIPAIS
# ============================
df_mov['eh_oficial_por_codigo'] = df_mov.apply(
    lambda row: bool(
        row['codigo_norm']
        and not row['eh_codigo_paralelo']
        and (row['codigo_norm'] in codigos_universais or row['codigo_norm'] in codigos_pecas_stara)
    ),
    axis=1,
)
df_mov_all['eh_oficial_por_codigo'] = df_mov_all.apply(
    lambda row: bool(
        row['codigo_norm']
        and not row['eh_codigo_paralelo']
        and (row['codigo_norm'] in codigos_universais or row['codigo_norm'] in codigos_pecas_stara)
    ),
    axis=1,
)

# Matcher robusto de PALAVRA BANIDA (evita falso-positivo por substring)
def _prep_banned_terms(terms):
    singles, phrases = set(), []
    for raw in terms:
        t = clean_desc(raw)
        if not t: continue
        if len(t) < 3: # evita termos curtos genéricos
            continue
        if " " in t: phrases.append(t)
        else: singles.add(t)
    return singles, phrases

_BANNED_SINGLE_TOKENS, _BANNED_PHRASES = _prep_banned_terms(palavras_excluir)

def detectar_palavra_banida(desc_limpa: str):
    if not isinstance(desc_limpa, str) or not desc_limpa:
        return ""
    tokens = set(desc_limpa.split())
    for t in _BANNED_SINGLE_TOKENS:
        if t in tokens:
            return t
    padded = f" {desc_limpa} "
    for ph in _BANNED_PHRASES:
        if f" {ph} " in padded:
            return ph
    return ""

df_mov['palavra_excluida'] = df_mov['desc_limpa'].apply(detectar_palavra_banida)
df_mov['tem_palavra_excluir'] = df_mov['palavra_excluida'].astype(bool)

df_mov_all['palavra_excluida'] = df_mov_all['desc_limpa'].apply(detectar_palavra_banida)
df_mov_all['tem_palavra_excluir'] = df_mov_all['palavra_excluida'].astype(bool)

# IDs estáveis p/ anti-join
df_mov.reset_index(drop=True, inplace=True)
df_mov['__rowid__'] = df_mov.index
df_mov_all.reset_index(drop=True, inplace=True)
df_mov_all['__rowid__'] = df_mov_all.index

# ============================
# FILTRO DE PERÍODO (somente por Data da movimentação / emissão fallback)
# ============================
if mov_date_col and 'data_mov_norm' in df_mov.columns and pd.notna(DATA_LIMITE):
    antes = len(df_mov)
    df_mov_period = df_mov[df_mov['data_mov_norm'] >= DATA_LIMITE].copy()
    print(f"Filtro de data (usando '{mov_date_col}') aplicado (>= {DATA_LIMITE.date()}): {antes} -> {len(df_mov_period)} linhas")
else:
    df_mov_period = df_mov.copy()
    print("[AVISO] Sem data válida para filtrar. Considerando todas as linhas no período.")

# ============================
# SELEÇÃO DO RELATÓRIO PRINCIPAL
# ============================
df_nao_casados = df_mov_period[
    ~df_mov_period['eh_movimento_interno']
    & ((~df_mov_period['eh_oficial_por_codigo'] & ~df_mov_period['tem_palavra_excluir'])
       | df_mov_period['eh_codigo_paralelo'])
].copy()

# NÃO remover duplicatas dentro do período (mantém todas as movimentações)

# ==============================================================
# Localização (estoque): detecção robusta + merge com múltiplas chaves + fallback
# ==============================================================

# 0) Detecta COLUNAS no estoque e loga o que achou
estoque_codigo_keywords = ['material','codigo','cod','codigodoproduto','codigo_do_produto','produto','produt','codproduto','cod_produto','ca3digodoproduto']
estoque_loc_keywords    = ['prateleira 1',' ALOCACAO', 'alocacao','prateleira1','prateleira','localizacao','localização','endereco','endereco_prateleira','enderecoestoque','endereco_estoque','posicao','posicao_estoque','outrasprateleiras']

def _norm(s): 
    return unidecode.unidecode(str(s)).strip().lower().replace(' ', '')

# encontra TODAS as colunas candidatas a "código" no estoque
# (exclui 'codigo_norm' pois essa coluna já foi criada por nós mais acima e não é uma coluna original do arquivo)
cand_codigo_cols = [c for c in df_estoque.columns if c != 'codigo_norm' and any(kw in _norm(c) for kw in estoque_codigo_keywords)]
estoque_loc_col  = find_col_robusto(df_estoque, estoque_loc_keywords)

print(f"[DEBUG ESTOQUE] colunas encontradas p/ código: {cand_codigo_cols}")
print(f"[DEBUG ESTOQUE] coluna localização detectada: {estoque_loc_col}")
print(f"[DEBUG ESTOQUE] amostra de valores brutos da coluna de código: {df_estoque[cand_codigo_cols[0]].head(5).tolist() if cand_codigo_cols else 'N/A'}")
print(f"[DEBUG MOVIMENTACAO] amostra de codigo_norm (movimentação): {df_mov['codigo_norm'].head(5).tolist()}")

if not cand_codigo_cols:
    print("[AVISO] Não encontrei NENHUMA coluna de código no estoque. Localização ficará vazia.")
    mapa_loc = pd.DataFrame(columns=['codigo_norm','localizacao'])
else:
    if not estoque_loc_col:
        print("[AVISO] Não encontrei coluna de localização no estoque (ex.: 'Prateleira 1'). Localização ficará vazia.")
        mapa_loc = pd.DataFrame(columns=['codigo_norm','localizacao'])
    else:
        # 1) cria um mapa (codigo_norm -> localizacao) combinando TODAS as colunas de código do estoque
        mapas = []
        for ccol in cand_codigo_cols:
            tmp = df_estoque[[ccol, estoque_loc_col]].copy()
            tmp['codigo_norm'] = tmp[ccol].apply(normalize_code).astype(str)
            tmp = tmp[['codigo_norm', estoque_loc_col]].dropna(subset=['codigo_norm'])
            tmp = tmp.rename(columns={estoque_loc_col: 'localizacao'})
            mapas.append(tmp)
        mapa_loc = pd.concat(mapas, ignore_index=True).drop_duplicates(subset=['codigo_norm']).copy()
        print(f"[DEBUG ESTOQUE] amostra de codigo_norm (estoque, já normalizado): {mapa_loc['codigo_norm'].head(5).tolist()}")

# 2) Merge padrão (por codigo_norm)
df_final = df_nao_casados.merge(mapa_loc, on='codigo_norm', how='left')

# 3) Diagnóstico inicial
total_final = len(df_final)
preen_p1 = int(df_final['localizacao'].notna().sum())
print(f"[CHECK Localização] após merge padrão -> {preen_p1}/{total_final}")

# 4) Fallback: remover zeros à esquerda nos dois lados e tentar casar de novo (sem usar _rowid_)
if total_final and preen_p1 < total_final and not mapa_loc.empty:
    # prepara visão da esquerda (linhas ainda sem localizacao)
    falta_mask = df_final['localizacao'].isna()
    if falta_mask.any():
        left = df_final.loc[falta_mask, ['codigo_norm']].copy()
        left['norm0'] = left['codigo_norm'].astype(str).str.lstrip('0')

        # prepara visão da direita (mapa do estoque)
        right = mapa_loc[['codigo_norm', 'localizacao']].copy()
        right['norm0'] = right['codigo_norm'].astype(str).str.lstrip('0')
        right = right[['norm0', 'localizacao']].drop_duplicates('norm0')

        # join pelo norm0 e aplica de volta na mesma ordem do left
        joined = left.merge(right, on='norm0', how='left')

        # cria uma Series alinhada pelo índice original das linhas em falta
        idx_falta = df_final.index[falta_mask]
        new_loc = pd.Series(joined['localizacao'].values, index=idx_falta)

        # preenche apenas onde faltava (fillna aceita Series com mesmo índice)
        df_final.loc[falta_mask, 'localizacao'] = df_final.loc[falta_mask, 'localizacao'].fillna(new_loc)

        preen_p2 = int(df_final['localizacao'].notna().sum())
        print(f"[CHECK Localização] após fallback zeros -> {preen_p2}/{total_final}")

        # limpeza
        df_final.drop(columns=['norm0'], errors='ignore', inplace=True)
        right.drop(columns=['norm0'], errors='ignore', inplace=True)

# 5) Se ainda zerado, mostra interseção de códigos para investigar
if total_final > 0 and df_final['localizacao'].notna().sum() == 0:
    mov_codes  = set(df_final['codigo_norm'].dropna().astype(str).unique())
    est_codes  = set(mapa_loc['codigo_norm'].dropna().astype(str).unique())
    inter = len(mov_codes & est_codes)

    mov0 = set([x.lstrip('0') for x in mov_codes])
    est0 = set([x.lstrip('0') for x in est_codes])
    inter0 = len(mov0 & est0)

    print(f"[DEBUG] Interseção por codigo_norm: {inter}")
    print(f"[DEBUG] Interseção por codigo_norm (sem zeros): {inter0}")

    if inter == 0 and inter0 == 0:
        print(" - Código no estoque não corresponde ao da movimentação;")
        print(" - Verifique também se a coluna de localização no estoque é exatamente 'Prateleira 1'.")
# Diagnóstico de cobertura da Localização
_total = len(df_final)
_preen = int(df_final['localizacao'].notna().sum())
print(f"[CHECK Localização] preenchidas: {_preen}/{_total}")
if _total > 0 and _preen == 0:
    print("[AVISO] Nenhuma localização encontrada. Possíveis causas:")
    print(" - Estoque e Movimentação de filiais/arquivos diferentes (ex.: Uberaba vs Uberlândia);")
    print(" - Código no estoque não corresponde ao da movimentação;")
    print(" - Coluna de localização não era 'Prateleira 1' neste arquivo de estoque.")
    
print(f"Total registros movimentação (após poss. filtro de data): {len(df_mov_period)}")
print(f"Oficiais por código (no período): {int(df_mov_period['eh_oficial_por_codigo'].sum())}")
print(f"Excluídos por palavra-chave (no período): {int(df_mov_period['tem_palavra_excluir'].sum())}")
print(f"Não casados (após exclusões e data): {len(df_final)}")

# ============================
# EXPORTAÇÃO PRINCIPAL
# ============================
# Deduplicação do relatório final por código do produto antes da exportação
if 'codigo_norm' in df_final.columns:
    linhas_antes = len(df_final)
    if mov_razao_col and mov_razao_col in df_final.columns:
        df_final['_tem_dados'] = (
            df_final[mov_razao_col].notna()
            & (df_final[mov_razao_col].astype(str).str.strip() != '')
        )
        df_final = (
            df_final
            .sort_values('_tem_dados', ascending=False, kind='stable')
            .drop_duplicates(subset=['codigo_norm'], keep='first')
            .drop(columns=['_tem_dados'])
            .copy()
        )
    else:
        df_final = df_final.drop_duplicates(subset=['codigo_norm'], keep='first').copy()
    linhas_removidas = linhas_antes - len(df_final)
    if linhas_removidas > 0:
        print(f"Duplicatas removidas no relatório final por código do produto: {linhas_removidas}")

# Remove registros da STARA do relatório final (qualquer razão social com 'STARA')
razao_social_col = mov_razao_col if mov_razao_col and mov_razao_col in df_final.columns else None
if razao_social_col:
    razao_norm = (
        df_final[razao_social_col]
        .map(lambda v: unidecode.unidecode(str(v)).upper().strip() if not pd.isna(v) else '')
        .astype(str)
        .str.replace(r'\s+', ' ', regex=True)
        .str.strip()
    )
    antes_stara = len(df_final)
    mask_stara = razao_norm.str.contains('STARA', na=False)
    df_final = df_final[~mask_stara].copy()
    removidas_stara = antes_stara - len(df_final)
    if removidas_stara > 0:
        print(f"Registros da STARA removidos do relatório final: {removidas_stara}")

if 'data_mov_norm' in df_final.columns:
    data_emissao_fmt = df_final['data_mov_norm'].dt.strftime('%d/%m/%Y').fillna("")
elif mov_date_col and mov_date_col in df_final.columns:
    data_emissao_fmt = to_datetime_robusto(df_final[mov_date_col]).dt.strftime('%d/%m/%Y').fillna("")
else:
    data_emissao_fmt = pd.Series([""]*len(df_final), index=df_final.index)

df_out = pd.DataFrame({
    "Código produto": col_or_blank(df_final, mov_code_col),
    "NF": col_or_blank(df_final, mov_nf_col),
    "Classificação do movimento": classificacao_movimento_saida(df_final),
    "Localização": df_final['localizacao'].fillna(""),
    "Descrição do produto": col_or_blank(df_final, mov_desc_col),
    "CPF/CNPJ do fornecedor/cliente": col_or_blank(df_final, mov_cpf_col),
    "Razão social": col_or_blank(df_final, mov_razao_col),
    "Data da movimentação": data_emissao_fmt
})

if not df_out.empty:
    codigo_series = df_out['Código produto'].fillna("").astype(str).str.strip().str.replace(r'\s+', ' ', regex=True).str.upper()
    linhas_antes_out = len(df_out)
    df_out = df_out.loc[~codigo_series.duplicated(keep='first')].copy()
    linhas_removidas_out = linhas_antes_out - len(df_out)
    if linhas_removidas_out > 0:
        print(f"Duplicatas removidas no export final pelo campo 'Código produto': {linhas_removidas_out}")

Path(caminho_saida).parent.mkdir(parents=True, exist_ok=True)
df_out.to_excel(caminho_saida, index=False)
print(f"\nRelatório gerado: {caminho_saida}")
print(f"Linhas exportadas (principal): {len(df_out)}")

caminho_sem_razao = str(Path(caminho_saida).with_name(Path(caminho_saida).stem + "-MOVIMENTACAO-SEM-RAZAO-SOCIAL.xlsx"))
df_mov_sem_razao.to_excel(caminho_sem_razao, index=False)
print(f"Relatório de linhas sem Razão social gerado: {caminho_sem_razao} (linhas: {len(df_mov_sem_razao)})")

# ============================
# RELATÓRIO: EXCLUÍDOS + MOTIVO
# ============================
parts = []

# chaves mantidas no período (para marcar DUPLICADO em fora do período)
if mov_date_col and 'data_mov_norm' in df_mov_all.columns and pd.notna(DATA_LIMITE):
    kept_keys_in_period = set(
        (df_mov_all.loc[df_mov_all['data_mov_norm'] >= DATA_LIMITE, 'codigo_norm'].astype(str) + '||' +
         df_mov_all.loc[df_mov_all['data_mov_norm'] >= DATA_LIMITE, 'desc_limpa'].astype(str)).unique()
    )
else:
    kept_keys_in_period = set()

# 1) Fora do período -> DUPLICADO se chave existe no período; senão FORA_DO_PERIODO
if mov_date_col and 'data_mov_norm' in df_mov_all.columns and pd.notna(DATA_LIMITE):
    m_out = df_mov_all['data_mov_norm'] < DATA_LIMITE
    if m_out.any():
        tmp = df_mov_all[m_out].copy()
        tmp['__key__'] = tmp['codigo_norm'].astype(str) + '||' + tmp['desc_limpa'].astype(str)
        tmp['__motivo__'] = np.where(tmp['__key__'].isin(kept_keys_in_period), 'DUPLICADO', 'FORA_DO_PERIODO')
        parts.append(tmp)

# 2) Movimento interno — não entra no relatório de paralelos
m = df_mov_all['eh_movimento_interno'] == True
if m.any():
    tmp = df_mov_all[m].copy()
    tmp['__motivo__'] = 'MOVIMENTO_INTERNO'
    parts.append(tmp)

# 3) Palavra banida — possíveis paralelos continuam no relatório principal
m = (df_mov_all['tem_palavra_excluir'] == True) & ~df_mov_all['eh_codigo_paralelo']
if m.any():
    tmp = df_mov_all[m].copy()
    tmp['__motivo__'] = tmp['palavra_excluida'].apply(lambda w: f"PALAVRA_BANIDA ({w})" if w else "PALAVRA_BANIDA")
    parts.append(tmp)

# 4) Oficial por código (sempre exclui)
m = df_mov_all['eh_oficial_por_codigo'] == True
if m.any():
    tmp = df_mov_all[m].copy()
    tmp['__motivo__'] = 'OFICIAL_POR_CODIGO'
    parts.append(tmp)

# Consolida
excl = pd.concat(parts, ignore_index=True) if parts else pd.DataFrame(columns=df_mov_all.columns.tolist() + ['__motivo__'])

# ===== REDE DE SEGURANÇA: qualquer linha que não foi p/ principal e ainda não apareceu aqui =====
kept_ids = set(df_final['__rowid__']) if '__rowid__' in df_final.columns else set()
already_excl_ids = set(excl['__rowid__']) if not excl.empty and '__rowid__' in excl.columns else set()
residual = df_mov_all[~df_mov_all['__rowid__'].isin(kept_ids | already_excl_ids)].copy()
if not residual.empty:
    residual['__motivo__'] = 'SEM_MOTIVO_REVISAO'
    excl = pd.concat([excl, residual], ignore_index=True)

# Prioriza motivo (se houver conflito)
prioridade = {'FORA_DO_PERIODO':0, 'PALAVRA_BANIDA':1, 'OFICIAL_POR_CODIGO':2, 'DUPLICADO':3, 'SEM_MOTIVO_REVISAO':4}
def _prio(mot):
    if isinstance(mot, str) and mot.startswith('PALAVRA_BANIDA'):
        return prioridade['PALAVRA_BANIDA']
    return prioridade.get(mot, 9)

if not excl.empty:
    excl['_p_'] = excl['__motivo__'].apply(_prio)
    excl = excl.sort_values(['__rowid__','_p_']).drop_duplicates(subset=['__rowid__'], keep='first').drop(columns=['_p_'])

# Data formatada EXCLUÍDOS
if not excl.empty:
    excl["data_mov_norm"] = pd.to_datetime(excl["data_mov_norm"], errors="coerce", dayfirst=True)
    if 'data_mov_norm' in excl.columns:
        data_fmt_ex = excl['data_mov_norm'].dt.strftime('%d/%m/%Y').fillna("")
    elif mov_date_col and mov_date_col in excl.columns:
        data_fmt_ex = to_datetime_robusto(excl[mov_date_col]).dt.strftime('%d/%m/%Y').fillna("")
    else:
        data_fmt_ex = pd.Series([""]*len(excl), index=excl.index)
else:
    data_fmt_ex = pd.Series([], dtype=str)

# Monta saída EXCLUÍDOS
df_excluidos = pd.DataFrame({
    "Código produto": col_or_blank(excl, mov_code_col),
    "Descrição do produto": col_or_blank(excl, mov_desc_col),
    "NF": col_or_blank(excl, mov_nf_col),
    "Classificação do movimento": classificacao_movimento_saida(excl),
    "CPF/CNPJ do fornecedor/cliente": col_or_blank(excl, mov_cpf_col),
    "Razão social": col_or_blank(excl, mov_razao_col),
    "Data da movimentação": data_fmt_ex,
    "Motivo exclusão": excl['__motivo__'].fillna("")
})

# Localização no EXCLUÍDOS (se houver)
if not excl.empty and 'codigo_norm' in excl.columns and 'codigo_norm' in df_estoque.columns:
    df_excluidos = df_excluidos.join(
        excl[['codigo_norm']].merge(
            df_estoque[['codigo_norm','localizacao']].drop_duplicates('codigo_norm'),
            on='codigo_norm', how='left'
        )['localizacao']
    )
    df_excluidos.rename(columns={'localizacao': 'Localização'}, inplace=True)

# Exporta EXCLUÍDOS
p = Path(caminho_saida)
caminho_excluidos = str(p.with_name(p.stem + "-EXCLUIDOS-MOTIVO" + p.suffix))
df_excluidos.to_excel(caminho_excluidos, index=False)
print(f"Relatório de EXCLUÍDOS gerado: {caminho_excluidos} (linhas: {len(df_excluidos)})")