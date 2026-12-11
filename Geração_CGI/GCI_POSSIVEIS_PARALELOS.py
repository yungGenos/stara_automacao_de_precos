from datetime import datetime
from pathlib import Path
import runpy

import pandas as pd


# ============================
# CONFIGURAÇÃO
# ============================
PASTA_REFERENCIAS = Path(r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara")
PASTA_DADOS = PASTA_REFERENCIAS / "GCI_AUDITORIA - PIONEIRA COMERCIO CAMAQUA- 2026"
PASTA_RESULTADOS = PASTA_REFERENCIAS / "Geração_CGI" / "SAINDA_PARALELOS"

caminho_mov = globals().get("caminho_mov", r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\AUDITORIA-PIONEIRA COMERCIO CAMAQUA-2026\movimentaçãoCamaquã.csv")
caminho_lista = globals().get("caminho_lista", r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\F-348_LISTA DE MATERIAIS UNIVERSAIS_REV 13 (29.06.2026).xlsx")
caminho_lista_pecas = globals().get("caminho_lista_pecas", r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Listas de Preços 2026\Listas de Preços 2026\Julho - Completa F-321 - V2\Listas configuradas Julho\STARA+DSH\F-321-Lista de Preços de Peças STARA+DSH - RS - JULHO 2026 - V2.xlsx")
caminho_estoque = globals().get("caminho_estoque", r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\AUDITORIA-PIONEIRA COMERCIO CAMAQUA-2026\estoquepioneiracamaqua.csv")
caminho_saida = globals().get("caminho_saida", r"C:\Users\kaiqu\OneDrive\Área de Trabalho\Scripts Stara\Geração_CGI\SAINDA_PARALELOS")

caminho_mov = Path(caminho_mov)
caminho_lista = Path(caminho_lista)
caminho_lista_pecas = Path(caminho_lista_pecas)
caminho_estoque = Path(caminho_estoque)
caminho_saida = Path(caminho_saida)


DATA_LIMITE = "2025-01-01"
SCRIPT_REGRAS = PASTA_REFERENCIAS / "POSSIVEIS-PARALELOS-19-08-INICIO_velitin-solution.py"


def _coluna(df: pd.DataFrame, *nomes: str) -> pd.Series:
	"""Retorna uma coluna existente ou uma série vazia com o mesmo índice."""
	for nome in nomes:
		if nome in df.columns:
			return df[nome]
	return pd.Series([""] * len(df), index=df.index)


def _formatar_saida(df: pd.DataFrame, incluir_motivo: bool = False) -> pd.DataFrame:
	"""Converte a saída de paralelos para o contrato de colunas do CGI."""
	if df is None or df.empty:
		return pd.DataFrame(columns=[
			"Numero_NF", "Código_Produto", "Descricao_Produto",
			"Natureza_Operação", "Razão_Social", "Data_Emissao", "CPF_CNPJ",
			"Classificação de Movimento", "Locacao"
		])

	saida = pd.DataFrame({
		"Numero_NF": _coluna(df, "NF", "Numero_NF", "numerododocumento"),
		"Código_Produto": _coluna(df, "Código produto", "Código_Produto", "codstara"),
		"Descricao_Produto": _coluna(
			df, "Descrição do produto", "Descricao_Produto", "descricaodoproduto"
		),
		"Natureza_Operação": _coluna(
			df, "Natureza_Operação", "descricaodomovimento"
		),
		"Razão_Social": _coluna(df, "Razão social", "Razão_Social", "razaosocialmovimento"),
		"Data_Emissao": _coluna(
			df, "Data da movimentação", "Data_Emissao", "datamovimentacao", "dataemissao"
		),
		"CPF_CNPJ": _coluna(
			df, "CPF/CNPJ do fornecedor/cliente", "CPF_CNPJ", "cpfcnpj"
		),
		"Classificação de Movimento": _coluna(
			df, "Classificação do movimento", "Classificação de Movimento",
			"classificacaodemovimento"
		),
		"Locacao": _coluna(df, "Localização", "Locacao", "locacao"),
	})

	if incluir_motivo:
		saida["Motivo_Exclusao"] = _coluna(df, "Motivo exclusão", "Motivo_Exclusao", "__motivo__")
	return saida


def _salvar(df: pd.DataFrame, caminho: Path, incluir_motivo: bool = False) -> None:
	caminho.parent.mkdir(parents=True, exist_ok=True)
	_formatar_saida(df, incluir_motivo).to_excel(caminho, index=False)
	print(f"[OK] Relatório formatado: {caminho}")


def main() -> None:
	# Os nomes e a pasta de saída acompanham o arquivo informado pelo usuário.
	pasta_resultados = caminho_saida
	identificador = caminho_mov.stem
	caminho_aud = pasta_resultados / f"AUDITORIA-POSSIVEIS-PARALELOS-{identificador}-CGI.xlsx"
	caminho_exc = pasta_resultados / f"EXCLUIDOS-POSSIVEIS-PARALELOS-{identificador}-CGI.xlsx"
	caminho_sem_razao = pasta_resultados / f"MOVIMENTACAO-SEM-RAZAO-SOCIAL-{identificador}-CGI.xlsx"
	caminho_regras = pasta_resultados / f"POSSIVEIS-PARALELOS-{identificador}-CGI.xlsx"

	if not SCRIPT_REGRAS.exists():
		raise FileNotFoundError(f"Script de regras não encontrado: {SCRIPT_REGRAS}")

	for caminho in (caminho_mov, caminho_estoque, caminho_lista, caminho_lista_pecas):
		if not caminho.exists():
			raise FileNotFoundError(f"Arquivo de entrada não encontrado: {caminho}")

	# runpy devolve os DataFrames produzidos pelo script sem duplicar as regras.
	contexto = runpy.run_path(
		str(SCRIPT_REGRAS),
		init_globals={
			"caminho_mov": str(caminho_mov),
			"caminho_estoque": str(caminho_estoque),
			"caminho_lista": str(caminho_lista),
			"caminho_lista_pecas": str(caminho_lista_pecas),
			"caminho_saida": str(caminho_regras),
			"DATA_LIMITE": DATA_LIMITE,
		},
	)

	pasta_resultados.mkdir(parents=True, exist_ok=True)
	_salvar(
		contexto.get("df_out", pd.DataFrame()),
		caminho_aud,
	)
	_salvar(
		contexto.get("df_excluidos", pd.DataFrame()),
		caminho_exc,
		incluir_motivo=True,
	)

	sem_razao = contexto.get("df_mov_sem_razao", pd.DataFrame())
	_salvar(
		sem_razao,
		caminho_sem_razao,
	)

	resumo = pd.DataFrame([
		{"Chave": "Script_Regras", "Valor": str(SCRIPT_REGRAS.resolve())},
		{"Chave": "Pasta_Dados", "Valor": str(PASTA_DADOS.resolve())},
		{"Chave": "Arquivo_Movimentacao", "Valor": str(caminho_mov.resolve())},
		{"Chave": "Arquivo_Estoque", "Valor": str(caminho_estoque.resolve())},
		{"Chave": "Lista_Universal", "Valor": str(caminho_lista.resolve())},
		{"Chave": "Lista_Pecas", "Valor": str(caminho_lista_pecas.resolve())},
		{"Chave": "Data_Limite", "Valor": DATA_LIMITE},
		{"Chave": "Arquivo_Auditoria", "Valor": str(caminho_aud.resolve())},
		{"Chave": "Arquivo_Excluidos", "Valor": str(caminho_exc.resolve())},
		{"Chave": "Arquivo_Sem_Razao_Social", "Valor": str(caminho_sem_razao.resolve())},
		{"Chave": "Linhas_Auditoria", "Valor": len(contexto.get("df_out", pd.DataFrame()))},
		{"Chave": "Linhas_Excluidos", "Valor": len(contexto.get("df_excluidos", pd.DataFrame()))},
		{"Chave": "Linhas_Sem_Razao_Social", "Valor": len(sem_razao)},
		{"Chave": "Gerado_em", "Valor": datetime.now().strftime("%Y-%m-%d %H:%M:%S")},
	])
	config_path = pasta_resultados / f"CONFIG_POSSIVEIS_PARALELOS_{identificador}_{datetime.now():%Y-%m-%d_%Hh%Mm}.xlsx"
	with pd.ExcelWriter(config_path, engine="openpyxl") as writer:
		resumo.to_excel(writer, sheet_name="GERAL", index=False)
	print(f"[OK] Log de configuração salvo em: {config_path}")


if __name__ == "__main__":
	main()
