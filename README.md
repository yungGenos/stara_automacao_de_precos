# Stara - Automação de Preços e Planilhas

Conjunto de scripts em Python para apoiar a conferência de preços e a análise de
movimentações e itens em planilhas. Os scripts leem arquivos Excel ou CSV,
aplicam regras de validação e geram relatórios para conferência.

> **Atenção:** este projeto foi desenvolvido para um ambiente e processos
> específicos. Os caminhos dos arquivos e algumas regras estão configurados
> diretamente nos scripts. Será necessário revisá-los e adaptá-los antes de
> executar em outro computador ou com outros dados.

## O que o projeto faz

- Compara movimentações e registros com listas de preços e outras referências.
- Gera relatórios de auditoria, itens excluídos, divergências e resumos, conforme
  o script utilizado.
- Confere resultados de auditoria por meio de uma verificação independente
  baseada nas tabelas de referência.
- Identifica possíveis itens paralelos e organiza os resultados para análise.
- Oferece variantes de scripts para diferentes períodos e formatos de sistemas
  de gestão.

Os relatórios são normalmente salvos em arquivos Excel (`.xlsx`). A classificação
produzida pelos scripts serve como apoio à análise e deve ser revisada por uma
pessoa responsável pelo processo.

## Principais scripts

| Arquivo | Finalidade |
| --- | --- |
| `MELHORIAS-2026-PREÇOS-SOLUTION.py` | Processa dados de movimentação e referências para gerar relatórios de auditoria de preços. |
| `MELHORIAS-09-09-2025DEBUG-PREÇO-SOLUTION.py` | Variante de processamento de preços para dados e regras de 2025. |
| `COMFERECIA DE PREÇOS_2026.py` | Confere os relatórios gerados e apresenta divergências encontradas. |
| `COMFERECIA DE  PREÇOS_2025.py` | Versão da conferência para os dados e regras de 2025. |
| `POSSIVEIS-PARALELOS-19-08-INICIO_velitin-solution.py` | Analisa movimentações para identificar possíveis paralelos e gerar relatórios relacionados. |
| `CONFERIR_POSSIVEIS_PARALELOS_PROCV.py` | Faz uma conferência independente dos resultados de possíveis paralelos. |
| `Geração_CGI/GCI_POSSIVEIS_PARALELOS.py` | Adapta e formata os resultados de possíveis paralelos para o formato CGI. |

Os arquivos de outras pastas podem conter variantes específicas para sistemas ou
processos diferentes. Consulte a configuração no início de cada script antes de
usá-lo.

## Requisitos

- Windows
- Python 3
- Bibliotecas Python: `pandas`, `numpy`, `openpyxl` e `Unidecode`

Nem todos os scripts usam todas essas bibliotecas.

## Instalação

Abra o PowerShell na pasta do projeto e crie um ambiente virtual:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install pandas numpy openpyxl Unidecode
```

Se a política do PowerShell impedir a ativação do ambiente, consulte as
orientações da sua equipe ou execute o Python do ambiente virtual diretamente.

## Configuração e execução

1. Faça uma cópia dos arquivos de entrada antes de processá-los.
2. Abra o script desejado e revise a seção de configuração no início do arquivo.
3. Atualize os caminhos para as movimentações, listas de preços, arquivos de
   referência e pastas de saída disponíveis no seu computador.
4. Verifique se os arquivos de entrada têm as colunas e o formato esperados pelo
   script.
5. Execute o script pelo PowerShell. Por exemplo:

   ```powershell
   python ".\MELHORIAS-2026-PREÇOS-SOLUTION.py"
   ```

Os nomes e os locais dos relatórios gerados dependem do script e da configuração
utilizada. Confira as mensagens no terminal e abra os arquivos de saída para
validar os resultados.

## Dados e privacidade

Os arquivos de movimentação, estoque, preços e relatórios podem conter dados
comerciais ou pessoais. Antes de publicar este repositório, confirme que você tem
autorização para compartilhar cada arquivo e remova dados confidenciais. Não
inclua no GitHub arquivos reais de clientes, planilhas internas, relatórios,
credenciais ou caminhos que revelem informações que não devam ser públicas.

## Observações

- As regras de negócio podem variar conforme o período, o sistema de origem e as
  tabelas de referência. Não presuma que uma regra configurada em um script se
  aplica a todos os outros.
- Os scripts podem depender de arquivos externos que não estão incluídos no
  repositório.
- Revise as entradas e os relatórios gerados antes de utilizá-los em decisões ou
  processos operacionais.
