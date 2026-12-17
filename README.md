Especificação do Projeto — Bright Minds Academy (DW & Data Mining)
1. Tema
Análise e Mineração de Padrões de Quitação Mensal (PAID vs. Lacunas) por Turma, Nacionalidade e Género na Bright Minds Academy (Ano Letivo 2026/2027)

2. Objetivo e Contexto
Transformar os dados operacionais da planilha BMA 2026.2027ORIGINAL.xlsx
(22 abas, 499 registos válidos de alunos após limpeza de cabeçalhos repetidos e linhas vazias) num modelo dimensional analítico (Star Schema) e aplicar técnicas de Data Mining para identificar padrões de quitação (PAID vs. células vazias/lacunas) e completude cadastral, com execução e demonstração ao vivo em sala de aula.
# Bright Minds Academy — DW e Mineração de Dados

Projeto de análise de registos mensais de pagamento do ano letivo 2026/2027.
O pipeline limpa as 22 abas do workbook, remove os campos pessoais diretos,
cria um star schema e aplica K-Means aos perfis anonimizados.

## Privacidade

- O workbook original é uma fonte local e não deve ser partilhado nem enviado
  para o Git. O `.gitignore` exclui `data/*.xlsx` e `data/raw/`.
- As tabelas processadas não incluem nomes, telefones nem códigos originais de
  aluno. `aluno_sk` e `student_code` são identificadores gerados.
- As tabelas anonimizadas continuam a conter pagamentos, turma e dados
  demográficos; grupos pequenos podem permitir reidentificação indireta.
  Partilhe-as apenas com autorização e no âmbito previsto.
- Uma célula mensal vazia é uma lacuna de registo, não prova de inadimplência.
- O workbook foi removido do índice atual do Git, mas pode continuar acessível
  em commits antigos. Se o repositório já foi partilhado, avalie a remoção do
  histórico e a resposta apropriada antes de o publicar novamente.

## Requisitos

Python 3.10+ e os pacotes listados em `requirements.txt`:

```bash
python -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
```

## Executar o pipeline

Coloque o workbook local em `data/BMA 2026.2027ORIGINAL.xlsx` (ou indique outro
caminho com `--input`). Execute:

```bash
python scripts/01_etl_anonimizar.py
python scripts/02_datamining.py
```

Para usar caminhos diferentes:

```bash
python scripts/01_etl_anonimizar.py --input "/caminho/ficheiro.xlsx" --output-dir data/processed
python scripts/02_datamining.py --input-dir data/processed --output-dir data/processed --clusters 4
```

O ETL falha explicitamente se faltar uma aba/cabeçalho ou surgir um marcador de
pagamento diferente de `PAID` ou vazio. Não publica valores do workbook em
mensagens de erro.

Para executar os testes automatizados:

```bash
python -m unittest discover -s tests
```

## Ficheiros gerados

Em `data/processed/`:

| Ficheiro | Conteúdo |
|---|---|
| `Dim_Aluno.csv` | Aluno anonimizado, género, nacionalidade e presença de telefone |
| `Dim_Turma.csv` | Turma, nome limpo da aba e nível de ensino |
| `Dim_Mes.csv` | Nove meses, ordem letiva e trimestre |
| `Fato_Pagamento_Mensal.csv` | Uma linha por aluno, turma e mês; `flag_paid` 0/1 |
| `relatorio_qualidade.json` | Contagens e validações sem dados pessoais |
| `alunos_clusters.csv` | Atributos anonimizados e cluster por `aluno_sk` |
| `Dim_Aluno_Minerado.csv` | Dimensão de aluno com cluster para o Power BI |
| `resumo_clusters.csv` | Quantidade e médias por cluster |
| `modelo_clusters.json` | Configuração e variáveis usadas pelo modelo |

O relatório de qualidade compara os totais reais com os valores da
especificação. O workbook atualmente incluído contém 623 registos válidos,
enquanto a especificação prevê 499; os códigos de origem repetem-se entre
abas, por isso não são usados para eliminar registos. Consulte o relatório após
cada execução.

## Power BI

Importe `Dim_Aluno_Minerado.csv`, `Dim_Turma.csv`, `Dim_Mes.csv` e
`Fato_Pagamento_Mensal.csv`. Crie relações 1:* da dimensão para a fato usando
`aluno_sk`, `turma_sk` e `mes_sk`. Ordene `Dim_Mes[mes_nome]` por
`Dim_Mes[ordem_letiva]`. Use filtros por nível, turma, nacionalidade, género e
cluster. As medidas e a proposta de páginas estão em
[`docs/notas_defesa.md`](docs/notas_defesa.md).

O relatório foi montado no Power BI Desktop e guardado em
[`powerbi/bma_quitacao_2026_2027.pbix`](powerbi/bma_quitacao_2026_2027.pbix).
O guia detalhado de implementação, código, DAX, visuais e perguntas de defesa
está em [`docs/guia_implementacao.md`](docs/guia_implementacao.md).

## Estrutura

```text
data/
  BMA 2026.2027ORIGINAL.xlsx  # fonte local, ignorada no Git
  processed/                 # tabelas anonimizadas geradas pelo pipeline
scripts/
  01_etl_anonimizar.py
  02_datamining.py
powerbi/
  ProjectDM.pbix              # projeto Power BI existente
  bma_quitacao_2026_2027.pbix # dashboard concluído
docs/
  guia_implementacao.md
  notas_defesa.md
spec.md
```
