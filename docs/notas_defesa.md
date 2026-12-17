# Notas para apresentação e defesa

## Objetivo

Mostrar como uma folha operacional de pagamentos pode ser preparada para
análise por aluno, mês, turma e perfil demográfico sem divulgar nomes,
telefones ou identificadores originais.

## Preparação e modelo dimensional

1. Executar `scripts/01_etl_anonimizar.py` para procurar cabeçalhos nas 22 abas,
   descartar linhas vazias e cabeçalhos repetidos e criar as dimensões e a fato.
2. `Dim_Aluno` contém apenas `aluno_sk`, um `student_code` gerado, género,
   nacionalidade e indicador de presença de telefone.
3. `Dim_Turma` contém a aba limpa, a turma e o nível; `Dim_Mes` ordena os nove
   meses e identifica os três períodos letivos.
4. `Fato_Pagamento_Mensal` tem granularidade de aluno × turma × mês e a métrica
   `flag_paid`. A turma é uma chave estrangeira na fato para que os filtros de
   nível e turma cheguem corretamente aos pagamentos.
5. `PAID` resulta em 1. Uma célula vazia resulta em 0 e significa apenas que não
   há um marcador de pagamento registado naquela célula.

## Mineração

Executar `scripts/02_datamining.py`. O K-Means usa `random_state=42`, quatro
grupos por omissão e:

- variáveis numéricas normalizadas: total de meses pagos, pagamento em
  setembro, pelo menos um pagamento no primeiro trimestre e telefone registado;
- variáveis categóricas codificadas: nível de ensino, nacionalidade e género.

`alunos_clusters.csv` guarda os grupos por chave anónima,
`Dim_Aluno_Minerado.csv` acrescenta o cluster e as variáveis derivadas à
dimensão de aluno e `resumo_clusters.csv` agrega o tamanho e médias de cada
grupo. Os grupos são exploratórios, não classificações de risco ou de
incumprimento.

## Divergência da contagem

A especificação prevê 499 alunos (4.491 linhas de fato), mas a fonte atualmente
disponível contém 623 registos válidos (5.607 linhas de fato após expansão por
nove meses). Existem códigos de origem repetidos entre abas; estes não são
tratados como identificadores globais nem usados para deduplicação. Antes da
apresentação, confirmar com a equipa responsável se as 623 linhas são todas
alunos ativos e se a expectativa de 499 está desatualizada. O ficheiro
`relatorio_qualidade.json` regista esta divergência sem expor identificadores.

## Importação no Power BI

O relatório foi montado e guardado em
[`../powerbi/bma_quitacao_2026_2027.pbix`](../powerbi/bma_quitacao_2026_2027.pbix).
Importar `Dim_Aluno_Minerado.csv`, `Dim_Turma.csv`, `Dim_Mes.csv` e
`Fato_Pagamento_Mensal.csv`. Criar relações 1:* a partir das dimensões:

- `Dim_Aluno_Minerado[aluno_sk]` → `Fato_Pagamento_Mensal[aluno_sk]`
- `Dim_Turma[turma_sk]` → `Fato_Pagamento_Mensal[turma_sk]`
- `Dim_Mes[mes_sk]` → `Fato_Pagamento_Mensal[mes_sk]`

Ordenar `Dim_Mes[mes_nome]` por `Dim_Mes[ordem_letiva]`. Sugestão de página:

- Cartões: alunos, total de marcadores `PAID` e taxa de marcadores `PAID`.
- Gráfico mensal: contagem de `PAID` e lacunas por mês.
- Barras: média de meses pagos por turma ou nível.
- Perfil de clusters: alunos por cluster e média de meses pagos.
- Segmentadores: nível, turma, nacionalidade, género e cluster.

Medidas DAX sugeridas:

```DAX
Registos Mensais = COUNTROWS(Fato_Pagamento_Mensal)

Marcadores PAID = SUM(Fato_Pagamento_Mensal[flag_paid])

Lacunas = [Registos Mensais] - [Marcadores PAID]

Taxa de Marcadores PAID =
DIVIDE([Marcadores PAID], [Registos Mensais])

Alunos = DISTINCTCOUNT(Fato_Pagamento_Mensal[aluno_sk])

Média de Meses Pagos =
AVERAGEX(
    VALUES(Fato_Pagamento_Mensal[aluno_sk]),
    CALCULATE(SUM(Fato_Pagamento_Mensal[flag_paid]))
)
```

Não chamar “inadimplentes” aos alunos com lacunas; apresentar a métrica como
ausência de marcador no workbook.

O procedimento detalhado para recriar ou explicar o relatório, incluindo os
comandos, o código, as medidas DAX, os visuais e perguntas prováveis da defesa,
está em [`guia_implementacao.md`](guia_implementacao.md).

## Limitações e privacidade

- O workbook não contém valores monetários e apenas uma pequena fração das
  datas de nascimento está preenchida; não inferir idade nem valor de propina.
- `tem_telefone` indica apenas se havia algum valor na célula. O número não é
  exportado.
- Nacionalidade, género, turma e padrões mensais continuam a ser dados sobre
  alunos e grupos pequenos podem permitir reidentificação indireta; partilhar
  apenas os ficheiros processados estritamente necessários e com autorização.
- Não apresentar clusters como decisão administrativa nem como prova de
  pagamento em falta. Validar qualquer interpretação com a escola.
