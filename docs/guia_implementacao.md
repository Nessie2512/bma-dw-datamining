# Guia de implementação e defesa — Bright Minds Academy

Este guia explica o percurso completo, desde o workbook até ao relatório Power
BI, incluindo as decisões técnicas, os comandos, o código e a interpretação dos
resultados. Foi escrito para permitir explicar e repetir a implementação.

## 1. Explicação do projeto em um minuto

> Limpei as 22 abas do workbook com Python, procurei os cabeçalhos pelo nome,
> retirei os identificadores pessoais das exportações e gerei um modelo
> dimensional com uma linha por aluno, turma e mês. `PAID` tornou-se 1 e uma
> célula vazia tornou-se 0, sem concluir que a lacuna prova inadimplência.
> Depois calculei variáveis por aluno e apliquei K-Means com quatro clusters e
> `random_state=42`. Por fim, carreguei as dimensões, a fato e os clusters no
> Power BI e montei cartões, gráficos mensais e por turma, gráfico de clusters
> e segmentadores.

## 2. Fluxo e ficheiros do projeto

```text
Workbook Excel (22 abas)
        │
        ▼
scripts/01_etl_anonimizar.py
        │
        ├── Dim_Aluno.csv
        ├── Dim_Turma.csv
        ├── Dim_Mes.csv
        ├── Fato_Pagamento_Mensal.csv
        └── relatorio_qualidade.json
        │
        ▼
scripts/02_datamining.py
        │
        ├── alunos_clusters.csv
        ├── Dim_Aluno_Minerado.csv
        ├── resumo_clusters.csv
        └── modelo_clusters.json
        │
        ▼
Power BI: relações + medidas DAX + visuais + filtros
```

| Ficheiro | Para que serve |
|---|---|
| [`../scripts/01_etl_anonimizar.py`](../scripts/01_etl_anonimizar.py) | Lê o Excel, normaliza valores e cria o star schema anonimizado. |
| [`../scripts/02_datamining.py`](../scripts/02_datamining.py) | Calcula características por aluno e treina o K-Means. |
| [`../requirements.txt`](../requirements.txt) | Lista `pandas`, `openpyxl` e `scikit-learn`. |
| [`../data/processed/Dim_Aluno.csv`](../data/processed/Dim_Aluno.csv) | Dimensão de alunos sem nomes, telefones nem códigos originais. |
| [`../data/processed/Dim_Aluno_Minerado.csv`](../data/processed/Dim_Aluno_Minerado.csv) | Dimensão de aluno enriquecida com características e cluster; usar no Power BI. |
| [`../data/processed/Dim_Turma.csv`](../data/processed/Dim_Turma.csv) | Dimensão de turma/aba e nível de ensino. |
| [`../data/processed/Dim_Mes.csv`](../data/processed/Dim_Mes.csv) | Dimensão dos nove meses, ordem e trimestre. |
| [`../data/processed/Fato_Pagamento_Mensal.csv`](../data/processed/Fato_Pagamento_Mensal.csv) | Fato com uma linha por aluno, turma e mês. |
| [`../data/processed/relatorio_qualidade.json`](../data/processed/relatorio_qualidade.json) | Contagens, divergências e verificações sem dados pessoais. |
| [`../data/processed/alunos_clusters.csv`](../data/processed/alunos_clusters.csv) | Características anonimizadas e cluster por aluno. |
| [`../data/processed/resumo_clusters.csv`](../data/processed/resumo_clusters.csv) | Tamanho e indicadores médios de cada cluster. |
| [`../data/processed/modelo_clusters.json`](../data/processed/modelo_clusters.json) | Algoritmo, parâmetros e variáveis usadas. |
| [`../powerbi/bma_quitacao_2026_2027.pbix`](../powerbi/bma_quitacao_2026_2027.pbix) | Relatório Power BI guardado após a montagem. |

O Excel original é uma fonte local; não o publicar. `data/*.xlsx` e `data/raw/`
estão excluídos pelo `.gitignore`. A exclusão do ficheiro do índice atual do
Git não apaga cópias que possam existir em commits antigos.

## 3. Regras de negócio e granularidade

### Regra mensal

- O marcador textual `PAID`, ignorando maiúsculas/minúsculas e espaços
  exteriores, é convertido em `flag_paid = 1`.
- Uma célula vazia é convertida em `flag_paid = 0`.
- Qualquer outro texto na célula causa um erro explícito, para não classificar
  silenciosamente valores não reconhecidos.
- `flag_paid = 0` significa apenas **sem marcador PAID registado**. Não prova
  incumprimento, dívida ou falta de pagamento.

A lógica está em [`payment_flag`](../scripts/01_etl_anonimizar.py#L103).

### Granularidade da fato

Uma linha da fato representa:

```text
um registo de aluno na turma × um mês letivo
```

Por isso, as chaves da fato são `aluno_sk`, `turma_sk` e `mes_sk`. `turma_sk`
está na fato para permitir que os filtros de nível/turma cheguem às linhas de
pagamento. A métrica é `flag_paid`.

### Divergência importante da fonte

A especificação inicial esperava 499 alunos e 4.491 linhas de fato. O workbook
disponível produziu **623 registos válidos e 5.607 linhas de fato** (623 × 9).
O ETL considera válido um registo quando há um código de aluno ou algum nome.
Foram encontrados códigos da fonte repetidos entre abas; como estes não são
uma chave global fiável, os registos não foram deduplicados. Cada linha válida
recebe um `aluno_sk` próprio.

Antes de apresentar os 623 como total oficial, confirmar se todas as linhas são
alunos ativos e se o valor 499 da especificação está desatualizado. Há 11
registos com `DOB` preenchido; não se calcula nem se infere idade.

## 4. ETL: leitura e anonimização do Excel

O script completo é [`01_etl_anonimizar.py`](../scripts/01_etl_anonimizar.py).

### 4.1 Meses e regras de trimestre

[`MONTHS` e `MONTH_TERMS`](../scripts/01_etl_anonimizar.py#L20) definem a ordem
letiva e o trimestre:

```python
MONTHS = ["Sept.", "Oct.", "Nov.", "Jan.", "Feb.", "Mar.", "May", "Jun.", "Jul."]

MONTH_TERMS = {
    "Sept.": "First Term",
    "Oct.": "First Term",
    "Nov.": "First Term",
    "Jan.": "Second Term",
    "Feb.": "Second Term",
    "Mar.": "Second Term",
    "May": "Third Term",
    "Jun.": "Third Term",
    "Jul.": "Third Term",
}
```

`enumerate(..., start=1)` transforma a posição na lista em `mes_sk` e
`ordem_letiva`, ambos de 1 a 9. Os primeiros três meses pertencem ao primeiro
trimestre; os seguintes, ao segundo; os últimos três, ao terceiro.

### 4.2 Cabeçalhos variáveis

As abas não começam todas na mesma linha. Por isso, o script não assume que o
cabeçalho está na linha 1 ou numa coluna fixa:

1. [`normalize_header`](../scripts/01_etl_anonimizar.py#L54) converte o texto
   para maiúsculas e remove espaços, pontos e outros sinais. Por exemplo,
   `Sept.` passa a `SEPT`.
2. [`find_header`](../scripts/01_etl_anonimizar.py#L62) percorre as linhas e
   procura simultaneamente os campos obrigatórios: aluno, género,
   nacionalidade e os nove meses.
3. O dicionário encontrado associa cada nome normalizado à posição da coluna.
   Assim, uma coluna pode mudar de posição sem quebrar o ETL.
4. Cabeçalhos repetidos no meio da aba são ignorados; linhas sem código e sem
   nomes são consideradas vazias e descartadas.

Se uma aba não tiver cabeçalho reconhecível, o processo termina com um erro
identificando a aba — não exporta uma tabela incompleta silenciosamente.

### 4.3 Categorias e nível de ensino

- [`normalize_gender`](../scripts/01_etl_anonimizar.py#L74) conserva `M` e `F`;
  outros valores ou vazios passam a `NAO_INFORMADO`.
- [`normalize_nationality`](../scripts/01_etl_anonimizar.py#L79) conserva
  `ANGOLA`, `NIGERIA` e `LEBANESE`; restantes valores passam a
  `NAO_INFORMADO`.
- [`level_for_class`](../scripts/01_etl_anonimizar.py#L85) infere o nível pelo
  prefixo do nome da aba: CRECHE, KG, PRIMARY (`PRI`/`PR`) ou JSS (`JSS`/`JS`).
  Uma aba fora dessas famílias causa erro em vez de receber um nível inventado.
- [`get_cell`](../scripts/01_etl_anonimizar.py#L98) lê uma coluna pelo nome
  encontrado no cabeçalho, não por uma posição fixa.

### 4.4 Chaves substitutas e privacidade

Em [`build_star_schema`](../scripts/01_etl_anonimizar.py#L115), para cada
registo válido:

1. É atribuído um `aluno_sk` sequencial, sem usar o código original.
2. `student_code` recebe um valor sintético, como `ALUNO0001`; não é o código
   que estava no Excel.
3. Nome, data de nascimento, idade e número de telefone não são escritos nas
   dimensões ou na fato.
4. Só se exporta `tem_telefone = 0/1`, que indica se a célula do telefone tinha
   algum valor.
5. Os códigos da fonte são usados apenas em memória para contar repetições
   entre abas; os valores não são gravados no relatório.

As chaves são substitutas, mas os restantes atributos — turma, género,
nacionalidade e pagamentos — ainda podem permitir reidentificação indireta,
especialmente em grupos pequenos. Partilhar apenas com autorização.

### 4.5 Criação da fato e dimensões

Para cada linha de aluno, o script percorre os nove meses e acrescenta nove
linhas à lista de pagamentos ([geração mensal](../scripts/01_etl_anonimizar.py#L185)):

```python
for month_sk, month in enumerate(MONTHS, start=1):
    month_header = normalize_header(month)
    payments.append({
        "aluno_sk": alumno_sk,
        "turma_sk": turma_sk,
        "mes_sk": month_sk,
        "flag_paid": payment_flag(
            get_cell(row, headers, month_header),
            class_name,
            row_index,
            month,
        ),
    })
```

As quatro tabelas CSV são criadas em
[`data/processed/`](../data/processed/):

- `Dim_Aluno`: `aluno_sk`, `student_code` sintético, `genero`,
  `nacionalidade`, `tem_telefone`.
- `Dim_Turma`: `turma_sk`, `nome_aba_limpo`, `turma`, `nivel_ensino`. No
  workbook, o nome da aba é a identificação disponível para turma; por isso
  `turma` e `nome_aba_limpo` têm o mesmo texto limpo.
- `Dim_Mes`: `mes_sk`, `mes_nome`, `ordem_letiva`, `trimestre`.
- `Fato_Pagamento_Mensal`: `aluno_sk`, `turma_sk`, `mes_sk`, `flag_paid`.

A criação das dimensões e exportação estão em
[`01_etl_anonimizar.py`](../scripts/01_etl_anonimizar.py#L206).

### 4.6 Relatório de qualidade e execução

O [`relatorio_qualidade.json`](../data/processed/relatorio_qualidade.json)
guarda o número de abas, alunos, linhas de fato, alunos com DOB, classes e
códigos de origem repetidos, sem expor os valores originais. A execução é
iniciada por [`main`](../scripts/01_etl_anonimizar.py#L261).

```bash
python scripts/01_etl_anonimizar.py
```

Para escolher outro workbook ou destino:

```bash
python scripts/01_etl_anonimizar.py \
  --input "/caminho/para/workbook.xlsx" \
  --output-dir data/processed
```

## 5. Mineração: variáveis e K-Means

O script completo é [`02_datamining.py`](../scripts/02_datamining.py).

### 5.1 Construção das características

[`build_student_features`](../scripts/02_datamining.py#L29) lê as quatro tabelas
do ETL, verifica os meses do primeiro trimestre e rejeita combinações repetidas
de `aluno_sk` + `mes_sk`.

A tabela fato é pivotada para obter uma linha por aluno e uma coluna por mês.
Depois são calculadas:

| Variável | Significado |
|---|---|
| `total_meses_pagos` | Soma dos nove marcadores `flag_paid`; varia de 0 a 9. |
| `pagou_setembro` | `flag_paid` de setembro: 0 ou 1. |
| `pagou_trimestre_1` | Máximo de setembro, outubro e novembro. `1` significa que há pelo menos um marcador `PAID` no trimestre; não significa que pagou os três meses. |
| `tem_telefone` | 0/1; apenas presença de valor, sem exportar o número. |
| `nivel_ensino`, `nacionalidade`, `genero` | Categorias normalizadas usadas na segmentação. |

As chaves `aluno_sk`, `turma_sk` e `student_code` acompanham a linha para
identificação/junção. Não são características usadas pelo K-Means.

### 5.2 Preparação para o modelo

[`NUMERIC_FEATURES`](../scripts/02_datamining.py#L19) e
[`CATEGORICAL_FEATURES`](../scripts/02_datamining.py#L25) separam os tipos de
variável:

- `StandardScaler` normaliza os atributos numéricos para que a contagem 0–9
  não domine os indicadores binários só pela escala.
- `OneHotEncoder` transforma as categorias em colunas binárias. Não se atribui
  um número ordinal arbitrário a nacionalidades ou géneros.
- `ColumnTransformer` aplica cada preparação ao conjunto de colunas adequado.

O modelo está em [`mine_profiles`](../scripts/02_datamining.py#L84):

```python
model = KMeans(n_clusters=n_clusters, random_state=42, n_init=20)
labels = model.fit_predict(encoded)
```

- `n_clusters=4`: número de grupos pretendido, ajustável pelo argumento
  `--clusters`.
- `random_state=42`: torna a inicialização reproduzível entre execuções com
  os mesmos dados e versões compatíveis das bibliotecas.
- `n_init=20`: tenta 20 inicializações e escolhe a solução de menor inércia.

Os números de cluster (0, 1, 2, 3) são rótulos arbitrários. O cluster 0 não é
“melhor” ou “pior” que o cluster 1. Os grupos são exploratórios e não devem ser
usados para decisões administrativas ou como classificação de dívida.

### 5.3 Ficheiros da mineração

- `alunos_clusters.csv`: cluster e características por `aluno_sk`.
- `Dim_Aluno_Minerado.csv`: `Dim_Aluno` enriquecida com cluster, nível e
  variáveis calculadas; esta é a dimensão de aluno a importar para o Power BI.
- `resumo_clusters.csv`: contagem e médias por cluster.
- `modelo_clusters.json`: algoritmo, número de clusters, semente e lista de
  atributos.

Executar depois do ETL:

```bash
python scripts/02_datamining.py
```

Ou ajustar o número de grupos:

```bash
python scripts/02_datamining.py \
  --input-dir data/processed \
  --output-dir data/processed \
  --clusters 4
```

## 6. Power BI: o que foi feito

O relatório foi guardado em
[`powerbi/bma_quitacao_2026_2027.pbix`](../powerbi/bma_quitacao_2026_2027.pbix).

### 6.1 Importar as tabelas certas

Importar **uma vez cada**:

1. `Dim_Aluno_Minerado.csv`
2. `Dim_Turma.csv`
3. `Dim_Mes.csv`
4. `Fato_Pagamento_Mensal.csv`

Não carregar `Dim_Aluno.csv` junto com `Dim_Aluno_Minerado.csv`: o segundo é a
versão enriquecida do primeiro. Não importar o Excel bruto para o relatório.

### 6.2 Relações do modelo

Na Exibição de modelo, verificar as três relações ativas:

| Lado 1 (dimensão) | Lado muitos (fato) | Cardinalidade | Filtro |
|---|---|---|---|
| `Dim_Aluno_Minerado[aluno_sk]` | `Fato_Pagamento_Mensal[aluno_sk]` | 1:* | Único |
| `Dim_Turma[turma_sk]` | `Fato_Pagamento_Mensal[turma_sk]` | 1:* | Único |
| `Dim_Mes[mes_sk]` | `Fato_Pagamento_Mensal[mes_sk]` | 1:* | Único |

As chaves devem ter o mesmo tipo de dados nos dois lados, de preferência
Número inteiro. Não relacionar por nomes, `student_code` ou texto do mês.
Relações 1:* deixam a dimensão filtrar as várias linhas de pagamento.

`Dim_Mes` estava oculta na Exibição de relatório; foi reexibida para se poder
usar `mes_nome` no eixo do gráfico.

### 6.3 Ordenação do mês

Na tabela `Dim_Mes`, selecionar `mes_nome` e definir:

```text
Ordenar por coluna → ordem_letiva
```

Sem esta configuração, o Power BI pode ordenar os meses alfabeticamente em vez
da sequência letiva.

### 6.4 Medidas DAX

As medidas foram criadas em `Fato_Pagamento_Mensal` por
**Nova medida / New measure**:

```DAX
Registos Mensais =
COUNTROWS('Fato_Pagamento_Mensal')
```

Conta as linhas aluno–mês no contexto atual. Sem filtros, o resultado é 5.607.

```DAX
Marcadores PAID =
SUM('Fato_Pagamento_Mensal'[flag_paid])
```

Soma os marcadores de pagamento. Sem filtros, o resultado é 580.

```DAX
Lacunas =
[Registos Mensais] - [Marcadores PAID]
```

Conta as células sem marcador no contexto atual. Sem filtros, o resultado é
5.027. Usar “lacunas” ou “sem marcador”, não “alunos inadimplentes”.

```DAX
Taxa de Marcadores PAID =
DIVIDE([Marcadores PAID], [Registos Mensais], 0)
```

Divide marcadores por registos; o terceiro argumento devolve 0 se o denominador
for 0. Formatar como Percentagem. Sem filtros, aproximadamente 10,34%.

```DAX
Alunos =
DISTINCTCOUNT('Fato_Pagamento_Mensal'[aluno_sk])
```

Conta alunos únicos depois dos filtros ativos. Sem filtros, 623.

```DAX
Média de Meses Pagos =
AVERAGEX(
    VALUES('Fato_Pagamento_Mensal'[aluno_sk]),
    CALCULATE(SUM('Fato_Pagamento_Mensal'[flag_paid]))
)
```

Para cada aluno no contexto atual, soma os marcadores nas linhas da fato e
calcula a média. Por isso, um filtro de turma chega à medida pela relação com a
fato.

Em instalações com separador regional diferente, o DAX pode requerer `;` em
vez de `,` entre argumentos. Se `DIVIDE` ou outra função indicar erro de
sintaxe, substituir os separadores de argumentos conforme a mensagem do Power
BI.

### 6.5 Visuais e segmentadores

O relatório contém:

- **Cartões:** `Alunos`, `Marcadores PAID`, `Lacunas` e
  `Taxa de Marcadores PAID`.
- **Colunas por mês:** `Dim_Mes[mes_nome]` no eixo X e as medidas `Marcadores
  PAID` e `Lacunas` nos valores.
- **Colunas por turma:** `Dim_Turma[nome_aba_limpo]` no eixo X e
  `Média de Meses Pagos` nos valores.
- **Colunas por cluster:** `Dim_Aluno_Minerado[cluster]` no eixo X e `Alunos`
  nos valores.
- **Segmentadores:** nível (`nivel_ensino`), turma (`turma`), nacionalidade,
  género e cluster.

Os segmentadores usam campos das dimensões e filtram as medidas através das
relações. Um teste prático é selecionar um nível e confirmar que os cartões e
gráficos mudam; depois limpar o filtro para voltar aos totais gerais.

## 7. Resultados de validação

| Verificação | Resultado atual |
|---|---:|
| Abas processadas | 22 |
| Registos válidos de aluno | 623 |
| Meses por registo | 9 |
| Linhas da fato | 5.607 |
| Marcadores `PAID` | 580 |
| Lacunas | 5.027 |
| Registos com DOB | 11 |
| Códigos da fonte repetidos entre abas | 25 |
| Clusters K-Means | 4 |

Marcadores por mês:

| Mês | `PAID` |
|---|---:|
| Sept. | 405 |
| Oct. | 61 |
| Nov. | 52 |
| Jan. | 17 |
| Feb. | 17 |
| Mar. | 16 |
| May | 4 |
| Jun. | 4 |
| Jul. | 4 |
| **Total** | **580** |

Validações executadas no projeto: dois testes automatizados para regra de
marcação e exportação sem identificadores diretos; verificação de cardinalidade
e unicidade da granularidade; verificações dos totais e categorias permitidas;
comparação dos CSVs com os valores de origem para confirmar que nomes,
telefones e códigos originais não foram exportados; duas execuções idênticas
do K-Means produziram exports iguais.

Para repetir os testes:

```bash
python -m unittest discover -s tests -v
python -m compileall -q scripts tests
```

## 8. Perguntas prováveis do professor

### Por que usar um star schema?

Separar medidas de pagamento na tabela fato e descrições reutilizáveis nas
dimensões facilita filtros, agregações e manutenção no Power BI.

### Qual é a granularidade da fato?

Uma linha por aluno da turma por mês. Com 623 registos e nove meses, a
expectativa é 5.607 linhas.

### Por que a fato também tem `turma_sk`?

Para ligar cada pagamento diretamente à dimensão de turma. Assim, filtros por
turma ou nível filtram corretamente os pagamentos sem depender de relações
ambíguas.

### Por que uma lacuna vale zero?

Para representar a ausência do marcador `PAID` naquela célula. Zero é uma
codificação binária da observação, não uma conclusão de inadimplência.

### Por que não usamos o código original como chave?

Além de identificar o aluno, códigos repetem-se entre abas e não formam uma
chave global segura. `aluno_sk` é uma chave substituta, criada por registo.

### Por que a fonte diz 623 e a especificação 499?

O ETL encontrou 623 linhas com código ou nome preenchido. A diferença precisa
ser reconciliada com a escola; não foi feita deduplicação por uma chave de
origem que se repete.

### Por que normalizar os atributos numéricos?

K-Means usa distância. `StandardScaler` evita que uma variável com maior
amplitude, como meses pagos (0–9), domine automaticamente variáveis binárias.

### Por que codificar género/nacionalidade com One-Hot?

São categorias sem ordem numérica natural. One-Hot evita sugerir, por exemplo,
que uma nacionalidade tem “distância” numérica para outra.

### O que significa `random_state=42`?

Fixa a semente da inicialização aleatória do modelo para tornar os resultados
reproduzíveis com os mesmos dados e ambiente.

### O cluster 0 é o melhor?

Não. Os números são identificadores arbitrários. Os clusters descrevem grupos
exploratórios; não são rótulos de risco, dívida ou qualidade do aluno.

### Por que não usamos idade ou propina?

Não há valores de propina na fonte, `AGE` não está preenchida e só 11 datas de
nascimento aparecem preenchidas. Não se deve inventar esses valores nem
inferir a idade.

### O que acontece se surgir um novo marcador mensal?

O ETL para e identifica a aba, linha e mês. A regra deve ser discutida e
atualizada antes de mapear qualquer novo texto para 0 ou 1.

## 9. Como atualizar quando receber um novo workbook

1. Guardar o workbook original numa localização local e protegida, mantendo-o
   fora do Git.
2. Executar primeiro `01_etl_anonimizar.py`.
3. Conferir `relatorio_qualidade.json`, sobretudo total de alunos, duplicados
   entre abas e contagem por turma.
4. Se os cabeçalhos ou os marcadores mudaram, ajustar/testar o ETL antes de
   continuar.
5. Executar `02_datamining.py` para regenerar os clusters.
6. No Power BI, usar **Atualizar / Refresh**. Se a pasta dos CSVs mudou,
   atualizar o caminho de origem em **Transformar dados / Data source settings**.
7. Validar novamente os totais gerais e limpar qualquer segmentador antes de
   comparar com os valores acima.
