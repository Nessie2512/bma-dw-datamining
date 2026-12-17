# Especificação do Projeto — Bright Minds Academy (DW & Data Mining)

## 1. Tema
**Análise e Mineração de Padrões de Quitação Mensal (`PAID` vs. Lacunas) por Turma, Nacionalidade e Género na Bright Minds Academy (Ano Letivo 2026/2027)**

## 2. Objetivo e Contexto
Transformar os dados operacionais da planilha `BMA 2026.2027ORIGINAL.xlsx` (22 abas; a expectativa inicial é de 499 registos válidos, a validar contra o workbook) num modelo dimensional analítico (**Star Schema**) e aplicar técnicas de **Data Mining** para identificar padrões de quitação (`PAID` vs. células vazias/lacunas) e completude cadastral, com execução e demonstração ao vivo em sala de aula. O workbook atualmente disponível produz 623 registos pela regra de validação adotada; a divergência é documentada nos ficheiros de qualidade.

## 3. Conceitos e Regras de Negócio
- **Quitação (`PAID`):** Presença do marcador `PAID` na coluna do mês (`Sept.`, `Oct.`, `Nov.`, `Jan.`, `Feb.`, `Mar.`, `May`, `Jun.`, `Jul.`), mapeada para `flag_paid = 1`.
- **Lacuna:** Célula vazia (`NaN`) no mês correspondente, mapeada para `flag_paid = 0`. **Não** deve ser interpretada automaticamente como inadimplência definitiva (pode representar ausência de pagamento, pendência ou falta de lançamento no extrato).
- **Ausência de valores monetários e idade:** A planilha não possui valor de propina nem coluna `AGE` preenchida. `DOB` tem apenas 11 registos preenchidos no workbook atualmente disponível (11/623; a estimativa original indicava 11/499). O foco é **frequência/padrão de quitação** e **perfil cadastral/demográfico**.
- **Privacidade:** Dados pessoais sensíveis (nomes completos e números de telefone) devem ser removidos ou anonimizados (via chave substituta `aluno_sk`) antes da partilha e da apresentação em aula.

## 4. Arquitetura de Dados (Star Schema)
- **Tabela Fato (`Fato_Pagamento_Mensal`):**
  - Granularidade: `aluno_sk` × `turma_sk` × `mes_sk` (cada registo da turma × 9 meses; os 499 alunos/4.491 registos são a expectativa, não um valor imposto ao ETL).
  - Métricas base: `flag_paid` (0/1).
- **Dimensões:**
  - `Dim_Aluno`: `aluno_sk`, `student_code`, `genero` (`M`, `F`, `NAO_INFORMADO`), `nacionalidade` (`ANGOLA`, `NIGERIA`, `LEBANESE`, `NAO_INFORMADO`), `tem_telefone` (0/1).
  - `Dim_Turma`: `turma_sk`, `nome_aba_limpo`, `turma`, `nivel_ensino` (`CRECHE`, `KG`, `PRIMARY`, `JSS`).
  - `Dim_Mes`: `mes_sk`, `mes_nome`, `ordem_letiva` (1 a 9), `trimestre` (`First Term`, `Second Term`, `Third Term`).

## 5. Abordagem de Data Mining (Execução em Sala de Aula)
- **Variáveis derivadas por aluno:** `total_meses_pagos` (0–9), `pagou_setembro` (0/1), `pagou_trimestre_1` (0/1), `tem_telefone` (0/1), `nivel_ensino`, `nacionalidade`, `genero`.
- **Técnica principal:** Clustering (**K-Means**, com `random_state=42`) e/ou **Árvore de Decisão** para segmentar perfis de quitação e lacunas.
- **Visualização no Power BI:** Painel interativo com filtros por nível de ensino, turma, nacionalidade e género, exibindo KPIs de quitação, evolução mensal (`PAID` vs. lacunas) e os grupos/clusters resultantes da mineração.

## 6. Ferramentas do Ambiente
- **Power BI Desktop:** ETL/modelagem (Power Query), medidas (DAX) e dashboard interativo para apresentação.
- **Python (`pandas`, `openpyxl`, `scikit-learn`) + VS Code / Jupyter:** Limpeza automatizada, geração de dataset anonimizado e execução rápida dos modelos de Data Mining.
- **Git & GitHub:** Versionamento, colaboração da equipa e documentação (`spec.md`, scripts, `.gitignore`).

## 7. Estrutura Sugerida de Pastas no GitHub
```text
bma-dw-datamining/
├── .gitignore
├── README.md
├── spec.md
├── data/
│   ├── raw/                  # Ignorado no Git (dados originais sensíveis)
│   └── processed/            # Dataset anonimizado / pronto para BI e ML
├── scripts/
│   ├── 01_etl_anonimizar.py
│   └── 02_datamining.py
├── powerbi/
│   └── bma_quitacao_2026_2027.pbix
└── docs/
    └── notas_defesa.md
```

## Implementação e validação da fonte

- O pipeline está em `scripts/01_etl_anonimizar.py` e
  `scripts/02_datamining.py`; os requisitos estão em `requirements.txt`.
- O ETL identifica cabeçalhos pelo conteúdo, ignora linhas vazias/cabeçalhos
  repetidos, substitui os identificadores originais por chaves geradas e grava
  as quatro tabelas CSV do star schema.
- O workbook atualmente disponível tem 22 abas e 623 linhas válidas segundo a
  regra “código do aluno ou nome preenchido”. A especificação previa 499.
  Códigos de origem repetem-se entre abas e não são uma chave global fiável;
  cada linha válida é mantida e recebe o seu próprio `aluno_sk`. A diferença
  deve ser reconciliada com a fonte antes de apresentar os totais como
  definitivos.
- A execução de K-Means usa `random_state=42` e gera grupos exploratórios;
  lacunas mensais não devem ser apresentadas como inadimplência confirmada.