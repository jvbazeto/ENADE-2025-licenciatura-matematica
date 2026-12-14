# Enade 2025 – Licenciatura em Matemática

**Desempenho por questão, por curso e por estudante, a partir dos microdados do Inep.**

Script em Python que lê os microdados do Enade 2025 e gera uma planilha Excel sobre o desempenho dos estudantes de **Matemática (Licenciatura)** (`CO_GRUPO = 702`):

- **taxa de acerto de cada questão** objetiva, por caderno de prova e no total;
- **Conceito Enade de cada curso** (1 a 5, conforme a NT 8/2026);
- **Nível de Desempenho individual** de cada estudante (conforme a NT 44/2025);
- **cruzamentos** entre esses resultados e o acerto em questões específicas;
- um **recorte para cursos escolhidos** por você.

> Este não é um produto oficial do Inep. Os resultados são cálculos próprios feitos a partir dos microdados públicos.

## Sumário

- [Início Rápido](#início-rápido)
- [Arquivos do repositório e de entrada](#arquivos-do-repositório-e-de-entrada)
- [Configuração](#configuração)
- [A planilha gerada](#a-planilha-gerada)
- [Metodologia](#metodologia)
- [Como ler as tabelas](#como-ler-as-tabelas)
- [Solução de problemas](#solução-de-problemas)

## Início Rápido

**1. Baixe este repositório** (botão **Code → Download ZIP**, ou `git clone`).

**2. Instale as dependências.** É preciso ter o Python 3 instalado.

```bash
pip install pandas numpy openpyxl
```

**3. Baixe os microdados do Enade 2025** no [portal de dados abertos do Inep](https://www.gov.br/inep/pt-br/acesso-a-informacao/dados-abertos), na seção **Microdados → Enade**. Copie `microdados2025_arq1.txt` e `microdados2025_arq3.txt` para a pasta do script.

**4. Execute o script** a partir dessa pasta:

```bash
python enade_matematica_2025.py
```

No Windows, use o comando completo acima. Digitar apenas o nome do arquivo pode abrir o script no editor em vez de executá-lo. Se `python` não for reconhecido, tente `py enade_matematica_2025.py`.

O andamento e as tabelas aparecem no console (as Tabelas 1, 6 e 8 só com as primeiras linhas). Ao final, é gravado o arquivo `enade_matematica_2025_tabelas.xlsx` na mesma pasta.

## Arquivos do repositório e de entrada

| Arquivo | Está no repositório? | Conteúdo |
|---|---|---|
| `enade_matematica_2025.py` | Sim | O script |
| `mapeamento_questoes.csv` | Sim | Posição de cada questão em cada um dos cadernos 1 a 4 |
| `microdados2025_arq1.txt` | **Não** (baixe do Inep) | Características dos cursos (`CO_CURSO`, `CO_GRUPO`, `CO_MODALIDADE`, `CO_CATEGAD`) |
| `microdados2025_arq3.txt` | **Não** (baixe do Inep) | Registros dos estudantes: vetores de resposta, presença e notas |

O `mapeamento_questoes.csv` usa `;` como separador, tem as colunas `questao;caderno1;caderno2;caderno3;caderno4` e uma linha por questão, **em ordem de Q1 a Q80**.

## Configuração

Tudo o que você pode ajustar está no bloco **CONFIGURAÇÃO**, no início do script. Depois de editar, execute o script de novo: os títulos das tabelas e a aba Resumo se atualizam sozinhos.

| Variável | Padrão | O que controla | Abas afetadas |
|---|---|---|---|
| `CONJUNTOS_TABELA7` | 3 conjuntos | Conjuntos de questões analisados por faixa de acerto | 7 e 12 |
| `LARGURA_FAIXA_TABELA7` | `25` | Largura das faixas de % de acerto | 7 e 12 |
| `QUESTOES_SELECIONADAS` | Q48, Q54, Q67 | Questões analisadas uma a uma | 9, 10, 11 e 13 |
| `CURSOS_ESCOLHIDOS` | 7 cursos | Cursos do recorte específico | 12 e 13 |
| `QUESTOES_EXCLUIDAS_ADICIONAIS` | lista vazia | Questões a excluir além das desconsideradas pela TRI | Todas as análises por questão |

### Conjuntos de questões (`CONJUNTOS_TABELA7`)

```python
CONJUNTOS_TABELA7 = {
    "todas as questões do Componente Específico (Q31 a Q80)": BLOCO_ESPECIFICO,
    "todas as questões do Componente de Formação Geral (Q1 a Q30)": BLOCO_GERAL,
    "questões definidas pelo usuário": [
        "Q32", "Q48", "Q54", "Q62", "Q80", "Q34", "Q65", "Q66", "Q67",
        "Q68", "Q70", "Q71", "Q72", "Q76", "Q77", "Q78",
    ],
}
```

- **A chave** (o texto antes dos dois-pontos) é o nome do conjunto e aparece nos títulos.
- **O valor** é `BLOCO_ESPECIFICO`, `BLOCO_GERAL` (todas as questões do bloco) ou uma **lista de questões**, de `"Q1"` a `"Q80"`, que pode misturar os dois blocos.
- Cada conjunto gera três tabelas, uma por Nível de Desempenho. Para criar ou remover um conjunto, acrescente ou apague uma entrada.
- Questões inexistentes ou excluídas da análise são **ignoradas**, com aviso no console. O título de cada bloco informa quantas questões entraram.

### Largura das faixas (`LARGURA_FAIXA_TABELA7`)

O padrão, `25`, gera `[0%, 25%)`, `[25%, 50%)`, `[50%, 75%)` e `[75%, 100%]`. O valor precisa dividir 100 exatamente (por exemplo, 10, 20, 25 ou 50). Com outros valores, como 30, os rótulos das faixas saem errados.

### Questões em foco (`QUESTOES_SELECIONADAS`)

```python
QUESTOES_SELECIONADAS = ["Q48", "Q54", "Q67"]
```

- Não inclua questões excluídas da análise (em 2025: Q3, Q15 e Q59).
- Use poucas questões. A Aba 10 cria uma coluna para cada combinação possível (2ⁿ colunas: 8 para três questões, 32 para cinco). A partir de 14 questões, o limite de colunas do Excel é ultrapassado.

### Cursos escolhidos (`CURSOS_ESCOLHIDOS`)

```python
CURSOS_ESCOLHIDOS = [696, 2711, 2921, 21427, 12553, 1333201, 1102402]
```

Informe os códigos `CO_CURSO` que deseja analisar em separado.

- Códigos que não sejam de cursos de Matemática (Licenciatura) no `arq1` são ignorados, com aviso no console.
- Com a lista vazia (`[]`), as Abas 12 e 13 não são geradas.

## A planilha gerada

A primeira aba, **Resumo**, explica o que cada tabela mede. As demais são:

| Aba | Tabelas | Conteúdo |
|---|---|---|
| 1 – Acerto por questão | 1 | Taxa de acerto de cada questão, por caderno e total |
| 2 – Conceito Enade do curso | 2 | Conceito Enade (1 a 5) de cada curso |
| 3 – Cursos sem conceito | 3 | Cursos "Sem Conceito (SC)" |
| 4 – Cursos x Conceito Enade | 4 | Cursos e estudantes por Conceito, no geral e em 8 recortes |
| 5 – Nível individual | 5 | Estudantes por Nível de Desempenho, no geral e em 8 recortes |
| 6 – Questões x Enade curso | 6 | Acerto de todas as questões, por Conceito do curso |
| 7 – Acerto individual | 7 | Estudantes por faixa de % de acerto e Nível de Desempenho |
| 8 – Questões x Individual | 8 | Acerto de todas as questões, por Nível de Desempenho |
| 9 – Questões em foco | 9 e 10 | Acerto das questões selecionadas, por Nível (9) e por Conceito (10) |
| 10 – Conceito x acerto | 11 e 12 | Conceito do curso x padrão de acerto (contagem e %) |
| 11 – Alternativas marcadas | 13 | Alternativa marcada em cada questão selecionada |
| 12 – Acerto indiv. (cursos) | 14 | Tabela 7 restrita aos cursos escolhidos |
| 13 – Q. em foco (cursos) | 15 e 16 | Tabelas 9 e 10 restritas aos cursos escolhidos |

## Metodologia

### Quem entra na análise

Só entram estudantes de Matemática (Licenciatura) presentes com resultado válido (`TP_PRES = 555`, NT 8/2026, item 6.2). Em 2025 são 10.459 registros, e o `arq1` lista 482 cursos. Deles saem duas bases:

| Base | Critério | Registros em 2025 | Usada em |
|---|---|---|---|
| **Base com nota** | Nota geral (`NT_GER`) preenchida | 10.429 (30 sem nota) | Nível de Desempenho e Conceito Enade |
| **Base por questão** | Cadernos 1 a 4 e vetor de acertos preenchido | 10.409 (50 de fora) | Todas as análises por questão |

O caderno 5 é uma reaplicação, com prova diferente. A base por questão não exige nota geral, mas as tabelas agrupadas por Nível ou Conceito só incluem estudantes que têm essa classificação.

### Acertos e questões desconsideradas

Para cada questão, o Inep registra um código por estudante: `1` (acertou), `0` (errou) ou `8` (questão desconsiderada). Uma **resposta válida** tem código `0` ou `1`. Respostas em branco ou com múltiplas marcações contam como erro (a Tabela 13 as mostra separadamente).

> taxa de acerto (%) = acertos ÷ (acertos + erros) × 100, com 2 casas decimais

Questões em que todos os estudantes têm código `8` são **desconsideradas pela TRI** e excluídas automaticamente. Em 2025 são a **Q3, a Q15 e a Q59**. Restam 77 questões: 28 de Formação Geral Docente (Q1 a Q30) e 49 do Componente Específico (Q31 a Q80).

### Nível de Desempenho individual

NT 44/2025, item 9.3, a partir da nota geral (`NT_GER`):

| `NT_GER` | Nível |
|---|---|
| menor que 50 | Abaixo do Básico |
| de 50 até menos de 70 | Básico |
| 70 ou mais | Adequado |

### Conceito Enade do curso

NT 8/2026, item 7.4. Para cada curso:

- `NC_ck`: estudantes do curso na base com nota;
- `NCDB_ck`: quantos deles têm `NT_GER` de 50 ou mais;
- `PDB_ck = NCDB_ck ÷ NC_ck`, com 3 casas decimais.

| `PDB_ck` | Conceito |
|---|---|
| menor que 0,400 | 1 |
| de 0,400 até menos de 0,600 | 2 |
| de 0,600 até menos de 0,750 | 3 |
| de 0,750 até menos de 0,900 | 4 |
| 0,900 ou mais | 5 |

Nas tabelas "por Conceito", cada estudante recebe o Conceito do curso em que está matriculado.

**Sem Conceito (SC):** o curso tem menos de 2 estudantes na base com nota (NT 8/2026, itens 5.1 e 6.6). Em 2025 são 441 cursos com Conceito e 41 SC. Estudantes de cursos SC não aparecem nas tabelas agrupadas por Conceito (4, 6, 10, 11, 12 e 16), mas continuam nas demais.

## Como ler as tabelas

Os exemplos numéricos vêm da planilha gerada com os microdados de Matemática 2025 e a configuração padrão do script. Se você mudar a configuração, os números mudam.

### Tabela 1 – Taxa de acerto por questão

Uma linha por questão. A mesma questão ocupa posições diferentes em cada caderno, por isso há resultados por caderno e no total.

| Coluna | O que é |
|---|---|
| `questao` | Número da questão |
| `posicao_vetor_ACE_OBJ` | Posição no vetor de acertos do Inep (igual ao número da questão) |
| `posicao_caderno1` a `4` | Posição da questão em cada caderno |
| `N_valido_caderno1` a `4` | Respostas válidas no caderno |
| `acertos_caderno1` a `4` | Acertos no caderno |
| `taxa_acerto_caderno1_%` a `4` | Taxa de acerto no caderno |
| `N_valido_TOTAL`, `acertos_TOTAL` | Soma dos quatro cadernos |
| `taxa_acerto_TOTAL_%` | `acertos_TOTAL ÷ N_valido_TOTAL` (não é a média das taxas dos cadernos) |

*Exemplo:* no caderno 1, a Q1 teve 2.636 respostas válidas e 788 acertos (29,89%). Somando os quatro cadernos, foram 10.409 respostas válidas e 3.435 acertos (33,00%).

### Tabela 2 – Conceito Enade de cada curso

Uma linha por curso com Conceito, com as colunas `CO_CURSO`, `NC_ck`, `NCDB_ck`, `PDB_ck` e `conceito_enade_curso`.

*Exemplo:* o curso 26 tem 11 estudantes, 8 com nota de 50 ou mais. O `PDB_ck` é 0,727, então o Conceito é 3.

### Tabela 3 – Cursos sem conceito

Uma linha por curso SC. A coluna `concluintes_validos_TP_PRES_555` conta os registros válidos do curso, mesmo sem nota geral. Os cursos das Tabelas 2 e 3 somam o total do `arq1` (441 + 41 = 482).

*Exemplo:* o curso 1907 não tem nenhum registro válido (`0`), e o curso 18354 tem apenas um (`1`). Ambos ficam sem Conceito.

### Tabela 4 – Cursos e estudantes por Conceito Enade

Nove blocos (geral e 8 recortes), sempre com 5 linhas cada, uma por Conceito. Considera apenas cursos com Conceito.

| Coluna | O que é |
|---|---|
| `numero_de_cursos` | Cursos com aquele Conceito |
| `total_de_estudantes` | Soma do `NC_ck` desses cursos |
| `porcentagem_cursos_%` | Parte dos cursos do bloco |
| `porcentagem_cursos_acumulada_%` | Acumulado, do Conceito 1 ao 5 |
| `porcentagem_estudantes_%` | Parte dos estudantes do bloco |
| `porcentagem_estudantes_acumulada_%` | Acumulado dos estudantes |
| `numero_medio_estudantes_por_curso` | `total_de_estudantes ÷ numero_de_cursos` (vazio se não há cursos) |

Os **8 recortes**, usados também na Tabela 5, seguem as características do curso:

| Recorte | Critério |
|---|---|
| EAD / Presencial | `CO_MODALIDADE`: 0 = EAD, demais = Presencial |
| Pública / Privada | `CO_CATEGAD`: 1 a 3 = Pública, demais = Privada |
| Pública sem EAD / Privada sem EAD | Apenas os cursos presenciais de cada tipo |
| Pública sem Presencial / Privada sem Presencial | Apenas os cursos EAD de cada tipo |

*Exemplo (bloco geral):* 163 cursos (36,96%) têm Conceito 1 e reúnem 5.025 estudantes (48,18%), em média 30,83 por curso.

### Tabela 5 – Estudantes por Nível de Desempenho

Nove blocos com 3 linhas cada, uma por Nível, sobre a base com nota. **Inclui estudantes de cursos SC**, diferentemente da Tabela 4.

| Coluna | O que é |
|---|---|
| `numero_de_alunos` | Estudantes no Nível |
| `pct_alunos_com_nivel_%` | Parte dos estudantes do bloco |
| `pct_acumulada_%` | Acumulado, de Abaixo do Básico a Adequado |

*Exemplo (bloco geral):* 5.880 (56,38%) estão no Abaixo do Básico, 3.939 (37,77%) no Básico e 610 (5,85%) no Adequado.

### Tabelas 6 e 8 – Todas as questões, por grupo

Uma linha por questão, com o bloco a que pertence e, para cada grupo, `acertos`, `erros` e `taxa_acerto_%`.

- **Tabela 6:** grupos pelo **Conceito do curso** (`Conceito1_...` a `Conceito5_...`).
- **Tabela 8:** grupos pelo **Nível do estudante** (`Abaixo_do_Básico_...`, `Básico_...`, `Adequado_...`), incluindo cursos SC.

*Exemplos para a Q1:* na Tabela 6, a taxa de acerto vai de 30,43% nos cursos de Conceito 1 a 39,29% nos de Conceito 5. Na Tabela 8, é de 26,03% no Abaixo do Básico, 41,10% no Básico e 47,87% no Adequado.

### Tabela 7 – Distribuição do % de acerto individual

Para cada estudante, o script divide os acertos pelas respostas válidas **dele** nas questões do conjunto (12 de 20 = 60%) e enquadra o resultado em uma faixa. Quem não tem resposta válida no conjunto fica de fora.

Há um bloco para cada conjunto e Nível (9 blocos na configuração padrão). O título informa o conjunto, o número de questões, o Nível e o `N` (total de estudantes do bloco).

| Coluna | O que é |
|---|---|
| `Faixa` | Faixa de % de acerto individual (fechada à esquerda e aberta à direita; a última inclui 100%) |
| `Número de alunos` | Estudantes do Nível naquela faixa |
| `% de alunos na faixa` | Parte do `N` do bloco (cada bloco soma 100%) |

O `N` pode ser menor que o da Tabela 5, pois aqui só entra a base por questão.

*Exemplo (Componente Específico):* no Abaixo do Básico (N = 5.870), 4.274 estudantes (72,81%) acertaram de 25% a menos de 50% das questões. No Adequado (N = 610), 302 (49,51%) acertaram 75% ou mais.

### Tabelas 9 e 10 – Questões em foco

Acerto apenas nas `QUESTOES_SELECIONADAS`. Cada questão é calculada separadamente, com as colunas `acertos`, `erros` e `taxa_acerto_%` (por exemplo, `Q48_acertos`).

- **Tabela 9:** uma linha por Nível de Desempenho.
- **Tabela 10:** uma linha por Conceito Enade do curso (sem cursos SC).

*Exemplos:* no Abaixo do Básico, a Q48 teve 1.376 acertos e 4.494 erros (23,44%). Na Tabela 10, a taxa da Q48 vai de 24,73% nos cursos de Conceito 1 a 80,56% nos de Conceito 5.

### Tabelas 11 e 12 – Conceito do curso x padrão de acerto

Respondem: *entre os estudantes de cursos de cada Conceito, quantos acertaram exatamente quais das questões selecionadas?*

O **padrão de acerto** é o conjunto das questões que o estudante acertou. Com três questões, há 8 padrões: `∅` (nenhuma), `{Q48}`, `{Q54}`, `{Q67}`, `{Q48, Q54}`, `{Q48, Q67}`, `{Q54, Q67}` e `{Q48, Q54, Q67}`. Cada estudante aparece em um único padrão.

Entram apenas estudantes de cursos com Conceito e com resposta válida em **todas** as questões selecionadas.

- **Tabela 11:** número de estudantes.
- **Tabela 12:** percentual dentro de cada linha (soma 100%, a menos de arredondamento).

*Exemplo:* dos 5.015 estudantes de cursos de Conceito 1, 1.762 (35,13%) não acertaram nenhuma das três e 290 (5,78%) acertaram as três. Nos cursos de Conceito 5, esses percentuais são 4,37% e 49,21%.

### Tabela 13 – Alternativa marcada

Uma tabela por questão selecionada, com as colunas `Alternativa Marcada` (`A`, `B`, `C`, `D`, `Em branco (.)` e `Múltiplas escolhas (*)`), `Qtd. Candidatos` e `% do Total`.

Considera toda a base por questão com resposta válida no item, de qualquer curso e caderno. O total é igual ao `N_valido_TOTAL` da Tabela 1.

*Exemplo (Q48):* 3.900 candidatos (37,47%) marcaram a alternativa D e 21 (0,20%) deixaram em branco.

### Tabelas 14 a 16 – Recorte dos cursos escolhidos

Têm o mesmo formato e os mesmos critérios das tabelas de origem, restritas aos estudantes dos `CURSOS_ESCOLHIDOS`. Os estudantes desses cursos são analisados **em conjunto**, não curso a curso.

| Tabela | Equivale à | Agrupamento |
|---|---|---|
| 14 | Tabela 7 | Faixa de % de acerto, por Nível |
| 15 | Tabela 9 | Nível de Desempenho |
| 16 | Tabela 10 | Conceito Enade do curso |

O console mostra quantos estudantes cada curso escolhido tem na base por questão.

*Exemplos (7 cursos da configuração padrão, com 179 estudantes na base por questão):*

- **Tabela 14:** no Componente Específico, 49 dos 72 estudantes do Adequado (68,06%) acertaram 75% ou mais das questões. Na Tabela 7, com todos os cursos, são 49,51%.
- **Tabela 15:** no Básico, 81 dos 95 estudantes acertaram a Q48 (85,26%), contra 50,37% na Tabela 9.
- **Tabela 16:** os sete cursos têm Conceito 5, por isso as linhas dos Conceitos 1 a 4 aparecem com zero acertos e erros, e sem taxa. No Conceito 5, a Q48 teve 86,59% de acerto, contra 80,56% na Tabela 10.

Grupos pequenos pedem cautela: o Abaixo do Básico desse recorte tem apenas 12 estudantes.

## Solução de problemas

| Mensagem ou sintoma | O que fazer |
|---|---|
| `ModuleNotFoundError` | Instale as dependências (passo 2 do início rápido) |
| `FileNotFoundError` | Confira os nomes dos arquivos e execute o script a partir da pasta em que eles estão |
| `PermissionError` ao gravar | Feche a planilha no Excel e execute de novo |
| `Aviso: questões ignoradas...` | Há questões em `CONJUNTOS_TABELA7` que não existem ou foram excluídas; a execução continua |
