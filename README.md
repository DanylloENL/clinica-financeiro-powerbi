# Controle financeiro de uma clínica de estética: do extrato bancário ao dashboard

> Projeto real, feito para uma clínica de estética odontológica (harmonização e procedimentos dentários).
> Nomes de pessoas, empresa e fornecedores foram removidos. Os valores são reais, referentes a novembro/2026.

![Visão geral](img/01_visao_geral.png)

---

## Resumo

| | |
|---|---|
| **Problema** | O dono não sabia se a clínica dava lucro: as contas da empresa pagavam também a vida pessoal do casal, e tudo aparecia misturado no extrato. |
| **Dados** | 2 extratos bancários em CSV (303 lançamentos) + uma planilha de fechamento feita à mão. |
| **O que eu fiz** | Classifiquei cada lançamento em clínica, pessoal ou não operacional; montei bases analítica e sintética; conciliei com o saldo dos extratos; construí um dashboard de 3 páginas no Power BI. |
| **Principal achado** | A clínica é saudável (49,5% de margem operacional), mas **65,7% do que ela gerou no mês foi para gastos pessoais** pagos pela conta da empresa. |
| **Ferramentas** | Python (pandas, openpyxl), Excel, Power BI (Power Query, DAX, tema JSON). |

---

## 1. Contexto

A clínica é pequena: uma profissional, um sócio na gestão e duas contas de recebimento (maquininha Stone e uma segunda conta). O fechamento do mês era uma planilha montada à mão, com categorias genéricas ("Gastos gerais", "Transferências próprias") e sem separar o que era da empresa e o que era da família.

A pergunta do dono era simples: **"A clínica está dando dinheiro?"**

Para responder, era preciso primeiro separar três coisas que estavam misturadas no mesmo extrato:

- **Clínica**: receita de pacientes, material, aluguel, marketing.
- **Pessoal**: restaurante, mercado, viagem, Uber, academia… pagos pela conta da clínica.
- **Não operacional**: dinheiro que entra e sai do caixa sem ser receita nem despesa (aplicação em CDB, transferências do casal, retiradas da sócia).

---

## 2. Dados

| Fonte | Formato | Período | Lançamentos |
|---|---|---|---:|
| Conta Stone (maquininha) | CSV, separado por vírgula | 06 a 30/11 | 94 |
| Segunda conta bancária | CSV, separado por `;` | 05 a 28/11 | 209 |
| Planilha de fechamento do dono | XLSX | 01 a 16/11 (parcial) | 103 |

Problemas encontrados nos dados brutos:

- Mesmo favorecido escrito de formas diferentes (`Facebook Servicos Online Do Brasil Ltda` × `FACEBOOK SERVICOS ONLINE DO BRASIL LTDA.`).
- Categorias do banco sem sentido para o negócio ("Pix enviado", "Transferência").
- Receita chegando **agrupada**: a maquininha repassa várias vendas num único lançamento, o que impede contar atendimentos pelo extrato.
- Códigos de transação repetidos em linhas legítimas (IOF com o mesmo código da compra, estornos).

---

## 3. Abordagem

```mermaid
flowchart LR
    A[CSVs dos extratos] --> B[Script Python<br/>leitura + padronização]
    B --> C[Regras de classificação<br/>60 regras de-para]
    C --> D[base_analitica<br/>1 linha por lançamento]
    D --> E[base_sintetica<br/>mês × natureza × grupo]
    D --> F[pendencias<br/>o que validar com o cliente]
    F -. respostas do cliente .-> C
    D --> G[Power BI<br/>modelo + 3 páginas]
```

### 3.1 Classificação por regras

Cada lançamento recebe **natureza → grupo → subcategoria**, a partir de regras de-para aplicadas ao nome do favorecido (com normalização de acentos e maiúsculas), ao sentido (entrada/saída), ao tipo de transação e à conta.

As regras ficam num CSV separado do código, então dá para incluir um favorecido novo sem mexer no script. Exemplos (anonimizados):

| Regra | Palavra-chave | Sentido | Natureza | Grupo | Subcategoria |
|---|---|---|---|---|---|
| R01 | `DISPONIVEL PIX` | Entrada | Clínica | Receita | Vendas via Pix |
| R04 | `FACEBOOK` | Saída | Clínica | Marketing | Tráfego pago (Meta Ads) |
| R08 | *fornecedor de material* | Saída | Clínica | Insumos | Material médico/odontológico |
| R14 | `CDB` | Saída | Não operacional | Investimentos | Aplicação em CDB |
| R21 | `UBER` | Ambos | Pessoal | Transporte | Uber |
| R99 | *(sem regra)* | Ambos | A confirmar | A confirmar | — |

Cada linha também recebe uma **confiança** (Alta / Média / Baixa). Tudo o que cai em Baixa ou em "A confirmar" vai para uma aba de **pendências**, que eu levava ao dono com perguntas objetivas ("Esse Pix de R$ 650 toda semana é de quem?").

Depois de algumas rodadas de perguntas e respostas com o cliente, **100% dos lançamentos ficaram classificados**.

### 3.2 Camadas analítica e sintética

- **`base_analitica`**: 1 linha por lançamento, com os campos originais + classificação + regra aplicada + observação. É a fonte de verdade e permite auditar qualquer número.
- **`base_sintetica`**: agregado por mês × natureza × grupo × subcategoria. Leve, ideal para o dashboard.
- **`resumo_clinica`**: DRE gerencial simplificada, da receita até a variação de caixa.

### 3.3 Conciliação

Toda versão da base passa por uma checagem automática: **a variação de caixa calculada pela classificação precisa bater, centavo por centavo, com a soma dos extratos**.

```
Resultado da clínica                     23.715,59
(-) Gastos pessoais                     -15.590,48
(-) Pix para a sócia                       -380,00
(+) Aporte do sócio                      +1.801,00
(+/-) CDB (aplicou − resgatou)               +0,60
= Variação de caixa                       9.546,71
  Soma dos extratos                       9.546,71
  Diferença                                   0,00  ✔
```

Quando o dono mandou o extrato completo do mês, o script reprocessou tudo a partir dos CSVs brutos. As 103 linhas da primeira quinzena saíram **com a mesma classificação** da versão manual, o que validou as regras.

---

## 4. Modelo no Power BI

Modelo estrela simples:

- **`fLancamentos`** (fato): a base analítica.
- **`dCalendario`** (dimensão): datas, mês, semana e dia da semana.
- **`dEtapas`**: tabela de apoio que define a ordem dos passos das cascatas.
- **`_Medidas`**: tabela só de medidas, organizada em pastas (Resultado, Caixa, Apoio).

Algumas medidas:

```DAX
Receita Bruta =
    CALCULATE([Valor Total], fLancamentos[natureza] = "Clínica", fLancamentos[grupo] = "Receita")

Resultado Operacional = [Margem Bruta] + [Marketing] + [Ocupação]

Pessoal % Resultado = DIVIDE([Pessoal Total], [Resultado Operacional])

-- Uma única medida alimenta as duas cascatas, conforme a etapa
Valor Etapa =
    SWITCH(
        SELECTEDVALUE(dEtapas[Etapa]),
        "Receita bruta",        [Receita Bruta],
        "Material e fornecedores", [Insumos],
        "Gastos pessoais",      [Gastos Pessoais],
        ...
    )

-- Barra de dados sem repetir o total na tabela
Gasto Barra = IF(HASONEVALUE(fLancamentos[data]), [Gasto])
```

As despesas ficam **negativas** na base, então as medidas somam em vez de subtrair. É isso que permite à cascata entender o que sobe e o que desce.

---

## 5. Dashboard

Três páginas, todas com o mesmo esqueleto: **título → uma frase que diz a conclusão → cartões → gráficos**. O dono recebe em PDF, então o layout foi pensado para funcionar sem interação (sem tooltips, sem expandir matriz, sem rolagem).

### Visão geral: a clínica dá lucro?
Duas cascatas: **da receita ao resultado** e **do resultado ao que sobrou na conta**.

![Visão geral](img/01_visao_geral.png)

### Marketing: quanto custa e para onde vai?
Verba por tipo, investimento × receita por semana e cada pagamento do mês.

![Marketing](img/02_marketing.png)

### Gastos pessoais: o que sai da conta da clínica?
Por grupo, por dia da semana e os 8 maiores itens.

![Gastos pessoais](img/03_gastos_pessoais.png)

**Decisões de design**

- **Cor com propósito.** Azul é a base, âmbar é o destaque ("olhe aqui") e verde/vermelho aparecem só nas cascatas, para "entrou" e "saiu".
- **Tema JSON próprio**, para todos os visuais novos já nascerem no padrão.
- **Gráficos separados quando as escalas brigam.** Marketing (até R$ 2 mil) e receita (até R$ 16 mil) ficaram em dois gráficos alinhados, em vez de um gráfico com dois eixos.
- **Sem linha suavizada**: uma curva sugere valores que não existem entre os pontos.

---

## 6. Resultados (novembro/2026)

| Indicador | Valor |
|---|---:|
| Receita bruta | R$ 47.938,49 |
| Margem bruta | 70,5% |
| Resultado operacional | R$ 23.715,59 (**49,5%** da receita) |
| Marketing | R$ 4.295,57 (9,0% da receita, 69% em Meta Ads) |
| Gastos pessoais pagos pela clínica | R$ 15.590,48 (**65,7% do resultado**) |
| Pagamentos pessoais | 186 no mês, média de R$ 83,82 |
| Sobrou na conta | R$ 9.546,71 |

**O que os números mostram**

1. **A operação é saudável.** De cada R$ 100 pagos pelos pacientes, R$ 49,50 sobram depois de material, aluguel e marketing.
2. **O problema não é a clínica, é o uso do caixa.** Dois terços do resultado foram para despesas pessoais, a maioria em gastos pequenos e frequentes: 35 idas a restaurante, 31 corridas de Uber, e o sábado sozinho somou R$ 4,3 mil.
3. **O gasto pessoal acompanha a entrada de dinheiro.** Ele subiu toda semana, e na última semana completa passou de 50% da receita, mesmo com a receita caindo.
4. **O retorno do marketing ainda não pode ser medido.** Entram R$ 11 de receita para cada R$ 1 investido, mas essa receita inclui pacientes antigos e indicações. Correlação não é causa.

---

## 7. Recomendações entregues ao cliente

- **Pró-labore fixo.** Definir uma retirada mensal para a vida pessoal e deixar o restante na conta da clínica. Isso separa o resultado da empresa do padrão de consumo da família.
- **Registrar a origem de cada paciente novo** (Instagram, indicação, Google). Com isso, dá para calcular o custo de aquisição por canal (CAC) e o retorno real do Meta Ads.
- **Informar o número de atendimentos do mês.** O extrato recebe as vendas agrupadas, então o ticket médio depende dessa informação da agenda ou do relatório de vendas da maquininha.

---

## 8. O que eu aprendi

- **Premissa não confirmada é risco.** Repasses da maquininha representavam 35% da receita. Tratei como venda, mas registrei como premissa e confirmei com o cliente antes de fechar o mês.
- **Uma única fonte da verdade.** Um erro no painel vinha de uma cópia antiga da planilha salva em outra pasta.
- **Fórmulas que dependem do idioma quebram.** `TEXTO(data; "yyyy-mm")` funciona em inglês e devolve outra coisa no Excel em português. Troquei por `ANO()` e `MÊS()`.
- **Resultado ≠ caixa.** Explicar a ponte entre os dois foi o que fez o dono entender o próprio negócio.
- **Desenhar para o formato de entrega.** Se o cliente lê em PDF, nada pode depender de clique.

---

## 9. Estrutura do repositório

```
├── scripts/
│   ├── classificar_lancamentos.py   # lê os CSVs, aplica as regras e gera a base tratada
│   └── regras_exemplo.csv           # regras de classificação de exemplo (as reais ficam fora do repo)
├── docs/
│   └── metodologia.md               # regras, decisões e validações
├── dashboard/
│   └── tema_clinica_escuro.json     # tema do Power BI
├── img/                             # prints do dashboard (anonimizados)
└── README.md
```

> Os dados brutos, a base tratada, o arquivo `.pbix` e as regras reais de classificação (que citam nomes de pessoas) **não estão no repositório**, porque contêm informações do cliente. O `regras_exemplo.csv` mostra o formato, com nomes genéricos.

### Como rodar

```bash
pip install pandas openpyxl
python scripts/classificar_lancamentos.py <pasta_com_os_csvs_do_mes> <saida.xlsx> scripts/regras_exemplo.csv
```

---

## 10. Próximos passos

- Página de **ticket médio**, assim que houver o número de atendimentos.
- Página de **evolução mensal**, a partir de dezembro.
- Acompanhar se a **receita sobe na semana seguinte ao investimento em anúncios**, hipótese que apareceu em novembro e precisa de mais meses para ser testada.

---

*Projeto desenvolvido por Danyllo · Analista de Dados*
