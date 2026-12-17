# Financial Planning & Analysis — Budget vs. Actual | Investment Banking

**Projeto acadêmico com dados totalmente simulados de 2025.** Nenhum valor, cliente ou cenário representa uma instituição real.

Uma divisão de Investment Banking concluiu as **149 operações previstas** e ainda assim ficou **R$ 5,628 milhões abaixo da meta de resultado operacional**. O que aconteceu? Este projeto usa o Excel para separar os efeitos do volume, dos honorários por operação e das despesas de M&A, ECM e DCM.

[Modelo Excel](excel/FPA_2025.xlsx) · [Apresentação](apresentacao/Resumo_2025.pptx) · [Base CSV](dados/Base_2025.csv) · [Guia de estudos](docs/Guia_de_Estudos.md) · [Testes](docs/Validacao.md)

![Dashboard consolidado exportado do Excel com os cinco gráficos e os seletores em Ano e Todas](imagens/Dashboard.png)

## Parecer executivo

A divisão atingiu **98,15% da meta de receita e 93,37% da meta de resultado**. As despesas superaram o orçamento em 2,22%. A margem ficou 2,24 pontos percentuais abaixo do plano.

| Indicador | Orçado | Realizado | Desvio | Leitura |
|---|---:|---:|---:|---|
| Operações | 149 | 149 | 0 | Em linha |
| Receita em R$ milhões | 184,470 | 181,050 | −3,420 | Desfavorável |
| Despesas em R$ milhões | 99,526 | 101,734 | +2,208 | Desfavorável |
| Resultado em R$ milhões | 84,944 | 79,316 | −5,628 | Desfavorável |
| Margem operacional | 46,05% | 43,81% | −2,24 p.p. | Desfavorável |
| Honorário médio | R$ 1.238.054 | R$ 1.215.101 | −R$ 22.953 | Desfavorável |

### Qual área teve o melhor desempenho?

**DCM liderou em relação ao orçamento**, com resultado 15,49% acima da meta. **M&A gerou o maior resultado em reais** e a maior margem, 49,10%. ECM ficou mais distante da meta, com apenas 42,32% do resultado esperado.

| Área | Operações orçadas / realizadas | Receita realizada¹ | Participação | Resultado orçado¹ | Resultado realizado¹ | Desvio do resultado¹ |
|---|---:|---:|---:|---:|---:|---:|
| M&A | 38 / 37 | 84,620 | 46,74% | 43,360 | 41,547 | −1,813 |
| ECM | 24 / 19 | 28,820 | 15,92% | 14,016 | 5,932 | −8,084 |
| DCM | 87 / 93 | 67,610 | 37,34% | 27,568 | 31,837 | +4,269 |

¹ Em R$ milhões. Os percentuais usam os valores integrais da base.

### Por que o volume total escondeu a perda de receita?

DCM concluiu seis operações acima do plano. O volume adicional compensou uma operação a menos em M&A e cinco a menos em ECM. Como DCM tinha o menor honorário orçado por operação, R$ 710 mil, a mudança de composição reduziu a receita esperada em R$ 5,740 milhões. O aumento dos honorários médios em M&A e DCM compensou parte desse efeito, mesmo com a queda do honorário médio em ECM.

| Efeito na receita em R$ milhões | M&A | ECM | DCM | Divisão |
|---|---:|---:|---:|---:|
| Quantidades ao honorário orçado de cada área | −2,250 | −7,750 | +4,260 | −5,740 |
| Mudança do honorário médio ao volume realizado | +1,370 | −0,630 | +1,580 | +2,320 |
| Desvio total | −0,880 | −8,380 | +5,840 | **−3,420** |

### Quais despesas mais pesaram?

Pessoal excedeu o plano em R$ 1.408.000 e tecnologia em R$ 1.100.000. As economias de R$ 180 mil em despesas administrativas e R$ 120 mil nas demais despesas reduziram o excesso líquido para R$ 2.208.000. Na cascata do Excel, aumentos de custo aparecem com sinal negativo.

### Quando ocorreu a maior perda?

**Maio foi o pior mês** pelo menor resultado e pelo maior desvio. A divisão concluiu sete operações das 12 previstas. As despesas de R$ 7,898 milhões superaram a receita de R$ 7,215 milhões, gerando prejuízo de R$ 683 mil contra lucro orçado de R$ 6,597 milhões. ECM passou o mês sem operações.

| Resultado em R$ milhões | Orçado | Realizado | Desvio | Desvio acumulado |
|---|---:|---:|---:|---:|
| 1T | 11,298 | 11,699 | +0,401 | +0,401 |
| 2T | 23,114 | 6,506 | −16,608 | −16,207 |
| 3T | 18,436 | 18,624 | +0,188 | −16,019 |
| 4T | 32,096 | 42,487 | +10,391 | −5,628 |

O 4T recuperou 62,6% do desvio adverso do 2T. A concentração de fechamentos no fim do ano faz parte da simulação. Um único exercício não permite concluir que o padrão se repete.

<details>
<summary>Ver o recorte de ECM no 2T exportado do Excel</summary>

![No segundo trimestre ECM economizou R$ 516 mil em despesas e teve prejuízo de R$ 2,716 milhões](imagens/ECM_2T.png)

</details>

## Recomendações

As relações numéricas acima são observáveis no cenário. A base agregada não contém status de mandatos, folhas de pagamento ou contratos que comprovem as causas comerciais.

| Evidência | Hipótese a testar | Ação proposta e acompanhamento |
|---|---|---|
| ECM concluiu duas das sete operações previstas no 2T. | Parte das ofertas pode ter sido adiada ou cancelada. | Revisar a carteira semanalmente com ECM e separar operações adiadas, perdidas e concluídas. Medir conversão e honorários em risco. |
| DCM superou o plano em seis operações, mas cada operação gerou menos receita que em M&A ou ECM. | Uma meta única de quantidade pode ocultar mudanças de composição. | Acompanhar mensalmente quantidade e honorário médio por área. Atualizar a previsão sem sobrescrever o orçamento original. |
| Pessoal foi a maior fonte de excesso de gastos. | Pagamentos variáveis podem ter acompanhado os fechamentos do fim do ano. | Conciliar mensalmente folha, provisões e bônus por área antes de rever o quadro. |
| Tecnologia ficou 12,73% acima do plano. | Contratos adicionais ou reajustes podem ter elevado os gastos. | Verificar contratos, datas de renovação e uso de licenças. Separar gastos pontuais de recorrentes. |

## Como explorar o Excel

1. Abra [FPA_2025.xlsx](excel/FPA_2025.xlsx) no Excel para computador. O arquivo funciona sem macros, scripts, conexão externa ou importação do CSV.
2. Em **Dashboard**, clique em **C4** para escolher Ano ou 1T a 4T e em **I4** para escolher Todas, M&A, ECM ou DCM. Comece com **2T e ECM**. Confira a economia de despesas em verde e o prejuízo de R$ 2,716 milhões.
3. Os cartões, os gastos e a cascata seguem os dois filtros. Os gráficos mensais mantêm os 12 meses da área selecionada. O gráfico de receita por área compara a divisão inteira no período escolhido.
4. Em **Análise de Desvios**, leia as linhas 7 a 16 para o recorte selecionado. As linhas 21 a 32 comparam todas as áreas do período. Confira as diferenças de conciliação em K29:K32 e C45.
5. Em **DRE Gerencial Simplificada** e **Orçamento**, consulte os meses nas linhas 7 a 18 e os trimestres e o ano nas linhas 22 a 26. O acumulado aparece na DRE a partir da linha 30.
6. Para testar uma hipótese, salve uma cópia e altere valores em azul em **Base de Dados**, F6:Q41. Mantenha as 36 combinações de área e mês. No Excel, use **Dados > Atualizar Tudo** para atualizar a tabela dinâmica em **Orçamento**. Seu filtro de mês e os filtros das linhas da base são independentes do painel.
7. Volte para **Ano** e **Todas** para reproduzir os resultados deste documento. A apresentação e as imagens registram a versão original do cenário. Alterar a planilha não atualiza esses arquivos.

## Metodologia e ferramentas

A unidade da base é **área por mês**. O cenário reconhece honorários no fechamento e aloca os gastos às áreas no mês de competência. Os honorários orçados por operação são R$ 2,25 milhões em M&A, R$ 1,55 milhão em ECM e R$ 710 mil em DCM. O gerador combina volumes mensais, honorários realizados variáveis, gastos fixos e componentes associados ao volume ou à receita. Todas as premissas são didáticas.

O **Excel** reúne a base estruturada, filtros, tabela dinâmica, formatação condicional, gráficos e cálculos com SOMASES, PROCV, SE e SEERRO. A DRE termina no resultado operacional e exclui tributos e resultado financeiro. A margem consolidada divide o resultado total pela receita total. O crescimento mensal compara receitas consecutivas. O YTD acumula o resultado desde janeiro. Sem denominador válido, a planilha indica `n.d.`. Um traço representa zero.

O **PowerPoint** contém cinco slides e gráficos editáveis com dados incorporados. O [código de geração](codigo/LEIA-ME.md) usa JavaScript, PowerShell e Python para gerar, finalizar e testar os arquivos. O CSV usa UTF-8 com BOM, ponto e vírgula, datas ISO e valores inteiros em reais. Nenhum programa de geração é necessário para consultar o modelo.

## Materiais de apoio

- [Guia de estudos e 15 perguntas de entrevista](docs/Guia_de_Estudos.md)
- [Inventário completo das fórmulas por célula](docs/Formulas.md)
- [Validação, escopo e limitações](docs/Validacao.md)

**Conclusão.** A prioridade para o próximo orçamento é acompanhar separadamente o volume e o honorário médio por área. A equipe também deve investigar o custo de pessoal e tecnologia antes de propor economias. A simulação demonstra um método de análise e não descreve experiência profissional ou resultados de um banco.
