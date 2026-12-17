# Guia de estudos de FP&A em Investment Banking

Este guia acompanha o [modelo Excel](../excel/FPA_2025.xlsx). Todos os dados são simulados. Comece com **Ano** em C4 e **Todas** em I4 no Dashboard. As referências de células abaixo usam essa visão, salvo indicação em contrário.

**Pergunta central.** Como uma área pode entregar a quantidade prevista de operações e ainda perder a meta de receita? Antes de ler a resposta, compare as colunas C e D das linhas 29 a 31 da aba Análise de Desvios.

## 1. A lógica do negócio

**FP&A** significa *Financial Planning & Analysis*, ou planejamento e análise financeira. A equipe organiza o orçamento, acompanha o fechamento, explica diferenças e atualiza as expectativas para os meses seguintes. Uma pergunta típica é quanto do desvio tende a desaparecer quando uma operação fecha no próximo mês.

**Investment Banking** é a atividade de assessorar empresas em transações, como aquisições e captação de recursos. O banco pode receber honorários pelo serviço. Se uma empresa emitir R$ 100 milhões em dívida e pagar R$ 700 mil à instituição pela estruturação, a receita do serviço no exemplo será R$ 700 mil. Os R$ 100 milhões constituem o volume captado pela empresa.

| Área | Significado | Exemplo de trabalho |
|---|---|---|
| M&A | *Mergers and Acquisitions*, fusões e aquisições | Assessorar o vendedor de uma empresa na negociação com compradores. |
| ECM | *Equity Capital Markets*, mercado de capitais de renda variável | Coordenar uma oferta de ações para captar capital. |
| DCM | *Debt Capital Markets*, mercado de capitais de dívida | Estruturar uma emissão de debêntures. |

No cenário, cada fechamento gera honorários em um único mês. Um **mandato** é a contratação da equipe para assessorar uma transação. Assinar um mandato não garante o fechamento. A **carteira de operações em andamento**, também chamada de *pipeline*, ajuda a estimar o que poderá fechar e quando.

**Budget vs. Actual** compara o orçamento de referência com o que aconteceu no mesmo período. O *forecast* é uma previsão atualizada. Se um negócio previsto para maio passar para junho, preserve o orçamento inicial e ajuste o forecast. Assim, a equipe consegue avaliar o erro de previsão.

**DRE** é a Demonstração do Resultado do Exercício. Esta versão gerencial simplificada subtrai da receita quatro categorias de despesas e termina no resultado operacional. Ela não calcula lucro líquido ou caixa. Pelo regime de competência adotado no exercício, a receita entra no mês do fechamento, mesmo que a cobrança ocorra depois.

## 2. Como ler os indicadores

| Indicador | Cálculo | Exemplo da simulação |
|---|---|---|
| Operações | Soma das quantidades | 149 previstas e 149 concluídas |
| Receita | Soma dos honorários | R$ 181.050.000 |
| Despesas operacionais | Pessoal + administrativas + tecnologia + outras | R$ 101.734.000 |
| Resultado operacional | Receita − despesas | R$ 79.316.000 |
| Margem operacional | Resultado ÷ receita | 43,81%. A cada R$ 100 de receita, sobraram R$ 43,81 antes das linhas excluídas. |
| Desvio absoluto | Realizado − orçado, na unidade original | Resultado de R$ 5.628.000 abaixo da meta. O termo “absoluto” aqui distingue reais de percentuais. Preserva-se o sinal. |
| Desvio percentual | Desvio ÷ orçamento positivo | −6,63% no resultado |
| Atingimento | Realizado ÷ meta positiva | 93,37% do resultado e 98,15% da receita |
| MoM | Receita do mês ÷ receita anterior − 1 | De abril para maio, R$ 9.780.000 para R$ 7.215.000, queda de 26,23%. |
| YTD | Soma do resultado desde janeiro | Em março, R$ 2.061.000 + R$ 2.293.000 + R$ 7.345.000 = R$ 11.699.000. |
| Participação | Receita de uma área ÷ receita da divisão no mesmo período | M&A representou 46,74% da receita anual. |
| Honorário médio | Receita ÷ quantidade de operações | R$ 1.215.101 por operação no consolidado, arredondado ao real |

A margem consolidada é **79.316.000 ÷ 181.050.000**. Uma média simples das três margens daria o mesmo peso a ECM e M&A, embora M&A tenha receita quase três vezes maior. Para comparar margens, use pontos percentuais. De 46,05% para 43,81%, a perda é de 2,24 p.p.

**Sinais.** Uma receita R$ 100 mil acima do plano aumenta o resultado em R$ 100 mil. Uma despesa R$ 100 mil acima do plano gera o mesmo desvio bruto positivo, mas diminui o resultado em R$ 100 mil. Por isso há uma coluna separada para o efeito no resultado. Parênteses indicam negativos, um traço representa zero e `n.d.` indica ausência de base válida.

## 3. Como construir o projeto do zero

1. **Crie as sete abas.** Use os mesmos nomes da planilha para reutilizar as fórmulas. Na Capa, informe a finalidade, o período e a origem simulada.
2. **Monte o calendário.** Em Dicionário de Dados, preencha B25:D36 com os números de 1 a 12, os nomes abreviados de Jan a Dez e os trimestres 1T a 4T. Cada número deve aparecer uma vez.
3. **Importe a [base](../dados/Base_2025.csv).** Use Dados > De Texto/CSV e selecione UTF-8 e ponto e vírgula. Confira o tipo Data na primeira coluna. Coloque os cabeçalhos em B5:R5 e os dados em B6:R41. Acrescente Conferência em S5. Selecione B5:S41 e use Inserir > Tabela, com cabeçalhos, e nomeie a tabela `BaseIB`. Confira a existência de três linhas por mês.
4. **Crie os filtros.** Na aba Dashboard, use Dados > Validação de Dados > Lista. Em C4, insira `Ano;1T;2T;3T;4T`. Em I4, insira `Todas;M&A;ECM;DCM`. O separador pode variar com a configuração do Excel. Defina Ano e Todas como valores iniciais.
5. **Monte o orçamento e a DRE.** Use B:M para mês, trimestre, operações, receita, pessoal, administração, tecnologia, outras, despesas, resultado, margem e honorário médio. Nas linhas 7 a 18, use as referências ao calendário e os exemplos da próxima seção. Preencha de 22 a 26 com 1T, 2T, 3T, 4T e Ano. Na DRE, adicione a comparação mensal nas linhas 30 a 41.
6. **Separe as causas.** Na aba Análise de Desvios, monte o comparativo C:I, com orçado, realizado, desvio, variação, efeito, avaliação e atingimento. Abaixo, calcule as três áreas e abra o desvio de receita em volume e honorário.
7. **Adicione a tabela dinâmica.** A partir de BaseIB, insira uma tabela dinâmica em Orçamento, B31. Arraste Área e Trimestre para Linhas, Mês para Filtros e as receitas orçada e realizada para Valores. Confirme que o cálculo é Soma. Em caso de Contagem, verifique os tipos numéricos na origem.
8. **Monte o Dashboard.** Vincule os cartões aos resultados, configure as regras de cor e crie os cinco gráficos da seção 5. Nas linhas 39 a 46 do Dashboard, mantenha o intervalo que alimenta a cascata. Marque a primeira e a última coluna como totais pelo menu de contexto do gráfico.
9. **Valide antes de apresentar.** Compare os quatro trimestres com os 12 meses, confira se as participações somam 100% e verifique se a cascata e a decomposição da receita fecham em zero. Mude os seletores para 2T e ECM e reproduza o exemplo da seção 6.

## 4. Fórmulas do arquivo

Os exemplos usam o Excel em português brasileiro. O [inventário completo](Formulas.md) contém as 882 fórmulas extraídas da planilha, inclusive as referências de gráficos. Para acompanhar, clique na célula indicada e examine a barra de fórmulas.

### Datas e qualidade da base

Na Base de Dados, C6 identifica o mês e D6 identifica o trimestre.

~~~excel
=PROCV(MÊS(B6);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
=PROCV(MÊS(B6);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
~~~

`MÊS` extrai um número da data. `PROCV` procura esse número na primeira coluna do calendário e traz a segunda ou a terceira coluna. `FALSO` exige uma correspondência exata. Os cifrões fixam as referências ao copiar a fórmula. Em `$B7`, só a coluna B fica fixa. Em `H$30`, só a linha 30 fica fixa.

Em S6, a planilha sinaliza registros que merecem revisão.

~~~excel
=SE(OU(ANO(B6)<>2025;CONT.NÚM(F6:Q6)<>12;CONT.SES(C$6:C$41;C6;E$6:E$41;E6)<>1;E(G6=0;I6<>0);E(F6=0;H6<>0));"Revisar";"OK")
~~~

`ANO` verifica o exercício. `CONT.NÚM` exige 12 campos numéricos, incluindo zeros. `CONT.SES` conta as linhas com o mesmo mês e área. `E` exige que as duas condições ocorram juntas, como quantidade zero e receita diferente de zero. `OU` aciona o alerta se uma das verificações falhar. `SE` escolhe a mensagem. A célula N4 do Dashboard conta os avisos. Corrija a origem antes de interpretar os totais, pois o aviso não exclui automaticamente linhas problemáticas.

### Orçamento e DRE

Em E7 da DRE, a fórmula soma as receitas realizadas de janeiro para a área escolhida.

~~~excel
=SOMASES('Base de Dados'!$I$6:$I$41;'Base de Dados'!$C$6:$C$41;$B7;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
~~~

O primeiro intervalo contém os valores. Depois vêm pares de intervalo e critério. O asterisco aceita todas as áreas com nome em texto. As fórmulas de quantidade e despesa seguem a mesma estrutura, mudando a coluna somada.

| Indicador | Coluna de orçamento na base | Coluna de realização na base |
|---|---|---|
| Operações | F | G |
| Receita | H | I |
| Pessoal | J | K |
| Administrativas | L | M |
| Tecnologia | N | O |
| Outras | P | Q |

| Célula | Fórmula | Interpretação |
|---|---|---|
| J7 | `=SOMA(F7:I7)` | Soma as quatro despesas, armazenadas como valores positivos. |
| K7 | `=E7-J7` | Calcula o resultado operacional. |
| L7 | `=SE(E7=0;"n.d.";K7/E7)` | Calcula a margem se houver receita. |
| M7 | `=SEERRO(E7/D7;"n.d.")` | Evita dividir por zero quando não houve operações. SEERRO também captura outros erros, por isso confira a base. |
| E22 | `=SOMASES(E$7:E$18;$C$7:$C$18;$B22)` | Soma os meses do 1T. |
| E26 | `=SOMA(E7:E18)` | Soma o ano sem incluir subtotais trimestrais. |
| D31 | `=SE(E7<=0;"n.d.";(E8-E7)/E7)` | Compara a receita de fevereiro à de janeiro. Em janeiro não há o dezembro anterior. |
| G30 | `=SE(E30=0;"n.d.";F30/E30)` | Mede o atingimento mensal de receita. |
| J30 | `=I30-H30` | Compara o resultado mensal realizado ao orçado. |
| K31 e L31 | `=SOMA(H$30:H31)` e `=SOMA(I$30:I31)` | Acumulam janeiro e fevereiro. Quando copiadas, o começo fica fixo e o fim avança. |
| M31 | `=SE(K31<=0;"n.d.";L31/K31)` | Compara o resultado acumulado à meta acumulada positiva. |

### Comparação e classificação

Na aba Análise de Desvios, C4 e E4 leem o período e a área do painel. O PROCV de D7 encontra a linha do trimestre ou do ano e devolve a quarta coluna do intervalo B:M, que é a receita. C7 faz a mesma busca no orçamento.

~~~excel
=PROCV($C$4;'DRE Gerencial Simplificada'!$B$22:$M$26;4;FALSO)
~~~

| Célula | Fórmula | Motivo |
|---|---|---|
| E7 | `=D7-C7` | Desvio de receita em reais. |
| F7 | `=SE(C7<=0;"n.d.";(D7-C7)/C7)` | Desvio relativo ao plano. |
| G7 e G8 | `=E7` e `=-E8` | Mantém o sinal de receita e inverte o de pessoal. |
| H7 | `=SE(G7="n.d.";"n.d.";SE(G7>0;"Favorável";SE(G7<0;"Desfavorável";"Em linha")))` | Classifica o efeito econômico. |
| I13 | `=SE(C13<=0;"n.d.";D13/C13)` | Calcula o percentual da meta de resultado. |
| E14 | `=SE(OU(C7=0;D7=0);"n.d.";(D14-C14)*100)` | Converte a diferença de margens para pontos percentuais. |
| E22 | `=SE($D$24=0;"n.d.";D22/$D$24)` | Mede a participação de ECM na receita da divisão. |
| K30 | `=SE(C30=0;"n.d.";ARRED(I30-G30-H30;2))` | Testa a decomposição de ECM. ARRED elimina resíduos abaixo de um centavo. |
| C45 | `=ARRED((SOMA(C38:C43)-C44)*1000000;2)` | Reconcilia a cascata e devolve a diferença em reais. |

Nas linhas 21 a 24, os SOMASES filtram área e trimestre. Para somar os gastos de cada área, a fórmula reúne quatro SOMASES, um por categoria. As colunas H e I subtraem os gastos das receitas, J compara os resultados e K divide resultado realizado por receita realizada.

### Onde entra a composição das operações

Em ECM, use a linha 30 do quadro de volume e a linha 22 do quadro de áreas. O plano previa 24 operações com média de R$ 1.550.000. O realizado foi de 19 operações com receita de R$ 28.820.000.

1. **Volume em G30** usa `=SE(C30=0;"n.d.";(D30-C30)*E30)`. Cinco operações a menos ao honorário orçado retiram R$ 7.750.000.
2. **Honorário em H30** usa `=SE(C30=0;"n.d.";D22-D30*E30)`. A receita de R$ 28.820.000 ficou R$ 630.000 abaixo do que 19 operações renderiam ao preço médio previsto.
3. **Conciliação em I30** usa `=D22-C22`. A soma dos dois fatores explica os R$ 8.380.000 de receita a menos. A economia de R$ 296.000 reduz o desvio do resultado para R$ 8.084.000 negativos.

Essa ordem atribui a interação entre volume e honorário ao segundo efeito. A soma das diferenças de quantidade é zero na divisão, mas a soma dos efeitos em reais é negativa, porque cada área tem uma média diferente. O termo “honorário” inclui mudanças no porte e no tipo de transação dentro de cada área. Sem os contratos individuais, não se pode concluir que a tabela de preços mudou.

### Cartões e dados dos gráficos

O cartão de resultado em N7 usa `='Análise de Desvios'!D13/1000000`. A divisão apenas muda a escala para milhões. Percentuais continuam em sua escala original. Os cartões da linha 8 trazem desvios brutos, por isso um valor positivo em despesas aparece como desfavorável. As cores mudam por formatação condicional.

A cascata lê Dashboard!B39:C46, que reproduz Análise de Desvios!B37:C44. O primeiro valor é o resultado orçado. Depois aparecem os efeitos de receita e das quatro despesas. O último valor é o resultado realizado. Somar a linha de despesas totais novamente duplicaria os gastos.

## 5. Como interpretar cada gráfico

| Gráfico | Intervalos na aba Análise de Desvios | Leitura sugerida |
|---|---|---|
| Receita mensal | B49:D60 | Compare as duas colunas do mesmo mês. Em maio, a receita ficou R$ 7,605 milhões abaixo da meta. |
| Resultado mensal | B49:B60 e E49:F60 | Procure cruzamentos das linhas e do zero. Em maio, o realizado ficou negativo. A partir de setembro superou o plano em todos os meses restantes. |
| Despesas | E38:F41 | Compare o tamanho de cada categoria dentro do gasto total. Uma despesa grande pode estar dentro do orçamento. Confira a coluna G do quadro de desvios. |
| Receita por área | H38:I40 | Identifique a área que gera mais honorários. M&A tem a maior receita, mas DCM apresentou o melhor desvio de resultado. |
| Cascata | B38:C44 | Leia do valor orçado até o realizado. Uma redução de despesas eleva o resultado. Uma perda de receita o reduz. |

Os gráficos mensais seguem a área e mantêm todo o ano para mostrar a trajetória. A comparação por área segue somente o período. Os demais gráficos e cartões seguem ambos os seletores.

## 6. Roteiro para entrevista

Use este exemplo depois de praticar no arquivo. Adapte a fala à sua participação real e explique o uso de automação e assistência de IA se perguntarem.

> Este é um estudo acadêmico com dados fictícios de uma divisão de Investment Banking. A pergunta foi por que o resultado ficou abaixo do orçamento mesmo com as 149 operações previstas. No Excel, comparei o volume e os honorários de cada área. O ganho de seis operações em DCM compensou a quantidade que faltou em M&A e ECM, mas os honorários orçados de DCM eram menores. A receita ficou R$ 3,42 milhões abaixo do plano. Somando o excesso de despesas, faltaram R$ 5,628 milhões de resultado. Eu começaria investigando os fechamentos de ECM e os gastos de pessoal e tecnologia.

**Demonstração de dois minutos.** Mostre o ano no painel, depois selecione 2T e ECM. Leia a queda de receita de R$ 8,090 milhões e a economia de R$ 516 mil. Mostre que R$ 4,858 milhões orçados menos R$ 8,090 milhões mais R$ 516 mil levam a um prejuízo de R$ 2,716 milhões. Volte para Ano e Todas, abra a linha 30 da análise e mostre o fechamento em zero na coluna K.

**Exercício para praticar.** Em uma cópia, aumente a receita de DCM em dezembro, I41 da base, em R$ 100 mil. Mantendo os custos, o resultado anual deve passar para R$ 79.416.000. A tabela dinâmica depende de Atualizar Tudo. Descarte a cópia após o exercício. O teste isola uma variável e não presume que os custos permaneceriam fixos em uma previsão real.

## 7. Quinze perguntas técnicas de entrevista

### 1. O que você verifica antes de comparar orçado e realizado?
Confiro período, área, unidade, competência e duplicidades. O caso precisa ter 36 chaves únicas. Uma importação repetida de maio aumentaria receitas e despesas indevidamente.

### 2. Por que usar SOMASES e PROCV no mesmo modelo?
SOMASES agrega várias linhas que atendem aos critérios. PROCV traz um valor de uma linha única. Buscar janeiro na base com PROCV devolveria só a primeira área encontrada.

### 3. Como 100% do volume gerou apenas 98,15% da receita?
As seis operações adicionais em DCM substituíram em quantidade negócios de maior honorário previsto. A composição custou R$ 5,740 milhões, parcialmente compensados por R$ 2,320 milhões no efeito de honorário médio por área.

### 4. Por que usar o honorário orçado para avaliar o volume?
Ele mantém constante a remuneração por operação, isolando a mudança de quantidade. Avaliar o segundo efeito ao volume realizado garante que a soma reconcilie com o desvio total de receita.

### 5. O que distingue desvio percentual de atingimento?
O desvio mede a distância relativa ao plano. O atingimento mede a parcela entregue. Para orçamento positivo, 93,37% de atingimento equivale a −6,63% de desvio.

### 6. Quando um desvio negativo é bom?
Quando a conta é de custo e a economia não prejudica a entrega. As despesas administrativas ficaram R$ 180 mil abaixo do orçamento e elevaram o resultado na mesma quantia.

### 7. Por que a margem anual não é a média das margens mensais?
Receitas mensais variam. A margem anual pondera cada mês pela receita ao dividir os totais. Sem receita, como em ECM em maio, a margem do mês é indefinida, mas o prejuízo continua no resultado do ano.

### 8. O que fazer quando o denominador é zero ou negativo?
Com denominador zero, sinalizo ausência de base. Para variação e atingimento de resultado com orçamento não positivo, priorizo a diferença em reais. Um percentual calculado sobre prejuízo pode inverter a leitura.

### 9. Como você evita interpretar um mês de recuperação como uma recuperação do ano inteiro?
Comparo o YTD com o orçamento acumulado. O 4T superou a meta em R$ 10,391 milhões, mas o ano terminou R$ 5,628 milhões abaixo.

### 10. Qual foi o pior mês e qual critério você usou?
Maio teve o menor resultado, prejuízo de R$ 683 mil, e o maior desvio desfavorável, R$ 7,280 milhões. Os critérios poderiam apontar meses diferentes se as metas mudassem.

### 11. Qual área foi melhor?
DCM superou a meta de resultado em R$ 4,269 milhões. M&A teve o maior resultado absoluto, R$ 41,547 milhões. Primeiro defino se a pergunta é sobre contribuição ou cumprimento da meta.

### 12. Qual a diferença entre pontos percentuais e variação percentual?
A diferença de 46,05% para 43,81% é 2,24 pontos percentuais. Para calcular uma variação relativa, ainda seria preciso dividir a diferença pela margem inicial.

### 13. Como confirmar se o desvio de ECM decorreu de adiamentos?
Eu solicitaria a lista de mandatos, datas previstas e efetivas, status e motivo. A base agregada comprova que houve menos fechamentos. Não permite distinguir atrasos, cancelamentos ou perda comercial.

### 14. Por que a tabela dinâmica pode divergir das fórmulas?
A tabela dinâmica pode estar desatualizada ou filtrada por mês. Verificaria a fonte BaseIB, atualizaria tudo, limparia filtros e compararia a mesma abrangência com o painel.

### 15. Que melhoria você priorizaria com mais dados?
Incluiria uma lista de operações com etapa, honorário esperado, responsável e data prevista. Compararia o previsto com o realizado a cada fechamento para melhorar o forecast e manteria o orçamento original para avaliação.

## 8. Checklist de domínio

Conseguiu explicar o efeito de volume sem decorar os números? Sabe localizar um erro de sinal na cascata? Consegue reconstruir o SOMASES de janeiro, alterar os dois filtros e justificar a ausência de margem em ECM em maio? Se uma resposta ainda for difícil, refaça apenas esse cálculo em uma cópia e compare com o [inventário de fórmulas](Formulas.md).
