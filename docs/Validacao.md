# Validação do projeto

Todos os números se referem ao cenário fictício de 2025. A entrega foi verificada no Excel e no PowerPoint para Windows. As alterações de teste foram descartadas.

## O que foi testado

| Teste | Resultado |
|---|---|
| Origem e integridade | 36 combinações distintas de mês e área. As 432 entradas numéricas do CSV correspondem às colunas F a Q do Excel. |
| Fórmulas | Recálculo completo no Excel, sete abas e 882 fórmulas no arquivo salvo. Nenhuma célula com erro registrado. Inventário extraído em português. |
| Orçamento e DRE | Confronto dos valores mensais de cada área e da divisão com agregações do CSV. Conferência de totais trimestrais, anuais, margens, MoM e YTD. |
| Filtros | Teste dos cinco períodos e quatro opções de área, num total de 20 combinações. As listas de validação existem em C4 e I4. Os testes alteraram os valores dessas células via automação do Excel. |
| Gráficos | Comparação ponto a ponto das séries de receita, resultado, gastos e áreas com as respectivas células. Na cascata nativa, verificação da fonte, dos totais, do fechamento e da renderização no consolidado e no 2T de ECM. |
| Filtros independentes | A tabela dinâmica confirmou R$ 181.050.000 no ano e R$ 7.215.000 em maio. O filtro da tabela BaseIB para DCM retornou R$ 67.610.000 de receita realizada. |
| Casos especiais | ECM em maio possui zero operação e receita zero. O mês seguinte fica sem base para MoM. Um campo numérico vazio e uma chave repetida acionaram o aviso de revisão. |
| Sensibilidade | Aumentar a receita de dezembro em R$ 100 mil, sem alterar os custos, elevou o resultado anual de R$ 79.316.000 para R$ 79.416.000. |
| Apresentação | Cinco slides abertos e renderizados no PowerPoint. Em uma cópia, os três gráficos conservaram mudanças de tamanho e legenda após salvar e reabrir. As três bases incorporadas e os 20 valores dos gráficos foram comparados com o Excel. |
| Documentos | Conferência dos principais números entre texto dos slides, Excel e README. Verificação dos links relativos e das 15 questões do guia. |
| Visual | Inspeção das sete abas durante a criação, do painel exportado pelo Excel em dois recortes, da tabela dinâmica e dos cinco slides. |

## Controles para repetir à mão

- **Análise de Desvios, C45** deve indicar 0,00. Em R$ milhões, a ponte anual é 84,944 − 3,420 − 1,408 + 0,180 − 1,100 + 0,120 = 79,316.
- **Análise de Desvios, K29:K32** deve indicar 0,00. Na divisão, −5,740 + 2,320 = −3,420 em R$ milhões.
- **DRE, K26 e L41** devem coincidir no fechamento anual. A margem usa K26 dividido por E26.
- **Dashboard, 2T e ECM** deve mostrar R$ 2,760 milhões de receita e prejuízo de R$ 2,716 milhões. O sinal da economia de custos deve ser favorável.

## Limites

O modelo considera o calendário de 2025 e 36 registros. Uma ampliação para outras áreas ou exercícios exige revisão dos intervalos, do calendário, dos filtros, das validações e dos gráficos. Mantenha a estrutura original ao fazer simulações. As verificações não substituem uma auditoria de dados.

O painel e as fórmulas funcionam sem macros ou scripts. Para refletir alterações na tabela dinâmica, use Dados > Atualizar Tudo. O PowerPoint, o CSV, a documentação e as imagens são registros da versão inicial. Os gráficos do PowerPoint possuem dados próprios e não se atualizam com o Excel.

O formato foi testado no Microsoft Office para Windows em português brasileiro. Outros aplicativos e versões podem exibir diferenças, especialmente na cascata, nas tabelas dinâmicas e na formatação numérica. Os arredondamentos de apresentação não alteram o resultado calculado. Não houve validação em Google Sheets, LibreOffice ou dispositivos móveis.
