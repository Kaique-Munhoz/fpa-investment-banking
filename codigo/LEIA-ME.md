# Código de geração e testes

Os scripts são opcionais. Os arquivos prontos funcionam sem executar código. A simulação usa premissas explícitas e determinísticas, sem sorteios. O README e o guia de estudos são textos editoriais em Markdown, com valores correspondentes ao cenário original.

## Verificação independente

Na raiz do projeto extraído, com Python 3.10 ou mais recente, rode `python codigo/conferir.py`. Esse teste usa apenas a biblioteca padrão para conferir os arquivos já entregues. Se a biblioteca estiver configurada para ignorar asserções, execute sem a opção `-O`.

## Geração original

O ambiente de criação usou Windows, PowerShell 7, Microsoft Excel e PowerPoint para computador em português do Brasil, Node.js 24, Python e a biblioteca `@oai/artifact-tool` do ambiente Codex. A finalização do PowerPoint requer os utilitários da habilidade Presentations do mesmo ambiente. A distribuição não inclui essas dependências proprietárias. Para exportar imagens, o Python precisa de pypdfium2 e Pillow. Não é necessário instalar essas ferramentas para usar o Excel ou consultar os scripts.

Copie os scripts para uma pasta de trabalho vazia antes de executar. Mantenha os scripts juntos nessa pasta e execute os comandos a partir dela. Aponte `RUNTIME_NODE_MODULES` para o diretório de módulos que contém `@oai/artifact-tool`, `PYTHON_EXE` para o Python do ambiente e `PPT_SKILL` para a pasta da habilidade Presentations que contém `container_tools`. Use um diretório novo por execução, pois alguns arquivos de trabalho têm nomes fixos e o finalizador recusa um destino já existente.

~~~powershell
New-Item -ItemType Junction -Path node_modules -Target $env:RUNTIME_NODE_MODULES
node dados.mjs
node modelo.mjs
./excel.ps1
./testes.ps1
./formulas.ps1
& $env:PYTHON_EXE previa.py
node slides.mjs pronto/resumo2.pptx
./ver_slides.ps1 pronto/resumo2.pptx
~~~

| Arquivo | Função |
|---|---|
| `dados.mjs` | Define volumes, honorários, gastos e o calendário. Exporta Base_2025.csv e calcula controles independentes. Os parâmetros monetários do gerador estão em milhares e são multiplicados por mil antes da exportação. |
| `modelo.mjs` | Cria o modelo intermediário modelo.xlsx com estilos, fórmulas, filtros e quatro gráficos. Com `PREVIA=1`, salva imagens intermediárias para inspeção. |
| `excel.ps1` | Usa o Excel para completar a tabela dinâmica e a cascata nativa, configurar a impressão e salvar FPA_2025.xlsx. Também exporta a visão anual do painel. |
| `testes.ps1` | Abre o Excel em modo somente leitura, compara o conteúdo com o CSV, testa os filtros, exporta o painel de ECM e descarta as edições. |
| `formulas.ps1` | Lê FormulaLocal no Excel e gera Formulas.md. |
| `previa.py` | Renderiza as páginas exportadas pelo Excel. painel.png e critico.png correspondem a Dashboard.png e ECM_2T.png no repositório. |
| `slides.mjs` | Lê o mesmo cenário, cria o PowerPoint e finaliza os dados editáveis dos gráficos. O arquivo em pronto corresponde a Resumo_2025.pptx. Sem os utilitários, gera apenas um rascunho. |
| `ver_slides.ps1` | Exporta os slides no PowerPoint e valida alterações feitas em uma cópia chamada teste.pptx. |
| `conferir.py` | Confere o pacote entregue, inclusive os arquivos incorporados nos gráficos. |

## Premissas do cenário

Os honorários orçados de M&A, ECM e DCM são respectivamente R$ 2.250 mil, R$ 1.550 mil e R$ 710 mil por fechamento. A receita de cada linha é o volume multiplicado pelo honorário médio. Os volumes e as médias realizadas por área estão nas três matrizes de `cenarios`.

Pessoal orçado combina um valor fixo por área e 12% da receita prevista. O realizado inclui um ajuste fixo por área, 8% do desvio de receita e um adicional no último trimestre. A administração oscila com o mês. Tecnologia tem acréscimo maior de abril a julho. Outros custos acompanham parcialmente o volume. Os arredondamentos do gerador ocorrem em milhares de reais. Essas regras criam o exercício e não demonstram causas econômicas em uma instituição.

Ao mudar as premissas, revise as narrativas e os controles que usam valores do cenário original. O Excel atualiza os indicadores por fórmula, enquanto os textos dos slides e da documentação precisam de uma nova análise.
