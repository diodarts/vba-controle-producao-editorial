# Automação de Controle e Métricas de Produção Editorial (VBA)

Macro desenvolvida em **Visual Basic for Applications (VBA)** para Microsoft Excel destinada ao acompanhamento de produtividade, contabilização de páginas diagramadas e monitoramento de prazos em equipes editoriais.

## Problema Resolvido
O controle manual de volume de páginas fechadas e cumprimento de cronogramas em planilhas extensas gera lentidão no fechamento mensal de indicadores. Esta rotina automatiza a apuração de resultados e a geração de relatórios gerenciais.

## Funcionalidades
- Leitura automatizada dos registros da aba `Producao_Diaria`.
- Comparação automática entre data prevista e data efetiva de entrega.
- Geração dinâmica da aba `Resumo_Gerencial` com totalização de páginas e indicadores de pontualidade.

## Tecnologias Utilizadas
- Microsoft Excel
- VBA (Visual Basic for Applications)

## Como Usar
1. No Excel, abra o editor VBA (**Alt+F11**) → **Arquivo → Importar arquivo** → selecione `ConsolidarMetricasProducao.bas`.
2. Garanta a aba `Producao_Diaria` com as colunas: A = Material/Projeto, B = Responsável, C = Páginas, D = Data prevista, E = Data de entrega.
3. Execute a macro `GerarResumoProducaoEditorial` (**Alt+F8**).

## Autor
**Diego Rodrigo Silva Viana**
