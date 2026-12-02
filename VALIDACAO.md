# Validação

Última verificação: 02/12/2026, Windows, Google Chrome 158.0.4370.45.

## Resultado automatizado

`python test_suite.py <pasta_do_projeto> <pasta_de_saida> <pasta_com_arquivos_de_teste>` — **60/60 aprovados**, sem erros de JavaScript.

A bateria cobre batidas e cálculo de jornada, importação CSV/XLSX e validações, exportação CSV/XLSX/PDF e backup/restore, CNPJ, proteção contra HTML injetado, navegação, temas, acessibilidade, telas móveis e relatórios de duas páginas.

Os arquivos de entrada e saída usados pela bateria ficam nas pastas locais `testdata/` e `test-output/`, ignoradas pelo Git; não são distribuídos para evitar publicar registros ou dados pessoais.

## Verificação da primeira abertura e imagens

- Em um perfil de navegador limpo, o setup inicial apareceu no passo 1, sem perfil ou registros pré-preenchidos.
- Foram capturadas quatro telas (setup, Hoje, Registros e Ajuda e links) em um contexto isolado com dados fictícios; nenhuma captura contém registros reais.
- O layout já validado anteriormente não apresenta rolagem horizontal em 70 combinações de largura, tema e tela; os alvos de toque móveis medem pelo menos 40 px.
