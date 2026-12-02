# Controle de Horas RM

Ferramenta gratuita para controle individual de horas de trabalho por profissionais PJ. Funciona localmente no navegador, sem servidor, conta ou sincronização. O projeto não traz registros nem perfil pré-preenchidos. Em um perfil de navegador sem configuração anterior, o setup inicial é exibido automaticamente.

> **Uso individual e local.** Os dados ficam no armazenamento do navegador deste computador e não são enviados pelo aplicativo. Esse armazenamento não é criptografado pelo app; use um perfil do Windows/navegador protegido e faça backups em local seguro.

## Capturas de tela

As imagens usam dados fictícios apenas para demonstrar a interface.

| Setup inicial | Controle de ponto | Registros |
|---|---|---|
| ![Setup inicial](docs/screenshots/setup-inicial.png) | ![Tela de controle de ponto](docs/screenshots/controle-de-ponto.png) | ![Tela de registros](docs/screenshots/registros.png) |

| Ajuda e links |
|---|
| ![Menu de ajuda](docs/screenshots/ajuda-e-links.png) |

## Instalação rápida no Windows

1. Baixe o ZIP do repositório pelo botão **Code → Download ZIP** e extraia a pasta.
2. Recomendado: crie/use `%LOCALAPPDATA%\Controle de Ponto` (normalmente dentro da pasta pessoal do Windows) e extraia os arquivos nessa pasta. Alternativamente, use `C:\Controle de Ponto`, desde que sua conta tenha permissão de gravação. Evite computadores/pastas compartilhados e pastas sincronizadas com nuvem.
3. Abra `index.html` no Edge ou Chrome. Na primeira abertura, o setup inicial será exibido.
4. Opcional: crie um atalho na Área de Trabalho conforme as instruções abaixo.

Mantenha os arquivos do aplicativo juntos e no mesmo caminho. Abra sempre com o mesmo navegador e perfil do Windows: os dados ficam no armazenamento local desse navegador e não acompanham automaticamente uma mudança de computador, perfil ou cópia da pasta.

### Criar o atalho opcional

O arquivo `.bat` **não é distribuído nem publicado neste repositório**. Para criá-lo no seu computador:

1. Abra o Bloco de Notas e cole o conteúdo abaixo.
2. Use **Arquivo → Salvar como** na pasta do aplicativo. Em **Tipo**, escolha **Todos os arquivos** e salve como `Criar Atalho no Desktop.bat` (confirme que não terminou em `.bat.txt`).
3. Dê dois cliques no `.bat`. Ele cria um atalho de Internet na Área de Trabalho apontando para o `index.html` ao lado do próprio arquivo.

```bat
@echo off
set "APP=%~dp0index.html"
set "LNK=%USERPROFILE%\Desktop\Controle de Horas RM.url"
>"%LNK%" echo [InternetShortcut]
>>"%LNK%" echo URL=file:///%APP:\=/%
>>"%LNK%" echo IconFile=%SystemRoot%\System32\shell32.dll
>>"%LNK%" echo IconIndex=167
echo Atalho criado na Area de Trabalho.
pause
```

Se o Windows redirecionar sua Área de Trabalho para outro local, abra `index.html` diretamente ou ajuste o caminho `%USERPROFILE%\Desktop` no arquivo local.

## O que oferece

- Registro de jornada em quatro batidas e lançamento/edição manual.
- Consultas por dia, semana, quinzena, mês e ano; exportação em CSV/Excel e relatório mensal em PDF.
- Importação de planilhas XLSX/CSV, backup e restauração JSON.
- Clientes/projetos, horas adicionais, feriados nacionais, temas claro/escuro e layout móvel.
- Setup inicial para configurar o perfil e começar do zero ou importar dados.

## Documentação

- [Configuração e instalação no Windows](docs/CONFIGURACAO.md)
- [Orientações para o setup inicial](docs/SETUP_INICIAL.md)
- [Termos de uso e limites](docs/TERMOS_DE_USO.md)
- [Validação funcional](VALIDACAO.md)
- [Histórico de versões](CHANGELOG.md)

## Dados e privacidade

O aplicativo grava os dados no `localStorage` do navegador. Não há servidor, login, sincronização ou envio automático. O navegador pode remover esses dados quando o usuário limpa os dados do site/arquivos; o aplicativo não substitui um backup. Os arquivos exportados (backup, CSV, XLSX e PDF) ficam sob o controle de quem os salvar.

Os diretórios locais `testdata/` e `test-output/`, que podem conter planilhas, relatórios, capturas e dados de validação, são ignorados pelo Git e não fazem parte da distribuição. Não coloque dados reais de ponto, CNPJ, backups ou exportações neste repositório.

## Atalhos de teclado

- `P`: registrar a próxima batida.
- `N`: novo registro manual.
- `R`: abrir o relatório mensal.
