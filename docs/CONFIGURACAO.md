# Configuração no Windows

## Requisitos

- Windows com Microsoft Edge ou Google Chrome atualizado.
- Não é necessário Python, Node.js, servidor web ou acesso à internet para registrar ponto. A internet só é necessária para abrir links externos da tela de ajuda.

## Instalar

1. No GitHub, abra o repositório e selecione **Code → Download ZIP**.
2. Extraia o ZIP. Não execute a aplicação dentro do ZIP compactado.
3. Coloque a pasta em um local de acesso restrito à sua conta:
   - **Recomendado:** `%LOCALAPPDATA%\Controle de Ponto` (por exemplo, `C:\Users\<seu usuário>\AppData\Local\Controle de Ponto`).
   - **Alternativa:** `C:\Controle de Ponto`, se sua conta tiver permissão para criar e gravar nessa pasta.
4. Abra `index.html` com Edge ou Chrome. Autorize a abertura do arquivo local se o navegador perguntar.
5. Ao primeiro uso sem dados salvos, o setup inicial aparece automaticamente.

Evite `C:\Windows`, `C:\Program Files`, pastas públicas/compartilhadas e locais sincronizados com nuvem quando isso puder expor dados. Não compartilhe o perfil do navegador com outras pessoas.

## Atalho opcional

O repositório não inclui `.bat`. Se quiser um atalho na Área de Trabalho, crie manualmente o arquivo `Criar Atalho no Desktop.bat` conforme o passo a passo e o conteúdo em [README.md](../README.md#criar-o-atalho-opcional). Salve-o na pasta extraída, ao lado de `index.html`, e só então execute-o. O arquivo cria um atalho local e não instala software.

## Armazenamento e backups

- Os dados do perfil e os registros são gravados no armazenamento local do navegador usado para abrir o arquivo.
- Use sempre o mesmo navegador, perfil do Windows e caminho da aplicação. Mover a pasta, mudar de perfil, limpar dados do navegador ou reinstalá-lo pode impedir o acesso aos dados salvos.
- Em **Dados e backup**, gere um backup JSON e guarde-o em uma pasta protegida. Backups e exportações podem conter informações pessoais e de trabalho; não os envie para este repositório.
- Para começar do zero, use **Ajustes → Restaurar padrões** e leia a confirmação antes de apagar. Essa ação apaga os dados do aplicativo nesse navegador; arquivos de backup/exportados separadamente não são apagados.
