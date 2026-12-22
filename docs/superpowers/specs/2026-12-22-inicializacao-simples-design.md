# Inicialização simples (mudança pequena)

**Objetivo:** abrir a Central com um único arquivo, sem passos manuais.
**Desenho aprovado:** `ABRIR.bat` instala o Python se faltar (winget), instala as
bibliotecas, cria o atalho na primeira vez e abre o app. `INSTALAR_TUDO.bat` e
`CRIAR_ATALHO.bat` saem; mensagens e ajuda citam só `ABRIR.bat`.
**Fora do escopo:** tela Início, etiquetas, impressão.
**Abordagens:** (A) um `.bat` que faz tudo, escolhida: muda pouco e não exige
empacotar; (B) `.exe` com PyInstaller: dispensa Python, mas exige gerar em Windows
a cada atualização.
**Limite:** a instalação precisa de internet; o teste final é num PC com Windows.
