# Inicialização simples: plano
Spec: ../specs/2026-12-22-inicializacao-simples-design.md

1. Teste `Encanta_Cliente/testes/test_inicializacao.py` (falha antes, passa depois):
   só `ABRIR.bat` na raiz; nenhuma citação aos `.bat` removidos; CRLF; todo `goto` tem rótulo.
2. `ABRIR.bat`: Python via winget se faltar; `venv --clear`; atalho na primeira
   abertura (e se a pasta mudar); janela visível se precisar instalar pelo atalho.
3. Remover `INSTALAR_TUDO.bat` e `CRIAR_ATALHO.bat`; atualizar mensagens e ajuda.

Riscos: PC sem winget (abre a página do Python); sem internet (mensagem e pausa);
pasta com espaços; falha no atalho não pode impedir a abertura.
