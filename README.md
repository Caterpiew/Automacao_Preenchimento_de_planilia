# Versão executável (v10 portátil)

Empacotamento da v10 para abrir direto no navegador com um clique, sem janela do CMD.

## O que vem no pacote
- `launcher.py`: sobe o Streamlit em uma porta livre (a partir da `8501`) e abre o navegador.
- `Iniciar_Conciliador.vbs`: abre o programa sem mostrar terminal; cria a `.venv` e instala as dependências se ainda não existirem.
- `Gerar_Executavel_Portatil.bat`: compila a pasta `dist\ConciliadorBase\` com `ConciliadorBase.exe` via PyInstaller para rodar em computadores sem Python.

## Como usar
1. Coloque `.env` e `credentials.json` na mesma pasta dos arquivos.
2. Para abrir neste computador, dê duplo clique em `Iniciar_Conciliador.vbs`.
3. Para enviar a outros computadores sem Python, rode `Gerar_Executavel_Portatil.bat`, confira se `.env` e `credentials.json` estão dentro de `dist\ConciliadorBase\`, compacte essa pasta e envie. No destino, basta clicar em `ConciliadorBase.exe`.
