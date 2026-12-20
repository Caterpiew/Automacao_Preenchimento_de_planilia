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

## Histórico de versões
Acompanhe a evolução completa do projeto (`v1.0.0` até `v10.0.0` e a versão portátil `v10.1.0`) no [CHANGELOG.md](CHANGELOG.md) ou na aba [Releases](https://github.com/Caterpiew/Automacao_Preenchimento_de_planilia/releases).
