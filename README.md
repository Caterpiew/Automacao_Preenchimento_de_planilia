# v1

Primeiro protótipo do conciliador de base em Python, focado em extrair dados iniciais do PDF e comparar com a planilha.

## O que faz
- Leitura básica de placas e nomes de associação do relatório.
- Conferência manual inicial contra a base antes da separação por seções da v2.
- Geração de saída simples para revisão.

## Como rodar
```bash
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
streamlit run app.py
```
