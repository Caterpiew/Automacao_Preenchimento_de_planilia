# v2

Aplicação local em Python e Streamlit que lê o PDF do portal de monitoramento e compara os veículos com a planilha do Google Sheets.

## O que faz
- Extrai placas, associações e datas do PDF.
- Identifica entradas novas e saídas comparando com a aba principal.
- Mantém as fórmulas existentes e permite baixar o resumo em Excel.

## Como rodar
```bash
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
streamlit run app.py
```
