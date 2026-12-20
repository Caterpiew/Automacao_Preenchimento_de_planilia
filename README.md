# v7

Transição para histórico por abas datadas.

## O que mudou
- O programa passou a ler a aba datada mais recente (`DD/MM/AAAA`) e mantê-la intacta como backup.
- Criação de uma nova aba com a data atual para receber as alterações.
- Baixa automática de veículos com status Retirada agendada que não estão mais na base.

## Como rodar
```bash
pip install -r requirements.txt
streamlit run app.py
```
