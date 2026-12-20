from __future__ import annotations

from datetime import datetime
from io import BytesIO
from typing import BinaryIO

import gspread
import openpyxl
import pandas as pd

from config import (
    AUTO_RETIRADA_ASSOCIATIONS,
    CONTACTS_WORKSHEET,
    FORMULA_SEP,
    GOOGLE_CREDENTIALS_PATH,
    MAIN_WORKSHEET,
    SPREADSHEET_ID,
)


def _open_spreadsheet() -> gspread.Spreadsheet:
    if not SPREADSHEET_ID:
        raise ValueError("SPREADSHEET_ID não configurado no arquivo .env.")
    gc = gspread.service_account(filename=GOOGLE_CREDENTIALS_PATH)
    return gc.open_by_key(SPREADSHEET_ID)


def load_sheet_data() -> tuple[pd.DataFrame, dict[str, str], int]:
    """Lê a aba principal e Contatos_Associacoes do Google Sheets."""
    sh = _open_spreadsheet()
    ws_main = sh.worksheet(MAIN_WORKSHEET)
    ws_contacts = sh.worksheet(CONTACTS_WORKSHEET)

    contact_values = ws_contacts.get_all_values()
    contacts: dict[str, str] = {}
    for row in contact_values[1:]:
        if row and row[0].strip():
            assoc = row[0].strip().upper()
            email = row[1].strip() if len(row) > 1 else ""
            contacts[assoc] = email

    main_values = ws_main.get_all_values()
    headers = main_values[0][:9]
    records = []
    last_data_row = 1

    for idx, row in enumerate(main_values[1:], start=2):
        padded = row[:9] + [""] * max(0, 9 - len(row))
        if any(cell.strip() for cell in padded[:6]):
            rec = dict(zip(headers, padded))
            rec["excel_row"] = idx
            records.append(rec)
            last_data_row = idx

    return pd.DataFrame(records), contacts, last_data_row


def load_local_excel_data(xlsx_file: BinaryIO) -> tuple[pd.DataFrame, dict[str, str], int]:
    """Modo offline/teste: lê a planilha a partir de um arquivo .xlsx local."""
    wb = openpyxl.load_workbook(xlsx_file, data_only=True)
    ws_main = wb[MAIN_WORKSHEET] if MAIN_WORKSHEET in wb.sheetnames else wb.active
    contacts: dict[str, str] = {}

    if CONTACTS_WORKSHEET in wb.sheetnames:
        ws_contacts = wb[CONTACTS_WORKSHEET]
        for r in range(2, ws_contacts.max_row + 1):
            a = ws_contacts.cell(r, 1).value
            b = ws_contacts.cell(r, 2).value
            if a and str(a).strip():
                contacts[str(a).strip().upper()] = str(b).strip() if b else ""

    headers = [str(ws_main.cell(1, c).value or f"Col{c}") for c in range(1, 10)]
    records = []
    last_data_row = 1

    for r in range(2, ws_main.max_row + 1):
        vals = [ws_main.cell(r, c).value for c in range(1, 10)]
        if any(v is not None and str(v).strip() != "" for v in vals[:6]):
            formatted = []
            for v in vals:
                if hasattr(v, "strftime"):
                    formatted.append(v.strftime("%d/%m/%Y"))
                elif v is None:
                    formatted.append("")
                else:
                    formatted.append(str(v))
            rec = dict(zip(headers, formatted))
            rec["excel_row"] = r
            records.append(rec)
            last_data_row = r

    return pd.DataFrame(records), contacts, last_data_row


def export_preview_excel(
    df_novas: pd.DataFrame,
    df_saidas: pd.DataFrame,
    df_agend_todos: pd.DataFrame,
) -> bytes:
    """Gera um arquivo .xlsx em memória com a prévia das alterações para conferência/backup."""
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        (df_novas if not df_novas.empty else pd.DataFrame(columns=["Sem novas entradas"])).to_excel(
            writer, sheet_name="Novas_Entradas", index=False
        )
        (df_saidas if not df_saidas.empty else pd.DataFrame(columns=["Sem saídas"])).to_excel(
            writer, sheet_name="Retirados_da_Base", index=False
        )
        (
            df_agend_todos
            if not df_agend_todos.empty
            else pd.DataFrame(columns=["Sem agendados na planilha"])
        ).to_excel(writer, sheet_name="Retiradas_Agendadas", index=False)
    buf.seek(0)
    return buf.getvalue()


def _build_situacao_formula(row_idx: int, default_else: str = "") -> str:
    conds = f"{FORMULA_SEP} ".join(
        f'TRIM(B{row_idx})="{assoc}"' for assoc in AUTO_RETIRADA_ASSOCIATIONS
    )
    return (
        f'=IF(OR({conds}){FORMULA_SEP} '
        f'"Associação responsável pela retirada"{FORMULA_SEP} "{default_else}")'
    )


def apply_changes_to_sheets(
    df_novas: pd.DataFrame,
    df_saidas: pd.DataFrame,
    df_agend_exist: pd.DataFrame,
    last_data_row: int,
    create_backup: bool = True,
    situacao_default_else: str = "",
) -> dict[str, str | int]:
    """Aplica alterações cirurgicamente no Google Sheets via batch_update."""
    sh = _open_spreadsheet()
    ws = sh.worksheet(MAIN_WORKSHEET)

    backup_name = ""
    if create_backup:
        backup_name = f"Backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
        sh.duplicate_sheet(source_sheet_id=ws.id, new_sheet_name=backup_name)

    batch_payload: list[dict] = []

    # 1. Saídas: altera APENAS a coluna D (Status)
    saidas_count = 0
    if not df_saidas.empty:
        selected = df_saidas[df_saidas["Aplicar"] == True]
        for _, row in selected.iterrows():
            batch_payload.append(
                {"range": f"D{int(row['Linha'])}", "values": [["Retirado da base"]]}
            )
            saidas_count += 1

    # 2. Agendados em linhas existentes: altera APENAS a coluna D (Status)
    agend_exist_count = 0
    if not df_agend_exist.empty:
        selected = df_agend_exist[df_agend_exist["Aplicar"] == True]
        for _, row in selected.iterrows():
            batch_payload.append(
                {"range": f"D{int(row['Linha'])}", "values": [["Retirada agendada"]]}
            )
            agend_exist_count += 1

    # 3. Novas entradas: adiciona a partir de last_data_row + 1
    novas_selected = (
        df_novas[df_novas["Aplicar"] == True].reset_index(drop=True)
        if not df_novas.empty
        else pd.DataFrame()
    )
    novas_count = len(novas_selected)

    start_row = last_data_row + 1
    end_row = start_row + novas_count - 1

    if novas_count > 0:
        if ws.row_count < end_row:
            ws.add_rows(end_row - ws.row_count + 10)

        new_rows_values = []
        for offset, row in novas_selected.iterrows():
            r_idx = start_row + offset
            new_rows_values.append(
                [
                    row["Placa"],
                    row["Associação"],
                    _build_situacao_formula(r_idx, default_else=situacao_default_else),
                    row["Status"],
                    row["Sistema"],
                    row["Data envio base"],
                ]
            )

        batch_payload.append(
            {"range": f"A{start_row}:F{end_row}", "values": new_rows_values}
        )

    if batch_payload:
        ws.batch_update(batch_payload, value_input_option="USER_ENTERED")

    # 4. Propaga formatação (A:I) e fórmulas (G:I) da última linha existente para as novas
    if novas_count > 0:
        src_idx = last_data_row - 1
        dst_start_idx = start_row - 1
        dst_end_idx = end_row

        sh.batch_update(
            {
                "requests": [
                    {
                        "copyPaste": {
                            "source": {
                                "sheetId": ws.id,
                                "startRowIndex": src_idx,
                                "endRowIndex": src_idx + 1,
                                "startColumnIndex": 0,
                                "endColumnIndex": 9,
                            },
                            "destination": {
                                "sheetId": ws.id,
                                "startRowIndex": dst_start_idx,
                                "endRowIndex": dst_end_idx,
                                "startColumnIndex": 0,
                                "endColumnIndex": 9,
                            },
                            "pasteType": "PASTE_FORMAT",
                        }
                    },
                    {
                        "copyPaste": {
                            "source": {
                                "sheetId": ws.id,
                                "startRowIndex": src_idx,
                                "endRowIndex": src_idx + 1,
                                "startColumnIndex": 6,
                                "endColumnIndex": 9,
                            },
                            "destination": {
                                "sheetId": ws.id,
                                "startRowIndex": dst_start_idx,
                                "endRowIndex": dst_end_idx,
                                "startColumnIndex": 6,
                                "endColumnIndex": 9,
                            },
                            "pasteType": "PASTE_FORMULA",
                        }
                    },
                ]
            }
        )

    return {
        "backup_tab": backup_name,
        "novas": novas_count,
        "saidas": saidas_count,
        "agendados_existentes": agend_exist_count,
    }
