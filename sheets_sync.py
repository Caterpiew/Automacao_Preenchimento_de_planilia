from __future__ import annotations

from copy import copy
from datetime import datetime
from io import BytesIO
from typing import BinaryIO

import gspread
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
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
    if not main_values:
        headers = [
            "Placa", "Associação", "Situação", "Status", "Sistema",
            "Data envio base", "Fazer contato", "Mandar e-mail?", "e-mail",
        ]
        return pd.DataFrame(columns=headers + ["excel_row"]), contacts, 1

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

    df = pd.DataFrame(records) if records else pd.DataFrame(columns=headers + ["excel_row"])
    return df, contacts, last_data_row


def load_local_excel_data(xlsx_bytes: bytes) -> tuple[pd.DataFrame, dict[str, str], int]:
    """Modo offline/teste: lê a planilha a partir dos bytes de um arquivo .xlsx local."""
    wb = openpyxl.load_workbook(BytesIO(xlsx_bytes), data_only=True)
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

    df = pd.DataFrame(records) if records else pd.DataFrame(columns=headers + ["excel_row"])
    return df, contacts, last_data_row


def _excel_col_c_formula(row_idx: int, default_else: str = "") -> str:
    conds = ", ".join(f'TRIM(B{row_idx})="{a}"' for a in AUTO_RETIRADA_ASSOCIATIONS)
    return f'=IF(OR({conds}), "Associação responsável pela retirada", "{default_else}")'


def _excel_col_g_formula(row_idx: int) -> str:
    conds = ", ".join(f'UPPER(TRIM(B{row_idx}))="{a}"' for a in AUTO_RETIRADA_ASSOCIATIONS)
    return (
        f'=IF(A{row_idx}="", "", '
        f'IF(OR(D{row_idx}="Retirada agendada", D{row_idx}="Retirada realizada", D{row_idx}="Retirado da base"), "Não", '
        f'IF(OR(C{row_idx}="Associação responsável pela retirada", {conds}), "Não", '
        f'IF(D{row_idx}="Está na base", "Sim", ""))))'
    )


def _excel_col_h_formula(row_idx: int) -> str:
    return (
        f'=IF(A{row_idx}="", "", '
        f'IF(D{row_idx}="Está na base", "Sim", '
        f'IF(OR(D{row_idx}="Retirada agendada", D{row_idx}="Retirada realizada", D{row_idx}="Retirado da base"), "Não", "")))'
    )


def _excel_col_i_formula(row_idx: int) -> str:
    return (
        f'=IF(B{row_idx}="", "", '
        f'IFERROR(VLOOKUP(TRIM(B{row_idx}), {CONTACTS_WORKSHEET}!$A$2:$B$944, 2, FALSE), ""))'
    )


def _sheets_col_c_formula(row_idx: int, default_else: str = "") -> str:
    conds = f"{FORMULA_SEP} ".join(
        f'TRIM(B{row_idx})="{assoc}"' for assoc in AUTO_RETIRADA_ASSOCIATIONS
    )
    return (
        f'=IF(OR({conds}){FORMULA_SEP} '
        f'"Associação responsável pela retirada"{FORMULA_SEP} "{default_else}")'
    )


def _sheets_col_g_formula(row_idx: int) -> str:
    conds = f"{FORMULA_SEP} ".join(
        f'UPPER(TRIM(B{row_idx}))="{assoc}"' for assoc in AUTO_RETIRADA_ASSOCIATIONS
    )
    return (
        f'=IF(A{row_idx}=""{FORMULA_SEP} ""{FORMULA_SEP} '
        f'IF(OR(D{row_idx}="Retirada agendada"{FORMULA_SEP} D{row_idx}="Retirada realizada"{FORMULA_SEP} D{row_idx}="Retirado da base"){FORMULA_SEP} "Não"{FORMULA_SEP} '
        f'IF(OR(C{row_idx}="Associação responsável pela retirada"{FORMULA_SEP} {conds}){FORMULA_SEP} "Não"{FORMULA_SEP} '
        f'IF(D{row_idx}="Está na base"{FORMULA_SEP} "Sim"{FORMULA_SEP} ""))))'
    )


def _sheets_col_h_formula(row_idx: int) -> str:
    return (
        f'=IF(A{row_idx}=""{FORMULA_SEP} ""{FORMULA_SEP} '
        f'IF(D{row_idx}="Está na base"{FORMULA_SEP} "Sim"{FORMULA_SEP} '
        f'IF(OR(D{row_idx}="Retirada agendada"{FORMULA_SEP} D{row_idx}="Retirada realizada"{FORMULA_SEP} D{row_idx}="Retirado da base"){FORMULA_SEP} "Não"{FORMULA_SEP} "")))'
    )


def _sheets_col_i_formula(row_idx: int) -> str:
    return (
        f'=IF(B{row_idx}=""{FORMULA_SEP} ""{FORMULA_SEP} '
        f'IFERROR(VLOOKUP(TRIM(B{row_idx}){FORMULA_SEP} {CONTACTS_WORKSHEET}!$A$2:$B$944{FORMULA_SEP} 2{FORMULA_SEP} FALSE){FORMULA_SEP} ""))'
    )


def _copy_row_style(ws, src_row: int, dst_row: int, max_col: int = 9) -> None:
    if src_row < 2:
        return
    ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height
    for c in range(1, max_col + 1):
        src = ws.cell(src_row, c)
        dst = ws.cell(dst_row, c)
        if src.has_style:
            dst.font = copy(src.font)
            dst.fill = copy(src.fill)
            dst.border = copy(src.border)
            dst.alignment = copy(src.alignment)
            dst.number_format = src.number_format
            dst.protection = copy(src.protection)


def _parse_date_or_str(date_str: str):
    try:
        return datetime.strptime(str(date_str).strip(), "%d/%m/%Y")
    except ValueError:
        return str(date_str).strip()


def build_updated_local_excel(
    original_xlsx_bytes: bytes,
    df_novas: pd.DataFrame,
    df_saidas: pd.DataFrame,
    df_agend_exist: pd.DataFrame,
    last_data_row: int,
    situacao_default_else: str = "",
) -> bytes:
    """Gera o arquivo .xlsx completo atualizado preservando estrutura, tabela e fórmulas."""
    wb = openpyxl.load_workbook(BytesIO(original_xlsx_bytes))
    ws = wb[MAIN_WORKSHEET] if MAIN_WORKSHEET in wb.sheetnames else wb.active

    # Corrige fórmulas DUMMYFUNCTION herdadas do Google Sheets na coluna G das linhas existentes
    for r in range(2, last_data_row + 1):
        if ws.cell(r, 1).value is not None and str(ws.cell(r, 1).value).strip() != "":
            g_val = str(ws.cell(r, 7).value or "")
            if "__xludf" in g_val or "DUMMYFUNCTION" in g_val:
                ws.cell(r, 7).value = _excel_col_g_formula(r)

    # 1. Aplica saídas (apenas coluna D)
    if not df_saidas.empty:
        for _, row in df_saidas[df_saidas["Aplicar"] == True].iterrows():
            ws.cell(int(row["Linha"]), 4).value = "Retirado da base"

    # 2. Aplica agendamentos em linhas existentes (apenas coluna D)
    if not df_agend_exist.empty:
        for _, row in df_agend_exist[df_agend_exist["Aplicar"] == True].iterrows():
            ws.cell(int(row["Linha"]), 4).value = row["Novo Status"]

    # 3. Insere todas as novas entradas aprovadas (incluindo múltiplas linhas da mesma placa se marcadas)
    cur_row = last_data_row + 1
    if not df_novas.empty:
        selected_novas = df_novas[df_novas["Aplicar"] == True]
        for _, row in selected_novas.iterrows():
            if last_data_row >= 2:
                _copy_row_style(ws, last_data_row, cur_row, max_col=9)
            ws.cell(cur_row, 1).value = row["Placa"]
            ws.cell(cur_row, 2).value = row["Associação"]
            ws.cell(cur_row, 3).value = _excel_col_c_formula(cur_row, default_else=situacao_default_else)
            ws.cell(cur_row, 4).value = row["Status"]
            ws.cell(cur_row, 5).value = row["Sistema"]
            dt_val = _parse_date_or_str(row["Data envio base"])
            ws.cell(cur_row, 6).value = dt_val
            if isinstance(dt_val, datetime):
                ws.cell(cur_row, 6).number_format = "dd/mm/yyyy"
            ws.cell(cur_row, 7).value = _excel_col_g_formula(cur_row)
            ws.cell(cur_row, 8).value = _excel_col_h_formula(cur_row)
            ws.cell(cur_row, 9).value = _excel_col_i_formula(cur_row)
            cur_row += 1

    final_row = max(last_data_row, cur_row - 1)
    if "PlanilhaAtualizada" in ws.tables and final_row >= 2:
        tbl = ws.tables["PlanilhaAtualizada"]
        tbl.ref = f"A1:I{final_row}"
        if tbl.autoFilter is not None:
            tbl.autoFilter.ref = f"A1:I{final_row}"

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def export_summary_excel(
    df_novas: pd.DataFrame,
    df_saidas: pd.DataFrame,
    df_agend_todos: pd.DataFrame,
    df_dups: pd.DataFrame,
    alertas: list[str],
) -> bytes:
    """Gera um arquivo .xlsx com o resumo completo da conciliação e das duplicidades conferidas."""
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
        (
            df_dups
            if not df_dups.empty
            else pd.DataFrame(columns=["Sem duplicidades detectadas"])
        ).to_excel(writer, sheet_name="Duplicidades_Conferidas", index=False)
        (
            pd.DataFrame({"Alertas": alertas})
            if alertas
            else pd.DataFrame({"Alertas": ["Nenhum alerta registrado"]})
        ).to_excel(writer, sheet_name="Alertas", index=False)

    # Auto-ajuste de largura e cabeçalho limpo
    buf.seek(0)
    wb = openpyxl.load_workbook(buf)
    header_fill = PatternFill("solid", fgColor="0B6E75")
    header_font = Font(bold=True, color="FFFFFF")
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for col in ws.columns:
            max_len = 0
            col_letter = col[0].column_letter
            for cell in col:
                cell.border = border
                val_str = str(cell.value or "")
                max_len = max(max_len, min(len(val_str), 55))
            ws.column_dimensions[col_letter].width = max(max_len + 4, 14)

    out = BytesIO()
    wb.save(out)
    out.seek(0)
    return out.getvalue()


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
                {"range": f"D{int(row['Linha'])}", "values": [[row["Novo Status"]]]}
            )
            agend_exist_count += 1

    # 3. Novas entradas: adiciona a partir de last_data_row + 1 (preserva múltiplas linhas da mesma placa!)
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
            if last_data_row >= 2:
                # Escreve A:F; G:I serão propagadas por copyPaste para manter exatamente a fórmula do Sheets
                new_rows_values.append(
                    [
                        row["Placa"],
                        row["Associação"],
                        _sheets_col_c_formula(r_idx, default_else=situacao_default_else),
                        row["Status"],
                        row["Sistema"],
                        row["Data envio base"],
                    ]
                )
            else:
                # Planilha estava 100% vazia: grava A:I diretamente com fórmulas completas
                new_rows_values.append(
                    [
                        row["Placa"],
                        row["Associação"],
                        _sheets_col_c_formula(r_idx, default_else=situacao_default_else),
                        row["Status"],
                        row["Sistema"],
                        row["Data envio base"],
                        _sheets_col_g_formula(r_idx),
                        _sheets_col_h_formula(r_idx),
                        _sheets_col_i_formula(r_idx),
                    ]
                )

        target_col_end = "F" if last_data_row >= 2 else "I"
        batch_payload.append(
            {"range": f"A{start_row}:{target_col_end}{end_row}", "values": new_rows_values}
        )

    if batch_payload:
        ws.batch_update(batch_payload, value_input_option="USER_ENTERED")

    # 4. Se havia linhas anteriores, propaga formatação (A:I) e fórmulas (G:I) da última linha existente
    if novas_count > 0 and last_data_row >= 2:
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
