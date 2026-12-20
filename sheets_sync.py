from __future__ import annotations

from copy import copy
from datetime import datetime
from io import BytesIO
import math
import re
import time

import gspread
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
import pandas as pd

from config import (
    AUTO_RETIRADA_ASSOCIATIONS,
    CONTACTS_WORKSHEET,
    FORMULA_SEP,
    GOOGLE_CREDENTIALS_PATH,
    MAIN_WORKSHEET,
    SPREADSHEET_ID,
)

DATE_TAB_PATTERN = re.compile(r"^(\d{2})[/\-](\d{2})[/\-](\d{4})$")


def _open_spreadsheet() -> gspread.Spreadsheet:
    if not SPREADSHEET_ID:
        raise ValueError("SPREADSHEET_ID não configurado no arquivo .env.")
    gc = gspread.service_account(filename=GOOGLE_CREDENTIALS_PATH)
    return gc.open_by_key(SPREADSHEET_ID)


def parse_tab_date(title: str) -> datetime | None:
    """Converte títulos de aba no formato DD/MM/AAAA (ou DD-MM-AAAA) em datetime."""
    m = DATE_TAB_PATTERN.match(str(title).strip())
    if not m:
        return None
    try:
        return datetime.strptime(f"{m.group(1)}/{m.group(2)}/{m.group(3)}", "%d/%m/%Y")
    except ValueError:
        return None


def format_google_table_name(tab_date_str: str) -> str:
    """Formata o nome da Tabela no padrão 'Tabela DD.MM.AA' (ex.: '08/12/2026' -> 'Tabela 08.12.26')."""
    dt = parse_tab_date(tab_date_str)
    if dt is not None:
        return f"Tabela {dt.strftime('%d.%m.%y')}"
    clean = re.sub(r"[/\-]+", ".", str(tab_date_str).strip())
    return f"Tabela {clean}"


def format_excel_table_name(tab_date_str: str) -> str:
    """Formata o displayName da Tabela no Excel local (sem espaços ou pontos): 'Tabela_DD_MM_AA'."""
    dt = parse_tab_date(tab_date_str)
    if dt is not None:
        return f"Tabela_{dt.strftime('%d_%m_%y')}"
    clean = re.sub(r"[^A-Za-z0-9_]+", "_", str(tab_date_str).strip()).strip("_")
    return f"Tabela_{clean or 'Atualizada'}"


def find_latest_dated_worksheet(sh: gspread.Spreadsheet) -> tuple[gspread.Worksheet, list[str]]:
    """
    Localiza a aba com a data mais recente (formato DD/MM/AAAA) no Google Sheets.
    Retorna (worksheet_mais_recente, lista_de_abas_datadas_ordenadas).
    Caso nenhuma aba esteja no formato DD/MM/AAAA, usa MAIN_WORKSHEET como fallback.
    """
    dated: list[tuple[datetime, gspread.Worksheet]] = []
    for ws in sh.worksheets():
        dt = parse_tab_date(ws.title)
        if dt is not None:
            dated.append((dt, ws))

    if dated:
        dated.sort(key=lambda item: (item[0], item[1].index))
        ordered_names = [ws.title for _, ws in dated]
        return dated[-1][1], ordered_names

    ws_fallback = sh.worksheet(MAIN_WORKSHEET)
    return ws_fallback, []


def load_sheet_data() -> tuple[pd.DataFrame, dict[str, str], int, list[list[str]], str, list[str]]:
    """
    Lê a aba datada mais recente (ex.: '01/12/2026') e Contatos_Associacoes do Google Sheets.
    Retorna: (df, contacts, last_data_row, contact_values, source_tab_name, all_dated_tabs)
    """
    sh = _open_spreadsheet()
    ws_main, dated_tabs = find_latest_dated_worksheet(sh)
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
        return pd.DataFrame(columns=headers + ["excel_row"]), contacts, 1, contact_values, ws_main.title, dated_tabs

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
    return df, contacts, last_data_row, contact_values, ws_main.title, dated_tabs


def load_local_excel_data(xlsx_bytes: bytes) -> tuple[pd.DataFrame, dict[str, str], int, list[list[str]], str]:
    """Modo offline/teste: lê a planilha a partir dos bytes de um arquivo .xlsx local."""
    wb = openpyxl.load_workbook(BytesIO(xlsx_bytes), data_only=True)

    # Se houver abas datadas DD/MM/AAAA no .xlsx local, usa a mais recente; senão MAIN_WORKSHEET ou ativa
    dated_local = []
    for name in wb.sheetnames:
        dt = parse_tab_date(name)
        if dt is not None:
            dated_local.append((dt, name))
    if dated_local:
        dated_local.sort(key=lambda item: item[0])
        chosen_name = dated_local[-1][1]
        ws_main = wb[chosen_name]
    elif MAIN_WORKSHEET in wb.sheetnames:
        ws_main = wb[MAIN_WORKSHEET]
    else:
        ws_main = wb.active

    contacts: dict[str, str] = {}
    contact_values: list[list[str]] = []

    if CONTACTS_WORKSHEET in wb.sheetnames:
        ws_contacts = wb[CONTACTS_WORKSHEET]
        for r in range(1, ws_contacts.max_row + 1):
            row_vals = [
                str(ws_contacts.cell(r, c).value).strip()
                if ws_contacts.cell(r, c).value is not None
                else ""
                for c in range(1, max(2, ws_contacts.max_column) + 1)
            ]
            if any(row_vals):
                contact_values.append(row_vals)
                if r >= 2 and row_vals[0]:
                    contacts[row_vals[0].upper()] = row_vals[1] if len(row_vals) > 1 else ""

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
    return df, contacts, last_data_row, contact_values, ws_main.title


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
        f'IFERROR(VLOOKUP(TRIM(B{row_idx}), {CONTACTS_WORKSHEET}!$A$2:$B$2000, 2, FALSE), ""))'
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
        f'IFERROR(VLOOKUP(TRIM(B{row_idx}){FORMULA_SEP} {CONTACTS_WORKSHEET}!$A$2:$B$2000{FORMULA_SEP} 2{FORMULA_SEP} FALSE){FORMULA_SEP} ""))'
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


def _estimate_situacao_display_text(cell_val, assoc_val) -> str:
    """Resolve o texto visível da coluna Situação (C) para dimensionar a altura da linha."""
    if cell_val is None:
        return ""
    s = str(cell_val).strip()
    if not s.startswith("="):
        return s

    assoc_clean = str(assoc_val or "").strip().upper()
    if assoc_clean in AUTO_RETIRADA_ASSOCIATIONS:
        return "Associação responsável pela retirada"

    literals = re.findall(r'"([^"]*)"', s)
    if literals:
        return literals[-1]
    return s


def _apply_situacao_wrap_and_height(ws, max_row: int) -> None:
    """Ativa quebra de texto na coluna C (Situação) e ajusta a altura da linha ao conteúdo."""
    col_width = ws.column_dimensions["C"].width or 36.0
    chars_per_line = max(int(col_width) - 3, 20)

    for r in range(1, max_row + 1):
        cell_c = ws.cell(r, 3)
        base_align = copy(cell_c.alignment) if cell_c.has_style else Alignment()
        base_align.wrap_text = True
        if not base_align.vertical:
            base_align.vertical = "center"
        cell_c.alignment = base_align

        if r == 1:
            continue

        visible_text = _estimate_situacao_display_text(cell_c.value, ws.cell(r, 2).value)
        if not visible_text:
            continue

        total_lines = 0
        for paragraph in visible_text.splitlines() or [visible_text]:
            total_lines += max(1, math.ceil(len(paragraph) / chars_per_line))

        needed_height = max(22.5, total_lines * 15.5 + 6.0)
        current_height = ws.row_dimensions[r].height or 0.0
        if needed_height > current_height:
            ws.row_dimensions[r].height = needed_height


def _sync_contacts_worksheet(wb: openpyxl.Workbook, contact_values: list[list[str]]) -> None:
    """Atualiza a aba Contatos_Associacoes do workbook com os contatos mais recentes."""
    if not contact_values:
        return

    if CONTACTS_WORKSHEET in wb.sheetnames:
        ws_c = wb[CONTACTS_WORKSHEET]
        template_c1 = copy(ws_c.cell(2, 1)) if ws_c.max_row >= 2 else None
        template_c2 = copy(ws_c.cell(2, 2)) if ws_c.max_row >= 2 else None
        old_max = ws_c.max_row
        for r in range(2, old_max + 1):
            for c in range(1, max(2, ws_c.max_column) + 1):
                ws_c.cell(r, c).value = None
    else:
        ws_c = wb.create_sheet(title=CONTACTS_WORKSHEET)
        template_c1 = None
        template_c2 = None

    for r_idx, row in enumerate(contact_values, start=1):
        for c_idx, val in enumerate(row, start=1):
            dst = ws_c.cell(r_idx, c_idx)
            dst.value = val
            if r_idx >= 2:
                src_tpl = template_c1 if c_idx == 1 else template_c2
                if src_tpl is not None and src_tpl.has_style:
                    dst.font = copy(src_tpl.font)
                    dst.fill = copy(src_tpl.fill)
                    dst.border = copy(src_tpl.border)
                    dst.alignment = copy(src_tpl.alignment)
                    dst.number_format = src_tpl.number_format
                elif c_idx == 2:
                    dst.alignment = Alignment(wrap_text=True, vertical="center")
        if r_idx >= 2 and len(row) > 1 and row[1]:
            lines = max(1, len(str(row[1]).splitlines()))
            ws_c.row_dimensions[r_idx].height = max(20.0, lines * 15.0 + 4.0)


def _normalize_existing_formulas_for_excel(ws, max_row: int) -> None:
    """Preserva todas as fórmulas existentes e corrige fórmulas __xludf.DUMMYFUNCTION do Sheets."""
    for r in range(2, max_row + 1):
        if ws.cell(r, 1).value is None or str(ws.cell(r, 1).value).strip() == "":
            continue

        g_val = str(ws.cell(r, 7).value or "")
        if "__xludf" in g_val or "DUMMYFUNCTION" in g_val:
            ws.cell(r, 7).value = _excel_col_g_formula(r)

        i_val = str(ws.cell(r, 9).value or "")
        if i_val.startswith("=") and CONTACTS_WORKSHEET in i_val:
            ws.cell(r, 9).value = re.sub(
                r"\$A\$\d+:\$B\$\d+|\$A\$\d+:\$B\d+",
                "$A$2:$B$2000",
                i_val,
            )


def build_updated_local_excel(
    original_xlsx_bytes: bytes,
    df_novas: pd.DataFrame,
    df_saidas: pd.DataFrame,
    df_agend_exist: pd.DataFrame,
    last_data_row: int,
    situacao_default_else: str = "",
    updated_contact_values: list[list[str]] | None = None,
    target_tab_date: str | None = None,
) -> bytes:
    """
    Gera o arquivo .xlsx completo atualizado preservando a aba original intacta como backup
    e criando a nova aba datada (DD/MM/AAAA) com as alterações aplicadas.
    """
    wb = openpyxl.load_workbook(BytesIO(original_xlsx_bytes))

    # Localiza aba base mais recente
    dated_local = []
    for name in wb.sheetnames:
        dt = parse_tab_date(name)
        if dt is not None:
            dated_local.append((dt, name))
    if dated_local:
        dated_local.sort(key=lambda item: item[0])
        src_ws = wb[dated_local[-1][1]]
    elif MAIN_WORKSHEET in wb.sheetnames:
        src_ws = wb[MAIN_WORKSHEET]
    else:
        src_ws = wb.active

    # Excel desktop não aceita "/" no nome da aba -> converte DD/MM/AAAA para DD-MM-AAAA no .xlsx local
    raw_target = (target_tab_date or datetime.now().strftime("%d/%m/%Y")).strip()
    new_tab_name = raw_target.replace("/", "-")
    if new_tab_name == src_ws.title:
        ws = src_ws
    else:
        if new_tab_name in wb.sheetnames:
            del wb[new_tab_name]
        ws = wb.copy_worksheet(src_ws)
        ws.title = new_tab_name

    if updated_contact_values:
        _sync_contacts_worksheet(wb, updated_contact_values)

    # 1. Aplica saídas e agendamentos nos índices originais ANTES de remover 'Retirado da base' anteriores
    if not df_saidas.empty:
        for _, row in df_saidas[df_saidas["Aplicar"] == True].iterrows():
            ws.cell(int(row["Linha"]), 4).value = "Retirado da base"

    if not df_agend_exist.empty:
        for _, row in df_agend_exist[df_agend_exist["Aplicar"] == True].iterrows():
            ws.cell(int(row["Linha"]), 4).value = row["Novo Status"]

    # 2. Remove da nova aba todas as linhas que já estavam como 'Retirado da base' na data anterior
    #    (mantendo intocadas as novas saídas do dia marcadas no passo acima)
    rows_to_remove: set[int] = set()
    for r in range(2, last_data_row + 1):
        placa_val = ws.cell(r, 1).value
        if placa_val is None or str(placa_val).strip() == "":
            continue
        # Verifica se esta linha já era 'Retirado da base' na aba anterior
        prev_status = str(src_ws.cell(r, 4).value or "").strip().lower()
        if prev_status == "retirado da base":
            rows_to_remove.add(r)

    if rows_to_remove:
        for r in sorted(rows_to_remove, reverse=True):
            ws.delete_rows(r, 1)

    # Recalcula última linha com dados (A:F) e reajusta fórmulas em TODAS as linhas (inclusive linhas-modelo vazias)
    new_last_row = 1
    for r in range(2, ws.max_row + 1):
        has_data = any(
            ws.cell(r, c).value is not None and str(ws.cell(r, c).value).strip() != ""
            for c in range(1, 7)
        )
        if has_data:
            new_last_row = r
        for c_idx in (3, 7, 8, 9):
            val = str(ws.cell(r, c_idx).value or "")
            if val.startswith("="):
                val = re.sub(r"\b([A-I])\d+\b", lambda m: f"{m.group(1)}{r}", val)
                ws.cell(r, c_idx).value = val

    _normalize_existing_formulas_for_excel(ws, new_last_row)

    # 3. Insere novas entradas aprovadas logo após a última linha ativa
    cur_row = new_last_row + 1
    if not df_novas.empty:
        selected_novas = df_novas[df_novas["Aplicar"] == True]
        for _, row in selected_novas.iterrows():
            if new_last_row >= 2:
                _copy_row_style(ws, new_last_row, cur_row, max_col=9)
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

    final_row = max(new_last_row, cur_row - 1)
    _apply_situacao_wrap_and_height(ws, final_row)

    if final_row >= 2:
        excel_tbl_name = format_excel_table_name(raw_target)
        existing_ws_tables = list(ws.tables.values())
        if existing_ws_tables:
            tbl = existing_ws_tables[0]
            tbl.ref = f"A1:I{final_row}"
            if tbl.autoFilter is not None:
                tbl.autoFilter.ref = f"A1:I{final_row}"
        elif src_ws.tables:
            # wb.copy_worksheet() do openpyxl não clona objetos Table; recria com o nome da nova data
            orig_tbl = list(src_ws.tables.values())[0]
            used_names = {
                t_name
                for s in wb.worksheets
                for t_name in s.tables.keys()
            }
            candidate_name = excel_tbl_name
            suffix = 2
            while candidate_name in used_names:
                candidate_name = f"{excel_tbl_name}_{suffix}"
                suffix += 1
            cloned_tbl = Table(displayName=candidate_name, ref=f"A1:I{final_row}")
            if orig_tbl.tableStyleInfo is not None:
                cloned_tbl.tableStyleInfo = copy(orig_tbl.tableStyleInfo)
            else:
                cloned_tbl.tableStyleInfo = TableStyleInfo(
                    name="TableStyleMedium2",
                    showFirstColumn=False,
                    showLastColumn=False,
                    showRowStripes=True,
                    showColumnStripes=False,
                )
            ws.add_table(cloned_tbl)

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def export_updated_sheets_as_xlsx(tab_name: str | None = None) -> bytes:
    """
    Baixa a planilha completa diretamente do Google Sheets (lendo a aba datada mais recente
    e a aba Contatos_Associacoes) com fórmulas preservadas e quebra de texto na coluna Situação.
    """
    sh = _open_spreadsheet()
    if tab_name:
        ws_main_gs = sh.worksheet(tab_name)
    else:
        ws_main_gs, _ = find_latest_dated_worksheet(sh)
    ws_contacts_gs = sh.worksheet(CONTACTS_WORKSHEET)

    main_formulas = ws_main_gs.get_all_values(value_render_option="FORMULA")
    main_display = ws_main_gs.get_all_values(value_render_option="FORMATTED_VALUE")
    contact_values = ws_contacts_gs.get_all_values(value_render_option="FORMATTED_VALUE")

    wb = openpyxl.Workbook()
    ws = wb.active
    # Excel não permite "/" em nomes de aba dentro do .xlsx -> usa "-" no nome da aba exportada
    ws.title = ws_main_gs.title.replace("/", "-")

    header_fill = PatternFill("solid", fgColor="0B6E75")
    header_font = Font(bold=True, color="FFFFFF")
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    last_row = 1
    for r_idx, row in enumerate(main_formulas, start=1):
        padded = row[:9] + [""] * max(0, 9 - len(row))
        if r_idx > 1 and not any(str(c).strip() for c in padded[:6]):
            continue
        last_row = r_idx
        for c_idx, val in enumerate(padded, start=1):
            cell = ws.cell(r_idx, c_idx)
            if r_idx == 1:
                cell.value = val
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                if c_idx == 6 and not str(val).startswith("="):
                    dt_val = _parse_date_or_str(val)
                    cell.value = dt_val
                    if isinstance(dt_val, datetime):
                        cell.number_format = "dd/mm/yyyy"
                else:
                    cell.value = val
                cell.alignment = Alignment(
                    horizontal="left" if c_idx in {2, 3, 9} else "center",
                    vertical="center",
                    wrap_text=(c_idx in {3, 9}),
                )
            cell.border = border

    ws.freeze_panes = "A2"
    col_widths = {"A": 12, "B": 20, "C": 38, "D": 18, "E": 11, "F": 16, "G": 14, "H": 16, "I": 48}
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

    chars_per_line = 34
    for r_idx in range(2, last_row + 1):
        disp_row = main_display[r_idx - 1] if r_idx - 1 < len(main_display) else []
        vis_c = disp_row[2] if len(disp_row) > 2 else ""
        if vis_c:
            total_lines = sum(
                max(1, math.ceil(len(p) / chars_per_line))
                for p in (str(vis_c).splitlines() or [str(vis_c)])
            )
            ws.row_dimensions[r_idx].height = max(22.5, total_lines * 15.5 + 6.0)

    ws_c = wb.create_sheet(title=CONTACTS_WORKSHEET)
    for r_idx, row in enumerate(contact_values, start=1):
        for c_idx, val in enumerate(row[:2], start=1):
            cell = ws_c.cell(r_idx, c_idx)
            cell.value = val
            cell.border = border
            if r_idx == 1:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(vertical="center", wrap_text=(c_idx == 2))
        if r_idx >= 2 and len(row) > 1 and row[1]:
            lines = max(1, len(str(row[1]).splitlines()))
            ws_c.row_dimensions[r_idx].height = max(20.0, lines * 15.0 + 4.0)
    ws_c.column_dimensions["A"].width = 32
    ws_c.column_dimensions["B"].width = 50

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def export_summary_excel(
    df_novas: pd.DataFrame,
    df_saidas: pd.DataFrame,
    df_agend_todos: pd.DataFrame,
    df_dups: pd.DataFrame,
    df_ign: pd.DataFrame,
    alertas: list[str],
) -> bytes:
    """Gera um arquivo .xlsx com o resumo completo da conciliação, duplicidades e serviços ignorados."""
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
            else pd.DataFrame(columns=["Sem agendados/em andamento na planilha"])
        ).to_excel(writer, sheet_name="Retiradas_Agendadas", index=False)
        (
            df_dups
            if not df_dups.empty
            else pd.DataFrame(columns=["Sem duplicidades detectadas"])
        ).to_excel(writer, sheet_name="Duplicidades_Conferidas", index=False)
        (
            df_ign
            if not df_ign.empty
            else pd.DataFrame(columns=["Nenhum serviço diferente de REBOQUE ignorado"])
        ).to_excel(writer, sheet_name="Ignorados_Nao_Reboque", index=False)
        (
            pd.DataFrame({"Alertas": alertas})
            if alertas
            else pd.DataFrame({"Alertas": ["Nenhum alerta registrado"]})
        ).to_excel(writer, sheet_name="Alertas", index=False)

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
    situacao_default_else: str = "",
    target_tab_date: str | None = None,
) -> dict[str, str | int]:
    """
    Mantém intacta a aba datada mais recente (que já funciona como backup) e cria uma nova aba
    com o nome da data atual (ex.: '08/12/2026') contendo a relação atualizada dos veículos.
    """
    sh = _open_spreadsheet()
    ws_source, _ = find_latest_dated_worksheet(sh)
    backup_tab_name = ws_source.title

    new_tab_name = (target_tab_date or datetime.now().strftime("%d/%m/%Y")).strip()
    if parse_tab_date(new_tab_name) is None:
        raise ValueError(
            f"O nome da nova aba ('{new_tab_name}') deve estar no formato DD/MM/AAAA (ex.: 08/12/2026)."
        )

    existing_titles = {w.title for w in sh.worksheets()}
    if new_tab_name in existing_titles:
        raise ValueError(
            f"Já existe uma aba chamada '{new_tab_name}' na planilha. "
            "Para não sobrescrever dados do mesmo dia, renomeie ou remova a aba existente antes de gerar novamente."
        )

    # Lê os valores atuais da aba anterior antes de duplicar para identificar linhas 'Retirado da base'
    src_display_rows = ws_source.get_all_values(value_render_option="FORMATTED_VALUE")
    prev_retired_rows: list[int] = []
    for r_idx, r_vals in enumerate(src_display_rows[1:], start=2):
        placa_cell = r_vals[0].strip() if len(r_vals) > 0 else ""
        status_cell = r_vals[3].strip().lower() if len(r_vals) > 3 else ""
        if placa_cell and status_cell == "retirado da base":
            prev_retired_rows.append(r_idx)

    # Duplica a aba mais recente (mantendo a original intacta como backup)
    ws = sh.duplicate_sheet(
        source_sheet_id=ws_source.id,
        insert_sheet_index=ws_source.index + 1,
        new_sheet_name=new_tab_name,
    )

    # 1. Aplica saídas do dia e agendamentos nos índices originais ANTES de excluir linhas antigas
    pre_delete_payload: list[dict] = []
    saidas_count = 0
    if not df_saidas.empty:
        selected = df_saidas[df_saidas["Aplicar"] == True]
        for _, row in selected.iterrows():
            pre_delete_payload.append(
                {"range": f"D{int(row['Linha'])}", "values": [["Retirado da base"]]}
            )
            saidas_count += 1

    agend_exist_count = 0
    if not df_agend_exist.empty:
        selected = df_agend_exist[df_agend_exist["Aplicar"] == True]
        for _, row in selected.iterrows():
            pre_delete_payload.append(
                {"range": f"D{int(row['Linha'])}", "values": [[row["Novo Status"]]]}
            )
            agend_exist_count += 1

    if pre_delete_payload:
        ws.batch_update(pre_delete_payload, value_input_option="USER_ENTERED")

    # 2. Exclui da nova aba todas as linhas que já estavam como 'Retirado da base' na data anterior
    #    (deleteDimension em ordem decrescente ajusta automaticamente as fórmulas das linhas mantidas)
    removed_prev_count = len(prev_retired_rows)
    if prev_retired_rows:
        delete_requests = [
            {
                "deleteDimension": {
                    "range": {
                        "sheetId": ws.id,
                        "dimension": "ROWS",
                        "startIndex": r_idx - 1,
                        "endIndex": r_idx,
                    }
                }
            }
            for r_idx in sorted(prev_retired_rows, reverse=True)
        ]
        sh.batch_update({"requests": delete_requests})

    effective_last_row = max(1, last_data_row - removed_prev_count)

    # 3. Insere novas entradas logo após a última linha mantida
    novas_selected = (
        df_novas[df_novas["Aplicar"] == True].reset_index(drop=True)
        if not df_novas.empty
        else pd.DataFrame()
    )
    novas_count = len(novas_selected)

    start_row = effective_last_row + 1
    end_row = start_row + novas_count - 1

    if novas_count > 0:
        if ws.row_count < end_row:
            ws.add_rows(end_row - ws.row_count + 10)

        # Grava fórmulas explícitas em C, G, H e I para cada nova linha (evita copiar valores fixos
        # manuais da última linha existente, como LOCAGORA, caso ela não possua fórmula em G)
        new_rows_values = []
        for offset, row in novas_selected.iterrows():
            r_idx = start_row + offset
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

        ws.batch_update(
            [{"range": f"A{start_row}:I{end_row}", "values": new_rows_values}],
            value_input_option="USER_ENTERED",
        )

    final_table_end = max(effective_last_row, end_row if novas_count > 0 else effective_last_row)
    requests = []

    if novas_count > 0:
        if effective_last_row >= 2:
            src_idx = effective_last_row - 1
            dst_start_idx = start_row - 1
            dst_end_idx = end_row
            requests.append(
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
                }
            )

        requests.append(
            {
                "repeatCell": {
                    "range": {
                        "sheetId": ws.id,
                        "startRowIndex": start_row - 1,
                        "endRowIndex": end_row,
                        "startColumnIndex": 2,
                        "endColumnIndex": 3,
                    },
                    "cell": {
                        "userEnteredFormat": {
                            "wrapStrategy": "WRAP",
                        }
                    },
                    "fields": "userEnteredFormat.wrapStrategy",
                }
            }
        )

    table_expanded = False
    table_renamed = False
    target_table_name = format_google_table_name(new_tab_name)
    table_note = ""

    # Atualiza o intervalo E o nome da Tabela nativa ('Tabela DD.MM.AA') e limpa eventual basicFilter solto
    if final_table_end >= 2:
        table_reqs_with_name: list[dict] = []
        table_reqs_range_only: list[dict] = []
        filter_reqs: list[dict] = []
        all_existing_table_names: set[str] = set()

        try:
            # Pequenas retentativas garantem que os metadados da tabela clonada por duplicate_sheet
            # já estejam propagados na Google Sheets API
            meta: dict = {}
            target_sheet_meta: dict | None = None
            for attempt in range(3):
                meta = sh.fetch_sheet_metadata()
                for sheet_meta in meta.get("sheets", []):
                    if sheet_meta.get("properties", {}).get("sheetId") == ws.id:
                        target_sheet_meta = sheet_meta
                        break
                if target_sheet_meta and target_sheet_meta.get("tables"):
                    break
                if attempt < 2:
                    time.sleep(0.6)

            for sheet_meta in meta.get("sheets", []):
                for tbl in sheet_meta.get("tables", []):
                    if tbl.get("name"):
                        all_existing_table_names.add(tbl["name"])

            # Garante nome único no arquivo caso já exista outra tabela com o mesmo nome
            resolved_table_name = target_table_name
            suffix = 2
            while resolved_table_name in all_existing_table_names:
                resolved_table_name = f"{target_table_name} ({suffix})"
                suffix += 1
            target_table_name = resolved_table_name

            if target_sheet_meta is not None:
                if target_sheet_meta.get("basicFilter") is not None:
                    filter_reqs.append({"clearBasicFilter": {"sheetId": ws.id}})
                for idx_t, tbl in enumerate(target_sheet_meta.get("tables", [])):
                    t_name = target_table_name if idx_t == 0 else f"{target_table_name}_{idx_t + 1}"
                    t_range = {
                        "sheetId": ws.id,
                        "startRowIndex": 0,
                        "endRowIndex": final_table_end,
                        "startColumnIndex": 0,
                        "endColumnIndex": 9,
                    }
                    table_reqs_with_name.append(
                        {
                            "updateTable": {
                                "table": {
                                    "tableId": tbl["tableId"],
                                    "name": t_name,
                                    "range": t_range,
                                },
                                "fields": "name,range",
                            }
                        }
                    )
                    table_reqs_range_only.append(
                        {
                            "updateTable": {
                                "table": {
                                    "tableId": tbl["tableId"],
                                    "range": t_range,
                                },
                                "fields": "range",
                            }
                        }
                    )
        except Exception as exc:
            table_note = f"Não foi possível ler metadados da tabela: {exc}"

        if filter_reqs:
            try:
                sh.batch_update({"requests": filter_reqs})
            except Exception:
                pass

        if table_reqs_with_name:
            try:
                sh.batch_update({"requests": table_reqs_with_name})
                table_expanded = True
                table_renamed = True
            except Exception:
                # Fallback: tenta expandir ao menos o intervalo caso a API rejeite alteração de nome
                try:
                    sh.batch_update({"requests": table_reqs_range_only})
                    table_expanded = True
                    table_note = (
                        f"Tabela expandida até a última linha (renomeie manualmente para '{target_table_name}' se necessário)."
                    )
                except Exception as exc2:
                    table_note = f"updateTable não aplicado pela API ({exc2}); ajuste o intervalo e o nome para '{target_table_name}'."
        elif not table_note:
            table_note = "Nenhuma tabela nativa encontrada na nova aba (filtro de aba limpo se havia)."

    if requests:
        sh.batch_update({"requests": requests})

    return {
        "backup_tab": backup_tab_name,
        "new_tab": new_tab_name,
        "table_name": target_table_name,
        "removed_prev_retired": removed_prev_count,
        "novas": novas_count,
        "saidas": saidas_count,
        "agendados_existentes": agend_exist_count,
        "table_expanded": table_expanded,
        "table_renamed": table_renamed,
        "table_note": table_note,
    }
