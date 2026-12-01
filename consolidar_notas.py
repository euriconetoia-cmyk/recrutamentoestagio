#!/usr/bin/env python3
"""Consolida notas de relatórios do Moodle em planilha modelo do SENAI."""

import argparse
import json
import os
import glob
import unicodedata
from typing import Dict, List, Optional, Tuple

import pandas as pd
from openpyxl import load_workbook


REPORT_ID_COL = "Número de identificação"
REPORT_TOTAL_COL = "Total do curso (Real)"

TEMPLATE_SHEET_CONSOLIDATED = "Notas Consolidadas"
TEMPLATE_ID_COL = "Número ID"
TEMPLATE_NAME_COL = "Nome Completo"
TEMPLATE_NOTE_COL = "Nota"
TEMPLATE_STATUS_COL = "Status"
TEMPLATE_MEDIA_COL = "Média Geral"


def normalize_name(value: str) -> str:
    """Normaliza nomes para comparação e logs."""
    if value is None:
        return ""
    text = " ".join(str(value).strip().split())
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    return text.upper()


def parse_grade(value) -> Optional[float]:
    """Converte valores de nota em float, retornando None para ausentes."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, str):
        cleaned = value.strip()
        if cleaned == "" or cleaned == "-":
            return None
        cleaned = cleaned.replace(",", ".")
        try:
            return float(cleaned)
        except ValueError:
            return None
    if isinstance(value, (int, float)):
        return float(value)
    return None


def status_from_grade(grade: Optional[float]) -> str:
    """Determina o status com base na nota."""
    if grade is None:
        return "Sem nota"
    if grade >= 70:
        return "Aprovado"
    if grade >= 50:
        return "Recuperação"
    return "Reprovado"


def read_report(path: str, sheet_name: str) -> pd.DataFrame:
    """Lê relatório do Moodle (.ods) em DataFrame."""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".ods":
        return pd.read_excel(path, sheet_name=sheet_name, engine="odf")
    return pd.read_excel(path, sheet_name=sheet_name)


def build_report_map(df: pd.DataFrame) -> Dict[str, Optional[float]]:
    """Cria mapeamento ID -> nota a partir do relatório."""
    columns = {str(col).strip(): col for col in df.columns}
    if REPORT_ID_COL not in columns:
        raise ValueError(f"Coluna obrigatória ausente no relatório: {REPORT_ID_COL}")
    if REPORT_TOTAL_COL not in columns:
        raise ValueError(f"Coluna obrigatória ausente no relatório: {REPORT_TOTAL_COL}")

    id_col = columns[REPORT_ID_COL]
    total_col = columns[REPORT_TOTAL_COL]

    report_map: Dict[str, Optional[float]] = {}
    for _, row in df.iterrows():
        raw_id = row[id_col]
        if raw_id is None or (isinstance(raw_id, float) and pd.isna(raw_id)):
            continue
        student_id = str(raw_id).strip()
        grade = parse_grade(row[total_col])
        report_map[student_id] = grade
    return report_map


def find_column_indexes(header_row) -> Dict[str, int]:
    """Retorna mapeamento de nome de coluna para índice (1-based)."""
    mapping = {}
    for cell in header_row:
        if cell.value is None:
            continue
        key = str(cell.value).strip()
        mapping[key] = cell.column
    return mapping


def ensure_columns(mapping: Dict[str, int], required: List[str], sheet_name: str) -> None:
    """Garante que as colunas obrigatórias existam na planilha."""
    missing = [col for col in required if col not in mapping]
    if missing:
        raise ValueError(
            f"Colunas ausentes na aba '{sheet_name}': {', '.join(missing)}"
        )


def has_formula(cell) -> bool:
    """Verifica se a célula contém fórmula."""
    return isinstance(cell.value, str) and cell.value.startswith("=")


def update_uc_sheet(
    sheet,
    report_map: Dict[str, Optional[float]],
    allow_add_new: bool,
) -> Tuple[Dict[str, Optional[float]], Dict[str, str], Dict[str, int]]:
    """Atualiza a aba Por UC e retorna mapas e métricas."""
    header = sheet[1]
    col_map = find_column_indexes(header)
    ensure_columns(
        col_map,
        [TEMPLATE_ID_COL, TEMPLATE_NAME_COL, TEMPLATE_NOTE_COL, TEMPLATE_STATUS_COL],
        sheet.title,
    )

    id_to_row: Dict[str, int] = {}
    id_to_name: Dict[str, str] = {}
    for row in range(2, sheet.max_row + 1):
        raw_id = sheet.cell(row=row, column=col_map[TEMPLATE_ID_COL]).value
        if raw_id is None:
            continue
        student_id = str(raw_id).strip()
        id_to_row[student_id] = row
        raw_name = sheet.cell(row=row, column=col_map[TEMPLATE_NAME_COL]).value
        id_to_name[student_id] = str(raw_name).strip() if raw_name else ""

    updated = 0
    sem_nota = 0
    not_found = 0

    for student_id, grade in report_map.items():
        if student_id not in id_to_row:
            not_found += 1
            if allow_add_new:
                new_row = sheet.max_row + 1
                id_to_row[student_id] = new_row
                sheet.cell(row=new_row, column=col_map[TEMPLATE_ID_COL]).value = student_id
            else:
                continue
        row = id_to_row[student_id]
        note_cell = sheet.cell(row=row, column=col_map[TEMPLATE_NOTE_COL])
        status_cell = sheet.cell(row=row, column=col_map[TEMPLATE_STATUS_COL])
        if grade is None:
            note_cell.value = "-"
            status_cell.value = "Sem nota"
            sem_nota += 1
        else:
            note_cell.value = grade
            status_cell.value = status_from_grade(grade)
        updated += 1

    template_without_report = sum(
        1 for student_id in id_to_row if student_id not in report_map
    )

    metrics = {
        "updated": updated,
        "sem_nota": sem_nota,
        "not_found": not_found,
        "template_without_report": template_without_report,
    }

    return report_map, id_to_name, metrics


def update_consolidated_sheet(
    sheet,
    uc_key: str,
    report_map: Dict[str, Optional[float]],
    id_to_name: Dict[str, str],
    uc_keys: List[str],
) -> None:
    """Atualiza a aba Notas Consolidadas para a UC especificada."""
    header = sheet[1]
    col_map = find_column_indexes(header)
    ensure_columns(col_map, [TEMPLATE_NAME_COL, uc_key], sheet.title)

    name_to_row: Dict[str, int] = {}
    for row in range(2, sheet.max_row + 1):
        raw_name = sheet.cell(row=row, column=col_map[TEMPLATE_NAME_COL]).value
        if raw_name is None:
            continue
        norm = normalize_name(str(raw_name))
        if norm not in name_to_row:
            name_to_row[norm] = row

    for student_id, grade in report_map.items():
        name = id_to_name.get(student_id, "")
        if not name:
            continue
        norm_name = normalize_name(name)
        if norm_name not in name_to_row:
            continue
        row = name_to_row[norm_name]
        cell = sheet.cell(row=row, column=col_map[uc_key])
        cell.value = "-" if grade is None else grade

    if TEMPLATE_MEDIA_COL in col_map and TEMPLATE_STATUS_COL in col_map:
        media_col = col_map[TEMPLATE_MEDIA_COL]
        status_col = col_map[TEMPLATE_STATUS_COL]
        for row in range(2, sheet.max_row + 1):
            media_cell = sheet.cell(row=row, column=media_col)
            status_cell = sheet.cell(row=row, column=status_col)
            if has_formula(media_cell) or has_formula(status_cell):
                continue
            grades: List[float] = []
            for key in uc_keys:
                if key not in col_map:
                    continue
                value = sheet.cell(row=row, column=col_map[key]).value
                grade = parse_grade(value)
                if grade is not None:
                    grades.append(grade)
            if not grades:
                media_cell.value = None
                status_cell.value = "Sem notas"
                continue
            avg = sum(grades) / len(grades)
            media_cell.value = avg
            status_cell.value = status_from_grade(avg)


def load_config(path: str) -> dict:
    """Carrega o arquivo de configuração JSON."""
    with open(path, "r", encoding="utf-8") as handle:
        return json.load(handle)


def main() -> None:
    """Executa o processo de consolidação."""
    parser = argparse.ArgumentParser(description="Consolida notas do Moodle no template SENAI.")
    parser.add_argument("--config", required=True, help="Caminho do arquivo JSON de configuração.")
    args = parser.parse_args()

    config = load_config(args.config)
    template_path = config["template_path"]
    input_dir = config["input_dir"]
    output_path = config["output_path"]
    allow_add_new = config.get("allow_add_new_students", False)
    ucs = config.get("ucs", [])
    if not ucs:
        raise ValueError("Nenhuma UC configurada em 'ucs'.")

    workbook = load_workbook(template_path)
    if TEMPLATE_SHEET_CONSOLIDATED not in workbook.sheetnames:
        raise ValueError(f"Aba '{TEMPLATE_SHEET_CONSOLIDATED}' não encontrada no template.")
    consolidated_sheet = workbook[TEMPLATE_SHEET_CONSOLIDATED]

    log_entries = []
    uc_keys = [uc["uc_key"] for uc in ucs]

    for uc in ucs:
        report_glob = uc["report_glob"]
        uc_key = uc["uc_key"]
        uc_sheet_name = uc["uc_sheet"]
        sheet_name = uc.get("sheet_name", "Notas")

        report_pattern = os.path.join(input_dir, report_glob)
        report_files = glob.glob(report_pattern)
        if not report_files:
            raise FileNotFoundError(f"Nenhum arquivo encontrado para padrão: {report_pattern}")
        report_path = report_files[0]

        if uc_sheet_name not in workbook.sheetnames:
            raise ValueError(f"Aba '{uc_sheet_name}' não encontrada no template.")
        uc_sheet = workbook[uc_sheet_name]

        df = read_report(report_path, sheet_name)
        report_map = build_report_map(df)

        report_map, id_to_name, metrics = update_uc_sheet(
            uc_sheet, report_map, allow_add_new
        )

        update_consolidated_sheet(
            consolidated_sheet, uc_key, report_map, id_to_name, uc_keys
        )

        log_entries.append(
            {
                "uc_key": uc_key,
                "uc_sheet": uc_sheet_name,
                "report_file": report_path,
                **metrics,
            }
        )

    workbook.save(output_path)

    print("Resumo da consolidação:\n")
    for entry in log_entries:
        print(f"UC: {entry['uc_key']}")
        print(f"  Arquivo: {entry['report_file']}")
        print(f"  Alunos atualizados: {entry['updated']}")
        print(f"  Sem nota: {entry['sem_nota']}")
        print(f"  IDs do relatório não encontrados no template: {entry['not_found']}")
        print(
            "  Alunos no template sem correspondência no relatório: "
            f"{entry['template_without_report']}"
        )
        print("")


if __name__ == "__main__":
    main()
