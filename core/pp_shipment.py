import os
import re
import shutil
import tempfile
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

from core.reconciler import resolve_shortcut, copy_to_local_temp, cleanup_temp_dir

FONT_RN = Font(name='Tahoma', size=16, bold=True, color='000000')
FILL_PP_SHIPPED = PatternFill(start_color='FFFF99CC', end_color='FFFF99CC', fill_type='solid')  # Розовый #FF99CC
THICK_SIDE = Side(style='thick')
THICK_BORDER = Border(left=THICK_SIDE, right=THICK_SIDE, top=THICK_SIDE, bottom=THICK_SIDE)
ALIGN_CENTER = Alignment(horizontal='center', vertical='center')

DOC_PATTERN = re.compile(r'(?:0+-)?0*(\d+)\s+от\s+(\d{2}\.\d{2}\.\d{4})')
PS_PATTERN = re.compile(r'ps\s*(\d{4,7})', re.IGNORECASE)


def normalize_date_str(date_text: str) -> str:
    """Приводит дату к формату ДД.ММ.ГГГГ."""
    s = (date_text or "").strip()
    m = re.search(r'(\d{2})\.(\d{2})\.(\d{2,4})', s)
    if not m:
        return ""
    d, mo, y = m.groups()
    if len(y) == 2:
        y = "20" + y
    return f"{d}.{mo}.{y}"


def parse_date_obj(date_text: str):
    """Возвращает datetime.date из строки или None."""
    norm = normalize_date_str(date_text)
    if not norm:
        return None
    try:
        return datetime.strptime(norm, "%d.%m.%Y").date()
    except ValueError:
        return None


def to_short_date(date_ddmmyyyy: str) -> str:
    """Преобразует ДД.ММ.ГГГГ в ДД.ММ.ГГ (например 21.04.2026 -> 21.04.26)."""
    norm = normalize_date_str(date_ddmmyyyy)
    if not norm:
        return datetime.now().strftime("%d.%m.%y")
    d, mo, y = norm.split(".")
    return f"{d}.{mo}.{y[-2:]}"


def _clean_digits(val) -> str:
    if val is None:
        return ""
    s = str(val).replace(".0", "").strip()
    return s if s.isdigit() else ""


def _extract_int_qty(val):
    """Извлекает основное целое число количества (например из '52(54.)' -> 52, из '20.' -> 20)."""
    if val is None:
        return None
    if isinstance(val, (int, float)):
        try:
            return int(round(val))
        except Exception:
            return None
    s = str(val).replace("\xa0", "").replace(" ", "").replace(",", ".").strip()
    m = re.match(r'^(\d+)', s)
    return int(m.group(1)) if m else None


def parse_1c_universal_report(excel_path: str, filter_date: str = "", use_date_filter: bool = False):
    """
    Читает выгрузку из 1С ('Универсальный отчет: Реализация (акты, накладные, УПД) — Товары')
    через локальную временную копию.
    Извлекает: номер документа (без ведущих нулей), дату, PS из Номенклатуры и Количество.
    Формирует текст 'р/н {Номер} от {ДД.ММ.ГГ}'.
    """
    real_path = resolve_shortcut(excel_path)
    if not real_path or not os.path.exists(real_path):
        raise FileNotFoundError(f"Файл выгрузки 1С не найден: {excel_path}")

    target_date = normalize_date_str(filter_date) if use_date_filter else ""
    temp_dir = tempfile.mkdtemp(prefix="pcb_1c_")

    try:
        local_1c = copy_to_local_temp(real_path, temp_dir, "report_1c")
        wb = openpyxl.load_workbook(local_1c, data_only=True, read_only=True)
        ws = wb.active

        doc_col = None
        nom_col = None
        qty_col = None
        header_row_idx = None

        # 1. Ищем строку заголовков таблицы ('Реализация...', 'Номенклатура', 'Количество')
        for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=30, values_only=True), start=1):
            row_strs = [str(c).strip() if c is not None else "" for c in row]
            c_doc = c_nom = c_qty = None
            for idx, text in enumerate(row_strs):
                low = text.lower()
                if c_doc is None and ("реализация" in low or low == "документ"):
                    c_doc = idx
                elif c_nom is None and "номенклатура" in low:
                    c_nom = idx
                elif low == "количество":
                    c_qty = idx
            if c_doc is not None and c_nom is not None and c_qty is not None:
                doc_col, nom_col, qty_col = c_doc, c_nom, c_qty
                header_row_idx = r_idx
                break

        if header_row_idx is None:
            wb.close()
            raise ValueError(
                "Не найдены колонки «Реализация», «Номенклатура» и «Количество». "
                "Убедитесь, что файл выгружен через Универсальный отчет (Документ → Реализация → Товары)."
            )

        records = []
        skipped_by_date = 0
        skipped_other = 0

        # 2. Разбираем строки отчёта
        for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
            if not row or len(row) <= max(doc_col, nom_col, qty_col):
                continue

            doc_val = row[doc_col]
            nom_val = row[nom_col]
            qty_val = row[qty_col]

            doc_str = str(doc_val).strip() if doc_val is not None else ""
            nom_str = str(nom_val).strip() if nom_val is not None else ""

            if not doc_str or doc_str.lower().startswith("итого"):
                continue

            m_doc = DOC_PATTERN.search(doc_str)
            if not m_doc:
                skipped_other += 1
                continue

            doc_num = m_doc.group(1)   # например '144' или '1'
            doc_date = m_doc.group(2)  # например '21.04.2026'

            if target_date and doc_date != target_date:
                skipped_by_date += 1
                continue

            m_ps = PS_PATTERN.search(nom_str)
            if not m_ps:
                skipped_other += 1
                continue

            ps = m_ps.group(1)
            qty = _extract_int_qty(qty_val)

            records.append({
                "ps": ps,
                "doc_num": doc_num,
                "date": doc_date,
                "date_obj": parse_date_obj(doc_date),
                "qty": qty,
                "nomenclature": nom_str,
                "rn_text": f"р/н {doc_num} от {to_short_date(doc_date)}"
            })

        wb.close()

        # Сортируем хронологически (от ранних к поздним), чтобы при выгрузке за месяц/год
        # ранние реализации закрывали ранние посылки, а поздние — более свежие
        records.sort(key=lambda x: (x["date_obj"] or datetime.min.date(), int(x["doc_num"])))

        return records, skipped_by_date, skipped_other
    finally:
        cleanup_temp_dir(temp_dir)


def apply_pp_shipment_to_posylka(
    posylka_path: str,
    records: list,
    output_path: str = None,
    make_backup: bool = True,
    backup_dir: str = None
):
    """
    Обрабатывает Посылку во временной локальной копии, находит незакрытые строки
    СТРОГО в первом блоке 'Печатные платы' (не трогая блок 'филиал')
    по точному совпадению PS + Количество (Отгрузить!/Получено) и проверке даты блока.
    Проставляет 'р/н {Номер} от {ДД.ММ.ГГ}' в колонку L (12) и закрашивает строку (A–L) в розовый #FF99CC.
    Записывает результат прямо в target_path (по умолчанию — в исходную Посылку).
    """
    real_pos = resolve_shortcut(posylka_path)
    if not real_pos or not os.path.exists(real_pos):
        raise FileNotFoundError(f"Файл Посылки не найден: {posylka_path}")

    if not records:
        raise ValueError("Нет записей из 1С для внесения в Посылку.")

    target_path = output_path if output_path else real_pos

    if make_backup and os.path.exists(target_path):
        b_dir = backup_dir if backup_dir else os.path.join(os.path.dirname(target_path), "Backups")
        os.makedirs(b_dir, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        try:
            shutil.copy2(target_path, os.path.join(b_dir, f"{ts}_{os.path.basename(target_path)}"))
        except Exception:
            with open(target_path, 'rb') as f_src, open(os.path.join(b_dir, f"{ts}_{os.path.basename(target_path)}"), 'wb') as f_dst:
                shutil.copyfileobj(f_src, f_dst)

    temp_dir = tempfile.mkdtemp(prefix="pcb_pp_ship_")
    try:
        local_pos = copy_to_local_temp(real_pos, temp_dir, "posylka_pp")
        tmp_out = os.path.join(temp_dir, "posylka_pp_out.xlsx")

        wb = openpyxl.load_workbook(local_pos)
        ws = wb['Посылка'] if 'Посылка' in wb.sheetnames else wb.active

        # 1. Собираем строки ИСКЛЮЧИТЕЛЬНО первого блока ('Печатные платы'), строго до плашки 'филиал'
        pp_candidates = []
        in_pp_block = False
        current_block_date = None

        for r in range(2, ws.max_row + 1):
            c1_str = str(ws.cell(row=r, column=1).value or "").strip().lower()
            c4_str = str(ws.cell(row=r, column=4).value or "").upper()
            c5_str = str(ws.cell(row=r, column=5).value or "").upper()

            if "ОТПРАВКА" in c4_str or "ОТПРАВКА" in c5_str:
                in_pp_block = True
                banner = c4_str if "ОТПРАВКА" in c4_str else c5_str
                current_block_date = parse_date_obj(banner)
                continue

            if c1_str == "филиал" or "филиал" in c1_str:
                in_pp_block = False
                continue

            if not in_pp_block:
                continue

            c_ps = _clean_digits(ws.cell(row=r, column=2).value)
            if not c_ps:
                continue

            curr_rn = ws.cell(row=r, column=12).value
            has_rn = curr_rn is not None and str(curr_rn).strip() != ""

            qty_otg = _extract_int_qty(ws.cell(row=r, column=7).value)  # Колонка G: Отгрузить!
            qty_pol = _extract_int_qty(ws.cell(row=r, column=6).value)  # Колонка F: Получено

            pp_candidates.append({
                "row": r,
                "ps": c_ps,
                "qty_otg": qty_otg,
                "qty_pol": qty_pol,
                "block_date": current_block_date,
                "has_rn": has_rn,
                "used": False
            })

        # Идём снизу вверх (от ближайших по дате к более ранним)
        pp_candidates.reverse()

        updated_rows = 0
        already_had_rn = 0
        not_found = []

        # 2. Для каждой позиции из 1С ищем ОДНУ подходящую строку (PS + Кол-во + Дата)
        for rec in records:
            rec_ps = rec["ps"]
            rec_qty = rec.get("qty")
            rec_date = rec.get("date_obj") or parse_date_obj(rec.get("date", ""))

            def date_ok(cand):
                # Реализация не может закрывать посылку, отправленную позже даты документа 1С
                if rec_date and cand["block_date"] and cand["block_date"] > rec_date:
                    return False
                return True

            same_key = [
                c for c in pp_candidates
                if not c["used"] and c["ps"] == rec_ps and date_ok(c)
            ]

            chosen = None

            # Приоритет 1: незакрытая строка с точным совпадением по 'Отгрузить!'
            if rec_qty is not None:
                for c in same_key:
                    if not c["has_rn"] and c["qty_otg"] == rec_qty:
                        chosen = c
                        break

            # Приоритет 2: незакрытая строка с точным совпадением по 'Получено' (до скобки)
            if chosen is None and rec_qty is not None:
                for c in same_key:
                    if not c["has_rn"] and c["qty_pol"] == rec_qty:
                        chosen = c
                        break

            # Приоритет 3: если количество не указано
            if chosen is None and rec_qty is None:
                for c in same_key:
                    if not c["has_rn"]:
                        chosen = c
                        break

            if chosen is not None:
                r = chosen["row"]
                rn_cell = ws.cell(row=r, column=12)
                rn_cell.value = rec["rn_text"]
                rn_cell.font = FONT_RN
                rn_cell.alignment = ALIGN_CENTER

                # Красим строку A–L в розовый #FF99CC с жирными границами, не сбивая цвет шрифтов A–K
                for col_i in range(1, 13):
                    cell = ws.cell(row=r, column=col_i)
                    cell.fill = FILL_PP_SHIPPED
                    cell.border = THICK_BORDER

                chosen["used"] = True
                chosen["has_rn"] = True
                updated_rows += 1
            else:
                # Проверяем, не закрыта ли уже такая же позиция ранее
                closed_match = None
                for c in same_key:
                    if c["has_rn"] and (rec_qty is None or c["qty_otg"] == rec_qty or c["qty_pol"] == rec_qty):
                        closed_match = c
                        break

                if closed_match is not None:
                    closed_match["used"] = True
                    already_had_rn += 1
                else:
                    qty_note = f" (кол-во {rec_qty} шт.)" if rec_qty is not None else ""
                    not_found.append({
                        **rec,
                        "rn_text": f"{rec['rn_text']}{qty_note}"
                    })

        wb.save(tmp_out)
        wb.close()

        try:
            shutil.copyfile(tmp_out, target_path)
        except PermissionError:
            raise PermissionError(
                "Файл Посылки сейчас открыт в Excel! Закройте его на пару секунд и нажмите кнопку снова "
                "(или нажмите «Сохранить копию...»)."
            )

        return {
            "total_records": len(records),
            "updated_rows": updated_rows,
            "already_had_rn": already_had_rn,
            "not_found": not_found,
            "output_path": target_path
        }
    finally:
        cleanup_temp_dir(temp_dir)
