import os
import re
import shutil
import subprocess
import tempfile
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

from core.reconciler import resolve_shortcut, copy_to_local_temp, cleanup_temp_dir

FONT_RN = Font(name='Tahoma', size=16, bold=True, color='000000')
FILL_SHIPPED = PatternFill(start_color='FFFFC000', end_color='FFFFC000', fill_type='solid')  # Оранжевый #FFC000
THICK_SIDE = Side(style='thick')
THICK_BORDER = Border(left=THICK_SIDE, right=THICK_SIDE, top=THICK_SIDE, bottom=THICK_SIDE)
ALIGN_CENTER = Alignment(horizontal='center', vertical='center')


def launch_elekon_rdp(rdp_path: str):
    """Запускает Elekon.rdp через стандартный клиент mstsc.exe."""
    clean = resolve_shortcut(rdp_path)
    if not clean or not os.path.exists(clean):
        raise FileNotFoundError(f"Файл RDP не найден: {rdp_path}")
    subprocess.Popen(["mstsc.exe", clean], shell=False)


def read_windows_clipboard() -> str:
    """Читает текст из буфера обмена Windows."""
    try:
        res = subprocess.run(
            ["powershell", "-NoProfile", "-Command", "Get-Clipboard -Raw"],
            capture_output=True,
            text=True,
            timeout=5
        )
        return res.stdout or ""
    except Exception:
        return ""


def copy_to_windows_clipboard(text: str):
    """Копирует строку в буфер обмена Windows."""
    try:
        subprocess.run(
            ["clip"],
            input=text.encode("utf-16le"),
            check=True,
            timeout=5
        )
    except Exception:
        pass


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
    """Преобразует ДД.ММ.ГГГГ в ДД.ММ.ГГ (например 30.11.2026 -> 30.11.26)."""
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
    """Извлекает основное целое число количества (например из '56.' -> 56, из '5(6.)' -> 5)."""
    if val is None:
        return None
    if isinstance(val, (int, float)):
        try:
            return int(val)
        except Exception:
            return None
    s = str(val).strip()
    m = re.match(r'^(\d+)', s)
    return int(m.group(1)) if m else None


def parse_elekon_table(raw_text: str, filter_date: str = "", use_date_filter: bool = True):
    """
    Парсит скопированную таблицу из Elekon ('Отгрузка клиенту из филиала').
    Ожидаемые колонки в строке (разделитель Tab):
    [опц. чекбокс] | Клиент | Номер специи (PS) | Номер документа | Счета по заказу (Сч/Н) | Количество | Дата операции
    """
    records = []
    skipped_by_date = 0
    target_date = normalize_date_str(filter_date) if use_date_filter else ""

    if not raw_text or not raw_text.strip():
        return records, skipped_by_date

    lines = [ln for ln in raw_text.splitlines() if ln.strip()]

    for line in lines:
        low = line.lower()
        if "номер докумен" in low or "дата операции" in low or ("клиент" in low and "счета" in low):
            continue

        parts = [p.strip() for p in line.split("\t")]
        while parts and parts[0] == "":
            parts.pop(0)

        if len(parts) < 4:
            parts = [p.strip() for p in re.split(r'\s{2,}', line.strip()) if p.strip()]

        if len(parts) < 4:
            continue

        # Ищем дату операции (ДД.ММ.ГГГГ ...) в строке
        op_date_full = ""
        date_idx = -1
        for idx, p in enumerate(parts):
            d_norm = normalize_date_str(p)
            if d_norm:
                op_date_full = d_norm
                date_idx = idx
                break

        if target_date and op_date_full and op_date_full != target_date:
            skipped_by_date += 1
            continue

        client = parts[0]
        ps = ""
        doc_num = ""
        schn = ""
        qty = None

        # Ищем числовые колонки до даты: PS, Номер документа, Сч/Н, Количество
        end_search = date_idx if date_idx > 0 else len(parts)
        num_indices = [i for i in range(1, end_search) if re.match(r'^\d+$', parts[i])]

        if len(num_indices) >= 3:
            i_ps = num_indices[0]
            i_doc = num_indices[1]
            i_sn = num_indices[2]
            ps = parts[i_ps]
            doc_num = parts[i_doc]
            schn = parts[i_sn]
            if len(num_indices) >= 4:
                qty = int(parts[num_indices[3]])
            if i_ps > 1:
                client = " ".join(parts[:i_ps]).strip()
        else:
            continue

        if not ps or not doc_num or not schn:
            continue

        doc_date = op_date_full or target_date or datetime.now().strftime("%d.%m.%Y")
        records.append({
            "client": client,
            "ps": ps,
            "doc_num": doc_num,
            "schn": schn,
            "qty": qty,
            "date": doc_date,
            "date_obj": parse_date_obj(doc_date),
            "rn_text": f"р/н {doc_num} от {to_short_date(doc_date)}г"
        })

    return records, skipped_by_date


def apply_filial_shipment_to_posylka(posylka_path: str, records: list, output_path: str, make_backup: bool = True):
    """
    Копирует Посылку во временную локальную папку (не блокируя сетевой файл),
    находит незакрытые строки СТРОГО в блоке 'филиал' (не трогая 'Печатные платы')
    с точным совпадением PS + Сч/Н + Количество (Отгрузить!/Получено) и проверкой даты блока.
    Каждая запись из Elekon применяется ровно один раз (1-к-1).
    """
    real_pos = resolve_shortcut(posylka_path)
    if not real_pos or not os.path.exists(real_pos):
        raise FileNotFoundError(f"Файл Посылки не найден: {posylka_path}")

    if not records:
        raise ValueError("Нет записей для внесения в Посылку.")

    if make_backup and os.path.exists(output_path):
        b_dir = os.path.join(os.path.dirname(output_path), "Backups")
        os.makedirs(b_dir, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        shutil.copy2(output_path, os.path.join(b_dir, f"{ts}_{os.path.basename(output_path)}"))

    temp_dir = tempfile.mkdtemp(prefix="pcb_ship_")
    try:
        local_pos = copy_to_local_temp(real_pos, temp_dir, "posylka_ship")
        wb = openpyxl.load_workbook(local_pos)
        ws = wb['Посылка'] if 'Посылка' in wb.sheetnames else wb.active

        # 1. Собираем метаданные только по строкам блока 'филиал' (игнорируя 'Печатные платы')
        filial_candidates = []
        in_filial = False
        current_block_date = None

        for r in range(2, ws.max_row + 1):
            c1_str = str(ws.cell(row=r, column=1).value or "").strip().lower()
            c4_str = str(ws.cell(row=r, column=4).value or "").upper()
            c5_str = str(ws.cell(row=r, column=5).value or "").upper()

            if "ОТПРАВКА" in c4_str or "ОТПРАВКА" in c5_str:
                in_filial = False
                # Извлекаем дату отправки из заголовка блока (первая дата после 'ОТПРАВКА')
                banner = c4_str if "ОТПРАВКА" in c4_str else c5_str
                current_block_date = parse_date_obj(banner)
                continue

            if c1_str == "филиал" or "филиал" in c1_str:
                in_filial = True
                continue

            if not in_filial:
                continue

            # Защита: строки с заполненным 'Счет пп' (col C) или 'ОТК' (col H) не трогаем
            c3_val = str(ws.cell(row=r, column=3).value or "").strip()
            c8_val = str(ws.cell(row=r, column=8).value or "").strip().upper()
            if c3_val or "ОТК" in c8_val:
                continue

            c_ps = _clean_digits(ws.cell(row=r, column=2).value)
            c_sn = _clean_digits(ws.cell(row=r, column=4).value)
            if not c_ps or not c_sn:
                continue

            curr_rn = ws.cell(row=r, column=12).value
            has_rn = curr_rn is not None and str(curr_rn).strip() != ""

            qty_otg = _extract_int_qty(ws.cell(row=r, column=7).value)  # Колонка G: Отгрузить!
            qty_pol = _extract_int_qty(ws.cell(row=r, column=6).value)  # Колонка F: Получено

            filial_candidates.append({
                "row": r,
                "ps": c_ps,
                "schn": c_sn,
                "qty_otg": qty_otg,
                "qty_pol": qty_pol,
                "block_date": current_block_date,
                "has_rn": has_rn,
                "used": False
            })

        # Идём от самых свежих (нижних) строк к более старым
        filial_candidates.reverse()

        updated_rows = 0
        already_had_rn = 0
        not_found = []

        # 2. Для каждой записи из Elekon ищем ОДНУ точно подходящую строку (PS + Сч/Н + Кол-во + Дата)
        for rec in records:
            rec_ps = rec["ps"]
            rec_sn = rec["schn"]
            rec_qty = rec.get("qty")
            rec_date = rec.get("date_obj") or parse_date_obj(rec.get("date", ""))

            def date_ok(cand):
                # Накладная не может закрывать посылку, отправленную позже даты самой накладной
                if rec_date and cand["block_date"] and cand["block_date"] > rec_date:
                    return False
                return True

            # Кандидаты с тем же PS и Сч/Н и допустимой датой
            same_key = [
                c for c in filial_candidates
                if not c["used"] and c["ps"] == rec_ps and c["schn"] == rec_sn and date_ok(c)
            ]

            chosen = None

            # Приоритет 1: незакрытая строка с точным совпадением по 'Отгрузить!'
            if rec_qty is not None:
                for c in same_key:
                    if not c["has_rn"] and c["qty_otg"] == rec_qty:
                        chosen = c
                        break

            # Приоритет 2: незакрытая строка с точным совпадением по 'Получено' (до скобки, на случай техзапаса)
            if chosen is None and rec_qty is not None:
                for c in same_key:
                    if not c["has_rn"] and c["qty_pol"] == rec_qty:
                        chosen = c
                        break

            # Приоритет 3: если в Elekon количество не распозналось вообще — берём первую незакрытую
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

                for col_i in range(1, 13):
                    cell = ws.cell(row=r, column=col_i)
                    cell.fill = FILL_SHIPPED
                    cell.border = THICK_BORDER

                chosen["used"] = True
                chosen["has_rn"] = True
                updated_rows += 1
            else:
                # Проверяем, не закрыта ли уже точно такая же строка (PS + Сч/Н + Кол-во) ранее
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

        wb.save(output_path)
        wb.close()

        return {
            "total_records": len(records),
            "updated_rows": updated_rows,
            "already_had_rn": already_had_rn,
            "not_found": not_found,
            "output_path": output_path
        }
    finally:
        cleanup_temp_dir(temp_dir)
