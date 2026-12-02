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
    s = str(val).replace("\xa0", "").replace(" ", "").strip()
    m = re.match(r'^(\d+)', s)
    return int(m.group(1)) if m else None


def _find_exact_subset(candidates: list, target_qty: int, qty_field: str):
    """
    Ищет комбинацию незакрытых строк (предпочитая более свежие),
    которая в сумме по qty_field даёт ровно target_qty.
    """
    pool = [c for c in candidates if c.get(qty_field) is not None and 0 < c[qty_field] <= target_qty]
    if len(pool) < 2:
        return None

    # Ограничиваем глубину поиска до 25 последних кандидатов для мгновенной работы
    pool = pool[:25]
    total_avail = sum(c[qty_field] for c in pool)
    if total_avail < target_qty:
        return None
    if total_avail == target_qty:
        return pool

    # Суффиксные суммы для быстрого отсечения
    suffix_sums = [0] * (len(pool) + 1)
    for i in range(len(pool) - 1, -1, -1):
        suffix_sums[i] = suffix_sums[i + 1] + pool[i][qty_field]

    result = []

    def dfs(idx: int, curr_sum: int, chosen: list) -> bool:
        if curr_sum == target_qty:
            result.extend(chosen)
            return True
        if idx >= len(pool) or curr_sum > target_qty or curr_sum + suffix_sums[idx] < target_qty:
            return False
        # Пробуем взять текущий элемент
        chosen.append(pool[idx])
        if dfs(idx + 1, curr_sum + pool[idx][qty_field], chosen):
            return True
        chosen.pop()
        # Пробуем пропустить текущий элемент
        return dfs(idx + 1, curr_sum, chosen)

    if dfs(0, 0, []):
        return result
    return None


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


def apply_filial_shipment_to_posylka(
    posylka_path: str,
    records: list,
    output_path: str = None,
    make_backup: bool = True,
    backup_dir: str = None
):
    """
    Обрабатывает Посылку во временной локальной копии, находит незакрытые строки
    СТРОГО в блоке 'филиал' (не трогая 'Печатные платы') по (PS + Сч/Н + Кол-во + Дата),
    включая сборные отгрузки (когда сумма нескольких открытых строк равна количеству в Elekon),
    проставляет 'р/н ... от ДД.ММ.ГГг' и закрашивает строки (#FFC000),
    после чего записывает прямо в output_path (по умолчанию — прямо в исходную Посылку).
    """
    real_pos = resolve_shortcut(posylka_path)
    if not real_pos or not os.path.exists(real_pos):
        raise FileNotFoundError(f"Файл Посылки не найден: {posylka_path}")

    if not records:
        raise ValueError("Нет записей для внесения в Посылку.")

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

    temp_dir = tempfile.mkdtemp(prefix="pcb_ship_")
    try:
        local_pos = copy_to_local_temp(real_pos, temp_dir, "posylka_ship")
        tmp_out = os.path.join(temp_dir, "posylka_ship_out.xlsx")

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

        filial_candidates.reverse()

        updated_rows = 0
        already_had_rn = 0
        not_found = []

        def mark_row(cand, rn_text: str):
            r = cand["row"]
            rn_cell = ws.cell(row=r, column=12)
            rn_cell.value = rn_text
            rn_cell.font = FONT_RN
            rn_cell.alignment = ALIGN_CENTER

            for col_i in range(1, 13):
                cell = ws.cell(row=r, column=col_i)
                cell.fill = FILL_SHIPPED
                cell.border = THICK_BORDER

            cand["used"] = True
            cand["has_rn"] = True

        # 2. Для каждой записи из Elekon ищем точное совпадение (1 строка или сумма нескольких строк)
        for rec in records:
            rec_ps = rec["ps"]
            rec_sn = rec["schn"]
            rec_qty = rec.get("qty")
            rec_date = rec.get("date_obj") or parse_date_obj(rec.get("date", ""))

            def date_ok(cand):
                if rec_date and cand["block_date"] and cand["block_date"] > rec_date:
                    return False
                return True

            same_key = [
                c for c in filial_candidates
                if not c["used"] and c["ps"] == rec_ps and c["schn"] == rec_sn and date_ok(c)
            ]
            open_same_key = [c for c in same_key if not c["has_rn"]]

            chosen_list = []

            # Приоритет 1: точное совпадение 1 строки по 'Отгрузить!'
            if rec_qty is not None:
                for c in open_same_key:
                    if c["qty_otg"] == rec_qty:
                        chosen_list = [c]
                        break

            # Приоритет 2: точное совпадение 1 строки по 'Получено' (до скобки)
            if not chosen_list and rec_qty is not None:
                for c in open_same_key:
                    if c["qty_pol"] == rec_qty:
                        chosen_list = [c]
                        break

            # Приоритет 3: сборная отгрузка — несколько открытых строк в сумме дают ровно rec_qty (по 'Отгрузить!')
            if not chosen_list and rec_qty is not None and len(open_same_key) >= 2:
                subset = _find_exact_subset(open_same_key, rec_qty, "qty_otg")
                if subset:
                    chosen_list = subset

            # Приоритет 4: сборная отгрузка по 'Получено'
            if not chosen_list and rec_qty is not None and len(open_same_key) >= 2:
                subset = _find_exact_subset(open_same_key, rec_qty, "qty_pol")
                if subset:
                    chosen_list = subset

            # Приоритет 5: если количество в Elekon не распознано
            if not chosen_list and rec_qty is None and open_same_key:
                chosen_list = [open_same_key[0]]

            if chosen_list:
                for c in chosen_list:
                    mark_row(c, rec["rn_text"])
                    updated_rows += 1
            else:
                closed_match = None
                for c in same_key:
                    if c["has_rn"] and (rec_qty is None or c["qty_otg"] == rec_qty or c["qty_pol"] == rec_qty):
                        closed_match = c
                        break

                if closed_match is not None:
                    closed_match["used"] = True
                    already_had_rn += 1
                else:
                    qty_note = f" (в Elekon {rec_qty} шт." if rec_qty is not None else ""
                    if open_same_key and rec_qty is not None:
                        open_sum = sum(c["qty_otg"] or 0 for c in open_same_key)
                        qty_note += f", в Посылке открыто {len(open_same_key)} стр. на сумму {open_sum} шт.)"
                    elif qty_note:
                        qty_note += ")"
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
