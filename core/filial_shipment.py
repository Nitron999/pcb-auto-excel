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

ORG_STOPWORDS = {
    "ооо", "оао", "зао", "пао", "ао", "ип", "нпп", "нпо", "нпф", "нпц",
    "нии", "цнии", "фгуп", "фгбу", "фгаоу", "гуп", "муп", "гбу", "кб",
    "скб", "окб", "гк", "тк", "тпк", "мпотк", "пп", "завод", "фирма",
    "компания", "группа", "групп", "центр", "институт", "университет",
    "академия", "лаборатория", "автоматизация", "автоматика", "сервис",
    "пром", "торг", "трейд", "платы", "компонент", "плюс", "рус",
    "система", "системы", "прибор", "электро", "техно", "инновация",
    "сенсор", "предприятие", "электроника", "автомотив", "технологии",
    "разработок",
}
LEGAL_FORM_WORDS = {
    "ооо", "оао", "зао", "пао", "ао", "ип", "нпп", "нпо", "нпф", "нпц",
    "нии", "цнии", "фгуп", "фгбу", "фгаоу", "гуп", "муп", "гбу",
}
ORG_SUBSTRINGS = ("сертиф", "печатн")
CH_L_PATTERN = re.compile(
    r'\(\s*(?:ч\.?\s*/?\s*л\.?|ф\.?\s*/?\s*л\.?|физ\.?\s*л(?:ицо)?\.?|частн\w*)\s*\)',
    re.IGNORECASE
)
PATRONYMIC_ENDINGS = (
    "ович", "евич", "ьевич", "ич",
    "овна", "евна", "ьевна", "ична", "инична",
    "оглы", "кызы", "улы", "кизи",
)
CHECKBOX_TOKENS = {"", "true", "false", "да", "нет", "✓", "☑", "☐", "v"}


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


def _norm_schn(val) -> str:
    """Нормализует номер счёта без ведущих нулей ('0671' -> '671', '0056' -> '56')."""
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    s = s.strip(" .")
    if s.isdigit():
        return s.lstrip("0") or "0"
    return ""


def _extract_schn_set(val) -> set:
    """Извлекает все нормализованные номера счетов из ячейки Посылки ('0671' -> {'671'})."""
    if val is None:
        return set()
    if isinstance(val, float) and val.is_integer():
        return {str(int(val))}
    if isinstance(val, int):
        return {str(val)}
    s = str(val).strip()
    if not s:
        return set()
    if s.endswith(".0") and s[:-2].strip().isdigit():
        return {s[:-2].strip().lstrip("0") or "0"}
    return {(n.lstrip("0") or "0") for n in re.findall(r'\d+', s)}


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


def _parse_invoice_list(val: str) -> list:
    """Разбирает графу '№№ счетов' ('25750', '0671' или '23162, 23942') в список номеров без ведущих нулей."""
    s = (val or "").strip()
    if not s:
        return []
    if not re.match(r'^\d+(?:[\s,;]+\d+)*$', s):
        return []
    return [(n.lstrip("0") or "0") for n in re.findall(r'\d+', s)]


def _normalize_fio(name: str) -> str:
    """Нормализует ФИО: убирает любые примечания в скобках (МСК), (Москва), (чл), (ПП) и т.п., ё -> е."""
    s = (name or "").strip()
    s = re.sub(r'\([^)]*\)', ' ', s)
    s = re.sub(r'\([^)]*$', ' ', s)
    s = s.lower().replace("ё", "е")
    s = re.sub(r'[^а-яa-z\s]', ' ', s)
    s = re.sub(r'\s+', ' ', s).strip()
    return s


def _fio_match_level(cand_fio: str, rec_fio: str) -> int:
    """
    Оценивает совпадение нормализованных ФИО:
    3 - полное совпадение ФИО (или все слова rec_fio присутствуют в строке Посылки)
    2 - совпадение Фамилия + Имя
    1 - совпадение фамилии (допускается только при точном совпадении номера счёта Сч/Н)
    0 - нет совпадения
    """
    if not cand_fio or not rec_fio:
        return 0
    if cand_fio == rec_fio:
        return 3
    c_words = cand_fio.split()
    r_words = rec_fio.split()
    c_set = set(c_words)
    r_set = set(r_words)
    if len(r_words) >= 2 and r_set.issubset(c_set):
        return 3
    if len(r_words) >= 2 and len(c_words) >= 2:
        if c_words[:2] == r_words[:2] or (r_words[0] in c_set and r_words[1] in c_set):
            return 2
    if r_words and r_words[0] in c_set:
        return 1
    return 0


def _is_private_person(name: str) -> bool:
    """
    Определяет, является ли строка в колонке 'Клиент' частным лицом (ФИО).
    Допускает примечания в скобках после ФИО вроде (МСК), (Москва), (чл), (ПП), (СДЭК),
    но жёстко исключает ООО/АО/ПАО/ЗАО/ИП/НПП/ФГБУ и любые организации.
    """
    if not name or not name.strip():
        return False
    raw = name.strip()

    paren_parts = re.findall(r'\(([^)]*)\)', raw)
    base_part = re.sub(r'\([^)]*\)', ' ', raw)
    base_part = re.sub(r'\([^)]*$', ' ', base_part).strip(" .,\t")

    if not base_part:
        return False

    base_low = base_part.lower().replace("ё", "е")

    # В основном имени ЧЛ не бывает кавычек и цифр
    if re.search(r'["«»\d]', base_part):
        return False

    for sub in ORG_SUBSTRINGS:
        if sub in base_low:
            return False

    base_tokens = re.findall(r'[а-яa-z]+', base_low)
    if any(t in ORG_STOPWORDS for t in base_tokens):
        return False

    # В скобках у ЧЛ не может быть правовой формы юрлица (ООО, АО, ИП, ФГБУ, НПП и т.п.)
    for p in paren_parts:
        p_low = p.lower().replace("ё", "е")
        p_tokens = re.findall(r'[а-яa-z]+', p_low)
        if any(t in LEGAL_FORM_WORDS for t in p_tokens):
            return False

    has_chl_tag = bool(CH_L_PATTERN.search(raw))

    # Фамилия + инициалы (например "Иванов И.И." или "Иванов И. И.")
    if re.match(r'^[А-ЯЁа-яё]+(?:-[А-ЯЁа-яё]+)?\s+[А-ЯЁа-яё]\.\s*[А-ЯЁа-яё]\.?$', base_part):
        return True

    words = [w.strip(".,") for w in base_part.split() if w.strip(".,")]
    if not words:
        return False

    # Все слова в ФИО должны быть на кириллице (допускается дефис в двойной фамилии)
    for w in words:
        if not re.match(r'^[А-ЯЁа-яё]+(?:-[А-ЯЁа-яё]+)?$', w):
            return False

    # Явная пометка (чл)/(фл) + 2–3 кириллических слова
    if has_chl_tag and 2 <= len(words) <= 3:
        return True

    # Стандартное ФИО: 3 слова и 3-е слово оканчивается как отчество (или инициал)
    if len(words) == 3:
        patr = words[2].lower().replace("ё", "е")
        if any(patr.endswith(end) for end in PATRONYMIC_ENDINGS) or len(patr) == 1:
            return True

    return False


def _split_elekon_lines(raw_text: str) -> list:
    """
    Разбивает вставленный текст на строки.
    Если при вставке через Ctrl+V переносы строк пропали и строки склеились
    после даты ('09.12.2026Алмаз-Фазотрон' или 'ДатаКожухов'), аккуратно разделяет их.
    """
    text = (raw_text or "").replace("\r\n", "\n").replace("\r", "\n")
    out_lines = []
    for raw_ln in text.split("\n"):
        ln = raw_ln.strip()
        if not ln:
            continue
        # Если в начале строки приклеилась шапка к первой записи
        ln = re.sub(
            r'^\s*Клиент\b.*?(?:Дата\s+операции|Дата)\s*(?=[А-ЯЁA-Z✓☑☐])',
            '',
            ln,
            flags=re.IGNORECASE
        ).strip()
        if not ln:
            continue
        date_matches = list(re.finditer(r'\d{2}\.\d{2}\.\d{2,4}(?:\s+\d{2}:\d{2}:\d{2})?', ln))
        if len(date_matches) > 1:
            start = 0
            for m in date_matches:
                chunk = ln[start:m.end()].strip()
                if chunk:
                    out_lines.append(chunk)
                start = m.end()
            tail = ln[start:].strip()
            if tail:
                out_lines.append(tail)
        else:
            out_lines.append(ln)
    return out_lines


def _find_exact_subset(candidates: list, target_qty: int, qty_field: str):
    """
    Ищет комбинацию незакрытых строк (предпочитая более свежие),
    которая в сумме по qty_field даёт ровно target_qty.
    """
    pool = [c for c in candidates if c.get(qty_field) is not None and 0 < c[qty_field] <= target_qty]
    if len(pool) < 2:
        return None

    pool = pool[:25]
    total_avail = sum(c[qty_field] for c in pool)
    if total_avail < target_qty:
        return None
    if total_avail == target_qty:
        return pool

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
        chosen.append(pool[idx])
        if dfs(idx + 1, curr_sum + pool[idx][qty_field], chosen):
            return True
        chosen.pop()
        return dfs(idx + 1, curr_sum, chosen)

    if dfs(0, 0, []):
        return result
    return None


def parse_elekon_table(raw_text: str, filter_date: str = "", use_date_filter: bool = True):
    """
    Автоматически распознаёт форматы таблиц из Elekon:
    1) 'Отгрузка клиенту из филиала':
       [чекбокс] | Клиент | PS | Номер документа | Сч/Н | Количество | Дата операции
    2) 'Документы реализации' с графой счёта:
       [чекбокс] | Клиент | Номер | №№ счетов | Дата
       -> берутся ТОЛЬКО частные лица (ФИО, включая пометки в скобках вроде (МСК), (Москва), (ПП)),
          привязка по ФИО + Сч/Н + Дата.
    3) 'Документы реализации' без графы счёта:
       [чекбокс] | Клиент | Номер | Дата
       -> берутся ТОЛЬКО частные лица (ФИО), привязка по ФИО + Дата.
    """
    records = []
    skipped_by_date = 0
    target_date = normalize_date_str(filter_date) if use_date_filter else ""

    if not raw_text or not raw_text.strip():
        return records, skipped_by_date

    lines = _split_elekon_lines(raw_text)

    for line in lines:
        low = line.lower()
        if (
            "номер докумен" in low
            or "дата операции" in low
            or "№№ счетов" in low
            or ("клиент" in low and "счета" in low)
            or ("клиент" in low and "номер" in low and "дата" in low)
        ):
            continue

        parts = [p.strip() for p in line.split("\t")]
        while parts and parts[0].lower() in CHECKBOX_TOKENS:
            parts.pop(0)
        if len(parts) >= 4 and parts[0] in {"0", "1", "-1", "+", "-"} and not parts[1].isdigit():
            parts.pop(0)

        if len(parts) < 3:
            parts = [p.strip() for p in re.split(r'\s{2,}', line.strip()) if p.strip()]
            while parts and parts[0].lower() in CHECKBOX_TOKENS:
                parts.pop(0)

        if len(parts) < 3:
            m_space4 = re.match(
                r'^(.+?)\s+(\d{3,8})\s+(\d{1,8}(?:\s*,\s*\d{1,8})*)\s+(\d{2}\.\d{2}\.\d{2,4})(?:\s+.*)?$',
                line.strip()
            )
            if m_space4:
                parts = [m_space4.group(1).strip(), m_space4.group(2), m_space4.group(3), m_space4.group(4)]
            else:
                m_space3 = re.match(r'^(.+?)\s+(\d{3,8})\s+(\d{2}\.\d{2}\.\d{2,4})(?:\s+.*)?$', line.strip())
                if m_space3:
                    parts = [m_space3.group(1).strip(), m_space3.group(2), m_space3.group(3)]
                else:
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

        end_search = date_idx if date_idx > 0 else len(parts)
        num_indices = [i for i in range(1, end_search) if re.match(r'^\d+$', parts[i])]

        # РЕЖИМ 1: Стандартная таблица 'Отгрузка клиенту из филиала' (PS, Номер док, Сч/Н, [Кол-во], Дата)
        if len(num_indices) >= 3:
            i_ps = num_indices[0]
            i_doc = num_indices[1]
            i_sn = num_indices[2]
            ps = parts[i_ps]
            doc_num = parts[i_doc]
            schn = _norm_schn(parts[i_sn]) or parts[i_sn]
            qty = int(parts[num_indices[3]]) if len(num_indices) >= 4 else None
            client = " ".join(parts[:i_ps]).strip() if i_ps > 1 else parts[0]

            if not ps or not doc_num or not schn:
                continue

            doc_date = op_date_full or target_date or datetime.now().strftime("%d.%m.%Y")
            records.append({
                "match_mode": "ps_schn",
                "client": client,
                "ps": ps,
                "doc_num": doc_num,
                "schn": schn,
                "qty": qty,
                "date": doc_date,
                "date_obj": parse_date_obj(doc_date),
                "rn_text": f"р/н {doc_num} от {to_short_date(doc_date)}г"
            })
            continue

        # РЕЖИМ 2А: 'Документы реализации' с графой '№№ счетов': Клиент | Номер | №№ счетов | Дата -> ТОЛЬКО ЧЛ
        if date_idx >= 3 and re.match(r'^\d+$', parts[date_idx - 2]):
            inv_raw = parts[date_idx - 1]
            inv_list = _parse_invoice_list(inv_raw)
            if inv_list or inv_raw == "":
                doc_num = parts[date_idx - 2]
                client = " ".join(p for p in parts[:date_idx - 2] if p).strip()
                if client and doc_num and _is_private_person(client):
                    doc_date = op_date_full or target_date or datetime.now().strftime("%d.%m.%Y")
                    records.append({
                        "match_mode": "fio",
                        "client": client,
                        "fio_key": _normalize_fio(client),
                        "ps": "ЧЛ (ФИО+Сч)" if inv_list else "ЧЛ (ФИО)",
                        "doc_num": doc_num,
                        "schn": ", ".join(inv_list) if inv_list else "—",
                        "schn_list": inv_list,
                        "qty": None,
                        "date": doc_date,
                        "date_obj": parse_date_obj(doc_date),
                        "rn_text": f"р/н {doc_num} от {to_short_date(doc_date)}г"
                    })
                continue

        # РЕЖИМ 2Б: 'Документы реализации' без графы счёта: Клиент | Номер | Дата -> ТОЛЬКО ЧЛ
        if len(num_indices) == 1 and date_idx >= 2:
            i_doc = num_indices[0]
            doc_num = parts[i_doc]
            client = " ".join(p for p in parts[:i_doc] if p).strip()
            if not client or not doc_num:
                continue
            if not _is_private_person(client):
                continue

            doc_date = op_date_full or target_date or datetime.now().strftime("%d.%m.%Y")
            records.append({
                "match_mode": "fio",
                "client": client,
                "fio_key": _normalize_fio(client),
                "ps": "ЧЛ (ФИО)",
                "doc_num": doc_num,
                "schn": "—",
                "schn_list": [],
                "qty": None,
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
    СТРОГО в блоке 'филиал' (не трогая 'Печатные платы'):
    - для 'Отгрузка клиенту из филиала': по (PS + Сч/Н + Кол-во + Дата), включая сборные отгрузки;
    - для 'Документы реализации' (частные лица): по (ФИО + Сч/Н) без зависимости от ведущих нулей
      (например '0671' == '671', '0056' == '56'), скобок вроде (МСК)/(Москва)/(ПП) и дефисов.
    Проставляет 'р/н ... от ДД.ММ.ГГг' и закрашивает строки (#FFC000),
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
            c1_raw = str(ws.cell(row=r, column=1).value or "").strip()
            c1_str = c1_raw.lower()
            c4_raw = ws.cell(row=r, column=4).value
            c4_str = str(c4_raw or "").upper()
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
            c_sn_set = _extract_schn_set(c4_raw)
            c_sn_norm = _norm_schn(c4_raw) or (next(iter(c_sn_set)) if c_sn_set else "")

            # Для стандартного режима нужен PS, а для ЧЛ достаточно Фирмы и Сч/Н
            if not c_ps and not (c1_raw and c_sn_set):
                continue

            curr_rn = ws.cell(row=r, column=12).value
            has_rn = curr_rn is not None and str(curr_rn).strip() != ""

            qty_otg = _extract_int_qty(ws.cell(row=r, column=7).value)  # Колонка G: Отгрузить!
            qty_pol = _extract_int_qty(ws.cell(row=r, column=6).value)  # Колонка F: Получено

            filial_candidates.append({
                "row": r,
                "ps": c_ps,
                "schn": c_sn_norm,
                "schn_set": c_sn_set,
                "firm_raw": c1_raw,
                "firm_fio": _normalize_fio(c1_raw),
                "firm_is_private": _is_private_person(c1_raw),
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

        # Сначала обычные записи (PS + Сч/Н), затем ЧЛ в хронологическом порядке
        ps_records = [r for r in records if r.get("match_mode") != "fio"]
        fio_records = sorted(
            [r for r in records if r.get("match_mode") == "fio"],
            key=lambda x: (
                x.get("date_obj") or datetime.min.date(),
                int(x["doc_num"]) if str(x.get("doc_num", "")).isdigit() else 0
            )
        )

        # 2А. Стандартный режим: PS + Сч/Н + Кол-во + Дата
        for rec in ps_records:
            rec_ps = rec["ps"]
            rec_sn_norm = _norm_schn(rec["schn"]) or rec["schn"]
            rec_qty = rec.get("qty")
            rec_date = rec.get("date_obj") or parse_date_obj(rec.get("date", ""))

            def date_ok(cand):
                if rec_date and cand["block_date"] and cand["block_date"] > rec_date:
                    return False
                return True

            same_key = [
                c for c in filial_candidates
                if not c["used"] and c["ps"] and c["ps"] == rec_ps and rec_sn_norm in c["schn_set"] and date_ok(c)
            ]
            open_same_key = [c for c in same_key if not c["has_rn"]]

            chosen_list = []

            if rec_qty is not None:
                for c in open_same_key:
                    if c["qty_otg"] == rec_qty:
                        chosen_list = [c]
                        break

            if not chosen_list and rec_qty is not None:
                for c in open_same_key:
                    if c["qty_pol"] == rec_qty:
                        chosen_list = [c]
                        break

            if not chosen_list and rec_qty is not None and len(open_same_key) >= 2:
                subset = _find_exact_subset(open_same_key, rec_qty, "qty_otg")
                if subset:
                    chosen_list = subset

            if not chosen_list and rec_qty is not None and len(open_same_key) >= 2:
                subset = _find_exact_subset(open_same_key, rec_qty, "qty_pol")
                if subset:
                    chosen_list = subset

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

        # 2Б. Режим 'Документы реализации': ТОЛЬКО частные лица (ФИО + Сч/Н + Дата)
        for rec in fio_records:
            rec_fio = rec.get("fio_key") or _normalize_fio(rec.get("client", ""))
            rec_words = rec_fio.split()
            rec_date = rec.get("date_obj") or parse_date_obj(rec.get("date", ""))
            rec_schn_set = {(_norm_schn(s) or s) for s in (rec.get("schn_list") or []) if s}

            def date_ok_fio(cand):
                if rec_date and cand["block_date"] and cand["block_date"] > rec_date:
                    return False
                return True

            if rec_schn_set:
                matched_by_date = [
                    c for c in filial_candidates
                    if not c["used"]
                    and bool(c["schn_set"] & rec_schn_set)
                    and date_ok_fio(c)
                    and _fio_match_level(c["firm_fio"], rec_fio) >= 1
                ]

                if matched_by_date:
                    matched_cands = matched_by_date
                else:
                    matched_cands = [
                        c for c in filial_candidates
                        if not c["used"]
                        and bool(c["schn_set"] & rec_schn_set)
                        and _fio_match_level(c["firm_fio"], rec_fio) >= 1
                    ]

                open_cands = [c for c in matched_cands if not c["has_rn"]]

                if open_cands:
                    for c in open_cands:
                        mark_row(c, rec["rn_text"])
                        updated_rows += 1
                else:
                    closed_cands = [c for c in matched_cands if c["has_rn"]]
                    if closed_cands:
                        for c in closed_cands:
                            c["used"] = True
                        already_had_rn += 1
                    else:
                        other_open = sorted({
                            c["schn"] for c in filial_candidates
                            if not c["used"]
                            and not c["has_rn"]
                            and _fio_match_level(c["firm_fio"], rec_fio) >= 2
                            and c["schn"]
                        })
                        same_schn_other_firm = sorted({
                            c["firm_raw"] for c in filial_candidates
                            if bool(c["schn_set"] & rec_schn_set) and c["firm_raw"]
                        })
                        if same_schn_other_firm:
                            note = f" (Сч/Н есть в Посылке на имя: {', '.join(same_schn_other_firm[:2])})"
                        elif other_open:
                            note = f" (в Посылке открыты другие Сч/Н: {', '.join(other_open[:4])})"
                        else:
                            note = " (нет в блоке «филиал» Посылки)"
                        not_found.append({
                            **rec,
                            "rn_text": f"{rec['rn_text']}{note}"
                        })
            else:
                matched_cands = [
                    c for c in filial_candidates
                    if not c["used"] and c["firm_is_private"] and date_ok_fio(c) and _fio_match_level(c["firm_fio"], rec_fio) == 3
                ]
                if not matched_cands and len(rec_words) >= 2:
                    matched_cands = [
                        c for c in filial_candidates
                        if not c["used"] and c["firm_is_private"] and date_ok_fio(c) and _fio_match_level(c["firm_fio"], rec_fio) >= 2
                    ]

                open_cands = [c for c in matched_cands if not c["has_rn"]]

                if open_cands:
                    anchor = open_cands[0]
                    if anchor["schn"]:
                        chosen_group = [c for c in open_cands if c["schn"] == anchor["schn"]]
                    else:
                        chosen_group = [anchor]

                    for c in chosen_group:
                        mark_row(c, rec["rn_text"])
                        updated_rows += 1
                else:
                    closed_cands = [c for c in matched_cands if c["has_rn"]]
                    if closed_cands:
                        anchor = closed_cands[0]
                        for c in closed_cands:
                            if not anchor["schn"] or c["schn"] == anchor["schn"]:
                                c["used"] = True
                        already_had_rn += 1
                    else:
                        not_found.append(rec)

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
