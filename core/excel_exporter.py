import os
import shutil
import tempfile
import uuid
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ==============================================================================
# НАСТРОЙКИ СТИЛЕЙ И ОФОРМЛЕНИЯ (СТАНДАРТ ТАБЛИЦЫ ПОСЫЛКИ)
# ==============================================================================
FONT_FIRM = Font(name='Tahoma', size=18, bold=True)
FONT_DATA_BLACK = Font(name='Tahoma', size=16, bold=True, color='000000')
FONT_DATA_RED = Font(name='Tahoma', size=16, bold=True, color='FF0000')
FONT_DATA_BLUE = Font(name='Tahoma', size=16, bold=True, color='0000FF')
FONT_FILIAL_HDR = Font(name='Tahoma', size=18, bold=True, color='FFFFFF')

FILL_SAMOVYVOZ_FILIAL = PatternFill(start_color='FFFFC000', end_color='FFFFC000', fill_type='solid')  # Оранжевый #FFC000
FILL_SAMOVYVOZ_PP = PatternFill(start_color='FFFF99CC', end_color='FFFF99CC', fill_type='solid')      # Розовый #FF99CC
FILL_FILIAL = PatternFill(start_color='FFFF0000', end_color='FFFF0000', fill_type='solid')            # Красный #FF0000
NO_FILL = PatternFill(fill_type=None)

THICK_SIDE = Side(style='thick')
THICK_BORDER = Border(left=THICK_SIDE, right=THICK_SIDE, top=THICK_SIDE, bottom=THICK_SIDE)

ALIGN_CENTER = Alignment(horizontal='center', vertical='center')
ALIGN_LEFT = Alignment(horizontal='left', vertical='center')

COLS_ORDER = [
    'Фирма', 'PS', 'Счет пп   ', 'Сч/Н', 'По счету', 'Получено', 'Отгрузить!',
    'Этикетка', 'на складе!', 'долг', 'Доставка', 'Расходная накладная'
]


def _safe_copy_read_only(src_path, dst_path):
    """Копирует файл в режиме только-чтение без блокировки сетевого оригинала."""
    try:
        shutil.copy2(src_path, dst_path)
    except Exception:
        with open(src_path, 'rb') as f_src, open(dst_path, 'wb') as f_dst:
            shutil.copyfileobj(f_src, f_dst)


def _safe_overwrite_target(tmp_out_path, output_path):
    """
    Безопасно записывает готовый локальный файл поверх целевого (в том числе прямо в Посылку).
    Если файл открыт в Excel, выдаёт понятное сообщение без повреждения оригинала.
    """
    try:
        shutil.copyfile(tmp_out_path, output_path)
    except PermissionError:
        raise PermissionError(
            "Файл Посылки сейчас открыт в Excel! Закройте его на пару секунд и нажмите кнопку снова "
            "(или нажмите «Сохранить копию...»)."
        )


def write_styled_row(ws, row_idx, row_dict, is_plates=False):
    d_val_raw = str(row_dict.get('Доставка') or '').strip()
    is_samovyvoz = (d_val_raw == 'Самовывоз')
    ws.row_dimensions[row_idx].height = 28

    for c_idx, col_name in enumerate(COLS_ORDER, start=1):
        cell = ws.cell(row=row_idx, column=c_idx)
        val = row_dict.get(col_name)
        cell.value = val
        cell.border = THICK_BORDER

        if is_samovyvoz:
            cell.fill = FILL_SAMOVYVOZ_PP if is_plates else FILL_SAMOVYVOZ_FILIAL
        else:
            cell.fill = NO_FILL

        if c_idx == 1:  # Фирма
            cell.font = FONT_FIRM
            cell.alignment = ALIGN_LEFT
        else:
            cell.alignment = ALIGN_CENTER
            if c_idx == 3:  # Счет пп (4 знака с ведущим нулём)
                cell.font = FONT_DATA_RED
                cell.number_format = '@'
                if val is not None and str(val).strip() != '':
                    cell.value = str(val).zfill(4)
            elif c_idx == 7:  # Отгрузить!
                cell.font = FONT_DATA_RED
            elif c_idx == 8:  # Этикетка (ОТК — синий шрифт, без отдельной заливки)
                if val and 'ОТК' in str(val):
                    cell.font = FONT_DATA_BLUE
                else:
                    cell.font = FONT_DATA_BLACK
            elif c_idx == 11:  # Доставка
                cell.font = FONT_DATA_RED if d_val_raw in ['ДМ', 'К', 'Самовывоз'] else FONT_DATA_BLACK
            else:
                cell.font = FONT_DATA_BLACK


def export_to_excel(df, output_path, row_statuses, make_backup=True, backup_dir=None, stats=None):
    """
    Собирает итоговый Excel строго в локальном временном файле, затем записывает
    в output_path (может быть прямо исходной 'Посылкой').
    """
    if make_backup and os.path.exists(output_path):
        b_dir = backup_dir if backup_dir else os.path.join(os.path.dirname(output_path), "Backups")
        os.makedirs(b_dir, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        base_name = os.path.basename(output_path)
        _safe_copy_read_only(output_path, os.path.join(b_dir, f"{ts}_{base_name}"))

    local_template = None
    own_temp_file = False
    tmp_out = os.path.join(tempfile.gettempdir(), f"pcb_out_{uuid.uuid4().hex[:8]}.xlsx")

    if stats:
        cached_local = stats.get("local_posylka_copy")
        if cached_local and os.path.exists(cached_local):
            local_template = cached_local
        elif stats.get("source_posylka_path") and os.path.exists(stats["source_posylka_path"]):
            local_template = os.path.join(tempfile.gettempdir(), f"pcb_exp_{uuid.uuid4().hex[:8]}.xlsx")
            _safe_copy_read_only(stats["source_posylka_path"], local_template)
            own_temp_file = True

    try:
        if stats and local_template and os.path.exists(local_template):
            wb = openpyxl.load_workbook(local_template)
            ws = wb['Посылка'] if 'Посылка' in wb.sheetnames else wb.active

            last_hdr_row = stats["last_hdr_row"] + 1  # перевод из 0-based pandas в 1-based openpyxl
            sorted_plates = stats.get("sorted_plates", [])
            sorted_filial = stats.get("sorted_filial", [])

            # Сохраняем всю строку заголовка целиком (включая жёлтую "Субботняя отгрузка" #FFFF00 и др.)
            header_snapshot = []
            for c in range(1, 13):
                cell = ws.cell(row=last_hdr_row, column=c)
                header_snapshot.append((
                    c,
                    cell.value,
                    cell.font.copy(),
                    cell.fill.copy(),
                    cell.border.copy(),
                    cell.alignment.copy()
                ))

            # Очищаем хвост начиная с last_hdr_row и записываем идеально выстроенный блок
            if ws.max_row >= last_hdr_row:
                ws.delete_rows(last_hdr_row, ws.max_row - last_hdr_row + 1)

            # 1. Восстанавливаем неприкосновенную шапку даты
            for c, val, fnt, fl, brd, aln in header_snapshot:
                cell = ws.cell(row=last_hdr_row, column=c)
                cell.value = val
                cell.font = fnt
                cell.fill = fl
                cell.border = brd
                cell.alignment = aln

            curr_r = last_hdr_row + 2  # 1 пустая строка после заголовка

            # 2. Записываем платы (ОТК без заливки, Самовывоз — розовый #FF99CC)
            for p_row in sorted_plates:
                write_styled_row(ws, curr_r, p_row, is_plates=True)
                curr_r += 1

            if sorted_filial:
                curr_r += 1  # 1 пустая строка перед плашкой филиал

                # 3. Записываем красную плашку "филиал"
                ws.row_dimensions[curr_r].height = 28
                c_fil = ws.cell(row=curr_r, column=1)
                c_fil.value = 'филиал'
                c_fil.font = FONT_FILIAL_HDR
                c_fil.fill = FILL_FILIAL
                c_fil.border = THICK_BORDER
                c_fil.alignment = ALIGN_CENTER

                curr_r += 2  # 1 пустая строка после плашки филиал

                # 4. Записываем филиал (Самовывоз — оранжевый #FFC000)
                for f_row in sorted_filial:
                    write_styled_row(ws, curr_r, f_row, is_plates=False)
                    curr_r += 1

            wb.save(tmp_out)
            wb.close()
        else:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Посылка"
            ws.append(COLS_ORDER)
            for idx, row_series in df.iterrows():
                row_d = row_series.to_dict()
                is_pp = bool(str(row_d.get('Счет пп   ') or '').strip()) or ('ОТК' in str(row_d.get('Этикетка') or ''))
                write_styled_row(ws, idx + 2, row_d, is_plates=is_pp)
            wb.save(tmp_out)
            wb.close()

        _safe_overwrite_target(tmp_out, output_path)
        return output_path
    finally:
        if os.path.exists(tmp_out):
            try:
                os.remove(tmp_out)
            except Exception:
                pass
        if own_temp_file and local_template and os.path.exists(local_template):
            try:
                os.remove(local_template)
            except Exception:
                pass
