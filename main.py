import asyncio
import os
import subprocess
import tempfile
import threading
import uuid
from datetime import datetime, timedelta
import flet as ft

from core.storage import load_settings, save_settings, load_history, add_history_record
from core.validator import get_file_info


async def main(page: ft.Page):
    # Мгновенно задаём тёмный фон окна и заголовок, чтобы не ловить белый экран на старте
    page.title = "PCB Auto Excel — Система сведения накладных"
    page.theme_mode = ft.ThemeMode.DARK
    page.bgcolor = "#0F172A"
    page.window.bgcolor = "#0F172A"
    page.window.width = 1320
    page.window.height = 840
    page.window.min_width = 1040
    page.window.min_height = 680
    page.padding = 0

    settings = load_settings()

    default_rdp = os.path.join(os.path.expanduser("~"), "Desktop", "Elekon.rdp")
    state = {
        "posylka_path": settings.get("last_posylka", "") if settings.get("auto_load_files", True) else "",
        "pp_path": settings.get("last_pp", "") if settings.get("auto_load_files", True) else "",
        "filial_path": settings.get("last_filial", "") if settings.get("auto_load_files", True) else "",
        "rdp_path": settings.get("elekon_rdp_path", default_rdp),
        "pp_1c_path": settings.get("last_pp_1c", ""),
        "result_df": None,
        "last_stats": None,
        "is_processing": False,
        "shipment_records": [],
        "pp_shipment_records": [],
        "active_nav": 1,
    }

    # Единый FilePicker вместо 9 отдельных — снимает нагрузку и подвисания при старте окна
    file_picker = ft.FilePicker()
    page.services.append(file_picker)

    def get_local_backup_dir():
        base_dir = settings.get("save_dir") or os.path.join(os.path.expanduser("~"), "Desktop")
        return os.path.join(base_dir, "Backups")

    def on_window_close(e):
        if state.get("last_stats") and state["last_stats"].get("temp_dir"):
            from core.reconciler import cleanup_temp_dir
            cleanup_temp_dir(state["last_stats"]["temp_dir"])

    page.on_close = on_window_close

    def notify(message: str, kind: str = "info"):
        colors = {
            "success": "#059669",
            "warning": "#D97706",
            "error": "#DC2626",
            "info": "#2563EB"
        }
        snack = ft.SnackBar(
            content=ft.Text(message, color=ft.Colors.WHITE, weight=ft.FontWeight.W_500),
            bgcolor=colors.get(kind, "#2563EB"),
            duration=6000
        )
        page.overlay.append(snack)
        snack.open = True
        page.update()

    def copy_clip_and_notify(text: str, msg: str):
        from core.filial_shipment import copy_to_windows_clipboard
        copy_to_windows_clipboard(text)
        notify(msg, "info")

    async def pick_posylka_click(e):
        files = await file_picker.pick_files(allowed_extensions=["xlsx", "xls", "lnk"])
        if files:
            update_file_path("posylka_path", files[0].path)

    async def pick_pp_click(e):
        files = await file_picker.pick_files(allowed_extensions=["xlsx", "xls", "lnk"])
        if files:
            update_file_path("pp_path", files[0].path)

    async def pick_filial_click(e):
        files = await file_picker.pick_files(allowed_extensions=["xlsx", "xls", "lnk"])
        if files:
            update_file_path("filial_path", files[0].path)

    async def pick_rdp_click(e):
        files = await file_picker.pick_files(allowed_extensions=["rdp", "lnk"])
        if files:
            state["rdp_path"] = files[0].path
            settings["elekon_rdp_path"] = files[0].path
            save_settings(settings)
            txt_rdp_path.value = files[0].path
            page.update()

    async def pick_pp_1c_click(e):
        files = await file_picker.pick_files(allowed_extensions=["xlsx", "xls", "lnk"])
        if files:
            state["pp_1c_path"] = files[0].path
            settings["last_pp_1c"] = files[0].path
            save_settings(settings)
            txt_pp_1c_path.value = files[0].path
            page.update()
            on_parse_pp_1c()

    async def pick_save_dir_click(e):
        directory = await file_picker.get_directory_path()
        if directory:
            settings["save_dir"] = directory
            save_settings(settings)
            txt_save_dir.value = directory
            notify(f"Папка сохранения изменена на: {directory}", "info")
            page.update()

    def on_save_direct_click(e):
        """Записывает сведённую посылку сразу в исходный файл Посылки (без копий)."""
        if state["result_df"] is None:
            notify("Сначала выполните сведение посылки!", "warning")
            return
        from core.reconciler import resolve_shortcut
        real_pos = resolve_shortcut(state["posylka_path"])
        if not real_pos or not os.path.exists(real_pos):
            notify("Файл Посылки не найден! Проверьте путь.", "error")
            return
        perform_save(real_pos, is_direct=True)

    async def on_save_copy_click(e):
        """Запасной вариант: сохранить копию отдельно, если Посылка занята."""
        if state["result_df"] is None:
            notify("Сначала выполните сведение посылки!", "warning")
            return
        default_name = f"Посылка_СВЕДЕНО_{datetime.now().strftime('%d.%m.%Y_%H-%M')}.xlsx"
        save_dir = settings.get("save_dir", os.path.join(os.path.expanduser("~"), "Desktop"))

        try:
            chosen_path = await file_picker.save_file(
                dialog_title="Сохранить копию сведённой посылки",
                file_name=default_name,
                initial_directory=save_dir,
                allowed_extensions=["xlsx"]
            )
            if chosen_path:
                out_path = chosen_path if chosen_path.endswith(".xlsx") else chosen_path + ".xlsx"
                perform_save(out_path, is_direct=False)
        except Exception:
            os.makedirs(save_dir, exist_ok=True)
            out_path = os.path.join(save_dir, default_name)
            perform_save(out_path, is_direct=False)

    file_cards_container = ft.Column(spacing=14)

    def build_file_card(num_tag: str, title: str, subtitle: str, state_key: str, on_browse_click, info_override=None):
        raw_path = state[state_key]
        if info_override is not None:
            info = info_override
            if info["exists"]:
                status_color = "#34D399"
                status_bg = "#064E3B"
                status_icon = ft.Icons.CHECK_CIRCLE
            else:
                status_color = "#F87171"
                status_bg = "#450A0A"
                status_icon = ft.Icons.ERROR_OUTLINE
        elif raw_path:
            info = {"exists": False, "status": "Проверка сети...", "name": os.path.basename(raw_path), "date": "..."}
            status_color = "#60A5FA"
            status_bg = "#172554"
            status_icon = ft.Icons.HOURGLASS_TOP
        else:
            info = {"exists": False, "status": "Не выбран", "name": "—", "date": "—"}
            status_color = "#F87171"
            status_bg = "#450A0A"
            status_icon = ft.Icons.ERROR_OUTLINE

        path_input = ft.TextField(
            value=raw_path,
            hint_text=r"Вставьте сетевой путь \\Fs01\... или выберите файл",
            expand=True,
            text_size=13,
            bgcolor="#0B1120",
            border_color="#334155",
            focused_border_color="#3B82F6",
            border_radius=8,
            content_padding=ft.Padding.symmetric(horizontal=12, vertical=10),
            on_submit=lambda e: update_file_path(state_key, e.control.value),
            on_blur=lambda e: update_file_path(state_key, e.control.value)
        )

        return ft.Container(
            bgcolor="#162032",
            border_radius=14,
            padding=18,
            border=ft.Border.all(1, "#263449"),
            content=ft.Column(
                spacing=12,
                controls=[
                    ft.Row(
                        alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                        controls=[
                            ft.Row(
                                spacing=12,
                                controls=[
                                    ft.Container(
                                        width=34,
                                        height=34,
                                        border_radius=9,
                                        bgcolor="#1E3A8A",
                                        alignment=ft.Alignment(0, 0),
                                        content=ft.Text(num_tag, size=13, weight=ft.FontWeight.BOLD, color="#93C5FD"),
                                    ),
                                    ft.Column(
                                        spacing=2,
                                        controls=[
                                            ft.Text(title, size=15, weight=ft.FontWeight.BOLD, color=ft.Colors.WHITE),
                                            ft.Text(subtitle, size=12, color="#94A3B8"),
                                        ]
                                    ),
                                ]
                            ),
                            ft.Container(
                                bgcolor=status_bg,
                                border_radius=20,
                                padding=ft.Padding.symmetric(horizontal=12, vertical=5),
                                content=ft.Row(
                                    spacing=6,
                                    controls=[
                                        ft.Icon(status_icon, color=status_color, size=15),
                                        ft.Text(info["status"], color=status_color, size=12, weight=ft.FontWeight.W_600)
                                    ]
                                )
                            )
                        ]
                    ),
                    ft.Row(
                        spacing=10,
                        controls=[
                            path_input,
                            ft.Button(
                                content=ft.Row([ft.Icon(ft.Icons.FOLDER_OPEN, size=17), ft.Text("Обзор")], spacing=6),
                                on_click=on_browse_click,
                                style=ft.ButtonStyle(bgcolor="#2563EB", color=ft.Colors.WHITE, shape=ft.RoundedRectangleBorder(radius=8)),
                                height=42
                            ),
                            ft.IconButton(
                                icon=ft.Icons.CLEAR,
                                tooltip="Очистить путь",
                                icon_color="#F87171",
                                on_click=lambda _: update_file_path(state_key, "")
                            )
                        ]
                    ),
                    ft.Row(
                        alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                        controls=[
                            ft.Text(f"Файл: {info['name']}", size=12, color="#CBD5E1"),
                            ft.Text(f"Изменён: {info['date']}", size=12, color="#64748B"),
                        ]
                    )
                ]
            )
        )

    def _resolve_all_infos_sync():
        from core.reconciler import resolve_shortcut
        res = {}
        for k in ("posylka_path", "pp_path", "filial_path"):
            raw = state[k]
            if raw:
                res[k] = get_file_info(resolve_shortcut(raw))
            else:
                res[k] = None
        return res

    def refresh_file_cards(infos_map=None):
        infos = infos_map or {}
        file_cards_container.controls = [
            build_file_card("01", "Накладная (Посылка)", "Запись идёт напрямую в этот файл (перед записью закройте его в Excel)", "posylka_path", pick_posylka_click, info_override=infos.get("posylka_path")),
            build_file_card("02", "Сводка ПП (Голова)", "Только чтение через локальную копию (первая рука не отнимается)", "pp_path", pick_pp_click, info_override=infos.get("pp_path")),
            build_file_card("03", "Сводка Филиала", "Только чтение через локальную копию (первая рука не отнимается)", "filial_path", pick_filial_click, info_override=infos.get("filial_path")),
        ]

    async def refresh_file_cards_async():
        infos = await asyncio.to_thread(_resolve_all_infos_sync)
        refresh_file_cards(infos)
        page.update()

    def update_file_path(key: str, new_path: str):
        clean = new_path.strip(' "') if new_path else ""
        if clean == state[key]:
            return
        state[key] = clean
        if key == "posylka_path":
            settings["last_posylka"] = clean
        elif key == "pp_path":
            settings["last_pp"] = clean
        elif key == "filial_path":
            settings["last_filial"] = clean
        save_settings(settings)
        refresh_file_cards(infos_map=None)
        page.update()
        page.run_task(refresh_file_cards_async)

    progress_bar = ft.ProgressBar(value=0, color="#3B82F6", bgcolor="#1E293B", visible=False)
    progress_label = ft.Text("", size=13, color="#93C5FD", visible=False)

    results_summary_box = ft.Container(visible=False)
    warnings_column = ft.Column(spacing=5)

    def perform_save(out_path: str, is_direct: bool = True):
        try:
            from core.excel_exporter import export_to_excel
            saved_file = export_to_excel(
                state["result_df"],
                out_path,
                state["last_stats"]["row_statuses"],
                make_backup=settings.get("backup_results", True),
                backup_dir=get_local_backup_dir(),
                stats=state["last_stats"]
            )
            add_history_record({
                "posylka": os.path.basename(state["posylka_path"]),
                "pp": os.path.basename(state["pp_path"]),
                "filial": os.path.basename(state["filial_path"]),
                "total_rows": state["last_stats"]["total_rows"],
                "matched": state["last_stats"]["matched_head"] + state["last_stats"]["matched_filial"],
                "warnings_count": len(state["last_stats"]["warnings"]),
                "output_path": saved_file,
                "status": "Записано в Посылку" if is_direct else "Сохранена копия"
            })
            if is_direct:
                notify(f"Сведение записано прямо в Посылку:\n{saved_file}", "success")
            else:
                notify(f"Копия Excel сохранена:\n{saved_file}", "success")
                folder = os.path.dirname(saved_file)
                if os.path.exists(folder):
                    subprocess.Popen(f'explorer /select,"{saved_file}"')
            refresh_dashboard()
            refresh_history()
            page.update()
        except Exception as ex:
            notify(f"Ошибка при записи Excel: {str(ex)}", "error")

    btn_save_direct = ft.Button(
        content=ft.Row([ft.Icon(ft.Icons.SAVE, size=20), ft.Text("ЗАПИСАТЬ ПРЯМО В ПОСЫЛКУ", weight=ft.FontWeight.BOLD)], alignment=ft.MainAxisAlignment.CENTER),
        on_click=on_save_direct_click,
        disabled=True,
        style=ft.ButtonStyle(bgcolor="#10B981", color=ft.Colors.WHITE, shape=ft.RoundedRectangleBorder(radius=10)),
        height=52,
        expand=True
    )

    btn_save_copy = ft.Button(
        content=ft.Row([ft.Icon(ft.Icons.SAVE_AS, size=18), ft.Text("Сохранить копию...")], alignment=ft.MainAxisAlignment.CENTER),
        on_click=on_save_copy_click,
        disabled=True,
        style=ft.ButtonStyle(bgcolor="#334155", color=ft.Colors.WHITE, shape=ft.RoundedRectangleBorder(radius=10)),
        height=52,
    )

    def start_reconciliation_thread(e):
        if state["is_processing"]:
            return

        state["is_processing"] = True
        btn_reconcile.disabled = True
        btn_save_direct.disabled = True
        btn_save_copy.disabled = True
        progress_bar.visible = True
        progress_bar.value = 0.05
        progress_label.visible = True
        progress_label.value = "Загрузка движка и копирование сетевых файлов..."
        results_summary_box.visible = False
        warnings_column.controls.clear()
        page.update()

        def worker():
            try:
                from core.reconciler import run_reconciliation, resolve_shortcut, cleanup_temp_dir

                real_pos = resolve_shortcut(state["posylka_path"])
                real_pp = resolve_shortcut(state["pp_path"])
                real_fil = resolve_shortcut(state["filial_path"])

                if not os.path.exists(real_pos) or not os.path.exists(real_pp) or not os.path.exists(real_fil):
                    notify("Один или несколько файлов не найдены. Проверьте пути к сетевым папкам.", "error")
                    return

                if state.get("last_stats") and state["last_stats"].get("temp_dir"):
                    cleanup_temp_dir(state["last_stats"]["temp_dir"])

                def update_progress(val, text):
                    progress_bar.value = val
                    progress_label.value = text
                    page.update()

                df_res, stats = run_reconciliation(
                    real_pos,
                    real_pp,
                    real_fil,
                    progress_callback=update_progress
                )

                state["result_df"] = df_res
                state["last_stats"] = stats

                total_matched = stats["matched_head"] + stats["matched_filial"]
                results_summary_box.content = ft.Container(
                    bgcolor="#162032",
                    border_radius=14,
                    padding=20,
                    border=ft.Border.all(1, "#263449"),
                    content=ft.Column(
                        spacing=15,
                        controls=[
                            ft.Row(
                                alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                                controls=[
                                    ft.Text("Отчёт о сведении последней посылки", size=18, weight=ft.FontWeight.BOLD, color=ft.Colors.WHITE),
                                    ft.Container(
                                        bgcolor="#065F46",
                                        padding=ft.Padding.symmetric(horizontal=12, vertical=6),
                                        border_radius=8,
                                        content=ft.Text("ВЫПОЛНЕНО", color="#34D399", weight=ft.FontWeight.BOLD, size=12)
                                    )
                                ]
                            ),
                            ft.Row(
                                spacing=14,
                                controls=[
                                    stat_mini_card("Всего строк", str(stats["total_rows"]), ft.Colors.BLUE_400),
                                    stat_mini_card("Печатные платы", str(stats["matched_head"]), ft.Colors.GREEN_400),
                                    stat_mini_card("Филиал", str(stats["matched_filial"]), ft.Colors.CYAN_400),
                                    stat_mini_card("Не найдено", str(stats["not_found"]), ft.Colors.RED_400),
                                    stat_mini_card("Дубликаты", str(stats["duplicates_in_summaries"]), ft.Colors.AMBER_400),
                                ]
                            ),
                            warnings_column
                        ]
                    )
                )

                if stats["warnings"]:
                    warnings_column.controls.append(ft.Text("Предупреждения и расхождения:", weight=ft.FontWeight.BOLD, color=ft.Colors.AMBER_400, size=13))
                    for w in stats["warnings"]:
                        warnings_column.controls.append(ft.Text(f"• {w}", color=ft.Colors.AMBER_200, size=12))

                results_summary_box.visible = True
                btn_save_direct.disabled = False
                btn_save_copy.disabled = False

                notify(f"Сведение завершено! Позиций: {total_matched}. Нажмите «ЗАПИСАТЬ ПРЯМО В ПОСЫЛКУ».", "success")

            except Exception as ex:
                notify(f"Ошибка при обработке: {str(ex)}", "error")
            finally:
                state["is_processing"] = False
                btn_reconcile.disabled = False
                progress_bar.visible = False
                progress_label.visible = False
                page.update()

        threading.Thread(target=worker, daemon=True).start()

    btn_reconcile = ft.Button(
        content=ft.Row([ft.Icon(ft.Icons.PLAY_ARROW, size=22), ft.Text("СВЕСТИ ПОСЛЕДНЮЮ ПОСЫЛКУ", weight=ft.FontWeight.BOLD)], alignment=ft.MainAxisAlignment.CENTER),
        on_click=start_reconciliation_thread,
        style=ft.ButtonStyle(bgcolor="#2563EB", color=ft.Colors.WHITE, shape=ft.RoundedRectangleBorder(radius=10)),
        height=52,
        expand=True
    )

    def stat_mini_card(label: str, value: str, color):
        return ft.Container(
            expand=True,
            bgcolor="#0B1120",
            padding=14,
            border_radius=10,
            border=ft.Border.all(1, "#263449"),
            content=ft.Column(
                spacing=4,
                controls=[
                    ft.Text(label, size=12, color="#94A3B8"),
                    ft.Text(value, size=22, weight=ft.FontWeight.BOLD, color=color)
                ]
            )
        )

    # ==========================================================================
    # РАЗДЕЛ: ОТГРУЗКА КЛИЕНТУ С ФИЛИАЛА (ELEKON -> ПОСЫЛКА р/н + #FFC000)
    # ==========================================================================
    txt_rdp_path = ft.TextField(
        label="Путь к Elekon.rdp",
        value=state["rdp_path"],
        expand=True,
        text_size=13,
        bgcolor="#0B1120",
        border_color="#334155",
        on_blur=lambda e: (
            state.__setitem__("rdp_path", e.control.value.strip(' "')),
            settings.__setitem__("elekon_rdp_path", e.control.value.strip(' "')),
            save_settings(settings)
        )
    )

    txt_ship_date = ft.TextField(
        label="Дата отгрузки (ДД.ММ.ГГГГ)",
        value=datetime.now().strftime("%d.%m.%Y"),
        width=210,
        text_size=14,
        bgcolor="#0B1120",
        border_color="#334155"
    )
    sw_filter_by_date = ft.Switch(label="Брать только строки за выбранную дату", value=True)

    txt_elekon_paste = ft.TextField(
        label="Вставьте сюда скопированные строки из Elekon (Склады → Отгрузка клиенту из филиала → Ctrl+C)",
        multiline=True,
        min_lines=6,
        max_lines=10,
        text_size=12,
        bgcolor="#0B1120",
        border_color="#334155",
        expand=True
    )

    ship_status_text = ft.Text("Ожидает вставки данных из Elekon...", size=13, color="#CBD5E1")
    ship_preview_container = ft.Column(spacing=6)
    ship_result_box = ft.Container(visible=False)

    def on_launch_rdp(e):
        try:
            from core.filial_shipment import launch_elekon_rdp
            launch_elekon_rdp(txt_rdp_path.value)
            notify("Elekon.rdp запущен. Логин: mskm2 | Пароль: 1232", "info")
        except Exception as ex:
            notify(f"Не удалось открыть RDP: {ex}", "error")

    def on_set_date(days_offset: int):
        target = datetime.now() + timedelta(days=days_offset)
        txt_ship_date.value = target.strftime("%d.%m.%Y")
        page.update()

    def on_parse_elekon(e=None):
        from core.filial_shipment import parse_elekon_table
        raw = txt_elekon_paste.value or ""
        records, skipped = parse_elekon_table(
            raw,
            filter_date=txt_ship_date.value,
            use_date_filter=sw_filter_by_date.value
        )
        state["shipment_records"] = records

        ship_preview_container.controls.clear()
        if not records:
            ship_status_text.value = (
                f"Записи не распознаны (отфильтровано по дате: {skipped}). "
                "Проверьте выбранную дату или скопируйте строки из Elekon."
            )
            ship_status_text.color = ft.Colors.AMBER_400
            btn_apply_shipment_direct.disabled = True
            btn_apply_shipment_copy.disabled = True
        else:
            ship_status_text.value = (
                f"Распознано позиций: {len(records)}"
                + (f" (пропущено за другие даты: {skipped})" if skipped else "")
            )
            ship_status_text.color = ft.Colors.GREEN_400
            btn_apply_shipment_direct.disabled = False
            btn_apply_shipment_copy.disabled = False

            cols = [
                ft.DataColumn(ft.Text("Клиент", weight=ft.FontWeight.BOLD, size=12)),
                ft.DataColumn(ft.Text("PS", weight=ft.FontWeight.BOLD, size=12)),
                ft.DataColumn(ft.Text("Сч/Н", weight=ft.FontWeight.BOLD, size=12)),
                ft.DataColumn(ft.Text("Кол-во", weight=ft.FontWeight.BOLD, size=12)),
                ft.DataColumn(ft.Text("Расходная накладная", weight=ft.FontWeight.BOLD, size=12)),
            ]
            rows = []
            for rec in records[:50]:
                rows.append(
                    ft.DataRow(cells=[
                        ft.DataCell(ft.Text(rec["client"][:40], size=12)),
                        ft.DataCell(ft.Text(rec["ps"], size=12)),
                        ft.DataCell(ft.Text(rec["schn"], size=12)),
                        ft.DataCell(ft.Text(str(rec["qty"] if rec["qty"] is not None else "—"), size=12)),
                        ft.DataCell(ft.Text(rec["rn_text"], size=12, color=ft.Colors.AMBER_300)),
                    ])
                )
            ship_preview_container.controls.append(
                ft.Row([
                    ft.DataTable(
                        columns=cols,
                        rows=rows,
                        border=ft.Border.all(1, "#334155"),
                        heading_row_color="#1E293B",
                        data_row_min_height=34
                    )
                ], scroll=ft.ScrollMode.AUTO)
            )
        page.update()

    def on_paste_clipboard(e):
        from core.filial_shipment import read_windows_clipboard
        clip_text = read_windows_clipboard()
        if not clip_text.strip():
            notify("Буфер обмена пуст. Скопируйте строки в Elekon (Ctrl+C).", "warning")
            return
        txt_elekon_paste.value = clip_text
        on_parse_elekon()

    def run_shipment_apply(out_path: str = None, is_direct: bool = True):
        if not state["shipment_records"]:
            notify("Сначала вставьте и распознайте строки из Elekon!", "warning")
            return

        btn_apply_shipment_direct.disabled = True
        btn_apply_shipment_copy.disabled = True
        ship_status_text.value = "Проставление р/н и закрашивание строк прямо в Посылке..." if is_direct else "Сохранение копии с р/н..."
        ship_status_text.color = ft.Colors.BLUE_300
        page.update()

        def ship_worker():
            try:
                from core.reconciler import resolve_shortcut
                from core.filial_shipment import apply_filial_shipment_to_posylka

                real_pos = resolve_shortcut(state["posylka_path"])
                if not real_pos or not os.path.exists(real_pos):
                    raise FileNotFoundError("Не выбран файл Посылки! Укажите путь в разделе «Сведение накладных».")

                res = apply_filial_shipment_to_posylka(
                    real_pos,
                    state["shipment_records"],
                    output_path=out_path if not is_direct else real_pos,
                    make_backup=settings.get("backup_results", True),
                    backup_dir=get_local_backup_dir()
                )
                nf_controls = []
                if res["not_found"]:
                    nf_controls.append(
                        ft.Text(
                            f"Не найдено в Посылке ({len(res['not_found'])} шт.):",
                            weight=ft.FontWeight.BOLD,
                            color=ft.Colors.AMBER_400,
                            size=13
                        )
                    )
                    for r in res["not_found"][:20]:
                        nf_controls.append(
                            ft.Text(
                                f"• {r['client']} | PS {r['ps']} | Сч/Н {r['schn']} | {r['rn_text']}",
                                color=ft.Colors.AMBER_200,
                                size=12
                            )
                        )

                ship_result_box.content = ft.Container(
                    bgcolor="#162032",
                    border_radius=14,
                    padding=18,
                    border=ft.Border.all(1, "#263449"),
                    content=ft.Column(
                        spacing=12,
                        controls=[
                            ft.Text("Отчёт по отгрузке с филиала", size=16, weight=ft.FontWeight.BOLD, color=ft.Colors.WHITE),
                            ft.Row(
                                spacing=14,
                                controls=[
                                    stat_mini_card("Из Elekon", str(res["total_records"]), ft.Colors.BLUE_400),
                                    stat_mini_card("Обновлено строк", str(res["updated_rows"]), ft.Colors.GREEN_400),
                                    stat_mini_card("Уже были с р/н", str(res["already_had_rn"]), ft.Colors.CYAN_400),
                                    stat_mini_card("Не найдено", str(len(res["not_found"])), ft.Colors.RED_400),
                                ]
                            ),
                            *nf_controls
                        ]
                    )
                )
                ship_result_box.visible = True
                if is_direct:
                    ship_status_text.value = f"Готово! Обновлено строк прямо в Посылке: {res['updated_rows']}"
                    notify(f"Отгрузка записана прямо в Посылку! Обновлено строк: {res['updated_rows']}", "success")
                else:
                    ship_status_text.value = f"Готово! Обновлено строк: {res['updated_rows']}. Копия: {res['output_path']}"
                    notify(f"Копия сохранена! Обновлено строк: {res['updated_rows']}", "success")
                    if os.path.exists(os.path.dirname(res["output_path"])):
                        subprocess.Popen(f'explorer /select,"{res["output_path"]}"')
                ship_status_text.color = ft.Colors.GREEN_400
            except Exception as ex:
                ship_status_text.value = f"Ошибка: {ex}"
                ship_status_text.color = ft.Colors.RED_400
                notify(f"Ошибка: {ex}", "error")
            finally:
                btn_apply_shipment_direct.disabled = False
                btn_apply_shipment_copy.disabled = False
                page.update()

        threading.Thread(target=ship_worker, daemon=True).start()

    def on_apply_shipment_direct_click(e):
        run_shipment_apply(out_path=None, is_direct=True)

    async def on_apply_shipment_copy_click(e):
        if not state["shipment_records"]:
            notify("Сначала вставьте и распознайте строки из Elekon!", "warning")
            return
        date_tag = (txt_ship_date.value or datetime.now().strftime("%d.%m.%Y")).replace("/", ".")
        default_name = f"Посылка_ОТГРУЗКА_{date_tag}.xlsx"
        save_dir = settings.get("save_dir", os.path.join(os.path.expanduser("~"), "Desktop"))

        try:
            chosen_path = await file_picker.save_file(
                dialog_title="Сохранить копию Посылки с номерами р/н",
                file_name=default_name,
                initial_directory=save_dir,
                allowed_extensions=["xlsx"]
            )
            if not chosen_path:
                return
            out_path = chosen_path if chosen_path.endswith(".xlsx") else chosen_path + ".xlsx"
        except Exception:
            os.makedirs(save_dir, exist_ok=True)
            out_path = os.path.join(save_dir, default_name)

        run_shipment_apply(out_path=out_path, is_direct=False)

    btn_apply_shipment_direct = ft.Button(
        content=ft.Row(
            [ft.Icon(ft.Icons.CHECK_CIRCLE, size=20), ft.Text("ПРОСТАВИТЬ р/н И ЗАКРАСИТЬ ПРЯМО В ПОСЫЛКЕ", weight=ft.FontWeight.BOLD)],
            alignment=ft.MainAxisAlignment.CENTER
        ),
        on_click=on_apply_shipment_direct_click,
        disabled=True,
        style=ft.ButtonStyle(bgcolor="#F59E0B", color=ft.Colors.BLACK, shape=ft.RoundedRectangleBorder(radius=10)),
        height=52,
        expand=True
    )

    btn_apply_shipment_copy = ft.Button(
        content=ft.Row([ft.Icon(ft.Icons.SAVE_AS, size=18), ft.Text("Сохранить копию...")], alignment=ft.MainAxisAlignment.CENTER),
        on_click=on_apply_shipment_copy_click,
        disabled=True,
        style=ft.ButtonStyle(bgcolor="#334155", color=ft.Colors.WHITE, shape=ft.RoundedRectangleBorder(radius=10)),
        height=52,
    )

    view_filial_shipment = ft.Column(
        scroll=ft.ScrollMode.AUTO,
        spacing=18,
        controls=[
            ft.Text("Отгрузка клиенту с филиала", size=26, weight=ft.FontWeight.BOLD, color=ft.Colors.WHITE),
            ft.Text(
                "Проставляет «р/н № от ДД.ММ.ГГг» из Elekon прямо в вашу Посылку (строго в блок «филиал» с проверкой количества и даты) и закрашивает строки оранжевым (#FFC000)",
                size=14,
                color="#94A3B8"
            ),
            ft.Container(
                bgcolor="#162032",
                border_radius=14,
                padding=18,
                border=ft.Border.all(1, "#263449"),
                content=ft.Column(
                    spacing=12,
                    controls=[
                        ft.Text("Шаг 1. Elekon (удалённый рабочий стол)", size=16, weight=ft.FontWeight.BOLD, color=ft.Colors.WHITE),
                        ft.Row(
                            spacing=10,
                            controls=[
                                txt_rdp_path,
                                ft.Button(
                                    content=ft.Text("Обзор"),
                                    on_click=pick_rdp_click,
                                    style=ft.ButtonStyle(bgcolor="#334155", color=ft.Colors.WHITE),
                                    height=44
                                ),
                                ft.Button(
                                    content=ft.Row([ft.Icon(ft.Icons.DESKTOP_WINDOWS, size=18), ft.Text("Открыть Elekon.rdp")], spacing=6),
                                    on_click=on_launch_rdp,
                                    style=ft.ButtonStyle(bgcolor="#2563EB", color=ft.Colors.WHITE),
                                    height=44
                                ),
                            ]
                        ),
                        ft.Row(
                            spacing=10,
                            controls=[
                                ft.Text("Доступ: логин mskm2 | пароль 1232", size=13, color=ft.Colors.AMBER_300),
                                ft.Button(
                                    content=ft.Text("Копировать логин"),
                                    on_click=lambda _: copy_clip_and_notify("mskm2", "Логин mskm2 скопирован"),
                                    style=ft.ButtonStyle(bgcolor="#334155", color=ft.Colors.WHITE),
                                    height=34
                                ),
                                ft.Button(
                                    content=ft.Text("Копировать пароль"),
                                    on_click=lambda _: copy_clip_and_notify("1232", "Пароль 1232 скопирован"),
                                    style=ft.ButtonStyle(bgcolor="#334155", color=ft.Colors.WHITE),
                                    height=34
                                ),
                            ]
                        ),
                    ]
                )
            ),
            ft.Container(
                bgcolor="#162032",
                border_radius=14,
                padding=18,
                border=ft.Border.all(1, "#263449"),
                content=ft.Column(
                    spacing=12,
                    controls=[
                        ft.Text("Шаг 2. Выберите день и вставьте таблицу из Elekon", size=16, weight=ft.FontWeight.BOLD, color=ft.Colors.WHITE),
                        ft.Row(
                            spacing=12,
                            vertical_alignment=ft.CrossAxisAlignment.CENTER,
                            controls=[
                                txt_ship_date,
                                ft.Button(
                                    content=ft.Text("Сегодня"),
                                    on_click=lambda _: on_set_date(0),
                                    style=ft.ButtonStyle(bgcolor="#334155", color=ft.Colors.WHITE),
                                    height=42
                                ),
                                ft.Button(
                                    content=ft.Text("Вчера"),
                                    on_click=lambda _: on_set_date(-1),
                                    style=ft.ButtonStyle(bgcolor="#334155", color=ft.Colors.WHITE),
                                    height=42
                                ),
                                sw_filter_by_date,
                            ]
                        ),
                        txt_elekon_paste,
                        ft.Row(
                            spacing=12,
                            controls=[
                                ft.Button(
                                    content=ft.Row([ft.Icon(ft.Icons.CONTENT_PASTE, size=18), ft.Text("Вставить из буфера")], spacing=6),
                                    on_click=on_paste_clipboard,
                                    style=ft.ButtonStyle(bgcolor="#2563EB", color=ft.Colors.WHITE),
                                    height=46
                                ),
                                ft.Button(
                                    content=ft.Row([ft.Icon(ft.Icons.REFRESH, size=18), ft.Text("Просчитать таблицу")], spacing=6),
                                    on_click=on_parse_elekon,
                                    style=ft.ButtonStyle(bgcolor="#0D9488", color=ft.Colors.WHITE),
                                    height=46
                                ),
                                ft.Button(
                                    content=ft.Text("Очистить"),
                                    on_click=lambda _: (
                                        setattr(txt_elekon_paste, "value", ""),
                                        on_parse_elekon()
                                    ),
                                    style=ft.ButtonStyle(bgcolor="#475569", color=ft.Colors.WHITE),
                                    height=46
                                ),
                            ]
                        ),
                        ship_status_text,
                        ship_preview_container,
                    ]
                )
            ),
            ft.Row([btn_apply_shipment_direct, btn_apply_shipment_copy], spacing=12),
            ship_result_box,
        ]
    )

    # ==========================================================================
    # РАЗДЕЛ: ОТГРУЗКА ПЕЧАТНЫХ ПЛАТ ИЗ 1С -> ПОСЫЛКА р/н + #FF99CC
    # ==========================================================================
    txt_pp_1c_path = ft.TextField(
        label="Excel-файл выгрузки из 1С (Универсальный отчет: Реализация → Товары)",
        value=state["pp_1c_path"],
        expand=True,
        text_size=13,
        bgcolor="#0B1120",
        border_color="#334155",
        on_blur=lambda e: (
            state.__setitem__("pp_1c_path", e.control.value.strip(' "')),
            settings.__setitem__("last_pp_1c", e.control.value.strip(' "')),
            save_settings(settings)
        )
    )

    txt_pp_ship_date = ft.TextField(
        label="Дата реализации (ДД.ММ.ГГГГ)",
        value=datetime.now().strftime("%d.%m.%Y"),
        width=210,
        text_size=14,
        bgcolor="#0B1120",
        border_color="#334155"
    )
    sw_pp_filter_date = ft.Switch(label="Брать только выбранную дату (если выкл — за весь период файла)", value=False)

    pp_ship_status_text = ft.Text("Выберите Excel-файл из 1С (Универсальный отчет) и нажмите «Просчитать файл»...", size=13, color="#CBD5E1")
    pp_ship_preview_container = ft.Column(spacing=6)
    pp_ship_result_box = ft.Container(visible=False)

    def on_set_pp_date(days_offset: int):
        target = datetime.now() + timedelta(days=days_offset)
        txt_pp_ship_date.value = target.strftime("%d.%m.%Y")
        page.update()

    def on_parse_pp_1c(e=None):
        file_p = (txt_pp_1c_path.value or "").strip(' "')
        if not file_p:
            notify("Выберите Excel-файл выгрузки из 1С!", "warning")
            return

        pp_ship_status_text.value = "Чтение и разбор выгрузки из 1С..."
        pp_ship_status_text.color = ft.Colors.BLUE_300
        btn_apply_pp_direct.disabled = True
        btn_apply_pp_copy.disabled = True
        page.update()

        def parse_worker():
            try:
                from core.pp_shipment import parse_1c_universal_report
                records, skipped_date, skipped_other = parse_1c_universal_report(
                    file_p,
                    filter_date=txt_pp_ship_date.value,
                    use_date_filter=sw_pp_filter_date.value
                )
                state["pp_shipment_records"] = records
                pp_ship_preview_container.controls.clear()

                if not records:
                    pp_ship_status_text.value = (
                        f"Позиции с PS не найдены (отфильтровано по дате: {skipped_date}, прочих строк: {skipped_other})."
                    )
                    pp_ship_status_text.color = ft.Colors.AMBER_400
                else:
                    pp_ship_status_text.value = (
                        f"Распознано позиций из 1С: {len(records)}"
                        + (f" | пропущено за другие даты: {skipped_date}" if skipped_date else "")
                        + (f" | трафаретов/черновиков: {skipped_other}" if skipped_other else "")
                    )
                    pp_ship_status_text.color = ft.Colors.GREEN_400
                    btn_apply_pp_direct.disabled = False
                    btn_apply_pp_copy.disabled = False

                    cols = [
                        ft.DataColumn(ft.Text("Дата", weight=ft.FontWeight.BOLD, size=12)),
                        ft.DataColumn(ft.Text("PS", weight=ft.FontWeight.BOLD, size=12)),
                        ft.DataColumn(ft.Text("Кол-во", weight=ft.FontWeight.BOLD, size=12)),
                        ft.DataColumn(ft.Text("Расходная накладная", weight=ft.FontWeight.BOLD, size=12)),
                        ft.DataColumn(ft.Text("Номенклатура", weight=ft.FontWeight.BOLD, size=12)),
                    ]
                    rows = []
                    for rec in list(reversed(records))[:50]:
                        rows.append(
                            ft.DataRow(cells=[
                                ft.DataCell(ft.Text(rec["date"], size=12)),
                                ft.DataCell(ft.Text(rec["ps"], size=12)),
                                ft.DataCell(ft.Text(str(rec["qty"] if rec["qty"] is not None else "—"), size=12)),
                                ft.DataCell(ft.Text(rec["rn_text"], size=12, color="#FF99CC")),
                                ft.DataCell(ft.Text(rec["nomenclature"][:42], size=12)),
                            ])
                        )
                    pp_ship_preview_container.controls.append(
                        ft.Row([
                            ft.DataTable(
                                columns=cols,
                                rows=rows,
                                border=ft.Border.all(1, "#334155"),
                                heading_row_color="#1E293B",
                                data_row_min_height=34
                            )
                        ], scroll=ft.ScrollMode.AUTO)
                    )
            except Exception as ex:
                pp_ship_status_text.value = f"Ошибка разбора файла 1С: {ex}"
                pp_ship_status_text.color = ft.Colors.RED_400
                notify(f"Ошибка 1С: {ex}", "error")
            finally:
                page.update()

        threading.Thread(target=parse_worker, daemon=True).start()

    def run_pp_shipment_apply(out_path: str = None, is_direct: bool = True):
        if not state["pp_shipment_records"]:
            notify("Сначала выберите и просчитайте файл из 1С!", "warning")
            return

        btn_apply_pp_direct.disabled = True
        btn_apply_pp_copy.disabled = True
        pp_ship_status_text.value = "Проставление р/н и розовое закрашивание ПП прямо в Посылке..." if is_direct else "Сохранение копии с р/н (ПП)..."
        pp_ship_status_text.color = ft.Colors.BLUE_300
        page.update()

        def pp_worker():
            try:
                from core.reconciler import resolve_shortcut
                from core.pp_shipment import apply_pp_shipment_to_posylka

                real_pos = resolve_shortcut(state["posylka_path"])
                if not real_pos or not os.path.exists(real_pos):
                    raise FileNotFoundError("Не выбран файл Посылки! Укажите путь в разделе «Сведение накладных».")

                res = apply_pp_shipment_to_posylka(
                    real_pos,
                    state["pp_shipment_records"],
                    output_path=out_path if not is_direct else real_pos,
                    make_backup=settings.get("backup_results", True),
                    backup_dir=get_local_backup_dir()
                )
                nf_controls = []
                if res["not_found"]:
                    nf_controls.append(
                        ft.Text(
                            f"Не найдено в блоке ПП ({len(res['not_found'])} шт., показаны последние 20):",
                            weight=ft.FontWeight.BOLD,
                            color=ft.Colors.AMBER_400,
                            size=13
                        )
                    )
                    for r in list(reversed(res["not_found"]))[:20]:
                        nf_controls.append(
                            ft.Text(
                                f"• PS {r['ps']} | {r['rn_text']} | {r['nomenclature'][:40]}",
                                color=ft.Colors.AMBER_200,
                                size=12
                            )
                        )

                pp_ship_result_box.content = ft.Container(
                    bgcolor="#162032",
                    border_radius=14,
                    padding=18,
                    border=ft.Border.all(1, "#263449"),
                    content=ft.Column(
                        spacing=12,
                        controls=[
                            ft.Text("Отчёт по отгрузке Печатных плат (1С)", size=16, weight=ft.FontWeight.BOLD, color=ft.Colors.WHITE),
                            ft.Row(
                                spacing=14,
                                controls=[
                                    stat_mini_card("Из 1С", str(res["total_records"]), ft.Colors.BLUE_400),
                                    stat_mini_card("Закрашено строк", str(res["updated_rows"]), ft.Colors.GREEN_400),
                                    stat_mini_card("Уже были с р/н", str(res["already_had_rn"]), ft.Colors.CYAN_400),
                                    stat_mini_card("Не найдено", str(len(res["not_found"])), ft.Colors.RED_400),
                                ]
                            ),
                            *nf_controls
                        ]
                    )
                )
                pp_ship_result_box.visible = True
                if is_direct:
                    pp_ship_status_text.value = f"Готово! Закрашено строк ПП прямо в Посылке: {res['updated_rows']}"
                    notify(f"Печатные платы закрашены прямо в Посылке! Обновлено строк: {res['updated_rows']}", "success")
                else:
                    pp_ship_status_text.value = f"Готово! Закрашено строк ПП: {res['updated_rows']}. Копия: {res['output_path']}"
                    notify(f"Копия сохранена! Закрашено строк ПП: {res['updated_rows']}", "success")
                    if os.path.exists(os.path.dirname(res["output_path"])):
                        subprocess.Popen(f'explorer /select,"{res["output_path"]}"')
                pp_ship_status_text.color = ft.Colors.GREEN_400
            except Exception as ex:
                pp_ship_status_text.value = f"Ошибка: {ex}"
                pp_ship_status_text.color = ft.Colors.RED_400
                notify(f"Ошибка: {ex}", "error")
            finally:
                btn_apply_pp_direct.disabled = False
                btn_apply_pp_copy.disabled = False
                page.update()

        threading.Thread(target=pp_worker, daemon=True).start()

    def on_apply_pp_direct_click(e):
        run_pp_shipment_apply(out_path=None, is_direct=True)

    async def on_apply_pp_copy_click(e):
        if not state["pp_shipment_records"]:
            notify("Сначала выберите и просчитайте файл из 1С!", "warning")
            return
        date_tag = datetime.now().strftime("%d.%m.%Y")
        default_name = f"Посылка_ОТГРУЗКА_ПП_{date_tag}.xlsx"
        save_dir = settings.get("save_dir", os.path.join(os.path.expanduser("~"), "Desktop"))

        try:
            chosen_path = await file_picker.save_file(
                dialog_title="Сохранить копию Посылки (Печатные платы)",
                file_name=default_name,
                initial_directory=save_dir,
                allowed_extensions=["xlsx"]
            )
            if not chosen_path:
                return
            out_path = chosen_path if chosen_path.endswith(".xlsx") else chosen_path + ".xlsx"
        except Exception:
            os.makedirs(save_dir, exist_ok=True)
            out_path = os.path.join(save_dir, default_name)

        run_pp_shipment_apply(out_path=out_path, is_direct=False)

    btn_apply_pp_direct = ft.Button(
        content=ft.Row(
            [ft.Icon(ft.Icons.CHECK_CIRCLE, size=20), ft.Text("ПРОСТАВИТЬ р/н И ЗАКРАСИТЬ ПП ПРЯМО В ПОСЫЛКЕ", weight=ft.FontWeight.BOLD)],
            alignment=ft.MainAxisAlignment.CENTER
        ),
        on_click=on_apply_pp_direct_click,
        disabled=True,
        style=ft.ButtonStyle(bgcolor="#F472B6", color=ft.Colors.BLACK, shape=ft.RoundedRectangleBorder(radius=10)),
        height=52,
        expand=True
    )

    btn_apply_pp_copy = ft.Button(
        content=ft.Row([ft.Icon(ft.Icons.SAVE_AS, size=18), ft.Text("Сохранить копию...")], alignment=ft.MainAxisAlignment.CENTER),
        on_click=on_apply_pp_copy_click,
        disabled=True,
        style=ft.ButtonStyle(bgcolor="#334155", color=ft.Colors.WHITE, shape=ft.RoundedRectangleBorder(radius=10)),
        height=52,
    )

    view_pp_shipment = ft.Column(
        scroll=ft.ScrollMode.AUTO,
        spacing=18,
        controls=[
            ft.Text("Отгрузка Печатных плат (1С)", size=26, weight=ft.FontWeight.BOLD, color=ft.Colors.WHITE),
            ft.Text(
                "Проставляет «р/н № от ДД.ММ.ГГ» из 1С прямо в первый блок Посылки («Печатные платы», не трогая «филиал») и закрашивает строки розовым (#FF99CC)",
                size=14,
                color="#94A3B8"
            ),
            ft.Container(
                bgcolor="#162032",
                border_radius=14,
                padding=18,
                border=ft.Border.all(1, "#263449"),
                content=ft.Column(
                    spacing=12,
                    controls=[
                        ft.Text("Шаг 1. Выберите файл выгрузки из 1С (Универсальный отчет: Документ → Реализация → Товары)", size=15, weight=ft.FontWeight.BOLD, color=ft.Colors.WHITE),
                        ft.Row(
                            spacing=10,
                            controls=[
                                txt_pp_1c_path,
                                ft.Button(
                                    content=ft.Row([ft.Icon(ft.Icons.FOLDER_OPEN, size=18), ft.Text("Выбрать Excel из 1С")], spacing=6),
                                    on_click=pick_pp_1c_click,
                                    style=ft.ButtonStyle(bgcolor="#2563EB", color=ft.Colors.WHITE),
                                    height=44
                                ),
                            ]
                        ),
                        ft.Row(
                            spacing=12,
                            vertical_alignment=ft.CrossAxisAlignment.CENTER,
                            controls=[
                                txt_pp_ship_date,
                                ft.Button(
                                    content=ft.Text("Сегодня"),
                                    on_click=lambda _: on_set_pp_date(0),
                                    style=ft.ButtonStyle(bgcolor="#334155", color=ft.Colors.WHITE),
                                    height=42
                                ),
                                ft.Button(
                                    content=ft.Text("Вчера"),
                                    on_click=lambda _: on_set_pp_date(-1),
                                    style=ft.ButtonStyle(bgcolor="#334155", color=ft.Colors.WHITE),
                                    height=42
                                ),
                                sw_pp_filter_date,
                            ]
                        ),
                        ft.Row(
                            spacing=12,
                            controls=[
                                ft.Button(
                                    content=ft.Row([ft.Icon(ft.Icons.REFRESH, size=18), ft.Text("Просчитать файл 1С")], spacing=6),
                                    on_click=on_parse_pp_1c,
                                    style=ft.ButtonStyle(bgcolor="#0D9488", color=ft.Colors.WHITE),
                                    height=46
                                ),
                            ]
                        ),
                        pp_ship_status_text,
                        pp_ship_preview_container,
                    ]
                )
            ),
            ft.Row([btn_apply_pp_direct, btn_apply_pp_copy], spacing=12),
            pp_ship_result_box,
        ]
    )

    dashboard_cards = ft.Column(spacing=20)

    def refresh_dashboard():
        history = load_history()
        total_ops = len(history)
        total_rows_all = sum(h.get("total_rows", 0) for h in history)
        total_matched_all = sum(h.get("matched", 0) for h in history)
        total_warnings_all = sum(h.get("warnings_count", 0) for h in history)
        last_op = history[0] if history else None

        dashboard_cards.controls = [
            ft.Text("Панель управления", size=26, weight=ft.FontWeight.BOLD, color=ft.Colors.WHITE),
            ft.Text("Сводная статистика работы системы автоматического сведения накладных", size=14, color="#94A3B8"),
            ft.Row(
                spacing=14,
                controls=[
                    stat_mini_card("Выполнено сведений", str(total_ops), ft.Colors.BLUE_400),
                    stat_mini_card("Всего обработано строк", str(total_rows_all), ft.Colors.WHITE),
                    stat_mini_card("Найдено совпадений", str(total_matched_all), ft.Colors.GREEN_400),
                    stat_mini_card("Предупреждений", str(total_warnings_all), ft.Colors.AMBER_400),
                ]
            ),
            ft.Container(
                bgcolor="#162032",
                border_radius=14,
                padding=20,
                border=ft.Border.all(1, "#263449"),
                content=ft.Column(
                    spacing=10,
                    controls=[
                        ft.Text("Последнее сведение", size=18, weight=ft.FontWeight.BOLD, color=ft.Colors.WHITE),
                        ft.Divider(color="#263449"),
                        ft.Text(
                            f"Дата и время: {last_op['timestamp']}\n"
                            f"Исходный файл: {last_op['posylka']}\n"
                            f"Найдено совпадений: {last_op['matched']} из {last_op['total_rows']} строк\n"
                            f"Итоговый файл: {last_op['output_path']}"
                            if last_op else "Операций сведения ещё не проводилось. Перейдите в раздел «Сведение накладных».",
                            size=14,
                            color="#CBD5E1"
                        )
                    ]
                )
            )
        ]

    refresh_file_cards(infos_map=None)

    view_reconcile = ft.Column(
        scroll=ft.ScrollMode.AUTO,
        spacing=18,
        controls=[
            ft.Text("Сведение накладных", size=26, weight=ft.FontWeight.BOLD, color=ft.Colors.WHITE),
            ft.Text("Сводки читаются через локальный буфер (не отнимая «первую руку»), а результат записывается прямо в вашу Посылку", size=14, color="#94A3B8"),
            file_cards_container,
            ft.Row([btn_reconcile, btn_save_direct, btn_save_copy], spacing=12),
            progress_label,
            progress_bar,
            results_summary_box
        ]
    )

    preview_source_dropdown = ft.Dropdown(
        label="Выберите таблицу для просмотра",
        width=320,
        value="result",
        options=[
            ft.dropdown.Option("result", "Результат сведения (Последняя посылка)"),
            ft.dropdown.Option("posylka", "Исходная Посылка"),
            ft.dropdown.Option("pp", "Сводка ПП (Голова)"),
            ft.dropdown.Option("filial", "Сводка Филиал")
        ]
    )
    preview_search = ft.TextField(label="Поиск по таблице (PS, фирма, доставка...)", expand=True, bgcolor="#0B1120")
    preview_table_container = ft.Column(scroll=ft.ScrollMode.AUTO, expand=True)
    preview_info_label = ft.Text("Отображается до 100 строк для быстрого просмотра", size=12, color="#94A3B8")

    def read_excel_via_local_copy(net_path):
        import pandas as pd
        from core.reconciler import resolve_shortcut, copy_to_local_temp

        resolved = resolve_shortcut(net_path)
        if not resolved or not os.path.exists(resolved):
            return None
        tmp_copy = copy_to_local_temp(resolved, tempfile.gettempdir(), f"preview_{uuid.uuid4().hex[:6]}")
        try:
            with pd.ExcelFile(tmp_copy) as xl:
                return xl.parse(xl.sheet_names[0])
        finally:
            if os.path.exists(tmp_copy):
                try:
                    os.remove(tmp_copy)
                except Exception:
                    pass

    def load_preview_data(e=None):
        src = preview_source_dropdown.value
        query = (preview_search.value or "").strip().lower()
        df = None

        try:
            if src == "result":
                df = state["result_df"]
                if df is None:
                    preview_table_container.controls = [ft.Text("Сначала выполните сведение посылки, чтобы увидеть результат.", color=ft.Colors.AMBER_400)]
                    page.update()
                    return
            elif src == "posylka":
                df = read_excel_via_local_copy(state["posylka_path"])
            elif src == "pp":
                df = read_excel_via_local_copy(state["pp_path"])
            elif src == "filial":
                df = read_excel_via_local_copy(state["filial_path"])

            if df is None:
                preview_table_container.controls = [ft.Text("Выбранный файл не найден или не указан.", color=ft.Colors.RED_400)]
                page.update()
                return

            if query:
                mask = df.astype(str).apply(lambda col: col.str.lower().str.contains(query, na=False)).any(axis=1)
                df_filtered = df[mask]
            else:
                df_filtered = df

            preview_info_label.value = f"Всего строк в таблице: {len(df)} | Найдено по фильтру: {len(df_filtered)} (показаны первые 100)"
            df_show = df_filtered.head(100).fillna("")

            cols = [ft.DataColumn(ft.Text(str(c), weight=ft.FontWeight.BOLD, size=12)) for c in df_show.columns[:12]]
            rows = []
            for _, r in df_show.iterrows():
                cells = [ft.DataCell(ft.Text(str(val)[:40], size=12)) for val in list(r)[:12]]
                rows.append(ft.DataRow(cells=cells))

            table = ft.DataTable(
                columns=cols,
                rows=rows,
                border=ft.Border.all(1, "#334155"),
                heading_row_color="#1E293B",
                data_row_min_height=36
            )
            preview_table_container.controls = [ft.Row([table], scroll=ft.ScrollMode.AUTO)]
        except Exception as ex:
            preview_table_container.controls = [ft.Text(f"Ошибка чтения таблицы: {ex}", color=ft.Colors.RED_400)]
        page.update()

    preview_source_dropdown.on_change = load_preview_data
    preview_search.on_submit = load_preview_data

    view_preview = ft.Column(
        expand=True,
        spacing=15,
        controls=[
            ft.Text("Предварительный просмотр таблиц", size=26, weight=ft.FontWeight.BOLD, color=ft.Colors.WHITE),
            ft.Row(
                spacing=15,
                controls=[
                    preview_source_dropdown,
                    preview_search,
                    ft.Button(
                        content=ft.Text("Обновить / Найти"),
                        on_click=load_preview_data,
                        style=ft.ButtonStyle(bgcolor="#2563EB", color=ft.Colors.WHITE),
                        height=48
                    )
                ]
            ),
            preview_info_label,
            preview_table_container
        ]
    )

    history_list = ft.Column(scroll=ft.ScrollMode.AUTO, spacing=10, expand=True)

    def open_folder(file_path):
        folder = os.path.dirname(file_path)
        if os.path.exists(folder):
            subprocess.Popen(f'explorer "{folder}"')
        else:
            notify("Папка больше не существует.", "error")

    def refresh_history():
        history = load_history()
        history_list.controls.clear()
        if not history:
            history_list.controls.append(ft.Text("Журнал операций пуст.", color="#94A3B8"))
            return

        for item in history:
            out_p = item.get("output_path", "")
            history_list.controls.append(
                ft.Container(
                    bgcolor="#162032",
                    border_radius=12,
                    padding=15,
                    border=ft.Border.all(1, "#263449"),
                    content=ft.Row(
                        alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                        controls=[
                            ft.Column(
                                spacing=4,
                                controls=[
                                    ft.Text(f"{item.get('timestamp')} — {item.get('posylka')}", weight=ft.FontWeight.BOLD, size=14, color=ft.Colors.WHITE),
                                    ft.Text(f"Совпадений: {item.get('matched')} из {item.get('total_rows')} | Предупреждений: {item.get('warnings_count')}", size=12, color=ft.Colors.GREEN_400),
                                    ft.Text(f"Файл: {out_p}", size=11, color="#64748B")
                                ]
                            ),
                            ft.Button(
                                content=ft.Row([ft.Icon(ft.Icons.FOLDER, size=16), ft.Text("Открыть папку")]),
                                on_click=lambda _, p=out_p: open_folder(p),
                                style=ft.ButtonStyle(bgcolor="#334155", color=ft.Colors.WHITE)
                            )
                        ]
                    )
                )
            )

    view_history = ft.Column(
        expand=True,
        spacing=15,
        controls=[
            ft.Text("История операций", size=26, weight=ft.FontWeight.BOLD, color=ft.Colors.WHITE),
            ft.Text("Журнал всех выполненных сведений и сформированных отчётов", size=14, color="#94A3B8"),
            history_list
        ]
    )

    txt_save_dir = ft.TextField(label="Локальная папка для резервных копий (Backups) и копий", value=settings.get("save_dir", ""), expand=True, bgcolor="#0B1120")
    sw_autoload = ft.Switch(label="Автоматически подставлять последние файлы при запуске", value=settings.get("auto_load_files", True))
    sw_backup = ft.Switch(label="Создавать локальную резервную копию (Backup) перед прямой записью в Посылку", value=settings.get("backup_results", True))

    def on_save_settings_click(e):
        settings["save_dir"] = txt_save_dir.value
        settings["auto_load_files"] = sw_autoload.value
        settings["backup_results"] = sw_backup.value
        save_settings(settings)
        notify("Настройки успешно сохранены!", "success")

    view_settings = ft.Column(
        spacing=20,
        controls=[
            ft.Text("Настройки приложения", size=26, weight=ft.FontWeight.BOLD, color=ft.Colors.WHITE),
            ft.Container(
                bgcolor="#162032",
                border_radius=14,
                padding=20,
                border=ft.Border.all(1, "#263449"),
                content=ft.Column(
                    spacing=15,
                    controls=[
                        ft.Row([
                            txt_save_dir,
                            ft.Button(content=ft.Text("Выбрать папку"), on_click=pick_save_dir_click, height=48)
                        ]),
                        sw_autoload,
                        sw_backup,
                        ft.Button(
                            content=ft.Text("Сохранить настройки", weight=ft.FontWeight.BOLD),
                            on_click=on_save_settings_click,
                            style=ft.ButtonStyle(bgcolor="#2563EB", color=ft.Colors.WHITE),
                            height=45
                        )
                    ]
                )
            )
        ]
    )

    view_about = ft.Column(
        spacing=15,
        controls=[
            ft.Text("О программе", size=26, weight=ft.FontWeight.BOLD, color=ft.Colors.WHITE),
            ft.Container(
                bgcolor="#162032",
                border_radius=14,
                padding=25,
                border=ft.Border.all(1, "#263449"),
                content=ft.Column(
                    spacing=10,
                    controls=[
                        ft.Text("PCB Auto Excel — Автоматическое сведение накладных", size=18, weight=ft.FontWeight.BOLD, color="#60A5FA"),
                        ft.Text("Версия: 2.9 Commercial Edition (Windows 10 / 11)", size=14, color="#CBD5E1"),
                        ft.Divider(color="#263449"),
                        ft.Text(
                            "Сводки читаются через локальный буфер (не отбирая «первую руку» у сотрудников). "
                            "Сведение накладных, отгрузка с филиала (Elekon, #FFC000) и отгрузка Печатных плат (1С, #FF99CC) "
                            "записываются напрямую в файл Посылки с автоматической локальной страховкой (Backup).",
                            size=14,
                            color="#CBD5E1"
                        )
                    ]
                )
            )
        ]
    )

    pages = [
        dashboard_cards,
        view_reconcile,
        view_filial_shipment,
        view_pp_shipment,
        view_preview,
        view_history,
        view_settings,
        view_about
    ]

    content_area = ft.Container(content=view_reconcile, expand=True, padding=28, bgcolor="#0F172A")

    # ==========================================================================
    # СТИЛЬНАЯ ВЫДЕЛЕННАЯ ЛЕВАЯ ПАНЕЛЬ (САЙДБАР)
    # ==========================================================================
    nav_items_spec = [
        ("РАБОТА С ПОСЫЛКОЙ", [
            (0, "Главная", ft.Icons.DASHBOARD_OUTLINED, ft.Icons.DASHBOARD, "#60A5FA"),
            (1, "Сведение накладных", ft.Icons.MERGE_TYPE_OUTLINED, ft.Icons.MERGE_TYPE, "#3B82F6"),
            (2, "Отгрузка с филиала", ft.Icons.LOCAL_SHIPPING_OUTLINED, ft.Icons.LOCAL_SHIPPING, "#F59E0B"),
            (3, "Отгрузка ПП (1С)", ft.Icons.MEMORY_OUTLINED, ft.Icons.MEMORY, "#F472B6"),
        ]),
        ("ИНСТРУМЕНТЫ", [
            (4, "Предпросмотр", ft.Icons.TABLE_VIEW_OUTLINED, ft.Icons.TABLE_VIEW, "#38BDF8"),
            (5, "История операций", ft.Icons.HISTORY_OUTLINED, ft.Icons.HISTORY, "#34D399"),
        ]),
        ("СИСТЕМА", [
            (6, "Настройки", ft.Icons.SETTINGS_OUTLINED, ft.Icons.SETTINGS, "#94A3B8"),
            (7, "О программе", ft.Icons.INFO_OUTLINE, ft.Icons.INFO, "#94A3B8"),
        ]),
    ]

    sidebar_nav_column = ft.Column(spacing=4, expand=True, scroll=ft.ScrollMode.AUTO)

    def select_nav(idx: int):
        state["active_nav"] = idx
        if idx == 0:
            refresh_dashboard()
        elif idx == 4:
            load_preview_data()
        elif idx == 5:
            refresh_history()
        content_area.content = pages[idx]
        render_sidebar_items()
        page.update()

    def build_nav_item(idx: int, label: str, icon_off, icon_on, accent_color: str):
        is_active = (state["active_nav"] == idx)
        return ft.Container(
            border_radius=10,
            bgcolor="#17253B" if is_active else ft.Colors.TRANSPARENT,
            border=ft.Border.all(1, "#2A3F5F") if is_active else ft.Border.all(1, ft.Colors.TRANSPARENT),
            padding=ft.Padding.symmetric(horizontal=10, vertical=10),
            ink=True,
            on_click=lambda _, i=idx: select_nav(i),
            content=ft.Row(
                spacing=10,
                vertical_alignment=ft.CrossAxisAlignment.CENTER,
                controls=[
                    ft.Container(
                        width=4,
                        height=20,
                        border_radius=4,
                        bgcolor=accent_color if is_active else ft.Colors.TRANSPARENT,
                    ),
                    ft.Icon(
                        icon_on if is_active else icon_off,
                        size=19,
                        color=accent_color if is_active else "#94A3B8",
                    ),
                    ft.Text(
                        label,
                        size=13,
                        weight=ft.FontWeight.W_600 if is_active else ft.FontWeight.W_400,
                        color=ft.Colors.WHITE if is_active else "#CBD5E1",
                        expand=True,
                    ),
                ]
            )
        )

    def render_sidebar_items():
        controls = []
        for sec_idx, (section_title, items) in enumerate(nav_items_spec):
            if sec_idx > 0:
                controls.append(ft.Container(height=10))
            controls.append(
                ft.Container(
                    padding=ft.Padding.only(left=14, bottom=4, top=4),
                    content=ft.Text(
                        section_title,
                        size=10,
                        weight=ft.FontWeight.BOLD,
                        color="#64748B",
                    )
                )
            )
            for idx, label, icon_off, icon_on, accent in items:
                controls.append(build_nav_item(idx, label, icon_off, icon_on, accent))
        sidebar_nav_column.controls = controls

    render_sidebar_items()

    sidebar = ft.Container(
        width=265,
        bgcolor="#090E1A",
        border=ft.Border(right=ft.BorderSide(1, "#1E293B")),
        padding=ft.Padding.symmetric(horizontal=14, vertical=18),
        content=ft.Column(
            expand=True,
            spacing=14,
            controls=[
                # Шапка-бренд левой панели
                ft.Container(
                    bgcolor="#111A2E",
                    border_radius=12,
                    padding=12,
                    border=ft.Border.all(1, "#1E293B"),
                    content=ft.Row(
                        spacing=12,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                        controls=[
                            ft.Container(
                                width=38,
                                height=38,
                                border_radius=10,
                                bgcolor="#2563EB",
                                alignment=ft.Alignment(0, 0),
                                content=ft.Icon(ft.Icons.MEMORY, color=ft.Colors.WHITE, size=22),
                            ),
                            ft.Column(
                                spacing=1,
                                controls=[
                                    ft.Text("PCB Auto Excel", size=15, weight=ft.FontWeight.BOLD, color=ft.Colors.WHITE),
                                    ft.Text("Накладные • v2.9", size=11, color="#60A5FA"),
                                ]
                            )
                        ]
                    )
                ),
                ft.Divider(height=1, color="#1E293B"),
                # Основное меню
                sidebar_nav_column,
                ft.Divider(height=1, color="#1E293B"),
                # Нижний бейдж защиты
                ft.Container(
                    bgcolor="#0D1F1A",
                    border_radius=10,
                    padding=ft.Padding.symmetric(horizontal=12, vertical=9),
                    border=ft.Border.all(1, "#134E4A"),
                    content=ft.Row(
                        spacing=8,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                        controls=[
                            ft.Icon(ft.Icons.VERIFIED_USER, color="#34D399", size=16),
                            ft.Text("«Первая рука» защищена", size=11, color="#A7F3D0", weight=ft.FontWeight.W_500),
                        ]
                    )
                ),
            ]
        )
    )

    page.add(
        ft.Row(
            expand=True,
            spacing=0,
            controls=[
                sidebar,
                content_area
            ]
        )
    )
    page.update()

    # Нативная асинхронная фоновая загрузка после отрисовки окна (без гонки потоков)
    async def initial_background_load():
        try:
            await asyncio.sleep(0.4)
            await refresh_file_cards_async()
            refresh_dashboard()
            refresh_history()
            page.update()
        except Exception:
            pass

    page.run_task(initial_background_load)


ft.run(main)
