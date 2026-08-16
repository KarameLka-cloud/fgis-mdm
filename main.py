import flet as ft

from config import TEMPLATES_DIR, base_path, ensure_app_dirs, files_path, templates_path
from services.report import ReportGenerationError, generate_report, list_templates
from utils.logger import print_error, print_info, print_section, print_warning, subscribe, unsubscribe

HEADER_BG = '#0E3A6B'
LOG_BG = '#0D1117'
LOG_COLORS = {
    'success': '#3FB950',
    'error': '#F85149',
    'warning': '#D29922',
    'section': '#79C0FF',
    'info': '#C9D1D9',
}


def main(page: ft.Page):
    page.title = 'ФГИС МДМ'
    page.theme_mode = ft.ThemeMode.LIGHT
    page.theme = ft.Theme(color_scheme_seed='#0E3A6B')
    page.bgcolor = '#F4F6F8'
    page.padding = 0
    page.spacing = 0
    page.window.width = 1100
    page.window.height = 740
    page.window.min_width = 860
    page.window.min_height = 560

    ensure_app_dirs()

    log_view = ft.ListView(
        expand=True,
        spacing=2,
        padding=12,
        auto_scroll=True,
    )

    def append_log(level: str, message: str) -> None:
        if message == '':
            log_view.controls.append(ft.Container(height=6))
        else:
            log_view.controls.append(
                ft.Text(
                    message,
                    size=13,
                    color=LOG_COLORS.get(level, '#C9D1D9'),
                    font_family='Consolas',
                    font_family_fallback=['Courier New', 'monospace'],
                    selectable=True,
                )
            )
        if len(log_view.controls) > 2000:
            del log_view.controls[:500]
        log_view.update()

    subscribe(append_log)

    logo = ft.Image(
        src='mfc_corp.png',
        width=64,
        height=64,
        fit=ft.BoxFit.CONTAIN,
        border_radius=12,
    )

    header = ft.Container(
        bgcolor=HEADER_BG,
        padding=ft.Padding.symmetric(horizontal=24, vertical=16),
        content=ft.Row(
            spacing=16,
            vertical_alignment=ft.CrossAxisAlignment.CENTER,
            controls=[
                logo,
                ft.Column(
                    spacing=4,
                    expand=True,
                    controls=[
                        ft.Text(
                            'ФГИС МДМ',
                            size=24,
                            weight=ft.FontWeight.W_700,
                            color='#FFFFFF',
                        ),
                        ft.Text(
                            'Формирование отчётности по шаблонам',
                            size=14,
                            color='#C5D7EE',
                        ),
                    ],
                ),
            ],
        ),
    )

    template_dropdown = ft.Dropdown(
        label='Шаблон',
        hint_text='Выберите шаблон',
        expand=True,
        options=[],
        leading_icon=ft.Icons.FOLDER_OPEN,
    )

    progress = ft.ProgressRing(width=22, height=22, stroke_width=3, visible=False)

    generate_btn = ft.FilledButton(
        content='Сформировать отчет',
        icon=ft.Icons.DESCRIPTION,
        height=48,
    )

    def refresh_templates() -> None:
        templates = list_templates()
        current = template_dropdown.value
        template_dropdown.options = [
            ft.DropdownOption(key=str(path), text=path.name) for path in templates
        ]
        keys = [str(path) for path in templates]
        if current in keys:
            template_dropdown.value = current
        elif keys:
            template_dropdown.value = keys[0]
        else:
            template_dropdown.value = None
        template_dropdown.update()

    def set_busy(busy: bool) -> None:
        generate_btn.disabled = busy
        template_dropdown.disabled = busy
        progress.visible = busy
        generate_btn.update()
        template_dropdown.update()
        progress.update()

    def run_generation() -> None:
        selected = template_dropdown.value
        if not selected:
            print_warning(f'В папке {TEMPLATES_DIR} не найден шаблон')
            set_busy(False)
            return

        print_section('Формирование отчёта')
        try:
            generate_report(selected)
        except ReportGenerationError:
            print_error('Формирование отчёта остановлено')
        except Exception as e:
            print_error(f'Непредвиденная ошибка: {e}')
        finally:
            set_busy(False)

    def on_generate(e: ft.ControlEvent) -> None:
        refresh_templates()
        if not template_dropdown.value:
            print_warning(f'В папке {TEMPLATES_DIR} не найдено ни одного .xls файла')
            return
        set_busy(True)
        page.run_thread(run_generation)

    generate_btn.on_click = on_generate
    template_dropdown.on_focus = lambda e: refresh_templates()

    toolbar = ft.Container(
        padding=ft.Padding.symmetric(horizontal=24, vertical=16),
        bgcolor='#FFFFFF',
        border=ft.Border.only(bottom=ft.BorderSide(1, '#E2E8F0')),
        content=ft.Row(
            spacing=12,
            vertical_alignment=ft.CrossAxisAlignment.CENTER,
            controls=[
                template_dropdown,
                progress,
                generate_btn,
            ],
        ),
    )

    logs_panel = ft.Container(
        expand=True,
        padding=ft.Padding.symmetric(horizontal=24, vertical=16),
        content=ft.Column(
            expand=True,
            spacing=8,
            controls=[
                ft.Row(
                    spacing=8,
                    vertical_alignment=ft.CrossAxisAlignment.CENTER,
                    controls=[
                        ft.Icon(ft.Icons.TERMINAL, size=18, color='#4B5563'),
                        ft.Text(
                            'Журнал выполнения',
                            size=14,
                            weight=ft.FontWeight.W_600,
                            color='#1F2937',
                        ),
                    ],
                ),
                ft.Container(
                    expand=True,
                    bgcolor=LOG_BG,
                    border_radius=10,
                    clip_behavior=ft.ClipBehavior.HARD_EDGE,
                    content=log_view,
                ),
            ],
        ),
    )

    page.add(
        ft.Column(
            expand=True,
            spacing=0,
            controls=[header, toolbar, logs_panel],
        )
    )

    refresh_templates()
    print_info(f'Рабочая папка приложения: {base_path}')
    print_info(f'Шаблоны: {templates_path}')
    print_info(f'Готовые отчёты: {files_path}')
    if not list_templates():
        print_warning(f'В папке {TEMPLATES_DIR} не найдено ни одного .xls файла')

    def on_disconnect(e):
        unsubscribe(append_log)

    page.on_disconnect = on_disconnect


if __name__ == '__main__':
    ft.run(main, assets_dir='assets')
