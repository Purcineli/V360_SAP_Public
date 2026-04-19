# main.py — V360 SAP: Flet GUI entry point
# Replaces all TTK/Tkinter GUI code. Core automation logic remains in V360.py.

import io
import os
import sys
import asyncio
import threading
import configparser
import queue as _queue
import subprocess
from pathlib import Path

import flet as ft

# In a PyInstaller bundle the playwright driver defaults to looking for browsers
# inside the bundle (_internal/playwright/driver/package/.local-browsers/) which
# is empty. Point it at the standard user-level install location instead.
if getattr(sys, "frozen", False) and "PLAYWRIGHT_BROWSERS_PATH" not in os.environ:
    _local_appdata = os.environ.get(
        "LOCALAPPDATA",
        os.path.join(os.path.expanduser("~"), "AppData", "Local"),
    )
    os.environ["PLAYWRIGHT_BROWSERS_PATH"] = os.path.join(_local_appdata, "ms-playwright")

# ===================================================
# CONFIG HELPERS (migrated from config_ui.py)
# ===================================================

def _resource_path_writable(relative_path: str) -> str:
    """Writable path relative to the executable (dev or frozen)."""
    base = os.path.dirname(
        sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__)
    )
    return os.path.join(base, relative_path)


CONFIG_PATH = _resource_path_writable("config.ini")

DEFAULTS = {
    "GERAL": {
        "headless": "false",
        "login_wait_mins": "2",
        "network_timeout_mins": "3",
    },
    "URLS": {
        "url_v360": (
            "https://yourcompany.virtual360.io/nf/tax_documents"
            "?current_user=YOUR_USER_ID"
            "&filters[assignedable_name][]=SampleCo+-+Finance"
            "&filters[filters_not][cf_installment_scenario_indicator]=1"
            "&filters[filters_not][process_instance_tags][]=Cen%C3%A1rio+de+Fundo+Fixo"
            "&filters[filters_not][process_instance_tags][]=Cen%C3%A1rio+com+Adiantamento"
            "&filters[filters_not][process_instance_tags][]=Cen%C3%A1rio+com+Reten%C3%A7%C3%A3o"
        ),
        "url_sap": (
            "https://fiori.sap.yourcompany.com/sap/bc/ui2/flp/"
            "FioriLaunchpad.html#ZSupplier-ZmanageLineItems"
        ),
    },
    "ARQUIVOS": {
        "base_empresas_file": "base_empresas.xlsx",
        "fornecedores_file": "fornecedores.xlsx",
        "auth_state_file": "auth_state.json",
        "auth_state2_file": "auth_state2.json",
    },
    "AVANCADO": {
        "capex_threshold": "0.9",
        "current_user": "YOUR_USER_ID",
        "sort_field": "net_due_date",
        "sort_direction": "dsc",
        "user_agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/120.0.0.0 Safari/537.36"
        ),
    },
}

SORT_FIELD_OPTIONS = ["net_due_date", "due_date", "document_date", "created_at", "updated_at", "amount"]
SORT_DIRECTION_OPTIONS = ["dsc", "asc"]


def _load_ini() -> configparser.RawConfigParser:
    cfg = configparser.RawConfigParser()
    for section, opts in DEFAULTS.items():
        cfg.add_section(section)
        for key, val in opts.items():
            cfg.set(section, key, val)
    if os.path.exists(CONFIG_PATH):
        cfg.read(CONFIG_PATH, encoding="utf-8")
    return cfg


def _save_ini(cfg: configparser.RawConfigParser) -> None:
    with open(CONFIG_PATH, "w", encoding="utf-8") as fh:
        cfg.write(fh)


def _reset_ini() -> configparser.RawConfigParser:
    cfg = configparser.RawConfigParser()
    for section, opts in DEFAULTS.items():
        cfg.add_section(section)
        for key, val in opts.items():
            cfg.set(section, key, val)
    return cfg


# ===================================================
# STDOUT REDIRECTOR — streams all print() to Flet log
# ===================================================

class FletLogRedirector(io.TextIOBase):
    def __init__(self, callback):
        self._cb = callback

    def write(self, text):
        if text and text.strip():
            self._cb(text.strip())
        return len(text)

    def flush(self):
        pass


# ===================================================
# MAIN
# ===================================================

def main(page: ft.Page):
    page.title = "V360 SAP"
    page.theme_mode = ft.ThemeMode.DARK
    page.window.width = 900
    page.window.height = 700
    page.window.min_width = 700
    page.window.min_height = 500
    page.padding = 0

    original_stdout = sys.stdout

    # Shared mutable state
    state = {
        "v360_module": None,
        "selecao": [],
        "tables": None,
        "counters": None,
    }

    # Log panel (built once, reused in running screen)
    log_list = ft.ListView(
        expand=True,
        spacing=1,
        auto_scroll=True,
        controls=[],
    )

    # Queue-based real-time log: append_log puts items in queue, flush thread drains periodically
    _log_queue = _queue.Queue()

    def append_log(line: str):
        color = ft.Colors.WHITE
        if line.startswith("!!!"):
            color = ft.Colors.RED_400
        elif line.startswith("⚠️") or "aviso" in line.lower():
            color = ft.Colors.AMBER_400
        elif "✅" in line or "concluído" in line.lower() or "sucesso" in line.lower():
            color = ft.Colors.GREEN_400
        elif line.startswith(">>>"):
            color = ft.Colors.BLUE_200
        elif line.upper().startswith("DEBUG"):
            color = ft.Colors.GREY_500
        _log_queue.put((line, color))  # non-blocking, instant

    def set_screen(controls):
        page.controls.clear()
        page.controls.append(
            ft.Column(controls=controls, expand=True, spacing=0)
        )
        page.update()

    # -------------------------------------------------------
    # SCREEN 1 — Startup / Chromium install check
    # -------------------------------------------------------
    def show_startup():
        progress = ft.ProgressBar(width=420, value=None)  # indeterminate
        status_text = ft.Text(
            "Verificando instalação do Chromium...",
            size=13,
            color=ft.Colors.BLUE_200,
        )
        title_text = ft.Text(
            "V360 SAP",
            size=28,
            weight=ft.FontWeight.BOLD,
        )
        subtitle = ft.Text(
            "Configurando ambiente. Aguarde...",
            size=13,
            color=ft.Colors.GREY_400,
        )

        set_screen([
            ft.Container(
                expand=True,
                alignment=ft.Alignment.CENTER,
                content=ft.Column(
                    horizontal_alignment=ft.CrossAxisAlignment.CENTER,
                    alignment=ft.MainAxisAlignment.CENTER,
                    spacing=16,
                    controls=[
                        ft.Icon(ft.Icons.ROCKET_LAUNCH, size=64, color=ft.Colors.BLUE_400),
                        title_text,
                        subtitle,
                        ft.Container(height=10),
                        progress,
                        status_text,
                    ],
                ),
            )
        ])

        def startup_worker():
            # Phase A: Check Chromium (no V360 import — deferred to selection screen)
            browsers_base = os.environ.get(
                "PLAYWRIGHT_BROWSERS_PATH",
                os.path.join(os.path.expanduser("~"), "AppData", "Local", "ms-playwright")
            )
            # More robust check: use pathlib to handle Windows paths properly
            from pathlib import Path
            browsers_path = Path(browsers_base)
            chromium_files = list(browsers_path.glob("chromium-*/chrome-win64/chrome.exe"))
            chromium_found = bool(chromium_files)

            if not chromium_found:
                status_text.value = "Instalando Chromium (primeira execução)..."
                try:
                    page.update()
                except Exception:
                    pass

                # In a PyInstaller frozen bundle sys.executable is the .exe, not
                # a Python interpreter — use the bundled Playwright driver instead.
                if getattr(sys, "frozen", False):
                    _driver = os.path.join(
                        sys._MEIPASS, "playwright", "driver", "playwright.exe"
                    )
                    _install_cmd = [_driver, "install", "chromium"]
                else:
                    _install_cmd = [sys.executable, "-m", "playwright", "install", "chromium"]

                result = subprocess.run(
                    _install_cmd,
                    capture_output=True,
                    timeout=300  # 5 minute timeout
                )

                if result.returncode != 0:
                    def _show_fail():
                        set_screen([
                            ft.Container(
                                expand=True,
                                alignment=ft.Alignment.CENTER,
                                content=ft.Column(
                                    horizontal_alignment=ft.CrossAxisAlignment.CENTER,
                                    alignment=ft.MainAxisAlignment.CENTER,
                                    spacing=16,
                                    controls=[
                                        ft.Icon(ft.Icons.ERROR_OUTLINE, size=64, color=ft.Colors.RED_400),
                                        ft.Text("Falha na instalação do Chromium", size=18, weight=ft.FontWeight.BOLD),
                                        ft.Text(
                                            "Não foi possível instalar o Chromium automaticamente.\n"
                                            "Execute manualmente:\n  python -m playwright install chromium",
                                            size=12,
                                            color=ft.Colors.GREY_400,
                                            text_align=ft.TextAlign.CENTER,
                                        ),
                                        ft.OutlinedButton(
                                            content="Fechar",
                                            on_click=lambda _: page.run_task(page.window.close),
                                        ),
                                    ],
                                ),
                            )
                        ])
                    _show_fail()
                    return

            show_selection()

        threading.Thread(target=startup_worker, daemon=True).start()

    # -------------------------------------------------------
    # SCREEN 2 — Company Selection (with lazy V360 loading)
    # -------------------------------------------------------
    def show_selection():
        # Check if V360 is already loaded (shouldn't be on first call, but may be on back navigation)
        if state["v360_module"] is None:
            # Show screen with loading state; load V360 in background
            loading_container = ft.Container(
                expand=True,
                alignment=ft.Alignment.CENTER,
                content=ft.Column(
                    horizontal_alignment=ft.CrossAxisAlignment.CENTER,
                    alignment=ft.MainAxisAlignment.CENTER,
                    spacing=12,
                    controls=[
                        ft.ProgressRing(),
                        ft.Text("Carregando dados das empresas...", size=14, color=ft.Colors.BLUE_200),
                    ],
                ),
            )

            run_btn_ref = ft.Ref[ft.Button]()
            body_ref = ft.Ref[ft.Container]()
            auth_row_ref = ft.Ref[ft.Row]()
            select_all_ref = ft.Ref[ft.OutlinedButton]()
            clear_all_ref = ft.Ref[ft.TextButton]()
            update_queue = _queue.Queue()

            set_screen([
                # AppBar-style header
                ft.Container(
                    bgcolor=ft.Colors.SURFACE_CONTAINER,
                    padding=ft.Padding.symmetric(horizontal=20, vertical=12),
                    content=ft.Row(
                        controls=[
                            ft.Text("V360 SAP", size=20, weight=ft.FontWeight.BOLD),
                            ft.Row(expand=True),
                            ft.OutlinedButton(
                                content="⚙  Configurações",
                                on_click=lambda e: show_config(back_callback=show_selection),
                            ),
                        ]
                    ),
                ),
                # Body
                ft.Container(
                    expand=True,
                    padding=20,
                    content=ft.Column(
                        expand=True,
                        spacing=12,
                        controls=[
                            ft.Text("Selecione as empresas a incluir:", size=14, weight=ft.FontWeight.BOLD),
                            ft.Row(
                                controls=[
                                    ft.OutlinedButton(
                                        ref=select_all_ref,
                                        content="Selecionar tudo",
                                        on_click=lambda e: None,
                                        disabled=True,
                                    ),
                                    ft.TextButton(
                                        ref=clear_all_ref,
                                        content="Limpar",
                                        on_click=lambda e: None,
                                        disabled=True,
                                    ),
                                ]
                            ),
                            ft.Container(
                                expand=True,
                                border=ft.Border.all(1, ft.Colors.OUTLINE_VARIANT),
                                border_radius=8,
                                padding=10,
                                ref=body_ref,
                                content=loading_container,
                            ),
                            # Auth status row (will be updated once V360 loads)
                            ft.Row(
                                spacing=20,
                                ref=auth_row_ref,
                                controls=[],
                            ),
                            # Run button (disabled until V360 loads)
                            ft.Row(
                                alignment=ft.MainAxisAlignment.END,
                                controls=[
                                    ft.Button(
                                        ref=run_btn_ref,
                                        content="Carregando...",
                                        icon=ft.Icons.PLAY_ARROW,
                                        bgcolor=ft.Colors.BLUE_700,
                                        color=ft.Colors.WHITE,
                                        disabled=True,
                                    ),
                                ],
                            ),
                        ],
                    ),
                ),
            ])

            # Background worker: load V360 and populate UI
            def load_v360_worker():
                try:
                    import V360 as v360_mod
                    state["v360_module"] = v360_mod

                    # Extract data
                    empresas = v360_mod.df["EMPRESA"].tolist()
                    auth1_path = v360_mod.AUTH_STATE
                    auth2_path = v360_mod.AUTH_STATE2

                    # Build checkbox state and controls
                    cb_refs = {}
                    def build_checkboxes():
                        cbs = []
                        for emp in empresas:
                            cb = ft.Checkbox(label=emp, value=True)
                            cb_refs[emp] = cb
                            cbs.append(cb)
                        return cbs

                    checkboxes = build_checkboxes()

                    def select_all(e):
                        for cb in cb_refs.values():
                            cb.value = True
                        page.update()

                    def clear_all(e):
                        for cb in cb_refs.values():
                            cb.value = False
                        page.update()

                    def on_run(e):
                        selecao = [emp for emp, cb in cb_refs.items() if cb.value]
                        if not selecao:
                            dlg = ft.AlertDialog(
                                modal=True,
                                title=ft.Text("Aviso"),
                                content=ft.Text("Selecione pelo menos uma empresa."),
                                actions=[ft.TextButton(content="OK", on_click=lambda _: page.pop_dialog())],
                            )
                            page.show_dialog(dlg)
                            return
                        state["selecao"] = selecao
                        show_running()

                    # Update UI with loaded data
                    grid = ft.GridView(
                        runs_count=4,
                        max_extent=120,
                        child_aspect_ratio=3.0,
                        spacing=2,
                        run_spacing=2,
                        expand=True,
                        controls=checkboxes,
                    )

                    # Queue the update instead of calling it directly from thread
                    def auth_badge(label, path):
                        exists = Path(path).exists()
                        return ft.Row(
                            spacing=6,
                            controls=[
                                ft.Icon(
                                    ft.Icons.CHECK_CIRCLE if exists else ft.Icons.WARNING_ROUNDED,
                                    color=ft.Colors.GREEN_400 if exists else ft.Colors.AMBER_400,
                                    size=16,
                                ),
                                ft.Text(
                                    f"{label}: {'Sessão salva ✔' if exists else 'Login manual na 1ª execução'}",
                                    size=11,
                                    color=ft.Colors.GREEN_400 if exists else ft.Colors.AMBER_400,
                                ),
                            ],
                        )

                    update_queue.put({
                        "type": "success",
                        "grid": grid,
                        "auth_badges": [
                            auth_badge("V360", auth1_path),
                            auth_badge("SAP", auth2_path),
                        ],
                        "select_all": select_all,
                        "clear_all": clear_all,
                        "on_run": on_run,
                    })

                except FileNotFoundError as e:
                    update_queue.put({
                        "type": "file_error",
                        "error": str(e),
                    })

                except Exception as e:
                    update_queue.put({
                        "type": "error",
                        "error": str(e),
                    })

            def process_update_queue():
                try:
                    msg = update_queue.get_nowait()
                    if msg["type"] == "success":
                        body_ref.current.content = msg["grid"]
                        select_all_ref.current.on_click = msg["select_all"]
                        select_all_ref.current.disabled = False
                        clear_all_ref.current.on_click = msg["clear_all"]
                        clear_all_ref.current.disabled = False
                        auth_row_ref.current.controls = msg["auth_badges"]
                        run_btn_ref.current.content = "Executar"
                        run_btn_ref.current.disabled = False
                        run_btn_ref.current.on_click = msg["on_run"]
                        page.update()
                    elif msg["type"] == "file_error":
                        body_ref.current.content = ft.Column(
                            horizontal_alignment=ft.CrossAxisAlignment.CENTER,
                            alignment=ft.MainAxisAlignment.CENTER,
                            spacing=12,
                            controls=[
                                ft.Icon(ft.Icons.ERROR_OUTLINE, size=64, color=ft.Colors.RED_400),
                                ft.Text("Arquivo obrigatório não encontrado", size=16, weight=ft.FontWeight.BOLD),
                                ft.Text(msg["error"], size=12, color=ft.Colors.RED_300),
                                ft.Text(
                                    "Certifique-se de que base_empresas.xlsx e fornecedores.xlsx\nestão na mesma pasta do executável.",
                                    size=12,
                                    color=ft.Colors.GREY_400,
                                    text_align=ft.TextAlign.CENTER,
                                ),
                            ],
                        )
                        run_btn_ref.current.disabled = True
                        page.update()
                    elif msg["type"] == "error":
                        body_ref.current.content = ft.Column(
                            horizontal_alignment=ft.CrossAxisAlignment.CENTER,
                            alignment=ft.MainAxisAlignment.CENTER,
                            spacing=12,
                            controls=[
                                ft.Icon(ft.Icons.ERROR_OUTLINE, size=64, color=ft.Colors.RED_400),
                                ft.Text("Erro ao carregar V360", size=16, weight=ft.FontWeight.BOLD),
                                ft.Text(msg["error"], size=12, color=ft.Colors.RED_300),
                            ],
                        )
                        run_btn_ref.current.disabled = True
                        page.update()
                except _queue.Empty:
                    pass

            # Poll the queue in background task instead of using page.update() from thread
            async def poll_queue():
                while True:
                    await asyncio.sleep(0.1)
                    process_update_queue()

            page.run_task(poll_queue)
            threading.Thread(target=load_v360_worker, daemon=True).start()

        else:
            # V360 already loaded (back navigation); re-render directly
            v360_mod = state["v360_module"]
            empresas = v360_mod.df["EMPRESA"].tolist()
            auth1_path = v360_mod.AUTH_STATE
            auth2_path = v360_mod.AUTH_STATE2

            cb_refs = {}

            def build_checkboxes():
                cbs = []
                for emp in empresas:
                    cb = ft.Checkbox(label=emp, value=True)
                    cb_refs[emp] = cb
                    cbs.append(cb)
                return cbs

            checkboxes = build_checkboxes()

            def select_all(e):
                for cb in cb_refs.values():
                    cb.value = True
                page.update()

            def clear_all(e):
                for cb in cb_refs.values():
                    cb.value = False
                page.update()

            def on_run(e):
                selecao = [emp for emp, cb in cb_refs.items() if cb.value]
                if not selecao:
                    dlg = ft.AlertDialog(
                        modal=True,
                        title=ft.Text("Aviso"),
                        content=ft.Text("Selecione pelo menos uma empresa."),
                        actions=[ft.TextButton(content="OK", on_click=lambda _: page.pop_dialog())],
                    )
                    page.show_dialog(dlg)
                    return
                state["selecao"] = selecao
                show_running()

            def on_config(e):
                show_config(back_callback=show_selection)

            def auth_badge(label, path):
                exists = Path(path).exists()
                return ft.Row(
                    spacing=6,
                    controls=[
                        ft.Icon(
                            ft.Icons.CHECK_CIRCLE if exists else ft.Icons.WARNING_ROUNDED,
                            color=ft.Colors.GREEN_400 if exists else ft.Colors.AMBER_400,
                            size=16,
                        ),
                        ft.Text(
                            f"{label}: {'Sessão salva ✔' if exists else 'Login manual na 1ª execução'}",
                            size=11,
                            color=ft.Colors.GREEN_400 if exists else ft.Colors.AMBER_400,
                        ),
                    ],
                )

            grid = ft.GridView(
                runs_count=4,
                max_extent=120,
                child_aspect_ratio=3.0,
                spacing=2,
                run_spacing=2,
                expand=True,
                controls=checkboxes,
            )

            set_screen([
                ft.Container(
                    bgcolor=ft.Colors.SURFACE_CONTAINER,
                    padding=ft.Padding.symmetric(horizontal=20, vertical=12),
                    content=ft.Row(
                        controls=[
                            ft.Text("V360 SAP", size=20, weight=ft.FontWeight.BOLD),
                            ft.Row(expand=True),
                            ft.OutlinedButton(
                                content="⚙  Configurações",
                                on_click=on_config,
                            ),
                        ]
                    ),
                ),
                ft.Container(
                    expand=True,
                    padding=20,
                    content=ft.Column(
                        expand=True,
                        spacing=12,
                        controls=[
                            ft.Text("Selecione as empresas a incluir:", size=14, weight=ft.FontWeight.BOLD),
                            ft.Row(
                                controls=[
                                    ft.OutlinedButton(content="Selecionar tudo", on_click=select_all),
                                    ft.TextButton(content="Limpar", on_click=clear_all),
                                ]
                            ),
                            ft.Container(
                                expand=True,
                                border=ft.Border.all(1, ft.Colors.OUTLINE_VARIANT),
                                border_radius=8,
                                padding=10,
                                content=grid,
                            ),
                            ft.Row(
                                spacing=20,
                                controls=[
                                    auth_badge("V360", auth1_path),
                                    auth_badge("SAP", auth2_path),
                                ],
                            ),
                            ft.Row(
                                alignment=ft.MainAxisAlignment.END,
                                controls=[
                                    ft.Button(
                                        content="Executar",
                                        icon=ft.Icons.PLAY_ARROW,
                                        bgcolor=ft.Colors.BLUE_700,
                                        color=ft.Colors.WHITE,
                                        on_click=on_run,
                                    ),
                                ],
                            ),
                        ],
                    ),
                ),
            ])

    # -------------------------------------------------------
    # SCREEN 3 — Running (real-time log)
    # -------------------------------------------------------
    def show_running():
        v360_mod = state["v360_module"]

        phase_text = ft.Text("Iniciando...", size=13, italic=True, color=ft.Colors.BLUE_200)
        progress = ft.ProgressBar(expand=True, value=None)

        # Clear previous log
        log_list.controls.clear()

        set_screen([
            ft.Container(
                bgcolor=ft.Colors.SURFACE_CONTAINER,
                padding=ft.Padding.symmetric(horizontal=20, vertical=12),
                content=ft.Row(
                    controls=[
                        ft.Text("V360 SAP — Executando", size=18, weight=ft.FontWeight.BOLD),
                        ft.Row(expand=True),
                        phase_text,
                    ],
                ),
            ),
            ft.Container(
                padding=ft.Padding.symmetric(horizontal=20, vertical=8),
                content=progress,
            ),
            ft.Container(
                expand=True,
                padding=ft.Padding.symmetric(horizontal=20, vertical=0),
                content=ft.Column(
                    expand=True,
                    spacing=4,
                    controls=[
                        ft.Text("Log de execução:", size=12, color=ft.Colors.GREY_400),
                        ft.Container(
                            expand=True,
                            bgcolor=ft.Colors.BLACK,
                            border_radius=6,
                            padding=8,
                            content=log_list,
                        ),
                    ],
                ),
            ),
            ft.Container(
                padding=ft.Padding.symmetric(horizontal=20, vertical=12),
                content=ft.Row(
                    alignment=ft.MainAxisAlignment.END,
                    controls=[
                        ft.Text(
                            "Aguardando conclusão... (feche o navegador Chromium para cancelar)",
                            size=11,
                            color=ft.Colors.GREY_500,
                        ),
                    ],
                ),
            ),
        ])

        sys.stdout = FletLogRedirector(append_log)

        # Start queue-based log flush thread: drains queue every 100ms and updates log_list
        def _start_log_flush():
            import time
            while True:
                time.sleep(0.1)
                items = []
                try:
                    while True:
                        items.append(_log_queue.get_nowait())
                except _queue.Empty:
                    pass
                if items:
                    for text, clr in items:
                        log_list.controls.append(
                            ft.Text(text, size=11, font_family="Consolas", color=clr, selectable=True)
                        )
                    while len(log_list.controls) > 500:
                        log_list.controls.pop(0)
                    async def _do_update():
                        log_list.update()
                    page.run_task(_do_update)

        threading.Thread(target=_start_log_flush, daemon=True).start()

        def run_worker():
            try:
                phase_text.value = "Fase 1/2: Coletando dados do V360..."
                try:
                    page.update()
                except Exception:
                    pass

                url = v360_mod.build_virtual360_url(
                    v360_mod.URL,
                    state["selecao"],
                    sort_field=v360_mod.SORT_FIELD,
                    sort_direction=v360_mod.SORT_DIRECTION,
                )
                append_log(f">>> URL construída. Empresas: {state['selecao']}")

                tables = v360_mod.v360(url)
                state["tables"] = tables

                if tables is None:
                    raise RuntimeError(
                        "v360() não retornou dados. "
                        "Verifique a sessão (apague auth_state.json) e tente novamente."
                    )
                if len(tables) == 0:
                    raise RuntimeError(
                        "Nenhuma linha retornada pelo V360. Verifique os filtros."
                    )

                phase_text.value = "Fase 2/2: Preenchendo SAP Fiori..."
                try:
                    page.update()
                except Exception:
                    pass

                counters = v360_mod.sap(tables)
                state["counters"] = counters

                show_completion(success=True)

            except Exception as ex:
                import traceback as _tb
                append_log(f"!!! Erro: {ex}")
                append_log(_tb.format_exc())
                show_completion(success=False, error=str(ex))
            finally:
                sys.stdout = original_stdout

        threading.Thread(target=run_worker, daemon=True).start()

    # -------------------------------------------------------
    # SCREEN 4 — Config
    # -------------------------------------------------------
    def show_config(back_callback=None):
        cfg = _load_ini()

        def g(section, key):
            return cfg.get(section, key, fallback=DEFAULTS.get(section, {}).get(key, ""))

        # Refs for all fields
        r = {
            "headless": ft.Ref[ft.Switch](),
            "login_wait_mins": ft.Ref[ft.TextField](),
            "network_timeout_mins": ft.Ref[ft.TextField](),
            "url_v360": ft.Ref[ft.TextField](),
            "url_sap": ft.Ref[ft.TextField](),
            "base_empresas_file": ft.Ref[ft.TextField](),
            "fornecedores_file": ft.Ref[ft.TextField](),
            "auth_state_file": ft.Ref[ft.TextField](),
            "auth_state2_file": ft.Ref[ft.TextField](),
            "capex_threshold": ft.Ref[ft.TextField](),
            "current_user": ft.Ref[ft.TextField](),
            "sort_field": ft.Ref[ft.Dropdown](),
            "sort_direction": ft.Ref[ft.Dropdown](),
            "user_agent": ft.Ref[ft.TextField](),
        }

        # FilePicker (flet 0.84: Service added to page.services; pick_files() is async)
        file_picker = ft.FilePicker()
        page.services.append(file_picker)
        page.update()

        def browse(key, exts):
            async def _pick():
                files = await file_picker.pick_files(allowed_extensions=exts)
                if files:
                    r[key].current.value = os.path.basename(files[0].path)
                    page.update()
            page.run_task(_pick)

        def section_title(text):
            return ft.Text(text, size=13, weight=ft.FontWeight.BOLD, color=ft.Colors.BLUE_200)

        def labeled_row(label, control, width=170):
            return ft.Row(
                spacing=12,
                controls=[
                    ft.Text(label, width=width, size=12),
                    control,
                ],
            )

        # ---- Tab Geral ----
        tab_geral_content = ft.Column(
            scroll=ft.ScrollMode.AUTO,
            spacing=14,
            controls=[
                ft.Container(
                    border=ft.Border.all(1, ft.Colors.OUTLINE_VARIANT),
                    border_radius=8,
                    padding=16,
                    content=ft.Column(spacing=12, controls=[
                        section_title("Opções Gerais"),
                        ft.Switch(
                            ref=r["headless"],
                            label="Modo Headless (sem janela do navegador)",
                            value=g("GERAL", "headless").lower() == "true",
                        ),
                        labeled_row("Aguardo de login (min):", ft.TextField(
                            ref=r["login_wait_mins"],
                            value=g("GERAL", "login_wait_mins"),
                            width=80,
                            keyboard_type=ft.KeyboardType.NUMBER,
                            text_align=ft.TextAlign.CENTER,
                        )),
                        labeled_row("Timeout de rede (min):", ft.TextField(
                            ref=r["network_timeout_mins"],
                            value=g("GERAL", "network_timeout_mins"),
                            width=80,
                            keyboard_type=ft.KeyboardType.NUMBER,
                            text_align=ft.TextAlign.CENTER,
                        )),
                    ]),
                ),
            ],
        )

        # ---- Tab URLs ----
        tab_urls_content = ft.Column(
            scroll=ft.ScrollMode.AUTO,
            spacing=14,
            controls=[
                ft.Container(
                    border=ft.Border.all(1, ft.Colors.OUTLINE_VARIANT),
                    border_radius=8,
                    padding=16,
                    content=ft.Column(spacing=14, controls=[
                        section_title("Endereços dos Sistemas"),
                        ft.TextField(
                            ref=r["url_v360"],
                            label="URL V360",
                            value=g("URLS", "url_v360"),
                            multiline=True,
                            min_lines=3,
                            max_lines=6,
                            expand=True,
                        ),
                        ft.TextField(
                            ref=r["url_sap"],
                            label="URL SAP Fiori",
                            value=g("URLS", "url_sap"),
                            expand=True,
                        ),
                    ]),
                ),
            ],
        )

        # ---- Tab Arquivos ----
        def file_row(label, ref_key, exts):
            return ft.Row(
                spacing=8,
                controls=[
                    ft.Text(label, width=150, size=12),
                    ft.TextField(ref=r[ref_key], value=g("ARQUIVOS", ref_key), expand=True),
                    ft.IconButton(
                        icon=ft.Icons.FOLDER_OPEN,
                        tooltip="Procurar",
                        on_click=lambda _, k=ref_key, e=exts: browse(k, e),
                    ),
                ],
            )

        tab_arquivos_content = ft.Column(
            scroll=ft.ScrollMode.AUTO,
            spacing=14,
            controls=[
                ft.Container(
                    border=ft.Border.all(1, ft.Colors.OUTLINE_VARIANT),
                    border_radius=8,
                    padding=16,
                    content=ft.Column(spacing=12, controls=[
                        section_title("Caminhos de Arquivos"),
                        file_row("Base Empresas:", "base_empresas_file", ["xlsx"]),
                        file_row("Fornecedores:", "fornecedores_file", ["xlsx"]),
                        file_row("Auth State V360:", "auth_state_file", ["json"]),
                        file_row("Auth State SAP:", "auth_state2_file", ["json"]),
                        ft.Text(
                            "Dica: Para forçar novo login, apague o arquivo Auth State correspondente.",
                            size=11,
                            color=ft.Colors.GREY_500,
                        ),
                    ]),
                ),
            ],
        )

        # ---- Tab Avançado ----
        tab_avancado_content = ft.Column(
            scroll=ft.ScrollMode.AUTO,
            spacing=14,
            controls=[
                ft.Container(
                    border=ft.Border.all(1, ft.Colors.OUTLINE_VARIANT),
                    border_radius=8,
                    padding=16,
                    content=ft.Column(spacing=12, controls=[
                        section_title("Parâmetros Avançados"),
                        labeled_row("CAPEX Threshold (0-1):", ft.TextField(
                            ref=r["capex_threshold"],
                            value=g("AVANCADO", "capex_threshold"),
                            width=100,
                        )),
                        labeled_row("ID do Usuário (URL):", ft.TextField(
                            ref=r["current_user"],
                            value=g("AVANCADO", "current_user"),
                            width=100,
                            keyboard_type=ft.KeyboardType.NUMBER,
                        )),
                        labeled_row("Campo de Ordenação:", ft.Dropdown(
                            ref=r["sort_field"],
                            value=g("AVANCADO", "sort_field"),
                            width=200,
                            options=[ft.DropdownOption(key=o, text=o) for o in SORT_FIELD_OPTIONS],
                        )),
                        labeled_row("Direção de Ordenação:", ft.Dropdown(
                            ref=r["sort_direction"],
                            value=g("AVANCADO", "sort_direction"),
                            width=120,
                            options=[ft.DropdownOption(key=o, text=o) for o in SORT_DIRECTION_OPTIONS],
                        )),
                        ft.Text("User Agent:", size=12),
                        ft.TextField(
                            ref=r["user_agent"],
                            value=g("AVANCADO", "user_agent"),
                            expand=True,
                        ),
                    ]),
                ),
            ],
        )

        # ---- Tabs widget (Flet 0.84 API) ----
        tab_bar = ft.TabBar(
            tabs=[
                ft.Tab(label="Geral"),
                ft.Tab(label="URLs"),
                ft.Tab(label="Arquivos"),
                ft.Tab(label="Avançado"),
            ],
        )
        tab_view = ft.TabBarView(
            controls=[
                ft.Container(padding=16, content=tab_geral_content, expand=True),
                ft.Container(padding=16, content=tab_urls_content, expand=True),
                ft.Container(padding=16, content=tab_arquivos_content, expand=True),
                ft.Container(padding=16, content=tab_avancado_content, expand=True),
            ],
            expand=True,
        )
        tabs_widget = ft.Tabs(
            content=ft.Column(
                controls=[tab_bar, tab_view],
                expand=True,
                spacing=0,
            ),
            length=4,
            expand=True,
        )

        # ---- Validation & save ----
        def collect_cfg():
            new_cfg = configparser.RawConfigParser()
            for section in DEFAULTS:
                new_cfg.add_section(section)

            capex_str = r["capex_threshold"].current.value.strip()
            try:
                capex_val = float(capex_str)
                if not (0.0 <= capex_val <= 1.0):
                    raise ValueError("fora do intervalo [0, 1]")
            except ValueError as e:
                show_error_dialog(f"CAPEX Threshold inválido: {e}")
                return None

            new_cfg.set("GERAL", "headless", "true" if r["headless"].current.value else "false")
            new_cfg.set("GERAL", "login_wait_mins", r["login_wait_mins"].current.value.strip())
            new_cfg.set("GERAL", "network_timeout_mins", r["network_timeout_mins"].current.value.strip())
            new_cfg.set("URLS", "url_v360", r["url_v360"].current.value.strip())
            new_cfg.set("URLS", "url_sap", r["url_sap"].current.value.strip())
            new_cfg.set("ARQUIVOS", "base_empresas_file", r["base_empresas_file"].current.value.strip())
            new_cfg.set("ARQUIVOS", "fornecedores_file", r["fornecedores_file"].current.value.strip())
            new_cfg.set("ARQUIVOS", "auth_state_file", r["auth_state_file"].current.value.strip())
            new_cfg.set("ARQUIVOS", "auth_state2_file", r["auth_state2_file"].current.value.strip())
            new_cfg.set("AVANCADO", "capex_threshold", capex_str)
            new_cfg.set("AVANCADO", "current_user", r["current_user"].current.value.strip())
            new_cfg.set("AVANCADO", "sort_field", r["sort_field"].current.value or "net_due_date")
            new_cfg.set("AVANCADO", "sort_direction", r["sort_direction"].current.value or "dsc")
            new_cfg.set("AVANCADO", "user_agent", r["user_agent"].current.value.strip())
            return new_cfg

        def show_error_dialog(msg):
            dlg = ft.AlertDialog(
                modal=True,
                title=ft.Text("Valor inválido"),
                content=ft.Text(msg),
                actions=[ft.TextButton(content="OK", on_click=lambda _: page.pop_dialog())],
            )
            page.show_dialog(dlg)

        def on_save(e):
            new_cfg = collect_cfg()
            if new_cfg is None:
                return
            _save_ini(new_cfg)
            # Reload config in V360 module
            if state["v360_module"]:
                state["v360_module"].load_config()
            # Remove FilePicker from overlay before navigating away
            page.services.remove(file_picker)
            if back_callback:
                back_callback()
            else:
                show_selection()

        def on_save_and_run(e):
            new_cfg = collect_cfg()
            if new_cfg is None:
                return
            _save_ini(new_cfg)
            if state["v360_module"]:
                state["v360_module"].load_config()
            page.services.remove(file_picker)
            show_selection()

        def on_cancel(e):
            page.services.remove(file_picker)
            if back_callback:
                back_callback()
            else:
                show_selection()

        def on_reset(e):
            dlg = ft.AlertDialog(
                modal=True,
                title=ft.Text("Resetar Padrões"),
                content=ft.Text("Isso vai restaurar todos os campos para os valores padrão. Deseja continuar?"),
                actions=[
                    ft.TextButton(content="Cancelar", on_click=lambda _: page.pop_dialog()),
                    ft.TextButton(content="Resetar", on_click=lambda _: _do_reset(dlg)),
                ],
            )
            page.show_dialog(dlg)

        def _do_reset(dlg):
            page.pop_dialog()
            dc = _reset_ini()
            r["headless"].current.value = dc.getboolean("GERAL", "headless")
            r["login_wait_mins"].current.value = dc.get("GERAL", "login_wait_mins")
            r["network_timeout_mins"].current.value = dc.get("GERAL", "network_timeout_mins")
            r["url_v360"].current.value = dc.get("URLS", "url_v360")
            r["url_sap"].current.value = dc.get("URLS", "url_sap")
            r["base_empresas_file"].current.value = dc.get("ARQUIVOS", "base_empresas_file")
            r["fornecedores_file"].current.value = dc.get("ARQUIVOS", "fornecedores_file")
            r["auth_state_file"].current.value = dc.get("ARQUIVOS", "auth_state_file")
            r["auth_state2_file"].current.value = dc.get("ARQUIVOS", "auth_state2_file")
            r["capex_threshold"].current.value = dc.get("AVANCADO", "capex_threshold")
            r["current_user"].current.value = dc.get("AVANCADO", "current_user")
            r["sort_field"].current.value = dc.get("AVANCADO", "sort_field")
            r["sort_direction"].current.value = dc.get("AVANCADO", "sort_direction")
            r["user_agent"].current.value = dc.get("AVANCADO", "user_agent")
            page.update()

        # ---- Full config screen ----
        set_screen([
            ft.Container(
                bgcolor=ft.Colors.SURFACE_CONTAINER,
                padding=ft.Padding.symmetric(horizontal=20, vertical=12),
                content=ft.Row(
                    controls=[
                        ft.Text("V360 SAP — Configurações", size=18, weight=ft.FontWeight.BOLD),
                    ],
                ),
            ),
            ft.Container(
                expand=True,
                padding=ft.Padding.symmetric(horizontal=20, vertical=12),
                content=tabs_widget,
            ),
            ft.Container(
                padding=ft.Padding.symmetric(horizontal=20, vertical=12),
                content=ft.Row(
                    controls=[
                        ft.TextButton(content="Resetar Padrões", on_click=on_reset),
                        ft.Row(expand=True),
                        ft.TextButton(content="Cancelar", on_click=on_cancel),
                        ft.OutlinedButton(content="Salvar", on_click=on_save),
                        ft.Button(
                            content="Salvar e Executar",
                            icon=ft.Icons.PLAY_ARROW,
                            bgcolor=ft.Colors.BLUE_700,
                            color=ft.Colors.WHITE,
                            on_click=on_save_and_run,
                        ),
                    ],
                ),
            ),
        ])

    # -------------------------------------------------------
    # SCREEN 5 — Completion
    # -------------------------------------------------------
    def show_completion(success: bool, error: str = None):
        counters = state.get("counters") or (0, 0, 0, 0)
        id_sucesso, id_ja, id_nao, id_erro = counters

        if success:
            icon = ft.Icon(ft.Icons.CHECK_CIRCLE_OUTLINE, size=72, color=ft.Colors.GREEN_400)
            title = ft.Text("Concluído com Sucesso!", size=22, weight=ft.FontWeight.BOLD, color=ft.Colors.GREEN_400)
            summary = ft.Column(
                horizontal_alignment=ft.CrossAxisAlignment.CENTER,
                spacing=4,
                controls=[
                    ft.Text(f"✅  Sucesso: {id_sucesso}", size=14, color=ft.Colors.GREEN_300),
                    ft.Text(f"⏭  Já processados: {id_ja}", size=14, color=ft.Colors.BLUE_200),
                    ft.Text(f"⚠️  Não processados: {id_nao}", size=14, color=ft.Colors.AMBER_400),
                    ft.Text(f"❌  Erros: {id_erro}", size=14, color=ft.Colors.RED_300),
                ],
            )
        else:
            icon = ft.Icon(ft.Icons.CANCEL_OUTLINED, size=72, color=ft.Colors.RED_400)
            title = ft.Text("Erro na Execução", size=22, weight=ft.FontWeight.BOLD, color=ft.Colors.RED_400)
            tip = ""
            if error and ("timeout" in error.lower() or "auth" in error.lower()):
                tip = "\nDica: apague auth_state.json ou auth_state2.json e tente novamente."
            summary = ft.Text(
                (error or "Erro desconhecido") + tip,
                size=13,
                color=ft.Colors.GREY_300,
                text_align=ft.TextAlign.CENTER,
            )

        log_visible = ft.Ref[ft.Container]()
        show_log = {"value": False}

        def toggle_log(e):
            show_log["value"] = not show_log["value"]
            log_visible.current.visible = show_log["value"]
            toggle_btn.content = "Ocultar Log" if show_log["value"] else "Ver Log"
            page.update()

        toggle_btn = ft.OutlinedButton(content="Ver Log", on_click=toggle_log)

        def copy_log(e):
            """Extract all log text and copy to clipboard."""
            log_text = "\n".join(
                ctrl.value for ctrl in log_list.controls if hasattr(ctrl, "value")
            )
            if log_text:
                try:
                    # Windows PowerShell clipboard with UTF-8 support via temp file
                    import subprocess
                    import tempfile

                    # Write to temp file with UTF-8 encoding to preserve line breaks and special chars
                    with tempfile.NamedTemporaryFile(mode='w', encoding='utf-8', delete=False, suffix='.txt') as tmp:
                        tmp.write(log_text)
                        tmp_path = tmp.name

                    try:
                        # Use PowerShell to read UTF-8 file and set clipboard
                        subprocess.run(
                            ["powershell", "-Command",
                             f"Get-Content -Path '{tmp_path}' -Raw -Encoding UTF8 | Set-Clipboard"],
                            check=True,
                            capture_output=True
                        )
                    finally:
                        import os
                        os.unlink(tmp_path)

                except Exception as ex:
                    print(f"⚠️ Erro ao copiar para área de transferência: {ex}")

                # Show feedback
                dlg = ft.AlertDialog(
                    modal=True,
                    title=ft.Text("Copiado"),
                    content=ft.Text("Log copiado para área de transferência."),
                    actions=[ft.TextButton(content="OK", on_click=lambda _: page.pop_dialog())],
                )
                page.show_dialog(dlg)

        copy_btn = ft.OutlinedButton(
            content="Copiar Log",
            icon=ft.Icons.CONTENT_COPY,
            on_click=copy_log,
        )

        set_screen([
            ft.Container(
                expand=True,
                alignment=ft.Alignment.CENTER,
                padding=30,
                content=ft.Column(
                    expand=True,
                    horizontal_alignment=ft.CrossAxisAlignment.CENTER,
                    alignment=ft.MainAxisAlignment.CENTER,
                    spacing=16,
                    controls=[
                        icon,
                        title,
                        summary,
                        ft.Container(height=8),
                        ft.Row(
                            alignment=ft.MainAxisAlignment.CENTER,
                            spacing=12,
                            controls=[
                                toggle_btn,
                                copy_btn,
                                ft.OutlinedButton(
                                    content="Executar Novamente",
                                    icon=ft.Icons.REFRESH,
                                    on_click=lambda _: show_selection(),
                                ),
                                ft.TextButton(
                                    content="Fechar",
                                    on_click=lambda _: page.run_task(page.window.close),
                                ),
                            ],
                        ),
                        ft.Container(
                            ref=log_visible,
                            expand=True,
                            visible=False,
                            bgcolor=ft.Colors.BLACK,
                            border_radius=6,
                            padding=8,
                            content=log_list,
                        ),
                    ],
                ),
            )
        ])

    # -------------------------------------------------------
    # BOOT
    # -------------------------------------------------------
    show_startup()


ft.run(main)
