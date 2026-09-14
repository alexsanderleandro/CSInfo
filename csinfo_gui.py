r"""CSInfo GUI

Front-end Tkinter limpo e consolidado para o backend `csinfo`.

Funcionalidades:
- Chama csinfo.main(...) com barra_callback para streaming de linhas/progresso
- Persiste máquinas em %APPDATA%\CSInfo\machines_history.json
- Ping para status ONLINE/OFFLINE
- Campos de credenciais (usuário/senha)
- Exporta TXT/PDF com padrão Info_maquina_<apelido>_<nomemaquina>
- UI bloqueada enquanto processamento está em andamento
"""

import json
import os
import queue
import tempfile
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import ttk, messagebox
from tkinter.scrolledtext import ScrolledText
import re
from datetime import datetime
import tkinter.font as tkfont
import socket
import importlib
try:
    from version import __version__
except Exception:
    # versão pode não estar disponível no ambiente congelado; usar fallback
    __version__ = None

# Hint for PyInstaller: ensure the csinfo package and its _impl module are
# included in the frozen binary. The import is inside an `if False` block so
# it never executes at runtime, but static analyzers (PyInstaller) will see
# it and bundle the module into the PYZ. This avoids dynamic fallback loads
# that can fail in certain extraction orders.
try:
    # Ensure static analyzers (PyInstaller) see the csinfo._impl module so it
    # is bundled into the frozen application. If it's not present during
    # runtime this will fail silently.
    import csinfo._impl  # type: ignore
except Exception:
    pass

# debug helper: grava um arquivo de diagnóstico em %TEMP% quando o exe falha em
# localizar o backend. Usado apenas para investigação; arquivo em append.
def _debug_log(msg):
    try:
        import tempfile
        import datetime
        fn = os.path.join(tempfile.gettempdir(), 'csinfo_gui_debug.log')
        ts = datetime.datetime.now().isoformat()
        with open(fn, 'a', encoding='utf-8') as fh:
            fh.write(f"[{ts}] {msg}\n")
    except Exception:
        pass
import traceback
try:
    import csinfo
except Exception:
    csinfo = None
    # Diagnostic logging helper (use temp dir so it works in frozen bundle)
    try:
        _DEBUG_LOG = os.path.join(tempfile.gettempdir(), 'csinfo_gui_debug.log')
        def _debug_log(msg, exc=None, extra=None):
            try:
                ts = datetime.utcnow().isoformat() + 'Z'
                with open(_DEBUG_LOG, 'a', encoding='utf-8') as _f:
                    _f.write(f"[{ts}] {msg}\n")
                    if extra is not None:
                        try:
                            _f.write(f"  EXTRA: {repr(extra)}\n")
                        except Exception:
                            pass
                    if exc is not None:
                        try:
                            _f.write('  EXC:\n')
                            _f.write(''.join(traceback.format_exception(type(exc), exc, exc.__traceback__)))
                        except Exception:
                            pass
            except Exception:
                pass
    except Exception:
        def _debug_log(*a, **k):
            pass
    _debug_log('Initial import of csinfo failed; entering fallback')
    # Fallback: tentar carregar a implementação interna diretamente (útil no bundle PyInstaller)
    try:
        impl = None
        # Primeira tentativa: garantir que, se estamos em um bundle PyInstaller,
        # a pasta extraída (sys._MEIPASS) está no sys.path para permitir import
        try:
            if getattr(sys, 'frozen', False):
                meip = getattr(sys, '_MEIPASS', None)
                if meip and meip not in sys.path:
                    sys.path.insert(0, meip)
                    _debug_log('Inserted sys._MEIPASS into sys.path', extra=meip)
                    try:
                        _debug_log('Current sys.path snapshot', extra=list(sys.path)[:10])
                    except Exception:
                        pass
                    try:
                        _debug_log('sys.modules snapshot (first 30 keys)', extra=list(sys.modules.keys())[:30])
                    except Exception:
                        pass
                    try:
                        if meip and os.path.exists(meip):
                            _debug_log('Listing _MEIPASS dir', extra=os.listdir(meip)[:50])
                            csdir = os.path.join(meip, 'csinfo')
                            if os.path.exists(csdir):
                                _debug_log('Listing csinfo dir in _MEIPASS', extra=os.listdir(csdir)[:200])
                    except Exception:
                        pass
                    try:
                        import importlib
                        try:
                            import platform as _plat
                            _debug_log('Platform module already importable', extra=repr(_plat))
                        except Exception as _e:
                            _debug_log('Platform import test failed', exc=_e)
                    except Exception:
                        pass
        except Exception:
            pass
        # Primeira tentativa: importar pelo nome do pacote (normal quando o package foi empacotado)
        try:
            impl = importlib.import_module('csinfo._impl')
        except Exception:
            _debug_log('importlib.import_module("csinfo._impl") failed', exc=sys.exc_info()[1])
            impl = None

        # Se falhar, procurar o arquivo _impl.py em locais prováveis e carregar por caminho
        if impl is None:
            candidates = []
            # local base: bundle _MEIPASS quando congelado, senão pasta do script
            bases = []
            try:
                if getattr(sys, 'frozen', False):
                    bases.append(getattr(sys, '_MEIPASS', None))
            except Exception:
                pass
            try:
                bases.append(os.path.dirname(__file__))
            except Exception:
                pass
            # também checar pastas comuns relativas ao código-fonte
            try:
                bases.append(os.path.join(os.path.dirname(__file__), 'csinfo'))
                bases.append(os.path.join(os.path.dirname(__file__), '..', 'csinfo'))
            except Exception:
                pass

            _debug_log('candidate bases for csinfo._impl', extra=bases)
            for b in bases:
                if not b:
                    continue
                p1 = os.path.join(b, 'csinfo', '_impl.py')
                p2 = os.path.join(b, '_impl.py')
                if os.path.exists(p1):
                    candidates.append(p1)
                if os.path.exists(p2):
                    candidates.append(p2)

            # última tentativa: procurar dentro do assets do bundle
            try:
                if getattr(sys, 'frozen', False):
                    meip = getattr(sys, '_MEIPASS', None)
                    if meip:
                        p = os.path.join(meip, 'csinfo', '_impl.py')
                        if os.path.exists(p):
                            candidates.append(p)
            except Exception:
                pass

            # carregar o primeiro candidato válido via importlib.util
            _debug_log('candidates discovered', extra=candidates)
            if candidates:
                for cand in candidates:
                    try:
                        import importlib.util
                        import types
                        # Ensure the extracted package directory is on sys.path so
                        # imports inside the loaded module (and stdlib/third-party)
                        # resolve correctly. Create a small package stub in
                        # sys.modules for 'csinfo' so that relative imports work
                        # when we exec the module.
                        pkg_dir = os.path.dirname(cand)
                        if pkg_dir not in sys.path:
                            sys.path.insert(0, pkg_dir)
                            _debug_log('Inserted candidate package dir into sys.path', extra=pkg_dir)
                        if 'csinfo' not in sys.modules:
                            pkg = types.ModuleType('csinfo')
                            pkg.__path__ = [pkg_dir]
                            sys.modules['csinfo'] = pkg
                            _debug_log('Inserted csinfo package stub into sys.modules', extra=pkg_dir)

                        spec = importlib.util.spec_from_file_location('csinfo._impl', cand)
                        if spec and spec.loader:
                            mod = importlib.util.module_from_spec(spec)
                            # ensure package context
                            try:
                                mod.__package__ = 'csinfo'
                            except Exception:
                                pass
                            spec.loader.exec_module(mod)
                            impl = mod
                            break
                    except Exception:
                        _debug_log(f'failed to load candidate {cand}', exc=sys.exc_info()[1])
                        impl = None
                        continue

        if impl:
            import types
            _shim = types.SimpleNamespace()
            for _name in ('main', 'write_report', 'write_pdf_report', 'set_default_credential', 'clear_default_credential', 'safe_filename', 'get_machine_name', 'enable_winrm_remote'):
                if hasattr(impl, _name):
                    setattr(_shim, _name, getattr(impl, _name))
            # version and app metadata
            try:
                setattr(_shim, '__version__', getattr(impl, '__version__', None))
            except Exception:
                pass
            try:
                setattr(_shim, '__logo_path__', getattr(impl, '__logo_path__', None))
            except Exception:
                pass
            try:
                setattr(_shim, '__app_name__', getattr(impl, '__app_name__', None))
            except Exception:
                pass
            csinfo = _shim
            _debug_log('Successfully loaded csinfo._impl and created shim', extra=list(getattr(_shim, '__dict__', {}).keys()))
    except Exception:
        _debug_log('Unexpected error while attempting fallback import', exc=sys.exc_info()[1])
        csinfo = None
import importlib


def _load_version():
    # Prefer reading version.py from the bundle or source tree first. This
    # ensures the About dialog reflects the value in the repository's
    # `version.py` regardless of whether the package `csinfo` is importable.
    candidates = []
    try:
        if getattr(sys, 'frozen', False):
            meip = getattr(sys, '_MEIPASS', None)
            if meip:
                candidates.append(os.path.join(meip, 'version.py'))
            # also check the exe directory
            try:
                candidates.append(os.path.join(os.path.dirname(sys.executable), 'version.py'))
            except Exception:
                pass
    except Exception:
        pass

    # runtime/source tree locations
    try:
        candidates.append(os.path.join(os.path.dirname(__file__), 'version.py'))
        candidates.append(os.path.join(os.path.dirname(__file__), '..', 'version.py'))
        candidates.append(os.path.join(os.getcwd(), 'version.py'))
    except Exception:
        pass

    # Normalize and check each candidate
    seen = set()
    for cand in candidates:
        try:
            if not cand:
                continue
            cand = os.path.normpath(cand)
            if cand in seen:
                continue
            seen.add(cand)
            if os.path.exists(cand):
                try:
                    with open(cand, 'r', encoding='utf-8') as fh:
                        txt = fh.read()
                    m = re.search(r"__version__\s*=\s*['\"]([^'\"]+)['\"]", txt)
                    if m:
                        return m.group(1)
                except Exception:
                    continue
        except Exception:
            continue

    # Try pkgutil.get_data for packaged resources (when version.py is a module)
    try:
        import pkgutil
        data = pkgutil.get_data('', 'version.py')
        if data:
            try:
                txt = data.decode('utf-8')
                m = re.search(r"__version__\s*=\s*['\"]([^'\"]+)['\"]", txt)
                if m:
                    return m.group(1)
            except Exception:
                pass
    except Exception:
        pass

    # Next, try to obtain version from the installed/top-level `version` module
    try:
        mod = importlib.import_module('version')
        v = getattr(mod, '__version__', None)
        if v:
            return v
    except Exception:
        pass

    # Then fall back to version exposed by csinfo package (if importable)
    try:
        if csinfo is not None:
            v = getattr(csinfo, '__version__', None)
            if v:
                return v
    except Exception:
        pass

    # final fallback
    return '0.0.0'


__version__ = _load_version()

# assets
ASSETS_DIR = os.path.join(os.path.dirname(__file__), 'assets')
APP_ICON_ICO = os.path.join(ASSETS_DIR, 'app.ico')
APP_ICON_PNG = os.path.join(ASSETS_DIR, 'ico.png')
APP_LOGO = APP_ICON_PNG  # usado no relatório PDF


def _compute_machine_json_path():
    """Compute the machine JSON path using same logic as CSInfoGUI._get_machine_json_path.
    This is used by the splash loader before creating the full GUI."""
    if sys.platform.startswith('win'):
        base = r'C:\CEOSOFTWARE'
    else:
        base = os.path.join(get_appdata_path(), 'CSInfo')
    try:
        os.makedirs(base, exist_ok=True)
    except Exception:
        base = os.getcwd()
    return os.path.join(base, 'machines_history.json')


def get_appdata_path():
    if sys.platform.startswith('win'):
        return os.environ.get('APPDATA') or os.path.expanduser('~')
    return os.path.expanduser('~')


class Tooltip:
    def __init__(self, widget, text, delay=400):
        self.widget = widget
        self.text = text
        self.delay = delay
        self._id = None
        self._tip = None
        widget.bind('<Enter>', self._schedule)
        widget.bind('<Leave>', self._hide)
        widget.bind('<ButtonPress>', self._hide)

    def _schedule(self, event=None):
        self._unschedule()
        self._id = self.widget.after(self.delay, self._show)

    def _unschedule(self):
        if self._id:
            try:
                self.widget.after_cancel(self._id)
            except Exception:
                pass
            self._id = None

    def _show(self):
        if self._tip or not self.widget.winfo_ismapped():
            return
        x = self.widget.winfo_rootx() + 20
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 6
        self._tip = tk.Toplevel(self.widget)
        self._tip.wm_overrideredirect(True)
        self._tip.wm_geometry(f'+{x}+{y}')
        lbl = tk.Label(self._tip, text=self.text, justify='left', background='#ffffe0', relief='solid', borderwidth=1, font=('Segoe UI', 9))
        lbl.pack(ipadx=6, ipady=3)

    def _hide(self, event=None):
        self._unschedule()
        if self._tip:
            try:
                self._tip.destroy()
            except Exception:
                pass
            self._tip = None


class CSInfoGUI(tk.Tk):
    def __init__(self, skip_initial_load=False):
        super().__init__()
        # título e icon
        # manter título na barra do sistema (visível em Alt+Tab e na caption)
        # o rótulo interno (`self.title_lbl`) continua sendo exibido e centralizado
        self.title(f'CSInfo |  Inventário e controle de computadores | v{__version__}' if __version__ else 'CSInfo |  Inventário e controle de computadores')
        try:
            # Usuário requisitou que o ícone mostrado na barra superior (caption)
            # seja o PNG em assets/ico.png. Em builds "frozen" (PyInstaller)
            # o arquivo pode ser extraído em sys._MEIPASS, então tentar esse caminho.
            icon_path = APP_ICON_PNG
            if getattr(sys, 'frozen', False):
                base = getattr(sys, '_MEIPASS', os.path.dirname(sys.executable))
                cand = os.path.join(base, os.path.basename(APP_ICON_PNG))
                if os.path.exists(cand):
                    icon_path = cand

            # Se o PNG existir, preferir aplicá-lo via iconphoto (PhotoImage).
            # Em algumas builds do Tk on Windows o caption pode ainda preferir .ico,
            # por isso mantemos um fallback para APP_ICON_ICO.
            if os.path.exists(icon_path):
                try:
                    img = tk.PhotoImage(file=icon_path)
                    # False indica que o ícone aplica-se só à janela (não aos ícones de ícone da app global)
                    self.iconphoto(False, img)
                except Exception:
                    # fallback: tentar ICO se disponível
                    if os.path.exists(APP_ICON_ICO) and sys.platform.startswith('win'):
                        try:
                            self.iconbitmap(APP_ICON_ICO)
                        except Exception:
                            pass
            else:
                # PNG não encontrado — tentar ICO como último recurso
                if os.path.exists(APP_ICON_ICO) and sys.platform.startswith('win'):
                    try:
                        self.iconbitmap(APP_ICON_ICO)
                    except Exception:
                        pass
        except Exception:
            pass
        self.geometry('980x640')

        # removida tentativa de centralizar o caption da janela (causava perda do título em fullscreen)

        # state
        self.queue = queue.Queue()
        self.worker_thread = None
        self._processing = False
        self._pinging = False
        self._keep_progress = False
        self.last_lines = []
        self._last_collection_computer = None
        self.machine_list = []
        self.machine_json_path = self._get_machine_json_path()

        # UI
        self._build_ui()
        # deferir carregamento inicial se solicitado (usado quando mostramos um splash primeiro)
        if not skip_initial_load:
            self.load_machine_list()
        self.protocol('WM_DELETE_WINDOW', self._on_close_attempt)
        self.after(100, self._process_queue)
        # Carregar o backend csinfo em background para não bloquear a inicialização
        try:
            # aguardar levemente antes de iniciar o loader para garantir que a UI já esteja visível
            self.after(200, lambda: threading.Thread(target=self._background_load_backend, daemon=True).start())
        except Exception:
            pass

    def _get_machine_json_path(self):
        # Alterado: usar pasta fixa em C:\CEOSOFTWARE quando rodando no Windows
        if sys.platform.startswith('win'):
            base = r'C:\CEOSOFTWARE'
        else:
            base = os.path.join(get_appdata_path(), 'CSInfo')
        try:
            os.makedirs(base, exist_ok=True)
        except Exception:
            base = os.getcwd()
        return os.path.join(base, 'machines_history.json')

    def _build_ui(self):
        frm = ttk.Frame(self)
        # aumentar padding superior para dar espaço ao menu flutuante no topo
        frm.pack(fill='both', expand=True, padx=8, pady=(36, 8))

        left = ttk.Frame(frm)
        left.pack(side='left', fill='y')

        ttk.Label(left, text='Máquina:').pack(anchor='w')
        self.ent_computer = ttk.Entry(left, width=32, justify='center')
        self.ent_computer.pack()
        self.ent_computer.bind('<KeyRelease>', self._on_name_keyrelease)
        try:
            # quando o usuário sai do campo ou pressiona Enter, confirmar alteração
            self.ent_computer.bind('<FocusOut>', lambda e: self._on_name_commit())
            self.ent_computer.bind('<Return>', lambda e: self._on_name_commit())
        except Exception:
            pass

        ttk.Label(left, text='Apelido:').pack(anchor='w', pady=(8, 0))
        self.ent_alias = ttk.Entry(left, width=32, justify='center')
        self.ent_alias.pack()
        self.ent_alias.bind('<KeyRelease>', self._on_alias_keyrelease)
        try:
            # confirmar alteração de apelido ao perder foco ou pressionar Enter
            self.ent_alias.bind('<FocusOut>', lambda e: self._on_alias_commit())
            self.ent_alias.bind('<Return>', lambda e: self._on_alias_commit())
        except Exception:
            pass

        btn_fr = ttk.Frame(left)
        btn_fr.pack(pady=8, fill='x')
        # Nova | Salvar | Excluir
        self.btn_new = ttk.Button(btn_fr, text='Nova', command=self.new_machine)
        self.btn_new.pack(side='left', fill='x', expand=True)
        self.btn_save = ttk.Button(btn_fr, text='Salvar', command=self.save_selected_or_new_machine)
        self.btn_save.pack(side='left', fill='x', expand=True, padx=(6, 0))
        self.btn_delete = ttk.Button(btn_fr, text='Excluir', command=self.delete_selected_machine)
        self.btn_delete.pack(side='left', fill='x', expand=True, padx=(6, 0))

        # separador fino antes das credenciais
        sep = ttk.Separator(left, orient='horizontal')
        sep.pack(fill='x', pady=(8, 8))

        # Campos de credenciais movidos para baixo dos botões (rótulos completos)
        # rótulo de seção
        ttk.Label(left, text='Administrador da rede', font=('Segoe UI', 9, 'bold'), foreground='#333').pack(anchor='w', pady=(0, 6))
        ttk.Label(left, text='Usuário:').pack(anchor='w')
        self.ent_user = ttk.Entry(left, width=32)
        self.ent_user.pack()
        ttk.Label(left, text='Senha:').pack(anchor='w', pady=(8, 0))
        self.ent_pass = ttk.Entry(left, width=32, show='*')
        self.ent_pass.pack()
        
        # separador após credenciais do administrador da rede
        ttk.Separator(left, orient='horizontal').pack(fill='x', pady=(8, 10))

        # Botão Coletar logo abaixo do separador das credenciais
        self.btn_start = ttk.Button(left, text='Coletar (F3)', command=self.start_collection)
        self.btn_start.pack(fill='x', pady=(0, 8))
        try:
            Tooltip(self.btn_start, 'Inicia coleta (atalho F3)')
        except Exception:
            pass
        # bind F3 para iniciar coleta
        try:
            self.bind('<F3>', lambda e: self.start_collection())
        except Exception:
            pass

        # separador antes da seção de exportação
        ttk.Separator(left, orient='horizontal').pack(fill='x', pady=(8, 8))

        ttk.Label(left, text='Exportar como:').pack(anchor='w', pady=(8, 0))
        # radiobuttons para formato de exportação: 'pdf' (padrão), 'txt', 'ambos'
        self.export_var = tk.StringVar(value='pdf')
        self.export_frame = ttk.Frame(left)
        self.export_frame.pack(fill='x')
        self.rb_pdf = ttk.Radiobutton(self.export_frame, text='PDF', value='pdf', variable=self.export_var, command=self._update_export_button_state)
        self.rb_pdf.pack(side='left', padx=(0, 6))
        self.rb_txt = ttk.Radiobutton(self.export_frame, text='TXT', value='txt', variable=self.export_var, command=self._update_export_button_state)
        self.rb_txt.pack(side='left', padx=(0, 6))
        self.rb_both = ttk.Radiobutton(self.export_frame, text='Ambos', value='ambos', variable=self.export_var, command=self._update_export_button_state)
        self.rb_both.pack(side='left')

        self.btn_export = ttk.Button(left, text='Exportar (F10)', command=self._do_export, state='disabled')
        self.btn_export.pack(fill='x', pady=(8, 0))
        # opção para abrir automaticamente a pasta do arquivo exportado (inicialmente desabilitada até haver coleta)
        self.open_export_dir_var = tk.BooleanVar(value=False)
        try:
            self.chk_open_export_dir = ttk.Checkbutton(left, text='Listar diretório automaticamente', variable=self.open_export_dir_var, state='disabled')
            self.chk_open_export_dir.pack(anchor='w', pady=(6, 0))
            # separador logo abaixo do checkbox
            ttk.Separator(left, orient='horizontal').pack(fill='x', pady=(6, 8))
        except Exception:
            pass
        try:
            self.bind('<F10>', lambda e: self._do_export())
            Tooltip(self.btn_export, 'Exportar relatório (F10)')
        except Exception:
            pass

    # botão 'Abrir pasta de máquinas' removido conforme solicitado

        # Botão para atualizar status das máquinas (F5)
        self.btn_refresh = ttk.Button(left, text='Atualizar (F5)', command=self.refresh_machine_status)
        self.btn_refresh.pack(fill='x', pady=(8, 0))
        try:
            Tooltip(self.btn_refresh, 'Atualiza o estado (ONLINE/OFFLINE) das máquinas')
        except Exception:
            pass
        try:
            self.bind('<F5>', lambda e: self.refresh_machine_status())
        except Exception:
            pass

        mid = ttk.Frame(frm)
        mid.pack(side='left', fill='both', expand=True, padx=(8, 8))
        self.tree = ttk.Treeview(mid, columns=('name', 'alias', 'status'), show='headings', selectmode='browse')
        # habilitar ordenação clicando no cabeçalho
        self._sort_column = None
        self._sort_reverse = False
        # labels originais (usados para compor o texto com a seta)
        self._col_labels = {'name': 'Máquina', 'alias': 'Apelido', 'status': 'Estado'}
        # aplicar headings via helper que também desenha a seta quando necessário
        def _make_heading(col):
            self.tree.heading(col, text=self._col_labels.get(col, col), command=lambda c=col: self._sort_by_column(c))
        _make_heading('name')
        _make_heading('alias')
        _make_heading('status')
        self.tree.column('name', width=200, anchor='center')
        self.tree.column('alias', width=160, anchor='center')
        self.tree.column('status', width=90, anchor='center')
        self.tree.pack(fill='both', expand=True)
        try:
            # online: fundo verde escuro com texto branco
            self.tree.tag_configure('online', background='#006400', foreground='#ffffff')
            # offline: fundo vermelho escuro com texto branco
            self.tree.tag_configure('offline', background='#8B0000', foreground='#ffffff')
        except Exception:
            pass
        # ao selecionar (single-click) limpar saída e desabilitar export até nova coleta
        self.tree.bind('<<TreeviewSelect>>', lambda e: self._on_tree_selection_change())
        self.tree.bind('<Double-1>', lambda e: self._load_selection_into_form())
        # menu de contexto (botão direito) na lista de máquinas
        try:
            self.tree_menu = tk.Menu(self, tearoff=0)
            self.tree_menu.add_command(label='Reiniciar', command=lambda: self._on_context_restart())
            self.tree_menu.add_command(label='Desligar', command=lambda: self._on_context_shutdown())
            self.tree_menu.add_separator()
            self.tree_menu.add_command(label='Habilitar WinRM remotamente', command=lambda: self._on_context_enable_winrm())
            # bind right click
            self.tree.bind('<Button-3>', self._on_tree_right_click)
        except Exception:
            self.tree_menu = None

        right = ttk.Frame(frm)
        right.pack(side='right', fill='both', expand=True)
        self.txt_output = ScrolledText(right, height=20, state='disabled', wrap='word', font=('Consolas', 10))
        self.txt_output.pack(fill='both', expand=True)

        bar_fr = ttk.Frame(right)
        bar_fr.pack(fill='x')
        self.progress = ttk.Progressbar(bar_fr, orient='horizontal', mode='determinate')
        self.progress.pack(fill='x', side='left', expand=True, padx=(0, 8))
        # indicador temporário usado durante refresh de ping
        self.lbl_ping_status = ttk.Label(bar_fr, text='', foreground='#0066cc')
        self.lbl_ping_status.pack(side='right', padx=(0, 8))
        self.lbl_progress = ttk.Label(bar_fr, text='Pronto')
        self.lbl_progress.pack(side='right')

        rodape = tk.Label(self, text='CSInfo by CEOsoftware', font=('Segoe UI', 8), fg='#666')
        rodape.pack(side='bottom', pady=(0, 6), fill='x')

        # topo com logotipo, nome e subtítulo
        try:
            # frame superior (espaço para título e futuros elementos). Não empacotar sobre os campos do formulário.
            top_frame = ttk.Frame(self)
            # começar em x=0 para que o frame ocupe toda a largura do root
            top_frame.place(x=0, y=6, relwidth=1.0)
            # título interno centralizado (visível também em tela cheia), com a versão
            # do app logo após o nome, à esquerda dentro do bloco do título
            try:
                # armazenar como atributo para permitir ajustes futuros
                self.title_frame = ttk.Frame(top_frame)
                self.title_frame.place(relx=0.5, rely=0.0, anchor='n')
                self.title_lbl = ttk.Label(self.title_frame, text='CSInfo - Inventário e controle de computadores', font=('Segoe UI', 10, 'bold'))
                self.title_lbl.pack(side='left')
                self.lbl_version = ttk.Label(self.title_frame, text=f'v{__version__}', font=('Segoe UI', 8), foreground='#888')
                self.lbl_version.pack(side='left', padx=(6, 0), pady=(3, 0))
            except Exception:
                pass
            # logo interno removido para evitar duplicidade com o caption da janela
            hdr = ttk.Frame(top_frame)
            hdr.pack(side='left')
            # botão de menu no canto superior direito usando place(relx=1.0)
            try:
                menu_btn = ttk.Menubutton(self, text='Ajuda ▾')
                menu = tk.Menu(menu_btn, tearoff=0)
                menu.add_command(label='Documentação', command=lambda: self._show_help())
                menu.add_separator()
                menu.add_command(label='Sobre o sistema', command=lambda: self._show_about())
                menu_btn['menu'] = menu
                # posicionar no canto superior direito com pequena margem e deslocamento vertical
                menu_btn.place(relx=1.0, x=-10, y=8, anchor='ne')
            except Exception:
                pass
        except Exception:
            pass

    def _show_help(self):
        try:
            help_win = tk.Toplevel(self)
            help_win.title('Ajuda - CSInfo')
            help_win.geometry('640x420')
            help_win.transient(self)
            txt = ScrolledText(help_win, wrap='word', font=('Segoe UI', 10))
            doc = """Uso do CSInfo:

- Preencha o campo 'Máquina' com o nome do computador que deseja realizar a coleta de informações; deixe em branco para analisar a máquina local.
- Use 'Apelido' para identificar a máquina na lista e nos relatórios, campo obrigatório para que a máquina possa ser salva na lista.
- Botões: Nova, Salvar, Excluir para gerenciar a lista de máquinas.
- Coletar (F3): inicia a coleta; enquanto coleta, a interface fica bloqueada.
- Atualizar (F5): realiza refresh para atualizar o status ONLINE/OFFLINE das máquinas na lista.
- Exportar (F10): gera relatórios em TXT e/ou PDF dentro da pasta Relatorio/PDF e Relatorio/TXT, no diretório onde o aplicativo foi executado.
- Com botão direito sobre o nome da máquina com status ONLINE é possível reiniciar ou desligar a máquina. 
- Para ações de coleta, reinicialização e desligamento de máquinas da rede são necessárias as credenciais de administrador da rede previamente definidas, bem como a ativação do protocolo de gerenciamento remoto para computadores Windows nas máquinas alvo (https://learn.microsoft.com/pt-br/windows/win32/winrm/installation-and-configuration-for-windows-remote-management).

"""
            txt.insert('1.0', doc)
            txt.configure(state='disabled')
            txt.pack(fill='both', expand=True, padx=8, pady=8)
            btn = ttk.Button(help_win, text='Fechar', command=help_win.destroy)
            btn.pack(pady=6)
        except Exception:
            try:
                messagebox.showinfo('Ajuda', "Uso do CSInfo:\n\n- Preencha o campo 'Máquina' com o nome do computador que deseja realizar a coleta de informações; deixe em branco para analisar a máquina local.\n- Use 'Apelido' para identificar a máquina na lista e nos relatórios, campo obrigatório para que a máquina possa ser salva na lista.\n- Botões: Nova, Salvar, Excluir para gerenciar a lista de máquinas.\n- Coletar (F3): inicia a coleta; enquanto coleta, a interface fica bloqueada.\n- Atualizar (F5): realiza refresh para atualizar o status ONLINE/OFFLINE das máquinas na lista.\n- Exportar (F10): gera relatórios em TXT e/ou PDF dentro da pasta Relatorio/PDF e Relatorio/TXT, no diretório onde o aplicativo foi executado.\n- Com botão direito sobre o nome da máquina com status ONLINE é possível reiniciar ou desligar a máquina. Para tais ações são necessárias as credenciais de administrador da rede previamente definidas.\n")
            except Exception:
                pass

    def _show_about(self):
        try:
            # tentar obter versão a partir de várias fontes para garantir
            # que o valor em version.py seja exibido quando empacotado.
            try:
                ver = __version__
            except Exception:
                ver = None
            try:
                if (not ver or ver == '0.0.0') and csinfo is not None:
                    v2 = getattr(csinfo, '__version__', None)
                    if v2:
                        ver = v2
            except Exception:
                pass
            try:
                if not ver or ver == '0.0.0':
                    ver = _load_version()
            except Exception:
                pass
            info = f"CSInfo\nDesenvolvedor: CEOsoftware Sistemas de Informática Ltda\nVersão: {ver}"
            messagebox.showinfo('Sobre o sistema', info)
        except Exception:
            try:
                messagebox.showinfo('Sobre o sistema', 'CSInfo - Desenvolvedor: CEOsoftware Sistemas de Informática Ltda')
            except Exception:
                pass

    # persistence
    def load_machine_list(self):
        try:
            if os.path.exists(self.machine_json_path):
                with open(self.machine_json_path, 'r', encoding='utf-8') as fh:
                    data = json.load(fh)
                    # backward compat: file could be a list (old format) or dict (new format)
                    if isinstance(data, list):
                        self.machine_list = data
                        self._loaded_meta = {}
                    elif isinstance(data, dict):
                        self.machine_list = data.get('machines', []) if isinstance(data.get('machines', []), list) else []
                        self._loaded_meta = data.get('_meta', {}) or {}
                    else:
                        self.machine_list = []
                        self._loaded_meta = {}
        except Exception:
            self.machine_list = []
            self._loaded_meta = {}
        self.populate_machine_tree()
        # sinalizar início de carregamento para UI (mostra progresso enquanto os pings executam)
        try:
            self._loading_machines = True
            # resetar indicador de progresso visual
            try:
                self.progress['value'] = 0
            except Exception:
                pass
            try:
                self.lbl_progress.configure(text='Carregando máquinas...')
            except Exception:
                pass
        except Exception:
            pass
        # aplicar ordenação carregada (se houver)
        try:
            meta = getattr(self, '_loaded_meta', {}) or {}
            col = meta.get('sort_column')
            rev = bool(meta.get('sort_reverse'))
            if col:
                self._apply_sort(col, rev)
        except Exception:
            pass
        # iniciar verificação de ping assim que a lista for carregada
        try:
            threading.Thread(target=self._ping_worker, daemon=True).start()
        except Exception:
            pass

    def save_machine_list(self):
        try:
            base = os.path.dirname(self.machine_json_path)
            os.makedirs(base, exist_ok=True)
            # salvar formato novo: objeto com lista e metadados (backward compat handled on load)
            tosave = {
                'machines': self.machine_list,
                '_meta': {
                    'sort_column': getattr(self, '_sort_column', None),
                    'sort_reverse': bool(getattr(self, '_sort_reverse', False)),
                }
            }
            with open(self.machine_json_path, 'w', encoding='utf-8') as fh:
                json.dump(tosave, fh, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def populate_machine_tree(self):
        try:
            self.tree.delete(*self.tree.get_children())
        except Exception:
            pass
        for m in self.machine_list:
            name = (m.get('name') or '').strip()
            alias = (m.get('alias') or '').strip()
            online = bool(m.get('online'))
            tag = 'online' if online else 'offline'
            try:
                self.tree.insert('', 'end', values=(name.upper(), alias.upper(), 'ONLINE' if online else 'OFFLINE'), tags=(tag,))
            except Exception:
                try:
                    self.tree.insert('', 'end', values=(name.upper(), alias.upper(), 'ONLINE' if online else 'OFFLINE'))
                except Exception:
                    pass

    def _sort_by_column(self, col):
        try:
            # determinar chave de ordenação
            if col == 'name':
                keyfunc = lambda m: (m.get('name') or '').strip().upper()
            elif col == 'alias':
                keyfunc = lambda m: (m.get('alias') or '').strip().upper()
            elif col == 'status':
                # ordenar por online: True primeiro quando ascendente
                keyfunc = lambda m: (0 if bool(m.get('online')) else 1, (m.get('name') or '').strip().upper())
            else:
                keyfunc = lambda m: (m.get(col) or '')

            # alternar direção se a mesma coluna for clicada
            if self._sort_column == col:
                self._sort_reverse = not self._sort_reverse
            else:
                self._sort_reverse = False
                self._sort_column = col

            self.machine_list.sort(key=keyfunc, reverse=self._sort_reverse)
            self.populate_machine_tree()
            # atualizar indicadores visuais nos headings e fazer um flash sutil
            try:
                self._refresh_sort_indicators()
            except Exception:
                pass
            try:
                self._flash_sort_indicator(self._sort_column)
            except Exception:
                pass
        except Exception:
            pass

    def _apply_sort(self, col, reverse=False):
        """Aplica uma ordenação já determinada (usada ao carregar do disco) sem alternar o sentido."""
        try:
            # determinar chave de ordenação (mesma lógica de _sort_by_column)
            if col == 'name':
                keyfunc = lambda m: (m.get('name') or '').strip().upper()
            elif col == 'alias':
                keyfunc = lambda m: (m.get('alias') or '').strip().upper()
            elif col == 'status':
                keyfunc = lambda m: (0 if bool(m.get('online')) else 1, (m.get('name') or '').strip().upper())
            else:
                keyfunc = lambda m: (m.get(col) or '')

            self._sort_column = col
            self._sort_reverse = bool(reverse)
            self.machine_list.sort(key=keyfunc, reverse=self._sort_reverse)
            self.populate_machine_tree()
            try:
                self._refresh_sort_indicators()
            except Exception:
                pass
        except Exception:
            pass

    def _refresh_sort_indicators(self):
        """Atualiza o texto dos headings adicionando ▴ (asc) ou ▾ (desc) na coluna ordenada."""
        try:
            for col, label in self._col_labels.items():
                txt = label
                if self._sort_column == col:
                    # usar setas discretas: ▴ (asc) / ▾ (desc)
                    arrow = '▴' if not self._sort_reverse else '▾'
                    txt = f"{label} {arrow}"
                try:
                    # reatribui o heading com o mesmo command
                    self.tree.heading(col, text=txt, command=lambda c=col: self._sort_by_column(c))
                except Exception:
                    pass
        except Exception:
            pass

    def _flash_sort_indicator(self, col):
        """Mostra uma seta 'grande' temporária para destaque e volta ao indicador discreto."""
        try:
            if not col:
                return
            label = self._col_labels.get(col, col)
            big = '▲' if not self._sort_reverse else '▼'
            try:
                self.tree.heading(col, text=f"{label} {big}", command=lambda c=col: self._sort_by_column(c))
            except Exception:
                pass
            # agendar retorno ao indicador discreto
            try:
                self.after(200, self._refresh_sort_indicators)
            except Exception:
                pass
        except Exception:
            pass

    # CRUD
    def save_selected_or_new_machine(self):
        name = (self.ent_computer.get() or '').strip()
        alias = (self.ent_alias.get() or '').strip()
        if not name:
            messagebox.showwarning('Salvar', 'Informe o nome da máquina antes de salvar')
            return
        if not alias:
            messagebox.showwarning('Salvar', 'Informe um apelido antes de salvar')
            return
        name = name.upper()
        alias = alias.upper()
        existing = next((x for x in self.machine_list if str(x.get('name') or '').strip().upper() == name), None)
        if existing:
            existing['alias'] = alias
        else:
            self.machine_list.append({'name': name, 'alias': alias, 'online': False})
        self.save_machine_list()
        # garantir refresh imediato da listagem ao salvar
        try:
            self.populate_machine_tree()
        except Exception:
            pass
        try:
            # reaplicar ordenação atual (se houver) para que a lista reflita mudanças de nome/apelido
            if getattr(self, '_sort_column', None):
                try:
                    self._apply_sort(self._sort_column, self._sort_reverse)
                except Exception:
                    pass
        except Exception:
            pass

        try:
            # atualizar os campos da UI com os valores normalizados (MAIÚSCULAS)
            try:
                self.ent_computer.delete(0, tk.END)
                self.ent_computer.insert(0, name)
            except Exception:
                pass
            try:
                self.ent_alias.delete(0, tk.END)
                self.ent_alias.insert(0, alias)
            except Exception:
                pass
        except Exception:
            pass
        try:
            # após salvar, forçar refresh de status (ping) para atualizar a lista imediatamente
            try:
                self.refresh_machine_status()
            except Exception:
                pass
        except Exception:
            pass
        try:
            # limpar saída e manter export desabilitado até que uma nova coleta ocorra
            try:
                self.clear_output()
            except Exception:
                pass
            try:
                self._update_export_button_state()
            except Exception:
                pass
            try:
                if getattr(self, 'chk_open_export_dir', None) is not None:
                    try:
                        self.chk_open_export_dir.configure(state='disabled')
                    except Exception:
                        pass
            except Exception:
                pass
            threading.Thread(target=self._ping_single_and_queue, args=(name,), daemon=True).start()
        except Exception:
            pass
        # atualizar a listagem e selecionar a máquina salva
        try:
            self.populate_machine_tree()
            # selecionar o item recém-salvo
            for child in self.tree.get_children():
                try:
                    vals = self.tree.item(child, 'values')
                    if vals and str(vals[0]).strip().upper() == name:
                        self.tree.selection_set(child)
                        self.tree.see(child)
                        break
                except Exception:
                    continue
        except Exception:
            pass

    def delete_selected_machine(self):
        sel = self.tree.selection()
        if not sel:
            return
        vals = self.tree.item(sel[0], 'values')
        name = vals[0] if vals else None
        if not name:
            return
        self.machine_list = [m for m in self.machine_list if str(m.get('name') or '').strip().upper() != str(name).strip().upper()]
        self.save_machine_list()
        # atualizar a listagem e limpar formulário se necessário
        try:
            self.populate_machine_tree()
            # se a máquina deletada estava no formulário, limpar campos
            cur_name = (self.ent_computer.get() or '').strip().upper()
            if cur_name == str(name).strip().upper():
                try:
                    self.ent_computer.delete(0, tk.END)
                    self.ent_alias.delete(0, tk.END)
                except Exception:
                    pass
        except Exception:
            pass

    def new_machine(self):
        # limpa formulário para inserir nova máquina
        try:
            self.tree.selection_remove(self.tree.selection())
        except Exception:
            pass
        try:
            self.ent_computer.delete(0, tk.END)
            self.ent_alias.delete(0, tk.END)
            self.ent_computer.focus_set()
            # desabilitar botão export enquanto não houver coleta
            try:
                self.btn_export.configure(state='disabled')
            except Exception:
                pass
            try:
                if getattr(self, 'chk_open_export_dir', None) is not None:
                    try:
                        self.chk_open_export_dir.configure(state='disabled')
                    except Exception:
                        pass
            except Exception:
                pass
            # limpar progresso mantido
            try:
                self._keep_progress = False
            except Exception:
                pass
            try:
                self.progress['value'] = 0
            except Exception:
                pass
        except Exception:
            pass

    def open_machine_json_folder(self):
        try:
            folder = os.path.dirname(self.machine_json_path)
            if os.path.exists(folder):
                if sys.platform.startswith('win'):
                    os.startfile(folder)
                else:
                    subprocess.run(['xdg-open', folder])
        except Exception:
            pass

    # UI helpers
    def _on_name_keyrelease(self, event=None):
        # não converter para maiúsculas enquanto o usuário digita;
        # a conversão passa a ocorrer apenas ao salvar/confirmar.
        return

    def _on_alias_keyrelease(self, event=None):
        # não converter para maiúsculas enquanto o usuário digita;
        # a conversão passa a ocorrer apenas ao salvar/confirmar.
        return

    def _on_name_commit(self):
        """Confirma alteração do nome da máquina quando o usuário sai do campo ou pressiona Enter.
        Atualiza `machine_list`, salva, repopula a árvore e dispara refresh de status.
        """
        try:
            new_name = (self.ent_computer.get() or '').strip().upper()
            if not new_name:
                return
            sel = self.tree.selection()
            if not sel:
                return
            try:
                vals = self.tree.item(sel[0], 'values') or ()
                old_name = str(vals[0]).strip().upper() if vals else None
            except Exception:
                old_name = None
            if not old_name or old_name == new_name:
                return
            # atualizar entry correspondente em machine_list
            try:
                for m in self.machine_list:
                    try:
                        if str(m.get('name') or '').strip().upper() == old_name:
                            m['name'] = new_name
                            break
                    except Exception:
                        continue
            except Exception:
                pass
            try:
                self.save_machine_list()
            except Exception:
                pass
            try:
                self.populate_machine_tree()
                # re-selecionar pelo novo nome
                for child in self.tree.get_children():
                    try:
                        vals2 = self.tree.item(child, 'values')
                        if vals2 and str(vals2[0]).strip().upper() == new_name:
                            self.tree.selection_set(child)
                            self.tree.see(child)
                            break
                    except Exception:
                        pass
            except Exception:
                pass
            try:
                # atualizar status das máquinas após alterar nome
                self.refresh_machine_status()
            except Exception:
                pass
        except Exception:
            pass

    def _on_alias_commit(self):
        """Confirma alteração do apelido quando o usuário sai do campo ou pressiona Enter.
        Atualiza `machine_list`, salva, repopula a árvore e dispara refresh de status.
        """
        try:
            new_alias = (self.ent_alias.get() or '').strip().upper()
            if new_alias is None:
                return
            sel = self.tree.selection()
            if not sel:
                return
            try:
                vals = self.tree.item(sel[0], 'values') or ()
                cur_name = str(vals[0]).strip().upper() if vals else None
            except Exception:
                cur_name = None
            if not cur_name:
                return
            # atualizar entry correspondente em machine_list
            try:
                for m in self.machine_list:
                    try:
                        if str(m.get('name') or '').strip().upper() == cur_name:
                            m['alias'] = new_alias
                            break
                    except Exception:
                        continue
            except Exception:
                pass
            try:
                self.save_machine_list()
            except Exception:
                pass
            try:
                self.populate_machine_tree()
                # re-selecionar pelo nome atual
                for child in self.tree.get_children():
                    try:
                        vals2 = self.tree.item(child, 'values')
                        if vals2 and str(vals2[0]).strip().upper() == cur_name:
                            self.tree.selection_set(child)
                            self.tree.see(child)
                            break
                    except Exception:
                        pass
            except Exception:
                pass
            try:
                # atualizar status das máquinas após alterar apelido
                self.refresh_machine_status()
            except Exception:
                pass
        except Exception:
            pass

    # ping helpers
    def _ping_host(self, host):
        if not host:
            return False
        host = host.strip()
        try:
            if sys.platform.startswith('win'):
                creationflags = getattr(subprocess, 'CREATE_NO_WINDOW', 0)
                proc = subprocess.run(['ping', '-n', '1', '-w', '1000', host], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, creationflags=creationflags)
                return proc.returncode == 0
            else:
                proc = subprocess.run(['ping', '-c', '1', '-W', '1', host], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                return proc.returncode == 0
        except Exception:
            return False

    def _ping_single_and_queue(self, name):
        try:
            on = self._ping_host(name)
            status_text = 'ONLINE' if on else 'OFFLINE'
            self.queue.put(('machine_status', name, status_text))
        except Exception:
            pass

    def refresh_machine_status(self):
        """Inicia uma atualização de status (ping) para todas as máquinas.
        Evita reentrância usando a flag self._pinging.
        """
        try:
            if self._pinging or self._processing:
                return
            def _runner():
                try:
                    self._pinging = True
                    # reutiliza a implementação existente do _ping_worker
                    try:
                        self._ping_worker()
                    except Exception:
                        # fallback: ping manualmente
                        for m in list(self.machine_list):
                            name = (m.get('name') or '').strip()
                            try:
                                on = self._ping_host(name)
                                status_text = 'ONLINE' if on else 'OFFLINE'
                                self.queue.put(('machine_status', name, status_text))
                            except Exception:
                                pass
                    # persist após atualização
                    try:
                        self.save_machine_list()
                    except Exception:
                        pass
                finally:
                    self._pinging = False
            threading.Thread(target=_runner, daemon=True).start()
        except Exception:
            pass

    def _ping_worker(self):
        try:
            machines = list(self.machine_list)
            total = len(machines)

            # Pings são independentes e cada um espera até 1s (timeout do ping). Em série,
            # com muitas máquinas cadastradas, o refresh (F5) e a carga inicial de status
            # levavam ~1s por máquina; em paralelo o custo cai para ~o ping mais lento.
            done = 0
            lock = threading.Lock()

            def _ping_one(m):
                nonlocal done
                name = (m.get('name') or '').strip()
                try:
                    on = self._ping_host(name)
                    m['online'] = on
                    self.queue.put(('machine_status', name, 'ONLINE' if on else 'OFFLINE'))
                except Exception:
                    # errors are silently ignored for individual hosts
                    pass
                finally:
                    with lock:
                        done += 1
                        atual = done
                    try:
                        if getattr(self, '_loading_machines', False):
                            self.queue.put(('machine_load_progress', atual, total))
                    except Exception:
                        pass

            if machines:
                try:
                    from concurrent.futures import ThreadPoolExecutor
                    # Concorrência limitada de propósito (ver comentário em show_splash_and_load):
                    # evita a rajada de processos que dispara heurística de antivírus.
                    with ThreadPoolExecutor(max_workers=min(6, max(2, total))) as ex:
                        list(ex.map(_ping_one, machines))
                except Exception:
                    # fallback: sequencial (comportamento anterior)
                    for m in machines:
                        _ping_one(m)
            # persist results
            self.save_machine_list()
            # sinalizar conclusão ao loop principal para limpar indicador
            try:
                self.queue.put(('ping_done',))
            except Exception:
                pass
        except Exception as e:
            try:
                self.queue.put(('ping_done',))
            except Exception:
                pass

    def _verify_admin_credentials(self, host, user, passwd, timeout=3):
        r"""Verificação rápida se as credenciais administrativas funcionam contra o host.
        Implementação leve: no Windows tenta um `net use \\\\host\ipc$` com timeout curto.
        Retorna uma tupla: (ok: bool, returncode: int|None, stdout: str, stderr: str).
        Esta função tenta limpar (net use /delete) em caso de sucesso.
        """
        try:
            if not host or not user or not passwd:
                return (False, None, '', '')
            if not sys.platform.startswith('win'):
                # fallback simples: não conseguimos verificar no não-Windows; assume True apenas se houver credenciais
                return (True, 0, '', '')
            # tratar host local/loopback como válido rapidamente - não faz sentido tentar net use para a própria máquina
            try:
                host_low = (host or '').strip().lower()
                local_names = {'localhost', '127.0.0.1', '::1', '.'}
                # obter nome da máquina local (Windows: COMPUTERNAME; fallback: uname)
                try:
                    local_comp = os.environ.get('COMPUTERNAME', '') or ''
                except Exception:
                    local_comp = ''
                if not local_comp:
                    try:
                        local_comp = os.uname().nodename
                    except Exception:
                        local_comp = ''
                local_comp = (local_comp or '').strip().lower()
                if host_low in local_names or (local_comp and host_low == local_comp):
                    # considerar válido localmente - não requer validação via SMB
                    return (True, 0, '', '')
            except Exception:
                # se algo falhar na detecção local, continuar com o fluxo normal
                pass
            # executar net use \\host\ipc$ <passwd> /user:<user>
            target = f"\\\\{host}\\ipc$"
            # limpar conexão existente (se houver) para forçar nova autenticação
            try:
                creationflags = getattr(subprocess, 'CREATE_NO_WINDOW', 0)
                subprocess.run(['net', 'use', target, '/delete'], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=2, creationflags=creationflags)
            except Exception:
                pass
            # incluir /persistent:no para evitar mapeamentos persistentes
            cmd = ['net', 'use', target, passwd, f'/user:{user}', '/persistent:no']
            try:
                creationflags = getattr(subprocess, 'CREATE_NO_WINDOW', 0)
                proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, timeout=timeout, creationflags=creationflags)
                rc = proc.returncode
                out = proc.stdout or ''
                err = proc.stderr or ''
                ok = rc == 0
            except subprocess.TimeoutExpired:
                # Se expirar, verificar se a porta SMB (445) está acessível — esta é uma causa comum
                try:
                    s = socket.create_connection((host, 445), timeout=1)
                    s.close()
                    # Porta 445 acessível mas o comando net use demorou: tentar novamente com timeout maior
                    try:
                        creationflags = getattr(subprocess, 'CREATE_NO_WINDOW', 0)
                        proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, timeout=8, creationflags=creationflags)
                        rc = proc.returncode
                        out = proc.stdout or ''
                        err = proc.stderr or ''
                        ok = rc == 0
                    except subprocess.TimeoutExpired:
                        return (False, None, '', 'timeout')
                    except Exception as e:
                        return (False, None, '', str(e))
                except Exception:
                    # SMB não acessível: retornar erro específico para ajudar diagnóstico
                    return (False, None, '', 'smb_unreachable')
            except Exception as e:
                return (False, None, '', str(e))
            # se ok, tentar validar que a sessão realmente autoriza acesso a shares administrativos
            validated = False
            if ok:
                try:
                    # testar admin$ e C$ via PowerShell; se qualquer um listar, consideramos validação
                    shares = [f"\\\\{host}\\admin$", f"\\\\{host}\\C$"]
                    for s in shares:
                            try:
                                # comando PowerShell que retorna 0 em sucesso, 1 em falha
                                ps_cmd = [
                                    'powershell', '-NoProfile', '-Command',
                                    f"Try {{ Get-ChildItem -Path '{s}' -ErrorAction Stop | Out-Null; exit 0 }} Catch {{ exit 1 }}"
                                ]
                                creationflags = getattr(subprocess, 'CREATE_NO_WINDOW', 0)
                                p2 = subprocess.run(ps_cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, timeout=5, creationflags=creationflags)
                                if p2.returncode == 0:
                                    validated = True
                                    break
                            except Exception:
                                continue
                except Exception:
                    validated = False
            # desconectar para não deixar sessão mapeada
            try:
                creationflags = getattr(subprocess, 'CREATE_NO_WINDOW', 0)
                subprocess.run(['net', 'use', target, '/delete'], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=2, creationflags=creationflags)
            except Exception:
                pass
            # considerar como ok somente se a validação adicional passar
            if ok and not validated:
                ok = False
                # ajustar mensagem de erro se necessário
                if not err:
                    err = 'verificacao_de_share_falhou'
            return (ok, rc, out, err)
        except Exception as e:
            return (False, None, '', str(e))

    # collection
    def start_collection(self):
        if self.worker_thread and self.worker_thread.is_alive():
            return
        computer = (self.ent_computer.get() or '').strip() or None
        alias = (self.ent_alias.get() or '').strip() or None

        self.clear_output()
        self._set_controls_state('disabled')
        try:
            # garantir radiobuttons/estado de export desabilitados enquanto processa
            self._update_export_button_state()
        except Exception:
            pass
        self._processing = True
        try:
            self.protocol('WM_DELETE_WINDOW', self._on_close_attempt)
        except Exception:
            pass
        self.btn_start.configure(text='⏳ Processando...')
        self.lbl_progress.configure(text='Iniciando...')
        self.progress['value'] = 0

        def barra_callback(percent_or_none, line_or_stage):
            try:
                if percent_or_none is None:
                    self.queue.put(('line', str(line_or_stage)))
                else:
                    try:
                        p = int(percent_or_none)
                    except Exception:
                        p = 0
                    self.queue.put(('progress', p, str(line_or_stage)))
            except Exception:
                pass

        def worker():
            global csinfo
            try:
                user = (self.ent_user.get() or '').strip()
                passwd = (self.ent_pass.get() or '')
                try:
                    self._last_collection_computer = computer
                except Exception:
                    self._last_collection_computer = None
                if csinfo and user and passwd:
                    try:
                        csinfo.set_default_credential(user, passwd)
                    except Exception:
                        pass
                try:
                    if csinfo:
                        # Não pedir export automático ao backend aqui; o usuário deve clicar em Exportar
                        try:
                            csinfo.main(barra_callback=barra_callback,
                                        computer_name=computer,
                                        machine_alias=alias)
                        except Exception as e:
                            import traceback as _tb
                            tb = _tb.format_exc()
                            try:
                                # enviar o traceback para a UI
                                self.queue.put(('line', f"Erro durante coleta: {str(e)}"))
                                for ln in tb.splitlines():
                                    self.queue.put(('line', ln))
                            except Exception:
                                pass
                    else:
                        # tentar recarregar dinamicamente o backend caso a importação
                        # tenha falhado na inicialização (isso melhora o comportamento
                        # em builds empacotados onde a ordem de extração pode variar)
                        reloaded = False
                        try:
                            impl = None
                            try:
                                # if frozen, make sure extracted path is on sys.path
                                if getattr(sys, 'frozen', False):
                                    meip = getattr(sys, '_MEIPASS', None)
                                    if meip and meip not in sys.path:
                                        sys.path.insert(0, meip)
                                        _debug_log('Inserted sys._MEIPASS into sys.path (worker)', extra=meip)
                                impl = importlib.import_module('csinfo._impl')
                            except Exception:
                                _debug_log('worker: importlib.import_module("csinfo._impl") failed', exc=sys.exc_info()[1])
                                impl = None

                            if impl is None:
                                # procurar arquivos prováveis e carregar por caminho
                                candidates = []
                                bases = []
                                try:
                                    if getattr(sys, 'frozen', False):
                                        bases.append(getattr(sys, '_MEIPASS', None))
                                except Exception:
                                    pass
                                try:
                                    bases.append(os.path.dirname(__file__))
                                except Exception:
                                    pass
                                try:
                                    bases.append(os.path.join(os.path.dirname(__file__), 'csinfo'))
                                    bases.append(os.path.join(os.path.dirname(__file__), '..', 'csinfo'))
                                except Exception:
                                    pass

                                for b in bases:
                                    if not b:
                                        continue
                                    p1 = os.path.join(b, 'csinfo', '_impl.py')
                                    p2 = os.path.join(b, '_impl.py')
                                    if os.path.exists(p1):
                                        candidates.append(p1)
                                    if os.path.exists(p2):
                                        candidates.append(p2)

                                try:
                                    if getattr(sys, 'frozen', False):
                                        meip = getattr(sys, '_MEIPASS', None)
                                        if meip:
                                            p = os.path.join(meip, 'csinfo', '_impl.py')
                                            if os.path.exists(p):
                                                candidates.append(p)
                                except Exception:
                                    pass

                                if candidates:
                                    for cand in candidates:
                                        try:
                                            import importlib.util as _il
                                            spec = _il.spec_from_file_location('csinfo._impl', cand)
                                            if spec and spec.loader:
                                                mod = _il.module_from_spec(spec)
                                                spec.loader.exec_module(mod)
                                                impl = mod
                                                break
                                        except Exception:
                                            impl = None
                                            continue

                                # se ainda não encontrou, escrever debug minimal em arquivo
                                try:
                                    if impl is None:
                                        try:
                                            import tempfile
                                            dbg_contents = []
                                            dbg_contents.append('sys.frozen=%r\n' % getattr(sys, 'frozen', False))
                                            dbg_contents.append("_MEIPASS=%r\n" % getattr(sys, '_MEIPASS', None))
                                            dbg_contents.append('sys.path:\n')
                                            for p in sys.path:
                                                dbg_contents.append('  %r\n' % p)
                                            dbg_contents.append('candidates:\n')
                                            for c in candidates:
                                                dbg_contents.append('  %r\n' % c)

                                            # write to temp
                                            dbg_path = os.path.join(tempfile.gettempdir(), 'csinfo_backend_debug.txt')
                                            try:
                                                with open(dbg_path, 'w', encoding='utf-8') as _dbg:
                                                    _dbg.writelines(dbg_contents)
                                            except Exception:
                                                pass

                                            # also try writing to Desktop for visibility
                                            try:
                                                desktop = os.path.join(os.path.expanduser('~'), 'Desktop')
                                                dbg_path2 = os.path.join(desktop, 'csinfo_backend_debug.txt')
                                                with open(dbg_path2, 'w', encoding='utf-8') as _dbg2:
                                                    _dbg2.writelines(dbg_contents)
                                            except Exception:
                                                pass
                                        except Exception:
                                            pass
                                except Exception:
                                    pass

                            if impl:
                                import types
                                _shim = types.SimpleNamespace()
                                for _name in ('main', 'write_report', 'write_pdf_report', 'set_default_credential', 'clear_default_credential', 'safe_filename', 'get_machine_name', 'enable_winrm_remote'):
                                    if hasattr(impl, _name):
                                        setattr(_shim, _name, getattr(impl, _name))
                                try:
                                    setattr(_shim, '__version__', getattr(impl, '__version__', None))
                                except Exception:
                                    pass
                                csinfo = _shim
                                reloaded = True
                        except Exception:
                            reloaded = False

                        try:
                            if not reloaded:
                                self.queue.put(('line', 'Backend csinfo não disponível. Verifique a instalação do módulo csinfo.'))
                        except Exception:
                            pass
                    self.queue.put(('done', None))
                finally:
                    if csinfo:
                        try:
                            csinfo.clear_default_credential()
                        except Exception:
                            pass
            except Exception as e:
                self.queue.put(('error', str(e)))

        self.worker_thread = threading.Thread(target=worker, daemon=True)
        self.worker_thread.start()

    # queue processing
    def _append_output(self, text):
        try:
            self.txt_output.configure(state='normal')
            self.txt_output.insert(tk.END, text + '\n')
            self.txt_output.see(tk.END)
            self.txt_output.configure(state='disabled')
        except Exception:
            pass

    def _process_queue(self):
        try:
            while True:
                item = self.queue.get_nowait()
                if not item:
                    continue
                kind = item[0]
                if kind == 'line':
                    line = item[1]
                    try:
                        self.last_lines.append(str(line))
                    except Exception:
                        pass
                    self.txt_output.configure(state='normal')
                    try:
                        normalized = str(line).replace('\r\n', '\n').replace('\r', '\n')
                        self.txt_output.insert(tk.END, normalized + '\n')
                        self.txt_output.see(tk.END)
                    except Exception:
                        try:
                            self.txt_output.insert(tk.END, str(line) + '\n')
                        except Exception:
                            pass
                    self.txt_output.configure(state='disabled')
                elif kind == 'progress':
                    pct = item[1]
                    stage = item[2]
                    try:
                        self.progress['value'] = int(pct)
                    except Exception:
                        pass
                    try:
                        self.lbl_progress.configure(text=str(stage))
                    except Exception:
                        pass
                elif kind == 'machine_status':
                    key = item[1]
                    status = item[2]
                    status_text = 'ONLINE' if str(status).strip().upper() == 'ONLINE' else 'OFFLINE'
                    # update tree if present
                    for child in self.tree.get_children():
                        try:
                            v = self.tree.item(child, 'values')
                            if v and (str(v[0]).strip().upper() == str(key).strip().upper() or str(v[1]).strip().upper() == str(key).strip().upper()):
                                try:
                                    self.tree.item(child, values=(v[0], v[1], status_text), tags=('online' if status_text == 'ONLINE' else 'offline',))
                                except Exception:
                                    pass
                                break
                        except Exception:
                            continue
                    try:
                        for m in self.machine_list:
                            if str(m.get('name') or '').strip().upper() == str(key).strip().upper():
                                m['online'] = (status_text == 'ONLINE')
                                break
                    except Exception:
                        pass
                    # não escrever logs de ping no painel para manter interface limpa
                    pass
                elif kind == 'machine_load_progress':
                    try:
                        cur = int(item[1])
                        total = int(item[2])
                        pct = 0
                        try:
                            pct = int((cur / total) * 100) if total else 0
                        except Exception:
                            pct = 0
                        try:
                            self.progress['value'] = pct
                        except Exception:
                            pass
                        try:
                            self.lbl_progress.configure(text=f'Acessando a listagem de máquinas ({cur}/{total})')
                        except Exception:
                            pass
                    except Exception:
                        pass
                elif kind == 'ping_done':
                    # limpar indicador visual de atualização
                    try:
                        self.lbl_ping_status.configure(text='')
                    except Exception:
                        pass
                    try:
                        if getattr(self, '_loading_machines', False):
                            self._loading_machines = False
                            try:
                                self.lbl_progress.configure(text='Pronto')
                            except Exception:
                                pass
                            try:
                                self.progress['value'] = 0
                            except Exception:
                                pass
                    except Exception:
                        pass
                elif kind == 'done':
                    self._processing = False
                    self._set_controls_state('normal')
                    self.btn_start.configure(text='Coletar (F3)')
                    self.lbl_progress.configure(text='Pronto')
                    self.progress['value'] = 100
                    # manter barra preenchida até que o usuário selecione outra máquina
                    try:
                        self._keep_progress = True
                    except Exception:
                        pass
                    # atualizar estado dos controles de export (radiobuttons + botão)
                    try:
                        self._update_export_button_state()
                    except Exception:
                        # fallback: habilitar botão de export se houver linhas
                        try:
                            if self.last_lines:
                                self.btn_export.configure(state='normal')
                        except Exception:
                            pass
                    # habilitar checkbox de abrir diretório automático após coleta bem-sucedida
                    try:
                        if getattr(self, 'chk_open_export_dir', None) is not None:
                            try:
                                if self.last_lines:
                                    self.chk_open_export_dir.configure(state='normal')
                                else:
                                    self.chk_open_export_dir.configure(state='disabled')
                            except Exception:
                                pass
                    except Exception:
                        pass
                elif kind == 'error':
                    self._processing = False
                    self._set_controls_state('normal')
                    self.btn_start.configure(text='Coletar (F3)')
                    self.lbl_progress.configure(text='Erro')
                    messagebox.showerror('Erro', str(item[1]))
                elif kind == 'backend_loaded':
                    # notificar usuário sobre resultado do carregamento do backend
                    try:
                        ok = bool(item[1]) if len(item) > 1 else False
                    except Exception:
                        ok = False
                    try:
                        if ok:
                            self._append_output('CSInfo carregado.')
                        else:
                            self._append_output('CSInfo não foi carregado — funcionalidades reduzidas.')
                    except Exception:
                        pass
        except queue.Empty:
            pass
        except Exception:
            pass
        finally:
            if not self._processing:
                # somente resetar se não estivermos mantendo o progresso pós-coleta
                if not getattr(self, '_keep_progress', False):
                    self.progress['value'] = 0
            self.after(100, self._process_queue)

    def _set_controls_state(self, state='normal'):
        # incluir botões que devem ser desabilitados durante processamento
        widgets = [
            self.ent_computer, self.ent_alias, self.ent_user, self.ent_pass,
            getattr(self, 'export_frame', None), self.btn_save, self.btn_delete, self.btn_export,
            getattr(self, 'chk_open_export_dir', None),
            self.btn_start, getattr(self, 'btn_new', None), getattr(self, 'btn_open_folder', None), getattr(self, 'btn_refresh', None), getattr(self, 'tree', None)
        ]
        for w in widgets:
            try:
                # tratar Treeview de forma especial porque nem sempre aceita 'state' da mesma
                # forma e precisamos também bloquear seleção interativa
                if w is getattr(self, 'tree', None):
                    try:
                        if state == 'disabled':
                            # salvar selectmode atual para restauração posterior
                            try:
                                self._saved_tree_selectmode = self.tree.cget('selectmode')
                            except Exception:
                                self._saved_tree_selectmode = None
                            try:
                                # prevenir seleção e interação
                                self.tree.configure(selectmode='none')
                            except Exception:
                                pass
                            try:
                                self.tree.configure(state='disabled')
                            except Exception:
                                pass
                            # também bloquear handlers de eventos (clique, duplo-clique, teclado, botão direito)
                            try:
                                # salvar bindings atuais para restauração
                                self._saved_tree_bindings = getattr(self, '_saved_tree_bindings', {}) or {}
                                events = ('<Button-1>', '<Double-1>', '<<TreeviewSelect>>', '<Button-3>', '<Key>')
                                for ev in events:
                                    try:
                                        cur = self.tree.bind(ev)
                                    except Exception:
                                        cur = None
                                    # store only if not already stored
                                    if ev not in self._saved_tree_bindings:
                                        self._saved_tree_bindings[ev] = cur
                                    try:
                                        # bind no-op that stops event propagation
                                        self.tree.bind(ev, lambda e: 'break')
                                    except Exception:
                                        pass
                            except Exception:
                                pass
                        else:
                            try:
                                if getattr(self, '_saved_tree_selectmode', None) is not None:
                                    self.tree.configure(selectmode=self._saved_tree_selectmode)
                            except Exception:
                                pass
                            try:
                                self.tree.configure(state='normal')
                            except Exception:
                                pass
                            # restaurar bindings salvos
                            try:
                                saved = getattr(self, '_saved_tree_bindings', {}) or {}
                                for ev, val in saved.items():
                                    try:
                                        if val:
                                            self.tree.bind(ev, val)
                                        else:
                                            # if there was no binding previously, unbind
                                            self.tree.unbind(ev)
                                    except Exception:
                                        pass
                                # clear saved bindings after restore
                                try:
                                    self._saved_tree_bindings = {}
                                except Exception:
                                    pass
                            except Exception:
                                pass
                    except Exception:
                        pass
                    continue

                # widgets padrão (Entry, Button, etc.) - muitos aceitam 'state'
                if state == 'disabled':
                    try:
                        w.configure(state='disabled')
                    except Exception:
                        pass
                else:
                    try:
                        w.configure(state='normal')
                    except Exception:
                        pass
            except Exception:
                pass
        # alterar cursor da janela para indicar espera durante processamento
        try:
            if state == 'disabled':
                try:
                    self.configure(cursor='watch')
                except Exception:
                    try:
                        self.configure(cursor='wait')
                    except Exception:
                        pass
            else:
                try:
                    self.configure(cursor='')
                except Exception:
                    pass
            try:
                # forçar atualização visual imediata
                self.update_idletasks()
            except Exception:
                pass
        except Exception:
            pass

        # bloquear cabeçalhos da tree (comandos de ordenação) para evitar interação
        try:
            if getattr(self, 'tree', None) is not None:
                if state == 'disabled':
                    try:
                        self._disable_tree_headings()
                    except Exception:
                        pass
                else:
                    try:
                        self._restore_tree_headings()
                    except Exception:
                        pass
        except Exception:
            pass

    def _disable_tree_headings(self):
        """Substitui temporariamente os comandos dos headings por no-ops para bloquear interação."""
        try:
            # armazenar comandos atuais para restauração
            self._saved_heading_cmds = getattr(self, '_saved_heading_cmds', {})
            for col in list(self._col_labels.keys()):
                try:
                    # salvar estado
                    try:
                        cmd = self.tree.heading(col, option='command')
                    except Exception:
                        cmd = None
                    self._saved_heading_cmds[col] = cmd
                    # atribuir no-op
                    self.tree.heading(col, command=lambda: None)
                except Exception:
                    pass
        except Exception:
            pass

    def _restore_tree_headings(self):
        """Restaura os comandos salvos dos headings e reaplica indicadores de ordenação."""
        try:
            saved = getattr(self, '_saved_heading_cmds', {}) or {}
            for col, label in self._col_labels.items():
                try:
                    cmd = saved.get(col)
                    if cmd:
                        self.tree.heading(col, text=self.tree.heading(col, 'text'), command=cmd)
                    else:
                        # restaurar via helper padrão
                        self.tree.heading(col, text=self.tree.heading(col, 'text'), command=lambda c=col: self._sort_by_column(c))
                except Exception:
                    pass
            try:
                # atualizar indicadores visuais
                self._refresh_sort_indicators()
            except Exception:
                pass
        except Exception:
            pass

    def clear_output(self):
        try:
            self.txt_output.configure(state='normal')
            self.txt_output.delete('1.0', tk.END)
            self.txt_output.configure(state='disabled')
            self.last_lines = []
            self.btn_export.configure(state='disabled')
        except Exception:
            pass

    def _update_export_button_state(self):
        fmt = self.export_var.get() if getattr(self, 'export_var', None) is not None else 'pdf'
        enabled = (bool(self.last_lines) and not self._processing)
        try:
            if enabled:
                self.btn_export.configure(state='normal')
            else:
                self.btn_export.configure(state='disabled')
        except Exception:
            pass
        # habilitar/desabilitar radiobuttons conforme disponibilidade
        try:
            state = 'normal' if enabled else 'disabled'
            try:
                self.rb_pdf.configure(state=state)
            except Exception:
                pass
            try:
                self.rb_txt.configure(state=state)
            except Exception:
                pass
            try:
                self.rb_both.configure(state=state)
            except Exception:
                pass
        except Exception:
            pass

    def _do_export(self):
        if not self.last_lines:
            messagebox.showinfo('Exportar', 'Nenhum dado para exportar')
            return
        fmt = self.export_var.get() if getattr(self, 'export_var', None) is not None else 'pdf'
        alias = (self.ent_alias.get() or '').strip() or None
        # Determinar nome da máquina para o arquivo de exportação:
        # 1) usar última coleta conhecida (self._last_collection_computer)
        # 2) se ausente, tentar extrair das linhas coletadas (procura por 'Nome do computador:')
        # 3) fallback para o campo de entrada
        # 4) fallback para hostname
        comp_field = (self.ent_computer.get() or '').strip()
        comp_name = None
        if getattr(self, '_last_collection_computer', None):
            comp_name = self._last_collection_computer
        else:
            # tentar extrair das linhas da última coleta
            try:
                for ln in (self.last_lines or []):
                    if isinstance(ln, str) and ln.strip().startswith('Nome do computador'):
                        parts = ln.split(':', 1)
                        if len(parts) > 1 and parts[1].strip():
                            comp_name = parts[1].strip()
                            break
            except Exception:
                comp_name = None
        if not comp_name:
            comp_name = comp_field or os.environ.get('COMPUTERNAME') or os.uname().nodename if hasattr(os, 'uname') else comp_field or os.environ.get('COMPUTERNAME') or os.path.basename(sys.executable)

        def _safe(s):
            try:
                if csinfo and hasattr(csinfo, 'safe_filename'):
                    return csinfo.safe_filename(s)
            except Exception:
                pass
            return re.sub(r'[^0-9A-Za-z_.-]+', '_', str(s or ''))

        # timestamp no formato ddMMyyyyHHMM (ex: 061020251430)
        ts = datetime.now().strftime('%d%m%Y%H%M')
        base = f"Info_maquina_{_safe(alias) + '_' if alias else ''}{_safe(comp_name)}_{ts}"
        base_cwd = os.getcwd()
        # Propagar metadados do front-end para o backend antes de quaisquer exports
        try:
            if csinfo:
                try:
                    csinfo.__version__ = __version__
                except Exception:
                    pass
                try:
                    csinfo.__logo_path__ = APP_LOGO
                except Exception:
                    pass
                try:
                    csinfo.__app_name__ = 'CSInfo'
                except Exception:
                    pass
        except Exception:
            pass
        # definir pastas de saída por tipo
        pdf_folder = os.path.join(base_cwd, 'Relatorio', 'PDF')
        txt_folder = os.path.join(base_cwd, 'Relatorio', 'TXT')
        try:
            os.makedirs(pdf_folder, exist_ok=True)
        except Exception:
            pass
        try:
            os.makedirs(txt_folder, exist_ok=True)
        except Exception:
            pass
        try:
            if fmt in ('txt', 'ambos'):
                p = os.path.join(txt_folder, base + '.txt')
                try:
                    if csinfo and hasattr(csinfo, 'write_report'):
                        try:
                            csinfo.write_report(p, self.last_lines)
                        except TypeError:
                            csinfo.write_report(p, self.last_lines)
                    else:
                        with open(p, 'w', encoding='utf-8') as fh:
                            fh.write('\n'.join(self.last_lines))
                    self._append_output(f'Exportado TXT: {p}')
                except Exception as e:
                    messagebox.showerror('Exportar', f'Erro ao escrever TXT: {e}')
                    return
            if fmt in ('pdf', 'ambos'):
                p = os.path.join(pdf_folder, base + '.pdf')
                try:
                    if csinfo and hasattr(csinfo, 'write_pdf_report'):
                        try:
                            # propagar versão do front-end para o backend para que o cabeçalho PDF mostre a versão correta
                            try:
                                csinfo.__version__ = __version__
                            except Exception:
                                pass
                            # também informar logo e nome do app
                            try:
                                csinfo.__logo_path__ = APP_LOGO
                            except Exception:
                                pass
                            try:
                                csinfo.__app_name__ = 'CSInfo'
                            except Exception:
                                pass
                            # usar comp_name (resolvido acima) como nome da máquina
                            csinfo.write_pdf_report(p, self.last_lines, comp_name)
                        except TypeError:
                            try:
                                csinfo.__version__ = __version__
                            except Exception:
                                pass
                            try:
                                csinfo.__logo_path__ = APP_LOGO
                            except Exception:
                                pass
                            try:
                                csinfo.__app_name__ = 'CSInfo'
                            except Exception:
                                pass
                            csinfo.write_pdf_report(p, self.last_lines)
                    else:
                        with open(p, 'w', encoding='utf-8') as fh:
                            fh.write('\n'.join(self.last_lines))
                    self._append_output(f'Exportado PDF: {p}')
                    # remover sidecars gerados pelo backend (ex.: *.pdf.tmp.annots.jsonl)
                    try:
                        import time, tempfile
                        try:
                            base_name = base
                        except Exception:
                            base_name = os.path.splitext(os.path.basename(p))[0]
                        # limpar no diretório de exportação local
                        try:
                            for fn in os.listdir(pdf_folder):
                                if not fn.endswith('.annots.jsonl'):
                                    continue
                                # só remover arquivos relacionados ao export atual
                                if base_name not in fn:
                                    continue
                                full = os.path.join(pdf_folder, fn)
                                for _attempt in range(3):
                                    try:
                                        if os.path.exists(full):
                                            os.remove(full)
                                        break
                                    except Exception:
                                        time.sleep(0.12)
                                        continue
                        except Exception:
                            pass
                        # também tentar limpar possíveis sidecars deixados em pasta temporária do sistema
                        try:
                            tmpd = tempfile.gettempdir()
                            for fn in os.listdir(tmpd):
                                if not fn.endswith('.annots.jsonl'):
                                    continue
                                if base_name not in fn:
                                    continue
                                full = os.path.join(tmpd, fn)
                                for _attempt in range(3):
                                    try:
                                        if os.path.exists(full):
                                            os.remove(full)
                                        break
                                    except Exception:
                                        time.sleep(0.12)
                                        continue
                        except Exception:
                            pass
                    except Exception:
                        pass
                except Exception as e:
                    messagebox.showerror('Exportar', f'Erro ao escrever PDF: {e}')
                    return
            # se opção de abrir pasta estiver marcada, abrir a pasta onde o(s) arquivo(s) foram salvos
            try:
                if getattr(self, 'open_export_dir_var', None) and self.open_export_dir_var.get():
                    try:
                        # abrir a pasta apropriada dependendo do formato selecionado
                        if fmt == 'pdf':
                            os.startfile(pdf_folder)
                        elif fmt == 'txt':
                            os.startfile(txt_folder)
                        else:
                            # ambos: abrir a pasta raiz Relatorio
                            os.startfile(os.path.join(base_cwd, 'Relatorio'))
                    except Exception:
                        try:
                            # fallback para explorer
                            if fmt == 'pdf':
                                subprocess.Popen(['explorer', pdf_folder])
                            elif fmt == 'txt':
                                subprocess.Popen(['explorer', txt_folder])
                            else:
                                subprocess.Popen(['explorer', os.path.join(base_cwd, 'Relatorio')])
                        except Exception:
                            pass
            except Exception:
                pass
            messagebox.showinfo('Exportar', 'Exportação concluída')
        except Exception as e:
            messagebox.showerror('Exportar', str(e))

    def _on_close_attempt(self):
        if self._processing:
            messagebox.showwarning('Aguarde', 'Processamento em andamento. Aguarde o fim antes de fechar.')
            return
        try:
            self.destroy()
        except Exception:
            try:
                self.quit()
            except Exception:
                pass

    def _load_selection_into_form(self):
        sel = self.tree.selection()
        if not sel:
            return
        vals = self.tree.item(sel[0], 'values')
        if vals:
            try:
                # limpar saída (resultados de coleta anteriores) e desabilitar export
                try:
                    self.clear_output()
                except Exception:
                    pass
                self.ent_computer.delete(0, tk.END)
                self.ent_computer.insert(0, vals[0])
                self.ent_alias.delete(0, tk.END)
                self.ent_alias.insert(0, vals[1] if len(vals) > 1 else '')
            except Exception:
                pass

    def _on_tree_selection_change(self):
        # chamado quando a seleção muda: limpar saída e desabilitar export
        try:
            self.clear_output()
            try:
                self._update_export_button_state()
            except Exception:
                pass
            try:
                # seleção nova: limpar progresso mantido
                try:
                    self._keep_progress = False
                except Exception:
                    pass
                try:
                    self.progress['value'] = 0
                except Exception:
                    pass
                try:
                    self.lbl_progress.configure(text='Pronto')
                except Exception:
                    pass
            except Exception:
                pass
        except Exception:
            pass

    def _on_tree_right_click(self, event):
        try:
            # identificar item sob o cursor
            iid = self.tree.identify_row(event.y)
            if not iid:
                return
            # selecionar o item clicado
            try:
                self.tree.selection_set(iid)
            except Exception:
                pass
            vals = self.tree.item(iid, 'values')
            if not vals:
                return
            status = (vals[2] if len(vals) > 2 else '').strip().upper()
            # ativar menu somente se ONLINE e se as credenciais administrativas forem validadas
            try:
                user = (self.ent_user.get() or '').strip()
                passwd = (self.ent_pass.get() or '')
            except Exception:
                user = ''
                passwd = ''

            # estado inicial: desabilitar ações por padrão
            try:
                self.tree_menu.entryconfigure('Reiniciar', state='disabled')
            except Exception:
                pass
            try:
                self.tree_menu.entryconfigure('Desligar', state='disabled')
            except Exception:
                pass
            try:
                self.tree_menu.entryconfigure('Habilitar WinRM remotamente', state='disabled')
            except Exception:
                pass

            # se não estiver ONLINE, mantém ambos desabilitados
            if status != 'ONLINE':
                pass
            else:
                # se houver credenciais preenchidas, realizar verificação assíncrona para habilitar ações
                if user and passwd:
                    host_to_check = (vals[0] or '').strip().upper()
                    def _verify_and_enable_both():
                        try:
                            result = self._verify_admin_credentials(host_to_check, user, passwd)
                            try:
                                ok, rc, out, err = (result if isinstance(result, tuple) else (bool(result), None, '', ''))
                            except Exception:
                                ok, rc, out, err = (False, None, '', '')
                            try:
                                # somente aplicar o resultado se ainda estivermos com a mesma seleção
                                try:
                                    cur_sel = self.tree.selection()
                                    if not cur_sel:
                                        return
                                    cur_vals = self.tree.item(cur_sel[0], 'values')
                                    cur_name = (cur_vals[0] if cur_vals else '')
                                    if not cur_name or cur_name.strip().upper() != host_to_check:
                                        return
                                    # também garantir que os campos de credenciais não mudaram durante a verificação
                                    try:
                                        cur_user = (self.ent_user.get() or '').strip()
                                        cur_pass = (self.ent_pass.get() or '')
                                        if cur_user != user or cur_pass != passwd:
                                            # credenciais alteradas enquanto verificávamos: abortar
                                            return
                                    except Exception:
                                        return
                                except Exception:
                                    return
                                state = 'normal' if ok else 'disabled'
                                try:
                                    self.tree_menu.entryconfigure('Reiniciar', state=state)
                                except Exception:
                                    pass
                                try:
                                    self.tree_menu.entryconfigure('Desligar', state=state)
                                except Exception:
                                    pass
                                try:
                                    self.tree_menu.entryconfigure('Habilitar WinRM remotamente', state=state)
                                except Exception:
                                    pass
                                # log detalhado do resultado para depuração
                                try:
                                    if ok:
                                        self._append_output(f'Credenciais confirmadas para {host_to_check} (rc={rc})')
                                    else:
                                        self._append_output(f'Falha na verificação para {host_to_check} (rc={rc}) stderr={err.strip()}')
                                except Exception:
                                    pass
                            except Exception:
                                pass
                        except Exception:
                            pass
                    try:
                        threading.Thread(target=_verify_and_enable_both, daemon=True).start()
                    except Exception:
                        pass
                else:
                    # sem credenciais, mantém ambos desabilitados
                    pass
            try:
                # mostrar o menu no ponto do clique
                self.tree_menu.tk_popup(event.x_root, event.y_root)
            except Exception:
                pass
            finally:
                try:
                    self.tree_menu.grab_release()
                except Exception:
                    pass
        except Exception:
            pass

    def _on_context_restart(self):
        # obtém a seleção e inicia reinício em thread
        try:
            sel = self.tree.selection()
            if not sel:
                return
            vals = self.tree.item(sel[0], 'values')
            if not vals:
                return
            name = (vals[0] or '').strip()
            if not name:
                return
            # (aviso informativo removido por solicitação) — mantém apenas a confirmação final
            # confirmar ação
            if not messagebox.askyesno('Reiniciar', f'Deseja reiniciar a máquina "{name}" agora?'):
                return
            # executar comando em thread para não bloquear a GUI
            def _runner():
                try:
                    # normalizar nome removendo barras iniciais e garantindo duas barras UNC
                    safe_name = re.sub(r'^[\\/]+', '', name)
                    cmd = ['shutdown', '/r', '/m', f'\\\\{safe_name}', '/t', '0', '/f']
                    try:
                        self._append_output(f'Executando: {" ".join(cmd)}')
                    except Exception:
                        pass
                    # chamar subprocess
                    try:
                        creationflags = getattr(subprocess, 'CREATE_NO_WINDOW', 0)
                        proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, creationflags=creationflags)
                        out = proc.stdout or ''
                        err = proc.stderr or ''
                        if out:
                            try:
                                self._append_output(out.strip())
                            except Exception:
                                pass
                        if err:
                            try:
                                self._append_output(f'Erro: {err.strip()}')
                            except Exception:
                                pass
                        try:
                            messagebox.showinfo('Reiniciar', f'Comando enviado para {name}.')
                        except Exception:
                            pass
                    except Exception as e:
                        try:
                            self._append_output(f'Erro ao executar reinício: {e}')
                        except Exception:
                            pass
                except Exception:
                    pass
            try:
                threading.Thread(target=_runner, daemon=True).start()
            except Exception:
                pass
        except Exception:
            pass

    def _on_context_shutdown(self):
        # obtém a seleção e inicia desligamento em thread
        try:
            sel = self.tree.selection()
            if not sel:
                return
            vals = self.tree.item(sel[0], 'values')
            if not vals:
                return
            name = (vals[0] or '').strip()
            if not name:
                return
            # confirmar ação
            if not messagebox.askyesno('Desligar', f'Deseja desligar a máquina "{name}" agora?'):
                return
            # executar comando em thread para não bloquear a GUI
            def _runner_shutdown():
                try:
                    # normalizar nome removendo barras iniciais e garantindo duas barras UNC
                    safe_name = re.sub(r'^[\\/]+', '', name)
                    cmd = ['shutdown', '/s', '/m', f'\\\\{safe_name}', '/t', '0', '/f']
                    try:
                        self._append_output(f'Executando: {" ".join(cmd)}')
                    except Exception:
                        pass
                    try:
                        creationflags = getattr(subprocess, 'CREATE_NO_WINDOW', 0)
                        proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, creationflags=creationflags)
                        out = proc.stdout or ''
                        err = proc.stderr or ''
                        if out:
                            try:
                                self._append_output(out.strip())
                            except Exception:
                                pass
                        if err:
                            try:
                                self._append_output(f'Erro: {err.strip()}')
                            except Exception:
                                pass
                        try:
                            messagebox.showinfo('Desligar', f'Comando enviado para {name}.')
                        except Exception:
                            pass
                    except Exception as e:
                        try:
                            self._append_output(f'Erro ao executar desligamento: {e}')
                        except Exception:
                            pass
                except Exception:
                    pass
            try:
                threading.Thread(target=_runner_shutdown, daemon=True).start()
            except Exception:
                pass
        except Exception:
            pass

    def _on_context_enable_winrm(self):
        # habilita o WinRM remotamente via DCOM na máquina selecionada (ação manual, com confirmação)
        try:
            sel = self.tree.selection()
            if not sel:
                return
            vals = self.tree.item(sel[0], 'values')
            if not vals:
                return
            name = (vals[0] or '').strip()
            if not name:
                return
            try:
                user = (self.ent_user.get() or '').strip()
                passwd = (self.ent_pass.get() or '')
            except Exception:
                user = ''
                passwd = ''
            if not user or not passwd:
                messagebox.showwarning('Habilitar WinRM', 'Informe usuário e senha de administrador de domínio antes de usar esta ação.')
                return
            if csinfo is None or not hasattr(csinfo, 'enable_winrm_remote'):
                messagebox.showerror('Habilitar WinRM', 'Função indisponível nesta build.')
                return
            if not messagebox.askyesno(
                'Habilitar WinRM',
                f'Isso vai rodar remotamente, via DCOM, o comando "Enable-PSRemoting -Force" em "{name}", '
                'usando a credencial de administrador informada. Isso abre um serviço e uma regra de firewall '
                'naquela máquina.\n\nDeseja continuar?',
            ):
                return

            def _runner_enable_winrm():
                try:
                    try:
                        self._append_output(f'Tentando habilitar WinRM em {name} via DCOM...')
                    except Exception:
                        pass
                    try:
                        resultado = csinfo.enable_winrm_remote(name, credential=(user, passwd))
                    except Exception as e:
                        resultado = {'sucesso': False, 'mensagem': f'Erro inesperado: {e}'}
                    ok = bool(resultado.get('sucesso'))
                    msg = resultado.get('mensagem', '')
                    try:
                        self._append_output(msg)
                    except Exception:
                        pass
                    try:
                        if ok:
                            messagebox.showinfo('Habilitar WinRM', msg)
                        else:
                            messagebox.showwarning('Habilitar WinRM', msg)
                    except Exception:
                        pass
                except Exception:
                    pass
            try:
                threading.Thread(target=_runner_enable_winrm, daemon=True).start()
            except Exception:
                pass
        except Exception:
            pass

    def _background_load_backend(self):
        """Tenta carregar csinfo._impl em background e notifica a UI via queue.
        Escreve logs em arquivo de debug usando _debug_log para análise de tempo.
        """
        try:
            _debug_log('background loader: start')
        except Exception:
            pass
        start = datetime.utcnow()
        try:
            impl = None
            try:
                # tentativa direta via importlib (deve funcionar se o módulo estiver no PYZ ou extraído)
                impl = importlib.import_module('csinfo._impl')
                try:
                    _debug_log('background loader: importlib.import_module csinfo._impl succeeded')
                except Exception:
                    pass
            except Exception as e:
                try:
                    _debug_log('background loader: importlib.import_module failed', exc=e)
                except Exception:
                    pass
                impl = None

            # se falhou, procurar arquivos candidatos e carregar por caminho
            if impl is None:
                candidates = []
                bases = []
                try:
                    if getattr(sys, 'frozen', False):
                        bases.append(getattr(sys, '_MEIPASS', None))
                except Exception:
                    pass
                try:
                    bases.append(os.path.dirname(__file__))
                    bases.append(os.path.join(os.path.dirname(__file__), 'csinfo'))
                except Exception:
                    pass

                for b in bases:
                    if not b:
                        continue
                    p1 = os.path.join(b, 'csinfo', '_impl.py')
                    p2 = os.path.join(b, '_impl.py')
                    if os.path.exists(p1):
                        candidates.append(p1)
                    if os.path.exists(p2):
                        candidates.append(p2)

                for cand in candidates:
                    try:
                        import importlib.util as _il
                        spec = _il.spec_from_file_location('csinfo._impl', cand)
                        if spec and spec.loader:
                            mod = _il.module_from_spec(spec)
                            spec.loader.exec_module(mod)
                            impl = mod
                            try:
                                _debug_log(f'background loader: loaded impl from candidate {cand}')
                            except Exception:
                                pass
                            break
                    except Exception as e:
                        try:
                            _debug_log(f'background loader: failed candidate {cand}', exc=e)
                        except Exception:
                            pass
                        impl = None

            if impl:
                import types
                _shim = types.SimpleNamespace()
                for _name in ('main', 'write_report', 'write_pdf_report', 'set_default_credential', 'clear_default_credential', 'safe_filename', 'get_machine_name', 'enable_winrm_remote'):
                    if hasattr(impl, _name):
                        setattr(_shim, _name, getattr(impl, _name))
                try:
                    setattr(_shim, '__version__', getattr(impl, '__version__', None))
                except Exception:
                    pass
                globals()['csinfo'] = _shim
                try:
                    _debug_log('background loader: shim created and assigned to csinfo')
                except Exception:
                    pass
                try:
                    self.queue.put(('backend_loaded', True))
                    self.queue.put(('line', 'Backend carregado com sucesso.'))
                except Exception:
                    pass
            else:
                try:
                    _debug_log('background loader: impl not found')
                except Exception:
                    pass
                try:
                    self.queue.put(('backend_loaded', False))
                    self.queue.put(('line', 'Backend não disponível após tentativa em background.'))
                except Exception:
                    pass
        except Exception as e:
            try:
                _debug_log('background loader: unexpected error', exc=e)
            except Exception:
                pass
            try:
                self.queue.put(('backend_loaded', False))
            except Exception:
                pass
        finally:
            try:
                end = datetime.utcnow()
                _debug_log('background loader duration (s): %0.3f' % ((end - start).total_seconds()))
            except Exception:
                pass


def main():
    # Mostrar splash que carrega as máquinas antes de abrir a janela principal
    def _ping_host_local(host):
        if not host:
            return False
        host = host.strip()
        try:
            if sys.platform.startswith('win'):
                creationflags = getattr(subprocess, 'CREATE_NO_WINDOW', 0)
                proc = subprocess.run(['ping', '-n', '1', '-w', '1000', host], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, creationflags=creationflags)
                return proc.returncode == 0
            else:
                proc = subprocess.run(['ping', '-c', '1', '-W', '1', host], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                return proc.returncode == 0
        except Exception:
            return False

    def show_splash_and_load():
        machines = []
        path = _compute_machine_json_path()
        try:
            if os.path.exists(path):
                with open(path, 'r', encoding='utf-8') as fh:
                    data = json.load(fh)
                    if isinstance(data, list):
                        machines = data
                    elif isinstance(data, dict):
                        machines = data.get('machines', []) if isinstance(data.get('machines', []), list) else []
        except Exception:
            machines = []

        # UI do splash
        root = tk.Tk()
        try:
            # Mensagem de fallback mostrada imediatamente ao iniciar o executável
            # Mudado para o texto genérico solicitado pelo usuário: "Carregando informações"
            root.title('CSInfo - Carregando módulo')
            root.geometry('480x120')
            root.resizable(False, False)
            frm = ttk.Frame(root, padding=12)
            frm.pack(fill='both', expand=True)
            lbl = ttk.Label(frm, text='Carregando informações de máquinas', font=('Segoe UI', 10))
            lbl.pack(pady=(4, 8))
            pb = ttk.Progressbar(frm, orient='horizontal', mode='determinate', length=420)
            pb.pack(pady=(2, 8))
            st = ttk.Label(frm, text='0/0')
            st.pack()
        except Exception:
            pass

        # Fechar o splash nativo do PyInstaller (mostrado durante a extração do onefile)
        # agora que já existe uma janela nossa na tela, para não ficarem as duas visíveis.
        try:
            root.update()
        except Exception:
            pass
        try:
            import pyi_splash  # só existe quando rodando pelo executável empacotado
            pyi_splash.close()
        except Exception:
            pass

        total = max(1, len(machines))

        def _worker():
            # Os pings são independentes e dominados por espera de rede (até 1s cada, por
            # causa do -w 1000). Em série, com 14 máquinas cadastradas, isso custava ~15s
            # antes de a janela principal abrir. Em paralelo o custo cai para ~o tempo do
            # ping mais lento.
            done = 0

            def _mark_done():
                nonlocal done
                done += 1
                try:
                    root.after(0, lambda d=done: pb.configure(value=int((d / total) * 100)))
                    root.after(0, lambda d=done: st.configure(text=f"{d}/{total}"))
                except Exception:
                    pass

            try:
                from concurrent.futures import ThreadPoolExecutor, as_completed
                # Limite proposital de concorrência: disparar dezenas de ping.exe no mesmo
                # instante é um padrão que a análise comportamental de antivírus (ex.: o
                # Inspetor do Sistema do Kaspersky) sinaliza como varredura de rede. Com 6
                # workers ainda ficamos muito mais rápidos que em série, sem a rajada.
                max_workers = min(6, max(2, len(machines)))
                with ThreadPoolExecutor(max_workers=max_workers) as ex:
                    futures = {
                        ex.submit(_ping_host_local, (m.get('name') or '').strip()): m
                        for m in machines
                    }
                    for fut in as_completed(futures):
                        m = futures[fut]
                        try:
                            m['online'] = bool(fut.result())
                        except Exception:
                            try:
                                m['online'] = False
                            except Exception:
                                pass
                        _mark_done()
            except Exception:
                # fallback: comportamento anterior (sequencial)
                for m in machines:
                    try:
                        m['online'] = bool(_ping_host_local((m.get('name') or '').strip()))
                    except Exception:
                        pass
                    _mark_done()
            # persistir resultados (opcional)
            try:
                base = os.path.dirname(path)
                os.makedirs(base, exist_ok=True)
                tosave = {'machines': machines}
                with open(path, 'w', encoding='utf-8') as fh:
                    json.dump(tosave, fh, ensure_ascii=False, indent=2)
            except Exception:
                pass
            try:
                root.after(100, root.destroy)
            except Exception:
                try:
                    root.destroy()
                except Exception:
                    pass

        t = threading.Thread(target=_worker, daemon=True)
        t.start()
        try:
            root.mainloop()
        except Exception:
            pass
        return machines

    machines = show_splash_and_load()
    # criar a janela principal sem o carregamento inicial (já fizemos)
    app = CSInfoGUI(skip_initial_load=True)
    try:
        app.machine_list = machines or []
        app.populate_machine_tree()
        # iniciar o ping worker agora que a UI principal está pronta
        try:
            threading.Thread(target=app._ping_worker, daemon=True).start()
        except Exception:
            pass
    except Exception:
        pass
    app.mainloop()


if __name__ == '__main__':
    main()


