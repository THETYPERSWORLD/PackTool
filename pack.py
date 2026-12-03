#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""pack.py - Python 桌面应用一键打包工具（PySide6 单文件界面）

流程：选项目文件夹 -> 自动扫描识别依赖 -> 填 exe 名称/图标/模式
     -> 确认后生成 requirements.txt 与 build.bat -> 确认后执行打包。

四个关键节点都会弹窗确认；不点确认不会写文件，也不会起子进程。
"""

import ast
import os
import re
import shutil
import subprocess
import sys
import time
from pathlib import Path

from PySide6.QtCore import Qt, QThread, Signal
from PySide6.QtGui import QColor, QIcon
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QRadioButton,
    QTableWidget,
    QTableWidgetItem,
    QTextBrowser,
    QVBoxLayout,
    QWidget,
)

SKIP_DIRS = {
    ".venv", "venv", "env", ".git", "build", "dist", "__pycache__",
    ".idea", ".vscode", "node_modules", ".mypy_cache", ".pytest_cache",
}
VENV_NAMES = (".venv", "venv", "env")

STDLIB = set(getattr(sys, "stdlib_module_names", ())) | {
    "abc", "argparse", "ast", "asyncio", "base64", "bisect", "builtins",
    "calendar", "collections", "concurrent", "contextlib", "copy", "csv",
    "ctypes", "dataclasses", "datetime", "decimal", "difflib", "email",
    "enum", "errno", "fnmatch", "functools", "gc", "getpass", "glob",
    "gzip", "hashlib", "heapq", "hmac", "html", "http", "importlib",
    "inspect", "io", "itertools", "json", "logging", "math", "mimetypes",
    "multiprocessing", "operator", "os", "pathlib", "pickle", "platform",
    "pprint", "queue", "random", "re", "secrets", "select", "shlex",
    "shutil", "signal", "socket", "sqlite3", "ssl", "stat", "statistics",
    "string", "struct", "subprocess", "sys", "sysconfig", "tempfile",
    "textwrap", "threading", "time", "tkinter", "traceback", "types",
    "typing", "unicodedata", "unittest", "urllib", "uuid", "venv",
    "warnings", "weakref", "xml", "zipfile", "zlib",
}

# 导入名 -> pip 包名。未命中的会原样保留并标记为“待确认”。
IMPORT_MAP = {
    "PIL": "Pillow",
    "cv2": "opencv-python",
    "yaml": "PyYAML",
    "sklearn": "scikit-learn",
    "skimage": "scikit-image",
    "bs4": "beautifulsoup4",
    "docx": "python-docx",
    "pptx": "python-pptx",
    "fitz": "PyMuPDF",
    "win32api": "pywin32",
    "win32con": "pywin32",
    "win32com": "pywin32",
    "win32gui": "pywin32",
    "pythoncom": "pywin32",
    "pymysql": "PyMySQL",
    "psycopg2": "psycopg2-binary",
    "MySQLdb": "mysqlclient",
    "jwt": "PyJWT",
    "dotenv": "python-dotenv",
    "Crypto": "pycryptodome",
    "serial": "pyserial",
    "usb": "pyusb",
    "hid": "hidapi",
    "wx": "wxPython",
    "pkg_resources": "setuptools",
    "dateutil": "python-dateutil",
    "magic": "python-magic",
    "multipart": "python-multipart",
    "OpenGL": "PyOpenGL",
    "PySide6": "PySide6",
    "PyQt5": "PyQt5",
    "PyQt6": "PyQt6",
    "sqlalchemy": "SQLAlchemy",
    "flask": "Flask",
    "django": "Django",
    "requests": "requests",
    "numpy": "numpy",
    "pandas": "pandas",
    "matplotlib": "matplotlib",
    "openpyxl": "openpyxl",
    "xlsxwriter": "XlsxWriter",
    "xlrd": "xlrd",
    "lxml": "lxml",
    "tqdm": "tqdm",
    "rich": "rich",
    "colorama": "colorama",
    "typer": "typer",
    "pydantic": "pydantic",
    "redis": "redis",
    "pymongo": "pymongo",
    "paramiko": "paramiko",
    "loguru": "loguru",
    "pytest": "pytest",
    "customtkinter": "customtkinter",
    "qdarkstyle": "qdarkstyle",
    "pyqtgraph": "pyqtgraph",
    "flet": "flet",
    "pygame": "pygame",
    "pytesseract": "pytesseract",
    "soundfile": "soundfile",
    "pydub": "pydub",
    "moviepy": "moviepy",
}

# 这些包带数据文件/动态加载模块，PyInstaller 默认收不全，需要 --collect-all
COLLECT_ALL = {"tkinterdnd2", "customtkinter", "flet", "qdarkstyle"}

# 探测 PyInstaller 是否自带该包的 hook：有 hook 就只收本平台文件，无需 --collect-all
HOOK_PROBE = r"""
import importlib.util, os, sys
pkg = sys.argv[1]
dirs = []
try:
    import PyInstaller
    dirs += [os.path.join(p, "hooks") for p in PyInstaller.__path__]
except Exception:
    pass
try:
    spec = importlib.util.find_spec("_pyinstaller_hooks_contrib")
    if spec and spec.submodule_search_locations:
        dirs += [os.path.join(p, "stdhooks") for p in spec.submodule_search_locations]
except Exception:
    pass
try:
    spec = importlib.util.find_spec(pkg)
    if spec and spec.submodule_search_locations:
        dirs += [os.path.join(p, "__pyinstaller") for p in spec.submodule_search_locations]
except Exception:
    pass
name = "hook-%s.py" % pkg.replace("-", "_")
print(1 if any(os.path.exists(os.path.join(d, name)) for d in dirs) else 0)
"""

# 探测 hook 要起一次子进程，打包路径上同一个包可能被问两次，结果按
# (解释器, 包名) 缓存；键里带解释器是因为不同环境的 PyInstaller 版本不一样。
_hook_cache = {}


def has_hook(py, pkg):
    key = (str(py), pkg.lower())
    if key not in _hook_cache:
        ok = False
        try:
            # 必须在目标解释器里查：当前进程可能根本没装 PyInstaller 或版本不同。
            res = subprocess.run(
                [str(py), "-c", HOOK_PROBE, pkg], capture_output=True,
                text=True, encoding="utf-8", errors="replace", timeout=60,
            )
            ok = (res.stdout or "").strip().endswith("1")
        except (OSError, subprocess.SubprocessError):
            ok = False
        _hook_cache[key] = ok
    return _hook_cache[key]

KIND_LABEL = {
    "third": "第三方",
    "unknown": "待确认",
    "local": "本地模块",
    "stdlib": "标准库",
}


# ---------------------------------------------------------------- 文件与识别

def find_venv(root):
    for n in VENV_NAMES:
        p = root / n
        if (p / "Scripts" / "python.exe").exists() or (p / "bin" / "python").exists():
            return p
    return None


def venv_python(venv):
    cands = [venv / "Scripts" / "python.exe", venv / "bin" / "python", venv / "Scripts" / "python"]
    for p in cands:
        if p.exists():
            return p
    return cands[0] if os.name == "nt" else cands[1]


def _probe_python(cand):
    """候选程序是否真是可用的解释器；返回它自报的 python 路径。

    不能只看 PATH：py.exe 是启动器、Store 版的 python 只是应用执行别名，
    直接拿它们跑 pip 会失败或弹窗，必须让候选自己报一次 sys.executable。
    """
    try:
        res = subprocess.run(
            [str(cand), "-c", "import sys; print(sys.executable)"],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=20,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0,
        )
    except (OSError, subprocess.SubprocessError):
        return None
    if res.returncode != 0:
        return None
    out = [x.strip() for x in (res.stdout or "").splitlines() if x.strip()]
    if not out:
        return None
    p = Path(out[-1])
    return p if p.is_file() else None


_INTERP = {"done": False, "path": None}


def resolve_interpreter():
    """本机可用解释器。打包成 exe 后 sys.executable 是工具自身，不能当 Python 用。

    顺序：PACKTOOL_PYTHON（用户显式指定，环境异常时的兜底）→ py 启动器 →
    PATH 里的 python/python3。只探测一次并缓存：选完文件夹与打包前都会问，
    每次重新探测要多等几秒。
    """
    if not getattr(sys, "frozen", False):
        return Path(sys.executable)
    if _INTERP["done"]:
        return _INTERP["path"]
    cands = []
    env = os.environ.get("PACKTOOL_PYTHON", "").strip()
    if env:
        cands.append(Path(env))
    if os.name == "nt" and shutil.which("py"):
        cands.append(Path(shutil.which("py")))
    for name in ("python", "python3"):
        p = shutil.which(name)
        if p:
            cands.append(Path(p))
    found = None
    for cand in cands:
        if "windowsapps" in str(cand).lower():
            # Store 的 python 是应用执行别名，子进程里常打不开，跳过免得白等超时。
            continue
        real = _probe_python(cand)
        if real:
            found = real
            break
    _INTERP.update(done=True, path=found)
    return found


def module_available(py, mod):
    try:
        res = subprocess.run([str(py), "-c", "import " + mod], capture_output=True, timeout=60)
        return res.returncode == 0
    except (OSError, subprocess.SubprocessError):
        return False


def norm_name(name):
    return re.sub(r"[-_.]+", "-", name.strip()).lower()


# pip freeze 要 1~2 秒，refresh() 和 specs() 都会调；按解释器路径分开缓存——
# 不同 venv 装的版本可能不同，共用一个结果会把版本钉错。
_version_cache = {}


def installed_versions(py):
    if not py:
        return {}
    key = str(py).lower()
    if key in _version_cache:
        return dict(_version_cache[key])
    try:
        res = subprocess.run(
            [str(py), "-m", "pip", "freeze"], capture_output=True,
            text=True, encoding="utf-8", errors="replace", timeout=90,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0,
        )
    except (OSError, subprocess.SubprocessError):
        # 解释器不对（比如把 exe 当 python）时这里会挂到超时：直接按「没装」返回，
        # 由界面区分「未安装」和「未找到 Python」，不要在这里弹窗打断扫描。
        return {}
    vers = {}
    for line in (res.stdout or "").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "==" not in line:
            continue
        name, ver = line.split("==", 1)
        if name and ver:
            vers[norm_name(name)] = ver.strip()
    _version_cache[key] = dict(vers)
    return vers


def iter_py(root):
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in dirnames if d.lower() not in SKIP_DIRS]
        for fn in filenames:
            if fn.endswith(".py"):
                yield Path(dirpath) / fn


def local_names(root):
    names = set()
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in dirnames if d.lower() not in SKIP_DIRS]
        for fn in filenames:
            if fn.endswith(".py"):
                names.add(fn[:-3])
        if "__init__.py" in filenames:
            names.add(Path(dirpath).name)
    return names


def scan_imports(root):
    imports = {}
    total = 0
    for f in iter_py(root):
        total += 1
        try:
            tree = ast.parse(f.read_text(encoding="utf-8", errors="ignore"))
        except (SyntaxError, OSError, ValueError):
            continue
        rel = str(f.relative_to(root))
        for node in ast.walk(tree):
            names = []
            if isinstance(node, ast.Import):
                names = [a.name.split(".")[0] for a in node.names]
            elif isinstance(node, ast.ImportFrom):
                if node.level and node.level > 0:
                    continue
                if node.module:
                    names = [node.module.split(".")[0]]
            for n in names:
                if n and n != "__future__":
                    imports.setdefault(n, set()).add(rel)
    return total, imports


def classify(root, imports):
    local = local_names(root)
    rows = []
    for name in sorted(imports):
        where = sorted(imports[name])
        if name in STDLIB:
            kind = "stdlib"
        elif name in local:
            kind = "local"
        elif name in IMPORT_MAP:
            kind = "third"
        else:
            kind = "unknown"
        pkg = IMPORT_MAP.get(name, name)
        rows.append({
            "pkg": pkg,
            "imp": name,
            "files": where,
            "kind": kind,
            "on": kind in ("third", "unknown"),
        })
    return rows


def requirements_text(pkgs):
    uniq = sorted({p.strip() for p in pkgs if p and p.strip()})
    return "".join(x + "\n" for x in uniq)


def pyinstaller_args(entry, name, icon, onefile, console, adddata):
    args = ["-m", "PyInstaller", "--noconfirm", "--clean"]
    args.append("--onefile" if onefile else "--onedir")
    args += ["--name", name]
    if icon:
        args += ["--icon", icon]
    if not console:
        args.append("--noconsole")
    for item in adddata:
        args += ["--add-data", item]
    args.append(entry)
    return args


def bat_quote(s):
    return '"' + s + '"' if (" " in s or "\t" in s) else s


def bat_text(args):
    cmd = " ".join(bat_quote(a) for a in ["python"] + args)
    lines = [
        "@echo off",
        "chcp 65001 >nul",
        'cd /d "%~dp0"',
        "set PYTHONUTF8=1",
        "",
        "set ENV=.venv",
        "if not exist %ENV%\\Scripts\\activate.bat if exist venv\\Scripts\\activate.bat set ENV=venv",
        "if not exist %ENV%\\Scripts\\activate.bat (",
        "  echo [1/3] 创建虚拟环境...",
        "  python -m venv %ENV%",
        "  if errorlevel 1 goto :fail",
        ")",
        "",
        "call %ENV%\\Scripts\\activate.bat",
        "echo [2/3] 安装依赖...",
        "python -m pip install --upgrade pip >nul",
        "pip install -r requirements.txt",
        "if errorlevel 1 goto :fail",
        "",
        "echo [3/3] 开始打包...",
        cmd,
        "if errorlevel 1 goto :fail",
        "",
        "echo.",
        "echo 打包完成，产物在 dist 目录。",
        "goto :end",
        "",
        ":fail",
        "echo.",
        "echo 上面有报错，先看最后 20 行。",
        ":end",
        "pause",
        "",
    ]
    return "\r\n".join(lines)


def backup_write(path, text, backup=True):
    if path.exists() and backup:
        bak = path.with_suffix(path.suffix + ".bak")
        try:
            if bak.exists():
                bak.unlink()
            path.replace(bak)
        except OSError:
            pass
    path.write_text(text, encoding="utf-8", newline="\n" if path.suffix != ".bat" else "")


# ---------------------------------------------------------------- 执行线程

def kill_tree(proc):
    """结束子进程及其派生进程（PyInstaller 会再拉起子进程）。"""
    if proc is None or proc.poll() is not None:
        return
    if os.name == "nt":
        try:
            subprocess.run(
                ["taskkill", "/F", "/T", "/PID", str(proc.pid)],
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
        except OSError:
            pass
    try:
        proc.kill()
    except OSError:
        pass


class Runner(QThread):
    line = Signal(str)
    done = Signal(int, float)

    def __init__(self, steps, cwd, env):
        super().__init__()
        self.steps = steps
        self.cwd = cwd
        self.env = env
        self.proc = None
        self.cancelled = False

    def cancel(self):
        self.cancelled = True
        kill_tree(self.proc)

    def run(self):
        start = time.time()
        code = 0
        for label, maker in self.steps:
            if self.cancelled:
                break
            try:
                cmd = maker()
            except Exception as exc:
                self.line.emit(">>> " + label)
                self.line.emit("[步骤准备失败] " + str(exc))
                code = -1
                break
            self.line.emit("")
            self.line.emit(">>> " + label)
            self.line.emit("    " + " ".join(cmd))
            # 提前一步检查：venv 没建成时 Popen 只抛一句 WinError，看不出是环境问题。
            if os.sep in cmd[0] and not os.path.exists(cmd[0]):
                self.line.emit("[找不到程序] " + cmd[0] + "（虚拟环境没有创建成功）")
                code = -1
                break
            try:
                proc = subprocess.Popen(
                    cmd, cwd=str(self.cwd), env=self.env,
                    stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                    text=True, encoding="utf-8", errors="replace", bufsize=1,
                )
            except OSError as exc:
                self.line.emit("[无法启动] " + str(exc))
                code = -1
                break
            assert proc.stdout is not None
            self.proc = proc
            for raw in proc.stdout:
                if self.cancelled:
                    break
                self.line.emit(raw.rstrip("\r\n"))
            if self.cancelled:
                code = -9
                self.line.emit("[已取消] 已中止子进程：" + label)
                break
            code = proc.wait()
            if code != 0:
                self.line.emit("[退出码] " + str(code))
                break
        self.proc = None
        self.done.emit(code, time.time() - start)


QSS = """
* { font-family: "Microsoft YaHei UI", "Microsoft YaHei", "Segoe UI", sans-serif; font-size: 13px; }
QWidget#root { background: #f4f5f7; }
QFrame#card { background: #ffffff; border: 1px solid #e6e8ec; border-radius: 10px; }
QLabel#fieldLabel { color: #4b5563; }
QLabel#cardTitle { font-weight: 600; color: #111827; }
QLabel#hint { color: #8b95a5; }
QLineEdit, QComboBox, QPlainTextEdit, QTableWidget {
    background: #ffffff;
    border: 1px solid #d9dde5;
    border-radius: 6px;
    padding: 6px 8px;
    selection-background-color: #dbe7ff;
    selection-color: #111827;
}
QLineEdit { min-height: 20px; }
QLineEdit[readOnly="true"] { background: #fbfcfd; color: #4b5563; }
QLineEdit:focus, QComboBox:focus, QPlainTextEdit:focus, QTableWidget:focus { border: 1px solid #2f6fed; }
QComboBox { min-height: 20px; padding-right: 4px; }
QComboBox QAbstractItemView {
    background: #ffffff; border: 1px solid #e6e8ec; border-radius: 6px;
    selection-background-color: #eaf1ff; selection-color: #111827; outline: 0;
}
QPushButton { background: #ffffff; border: 1px solid #d9dde5; border-radius: 6px; padding: 6px 14px; color: #1f2937; }
QPushButton:hover { background: #f2f5fb; border-color: #c3cddd; }
QPushButton:pressed { background: #e8eef9; }
QPushButton:disabled { color: #a9b1bd; background: #f6f7f9; border-color: #e6e8ec; }
QPushButton#primary { background: #2f6fed; color: #ffffff; border: 1px solid #2559c4; font-weight: 600; }
QPushButton#primary:hover { background: #3b7bf2; }
QPushButton#primary:pressed { background: #2559c4; }
QPushButton#primary:disabled { background: #b9c7e5; color: #f2f5fb; border-color: #a9b8d8; }
QPushButton#danger { color: #c0392b; border-color: #e3b3ad; background: #fffafa; }
QPushButton#danger:hover { background: #fdf1ef; border-color: #d98a80; }
QPushButton#danger:pressed { background: #f8e2de; }
QPushButton#danger:disabled { color: #c9a6a2; background: #fbf7f7; border-color: #efe0de; }
QTextBrowser { background: #ffffff; border: 1px solid #e6e8ec; border-radius: 8px; padding: 10px 12px; }
QMessageBox { background: #ffffff; }
QMessageBox QLabel { color: #1f2937; }
QMessageBox QPushButton { min-width: 88px; min-height: 30px; }
QRadioButton, QCheckBox { spacing: 7px; }
QTableWidget { gridline-color: transparent; alternate-background-color: #fbfcfd; }
QHeaderView::section {
    background: #f7f8fa; color: #5b6472; border: none;
    border-bottom: 1px solid #e6e8ec; padding: 7px 8px; font-weight: 600;
}
QTableWidget::item { padding: 5px 8px; border: none; }
QTableWidget QLineEdit { border: none; border-radius: 0; background: transparent; padding: 0 6px; }
QTableWidget::item:selected { background: #eaf1ff; color: #111827; }
QPlainTextEdit#log { background: #fbfcfd; font-family: "Cascadia Mono", Consolas, monospace; font-size: 12px; }
QScrollBar:vertical { background: transparent; width: 10px; margin: 2px; }
QScrollBar::handle:vertical { background: #cfd6e0; border-radius: 5px; min-height: 24px; }
QScrollBar::handle:vertical:hover { background: #b7c0ce; }
QScrollBar::add-line, QScrollBar::sub-line { height: 0; }
QScrollBar:horizontal { background: transparent; height: 10px; margin: 2px; }
QScrollBar::handle:horizontal { background: #cfd6e0; border-radius: 5px; min-width: 24px; }
QToolTip { background: #1f2937; color: #ffffff; border: none; padding: 6px 8px; border-radius: 4px; }
"""


# ---------------------------------------------------------------- 主窗口

HELP_HTML = """
<h3>Python 一键打包 v1.2</h3>
<p>把「扫依赖 → 装依赖 → PyInstaller 打包 → 找产物」合成一个窗口，底层仍是标准的
venv + pip + PyInstaller，生成的命令和手写的一致。</p>

<h4>四步流程</h4>
<ol>
<li><b>选项目文件夹</b>：拖进来或点「选择…」。工具会扫描所有 .py 的 import。</li>
<li><b>确认依赖</b>：第三方包自动勾选，标准库和本地模块不列出来。取消勾选＝这次不装、不写进 requirements.txt。</li>
<li><b>填 exe 名称 / 图标 / 模式</b>：单文件（-F）适合分发，文件夹（-D）启动更快。</li>
<li><b>点「开始打包」</b>：先弹确认框列出各步骤命令，确认后才会起子进程。</li>
</ol>

<h4>几个容易误解的选项</h4>
<ul>
<li><b>显示控制台窗口</b>：不勾＝加 --noconsole，Excel 式的 GUI 程序应该不勾；有 print 调试需求才勾。</li>
<li><b>额外数据</b>：格式 <code>源;目标</code>，例如 <code>assets;assets</code>，会转成 --add-data。多个用分号隔开。</li>
<li><b>复用本机已装版本</b>：按当前虚拟环境里的版本钉成 <code>包==x.y.z</code>，避免重新下载，也能命中 pip 缓存。</li>
<li><b>.ico 图标</b>：只影响 exe 在资源管理器里的图标；窗口左上角图标要在代码里 <code>iconbitmap()</code> 并把它作为数据文件带上。</li>
</ul>

<h4>产物与文件</h4>
<ul>
<li><code>dist/</code>：最终 exe 或程序文件夹；<code>build/</code> 和 <code>*.spec</code> 是中间产物，可删可留。</li>
<li><code>requirements.txt</code>：勾选的依赖清单，pip 通用格式。</li>
<li><code>&lt;exe名&gt;_build.bat</code>：等价于本工具整套操作的可双击脚本，换机器也能用。</li>
</ul>

<h4>注意事项</h4>
<ul>
<li>PyInstaller <b>不能交叉编译</b>：Windows 上只能出 Windows 的 exe。</li>
<li>单文件 exe 每次启动都要解包到临时目录，首次启动偏慢属正常。</li>
<li>打包中可点「取消打包」强制结束；关窗会被拦截并询问。</li>
<li>杀毒软件偶尔误报 PyInstaller 产物，属常见现象，可加白名单。</li>
<li>改过 .spec 的项目不要随手删 spec，否则自定义配置会丢。</li>
</ul>

<p style="color:#8b95a5">依赖 PySide6 与 PyInstaller，不需要联网也能运行本工具（打包时 pip 需联网）。</p>
"""


def _dialog(parent, title, text, detail=""):
    box = QMessageBox(parent)
    box.setWindowTitle(title)
    box.setIcon(QMessageBox.Icon.NoIcon)
    box.setWindowFlag(Qt.WindowType.WindowContextHelpButtonHint, False)
    box.setTextFormat(Qt.TextFormat.PlainText)
    box.setText(text)
    if detail:
        box.setInformativeText(detail)
    return box


def msg_info(parent, text, detail="", title="提示"):
    box = _dialog(parent, title, text, detail)
    box.addButton("知道了", QMessageBox.ButtonRole.AcceptRole)
    box.exec()


def msg_warn(parent, text, detail="", title="提示"):
    box = _dialog(parent, title, text, detail)
    box.addButton("知道了", QMessageBox.ButtonRole.AcceptRole)
    box.exec()


def msg_error(parent, text, detail="", title="出错了"):
    box = _dialog(parent, title, text, detail)
    box.addButton("关闭", QMessageBox.ButtonRole.AcceptRole)
    box.exec()


def msg_ask(parent, text, detail="", title="请确认", yes="继续", no="取消"):
    box = _dialog(parent, title, text, detail)
    b_yes = box.addButton(yes, QMessageBox.ButtonRole.AcceptRole)
    box.addButton(no, QMessageBox.ButtonRole.RejectRole)
    box.setDefaultButton(b_yes)
    box.exec()
    return box.clickedButton() is b_yes


def msg_choice(parent, text, detail="", title="请确认", yes="是", no="否", cancel="取消"):
    box = _dialog(parent, title, text, detail)
    b_yes = box.addButton(yes, QMessageBox.ButtonRole.AcceptRole)
    b_no = box.addButton(no, QMessageBox.ButtonRole.DestructiveRole)
    box.addButton(cancel, QMessageBox.ButtonRole.RejectRole)
    box.setDefaultButton(b_yes)
    box.exec()
    hit = box.clickedButton()
    if hit is b_yes:
        return "yes"
    if hit is b_no:
        return "no"
    return "cancel"


class MainWindow(QWidget):
    def __init__(self):
        super().__init__()
        self.root = None
        self.venv = None
        self.interp = None
        self.rows = []
        self.runner = None
        self.auto_name = True
        self.icons = []
        self.setObjectName("root")
        self.log_open = True
        self.setWindowTitle("Python 一键打包")
        self.resize(1180, 900)
        self.setMinimumSize(1040, 760)
        self.setAcceptDrops(True)
        self._build()

    # -- 界面
    def _build(self):
        outer = QVBoxLayout(self)
        outer.setContentsMargins(14, 14, 14, 12)
        outer.setSpacing(12)

        def label(text):
            w = QLabel(text)
            w.setObjectName("fieldLabel")
            w.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
            w.setFixedWidth(78)
            return w

        def small_btn(text, slot, tip=""):
            b = QPushButton(text)
            b.setFixedWidth(90)
            b.setMinimumHeight(30)
            b.setToolTip(tip)
            b.clicked.connect(slot)
            return b

        # 卡片一：项目设置
        card = QFrame()
        card.setObjectName("card")
        grid = QGridLayout(card)
        grid.setContentsMargins(16, 14, 16, 14)
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(10)
        grid.setColumnStretch(1, 1)
        grid.setColumnStretch(3, 1)

        self.folder_edit = QLineEdit()
        self.folder_edit.setReadOnly(True)
        self.folder_edit.setPlaceholderText("拖入文件夹，或点右侧按钮选择")
        folder_row = QHBoxLayout()
        folder_row.setContentsMargins(0, 0, 0, 0)
        folder_row.setSpacing(10)
        folder_row.addWidget(self.folder_edit, 1)
        folder_row.addWidget(small_btn("选择…", self.choose_folder, "选择项目根目录"))
        grid.addWidget(label("项目文件夹"), 0, 0)
        grid.addLayout(folder_row, 0, 1, 1, 3)

        self.entry = QComboBox()
        self.entry.setMinimumWidth(220)
        self.entry.setToolTip("下拉选择项目里的 .py 文件；不在列表里就点右侧「浏览…」")
        self.entry.currentTextChanged.connect(self.on_entry_changed)
        entry_row = QHBoxLayout()
        entry_row.setContentsMargins(0, 0, 0, 0)
        entry_row.setSpacing(10)
        entry_row.addWidget(self.entry, 1)
        entry_row.addWidget(small_btn("浏览…", self.choose_entry, "选择列表里没有的 .py"))
        grid.addWidget(label("入口文件"), 1, 0)
        grid.addLayout(entry_row, 1, 1)

        self.name_edit = QLineEdit()
        self.name_edit.setPlaceholderText("例：FileMover")
        self.name_edit.textEdited.connect(lambda _t: setattr(self, "auto_name", False))
        grid.addWidget(label("exe 名称"), 1, 2)
        grid.addWidget(self.name_edit, 1, 3)

        self.icon_pick = QComboBox()
        self.icon_pick.setToolTip("自动识别项目里的 .ico；默认选第一个")
        self.icon_pick.addItem("不使用图标")
        icon_row = QHBoxLayout()
        icon_row.setContentsMargins(0, 0, 0, 0)
        icon_row.setSpacing(10)
        icon_row.addWidget(self.icon_pick, 1)
        icon_row.addWidget(small_btn("浏览…", self.choose_icon, "选择项目外的 .ico"))
        grid.addWidget(label("图标 .ico"), 2, 0)
        grid.addLayout(icon_row, 2, 1)

        self.rb_one = QRadioButton("单文件 -F")
        self.rb_one.setChecked(True)
        self.rb_dir = QRadioButton("文件夹 -D")
        mode_row = QHBoxLayout()
        mode_row.setContentsMargins(0, 0, 0, 0)
        mode_row.setSpacing(18)
        mode_row.addWidget(self.rb_one)
        mode_row.addWidget(self.rb_dir)
        mode_row.addStretch(1)
        grid.addWidget(label("打包模式"), 2, 2)
        grid.addLayout(mode_row, 2, 3)

        self.data_edit = QLineEdit()
        self.data_edit.setPlaceholderText("如 assets;assets")
        self.data_edit.setToolTip("源;目标，多个用分号分隔。源是项目里的文件或文件夹，目标是 exe 内部的路径；留空表示不附加。")
        grid.addWidget(label("额外数据"), 3, 0)
        grid.addWidget(self.data_edit, 3, 1)

        self.extra_edit = QLineEdit()
        self.extra_edit.setPlaceholderText("如 requests, pandas")
        self.extra_edit.setToolTip("扫描不到的包写这里，逗号分隔。")
        grid.addWidget(label("额外包"), 3, 2)
        grid.addWidget(self.extra_edit, 3, 3)

        self.cb_console = QCheckBox("显示控制台窗口（命令行程序才勾）")
        grid.addWidget(self.cb_console, 4, 1)
        self.cb_pin = QCheckBox("复用本机已装版本（命中缓存不重复下载）")
        self.cb_pin.setChecked(True)
        grid.addWidget(self.cb_pin, 4, 3)
        outer.addWidget(card)

        # 卡片二：依赖识别
        card2 = QFrame()
        card2.setObjectName("card")
        box2 = QVBoxLayout(card2)
        box2.setContentsMargins(16, 14, 16, 14)
        box2.setSpacing(10)
        head = QHBoxLayout()
        title = QLabel("依赖识别结果")
        title.setObjectName("cardTitle")
        head.addWidget(title)
        head.addStretch(1)
        b1 = QPushButton("重新识别")
        b1.clicked.connect(self.refresh)
        b2 = QPushButton("全选")
        b2.clicked.connect(lambda: self.set_all(True))
        b3 = QPushButton("全不选")
        b3.clicked.connect(lambda: self.set_all(False))
        for b in (b1, b2, b3):
            b.setMinimumHeight(30)
            head.addWidget(b)
        box2.addLayout(head)

        self.table = QTableWidget(0, 6)
        self.table.setHorizontalHeaderLabels(["", "包名", "导入名", "本机版本", "出现位置", "判定"])
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(34)
        self.table.setAlternatingRowColors(True)
        self.table.setShowGrid(False)
        self.table.setWordWrap(False)
        self.table.setTextElideMode(Qt.TextElideMode.ElideRight)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        hh = self.table.horizontalHeader()
        hh.setStretchLastSection(False)
        hh.setDefaultAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        hh.setMinimumSectionSize(36)
        self.table.setColumnWidth(0, 38)
        self.table.setColumnWidth(1, 230)
        self.table.setColumnWidth(2, 170)
        self.table.setColumnWidth(3, 120)
        self.table.setColumnWidth(5, 96)
        hh.setSectionResizeMode(0, QHeaderView.ResizeMode.Fixed)
        for col in (1, 2, 3, 4, 5):
            hh.setSectionResizeMode(col, QHeaderView.ResizeMode.Interactive)

        box2.addWidget(self.table, 1)
        outer.addWidget(card2, 3)

        # 卡片三：日志
        card3 = QFrame()
        card3.setObjectName("card")
        box3 = QVBoxLayout(card3)
        box3.setContentsMargins(16, 12, 16, 12)
        box3.setSpacing(8)
        lhead = QHBoxLayout()
        ltitle = QLabel("日志")
        ltitle.setObjectName("cardTitle")
        lhead.addWidget(ltitle)
        lhead.addStretch(1)
        self.btn_log = QPushButton("收起")
        self.btn_log.setFixedWidth(72)
        self.btn_log.setMinimumHeight(28)
        self.btn_log.clicked.connect(self.toggle_log)
        lhead.addWidget(self.btn_log)
        box3.addLayout(lhead)
        self.log = QPlainTextEdit()
        self.log.setObjectName("log")
        self.log.setReadOnly(True)
        self.log.setPlaceholderText("打包过程中的输出会显示在这里")
        self.log.setFixedHeight(130)
        box3.addWidget(self.log)
        outer.addWidget(card3)

        row = QHBoxLayout()
        row.setSpacing(10)
        self.btn_run = QPushButton("开始打包")
        self.btn_run.setObjectName("primary")
        self.btn_run.setToolTip("按当前设置执行：装依赖 → 打包")
        self.btn_run.clicked.connect(self.start_build)
        self.btn_req = QPushButton("生成 requirements")
        self.btn_req.setToolTip("把勾选的依赖写进 requirements.txt")
        self.btn_req.clicked.connect(self.gen_requirements)
        self.btn_bat = QPushButton("生成 build.bat")
        self.btn_bat.setToolTip("把当前的打包命令写成可双击的批处理")
        self.btn_bat.clicked.connect(self.gen_bat)
        self.btn_open = QPushButton("打开 dist 目录")
        self.btn_open.clicked.connect(self.open_dist)
        self.btn_help = QPushButton("帮助")
        self.btn_help.setToolTip("软件说明与常见问题")
        self.btn_help.clicked.connect(self.show_help)
        self.btn_cancel = QPushButton("取消打包")
        self.btn_cancel.setObjectName("danger")
        self.btn_cancel.setToolTip("强制结束正在运行的 pip / PyInstaller 子进程")
        self.btn_cancel.clicked.connect(self.cancel_build)
        self.btn_cancel.setVisible(False)
        # 底部按钮等宽并占满整行（宽度由 fit_buttons 计算；取消按钮隐藏时不占位）
        for b in (self.btn_run, self.btn_cancel, self.btn_req, self.btn_bat, self.btn_open, self.btn_help):
            b.setMinimumHeight(36)
            row.addWidget(b)
        outer.addLayout(row)

        row = QHBoxLayout()
        row.addStretch(1)
        self.status = QLabel("请先选择项目文件夹")
        self.status.setObjectName("hint")
        row.addWidget(self.status)
        outer.addLayout(row)

    def showEvent(self, ev):
        super().showEvent(ev)
        self.fit_columns()
        self.fit_buttons()

    def resizeEvent(self, ev):
        super().resizeEvent(ev)
        self.fit_columns()
        self.fit_buttons()

    def fit_columns(self):
        table = getattr(self, "table", None)
        if table is None:
            return
        total = table.viewport().width()
        if total <= 120:
            return
        rest = total - 38
        cols = (1, 2, 3, 4, 5)
        each = max(60, rest // len(cols))
        for idx, col in enumerate(cols):
            w = each if idx < len(cols) - 1 else max(60, rest - each * (len(cols) - 1))
            table.setColumnWidth(col, w)

    def fit_buttons(self):
        """底部按钮等宽、占满整行；取消按钮隐藏时其它按钮自动补位。"""
        btns = [self.btn_run, self.btn_cancel, self.btn_req, self.btn_bat, self.btn_open, self.btn_help]
        vis = [b for b in btns if not b.isHidden()]
        if not vis:
            return
        spacing = 10
        avail = self.width() - 28 - spacing * (len(vis) - 1)  # 外层左右边距 14*2
        each = max(96, avail // len(vis))
        for b in vis:
            b.setFixedWidth(each)

    def toggle_log(self):
        self.log_open = not self.log_open
        self.log.setVisible(self.log_open)
        self.btn_log.setText("收起" if self.log_open else "展开")

    # -- 选择与拖放
    def choose_folder(self):
        d = QFileDialog.getExistingDirectory(self, "选择项目文件夹")
        if d:
            self.load_folder(Path(d))

    def find_icons(self):
        found = []
        for pat in ("*.ico", "*/*.ico"):
            for p in sorted(self.root.glob(pat)):
                if any(d.lower() in SKIP_DIRS for d in p.relative_to(self.root).parts[:-1]):
                    continue
                found.append(str(p.relative_to(self.root)).replace("\\", "/"))
        return found

    def paint_icons(self):
        found = self.icons
        self.icon_pick.blockSignals(True)
        self.icon_pick.clear()
        self.icon_pick.addItem("不使用图标")
        if found:
            self.icon_pick.addItems(found)
            self.icon_pick.setCurrentIndex(1)
            self.icon_pick.setToolTip("项目里的 .ico：\n" + "\n".join(found))
        else:
            self.icon_pick.setCurrentIndex(0)
            self.icon_pick.setToolTip("项目里没找到 .ico；可点右侧「浏览…」选一个")
        self.icon_pick.blockSignals(False)

    def icon_text(self):
        if self.icon_pick.currentIndex() <= 0:
            return ""
        return self.icon_pick.currentText().strip()

    def choose_icon(self):
        f, _ = QFileDialog.getOpenFileName(self, "选择图标", str(self.root or ""), "图标 (*.ico)")
        if not f:
            return
        name = f
        if self.root:
            try:
                name = str(Path(f).relative_to(self.root)).replace("\\", "/")
            except ValueError:
                name = f
        idx = self.icon_pick.findText(name)
        if idx < 0:
            self.icon_pick.addItem(name)
            idx = self.icon_pick.count() - 1
        self.icon_pick.setCurrentIndex(idx)

    def choose_entry(self):
        f, _ = QFileDialog.getOpenFileName(self, "选择入口文件", str(self.root or ""), "Python 脚本 (*.py)")
        if not f:
            return
        name = f
        if self.root:
            try:
                name = str(Path(f).relative_to(self.root)).replace("\\", "/")
            except ValueError:
                name = f
        idx = self.entry.findText(name)
        if idx < 0:
            self.entry.addItem(name)
            idx = self.entry.count() - 1
        self.entry.setCurrentIndex(idx)
        self.on_entry_changed(name)

    def dragEnterEvent(self, ev):
        if ev.mimeData().hasUrls():
            ev.acceptProposedAction()

    def dropEvent(self, ev):
        for url in ev.mimeData().urls():
            p = Path(url.toLocalFile())
            if p.is_dir():
                self.load_folder(p)
                return
            if p.suffix.lower() == ".py":
                self.load_folder(p.parent)
                self.entry.setCurrentText(str(p.relative_to(p.parent)))
                return

    def load_folder(self, root):
        self.root = Path(root)
        self.folder_edit.setText(str(self.root))
        self.log.clear()
        self.append("项目根：%s" % self.root)
        self.icons = self.find_icons()
        self.paint_icons()
        self.venv = find_venv(self.root)
        if self.venv:
            self.append("虚拟环境：%s（%s）" % (self.venv, venv_python(self.venv)))
        else:
            self.append("虚拟环境：未发现（打包前会询问是否创建）")
        self.interp = resolve_interpreter()
        if self.interp:
            self.append("本机解释器：%s" % self.interp)
        else:
            self.append("本机解释器：未找到（无法判断已装版本；打包前请先装 Python）")
        pys = sorted(str(p.relative_to(self.root)).replace("\\", "/") for p in iter_py(self.root))
        self.entry.blockSignals(True)
        self.entry.clear()
        self.entry.addItems(pys[:500])
        default = "main.py" if "main.py" in pys else (pys[0] if pys else "")
        self.entry.setCurrentText(default)
        self.entry.blockSignals(False)
        self.on_entry_changed(default)
        self.refresh()

    def on_entry_changed(self, text):
        if self.auto_name and text:
            stem = Path(text).stem
            self.name_edit.setText(stem)

    # -- 识别
    def refresh(self):
        if not self.root:
            return
        total, imports = scan_imports(self.root)
        self.rows = classify(self.root, imports)
        py = venv_python(self.venv) if self.venv else self.interp
        py = Path(py) if py else None
        pins = installed_versions(py) if py and py.exists() else {}
        self.table.setRowCount(0)
        for r in self.rows:
            if r["kind"] in ("local", "stdlib"):
                continue
            i = self.table.rowCount()
            self.table.insertRow(i)
            chk = QTableWidgetItem()
            chk.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled)
            chk.setCheckState(Qt.Checked if r["on"] else Qt.Unchecked)
            chk.setTextAlignment(Qt.AlignCenter)
            self.table.setItem(i, 0, chk)
            ver = pins.get(norm_name(r["pkg"]))
            # 必须区分两种「查不到」：有解释器但没装 -> 未安装；压根没有解释器 -> 未知。
            # 混成一句时，冻结版把 PackTool.exe 当 Python 会谎报「未安装」，误导用户。
            ver_text = ver or ("未安装" if py else "未知（未找到 Python）")
            cells = [
                (1, r["pkg"], Qt.AlignLeft),
                (2, r["imp"], Qt.AlignLeft),
                (3, ver_text, Qt.AlignLeft),
                (4, ", ".join(r["files"][:3]) + (" ..." if len(r["files"]) > 3 else ""), Qt.AlignLeft),
                (5, KIND_LABEL[r["kind"]], Qt.AlignLeft),
            ]
            for col, value, align in cells:
                it = QTableWidgetItem(value)
                it.setTextAlignment(align | Qt.AlignVCenter)
                if col == 3:
                    if ver:
                        it.setToolTip("本机已装 " + ver + "，打包时按这个版本钉住（取消勾选底部的复用选项可装最新）")
                    elif py:
                        it.setToolTip("本机（虚拟环境）没有装这个包，打包时会现场安装")
                        it.setForeground(QColor("#b45309"))
                    else:
                        it.setToolTip("没有找到可用的本机 Python，无法判断是否已安装；装好 Python 后点「重新识别」")
                        it.setForeground(QColor("#b45309"))
                else:
                    it.setToolTip(value)
                self.table.setItem(i, col, it)
        n_third = sum(1 for r in self.rows if r["kind"] == "third")
        n_unk = sum(1 for r in self.rows if r["kind"] == "unknown")
        n_skip = sum(1 for r in self.rows if r["kind"] in ("local", "stdlib"))
        self.append("扫描 %d 个 .py：第三方 %d，待确认 %d，已排除 %d（本地模块/标准库）" % (total, n_third, n_unk, n_skip))
        self.status.setText("识别完成：%d 个包" % (n_third + n_unk))

    def specs(self):
        pkgs = self.packages()
        if not self.cb_pin.isChecked():
            return pkgs
        pins = {}
        cands = []
        if self.venv:
            cands.append(venv_python(self.venv))
        if self.interp:
            cands.append(Path(self.interp))
        seen = set()
        for cand in cands:
            key = str(cand).lower()
            if key in seen or not cand.exists():
                continue
            seen.add(key)
            for name, ver in installed_versions(cand).items():
                pins.setdefault(name, ver)
        out = []
        for pkg in pkgs:
            if any(op in pkg for op in ("==", ">=", "<=", "~=", "!=")):
                out.append(pkg)
                continue
            ver = pins.get(norm_name(pkg))
            out.append(pkg + "==" + ver if ver else pkg)
        return out

    def set_all(self, on):
        for i in range(self.table.rowCount()):
            self.table.item(i, 0).setCheckState(Qt.Checked if on else Qt.Unchecked)

    def packages(self):
        out = []
        for i in range(self.table.rowCount()):
            if self.table.item(i, 0).checkState() == Qt.Checked:
                out.append(self.table.item(i, 1).text().strip())
        for part in self.extra_edit.text().replace("，", ",").split(","):
            s = part.strip()
            if s:
                out.append(s)
        seen, uniq = set(), []
        for p in out:
            k = p.lower()
            if k not in seen:
                seen.add(k)
                uniq.append(p)
        return uniq

    def adddata(self):
        raw = self.data_edit.text().strip()
        return [x.strip() for x in raw.split(";") if x.strip()] if raw else []

    # -- 生成
    def ask_backup(self, names, detail=""):
        text = "将写入：\n%s\n\n已存在的同名文件会改为 .bak 备份。" % names
        if detail:
            text = detail + "\n\n" + text
        box = _dialog(self, "写入文件", text)
        chk = QCheckBox("备份同名旧文件")
        chk.setChecked(True)
        box.setCheckBox(chk)
        b_ok = box.addButton("写入", QMessageBox.ButtonRole.AcceptRole)
        box.addButton("取消", QMessageBox.ButtonRole.RejectRole)
        box.setDefaultButton(b_ok)
        box.exec()
        if box.clickedButton() is not b_ok:
            return None
        return chk.isChecked()

    def gen_requirements(self):
        if not self.root:
            msg_warn(self, "请先选择项目文件夹。")
            return
        pkgs = self.specs()
        if not pkgs:
            msg_warn(self, "依赖列表为空，请先识别或手动填写「额外包」。")
            return
        preview = "\n".join(pkgs[:20]) + ("\n..." if len(pkgs) > 20 else "")
        if not msg_ask(
            self,
            "将写入 %d 个依赖：\n\n%s" % (len(pkgs), preview),
            "是否继续？",
            title="生成 requirements.txt",
            yes="写入",
        ):
            return
        keep = self.ask_backup("requirements.txt")
        if keep is None:
            return
        try:
            backup_write(self.root / "requirements.txt", requirements_text(pkgs), keep)
        except OSError as exc:
            msg_error(self, str(exc), title="写入失败")
            return
        self.append("已生成 requirements.txt（%d 行）" % len(pkgs))
        self.status.setText("已生成 requirements.txt")

    def bat_name(self):
        name = self.name_edit.text().strip()
        return "%s_build.bat" % name if name else "build.bat"

    def gen_bat(self):
        if not self.root:
            msg_warn(self, "请先选择项目文件夹。")
            return
        args = self.build_args()
        bat = self.bat_name()
        keep = self.ask_backup(bat, "%s 里的打包命令：\n\n%s" % (bat, " ".join(args)))
        if keep is None:
            return
        try:
            backup_write(self.root / bat, bat_text(args), keep)
        except OSError as exc:
            msg_error(self, str(exc), title="写入失败")
            return
        self.append("已生成 %s" % bat)
        self.status.setText("已生成 %s" % bat)

    def build_args(self, py=None):
        icon = self.icon_text()
        adddata = self.adddata()
        if icon:
            adddata.append(icon + ";.")
        args = pyinstaller_args(
            self.entry.currentText().strip(),
            self.name_edit.text().strip() or "app",
            icon,
            self.rb_one.isChecked(),
            self.cb_console.isChecked(),
            adddata,
        )
        # gen_bat 只拼命令文本，不需要解释器；start_build 已经定好解释器，显式传入，
        # 避免两处各推一遍、推不一致。
        if py is None:
            py = venv_python(self.venv) if self.venv else self.interp
        extra, done = [], set()
        for pkg in self.packages():
            low = pkg.lower()
            if low not in COLLECT_ALL or low in done:
                continue
            done.add(low)
            if py is not None and has_hook(py, low):
                self.append("  %s 自带 PyInstaller hook，只收本平台文件（跳过 --collect-all）" % pkg)
                continue
            extra += ["--collect-all", pkg]
            self.append("  %s 没有 hook，补 --collect-all" % pkg)
        if extra:
            args = args[:-1] + extra + [args[-1]]
        return args

    # -- 执行
    def start_build(self):
        if not self.root:
            msg_warn(self, "请先选择项目文件夹。")
            return
        entry = self.entry.currentText().strip()
        if not (self.root / entry).exists():
            msg_warn(self, "入口文件不存在：%s" % entry)
            return
        icon = self.icon_text()
        if icon and not icon.lower().endswith(".ico"):
            msg_warn(self, "--icon 只接受 .ico 文件。")
            return
        if icon and not Path(icon).is_absolute() and not (self.root / icon).exists():
            msg_warn(self, "找不到图标文件：%s" % icon)
            return

        missing = (
            "打包后的工具自身不含 pip，需要本机 Python。\n"
            "请安装 Python 并加入 PATH，或给项目创建 .venv，\n"
            "也可设置环境变量 PACKTOOL_PYTHON 指向 python.exe。"
        )
        venv = find_venv(self.root)
        create = False
        if venv is None:
            choice = msg_choice(
                self,
                "项目里没有 .venv / venv / env。",
                "是否创建 .venv 并安装 requirements.txt 里的依赖？\n选「不创建」则直接用当前 Python 打包。",
                title="未发现虚拟环境",
                yes="创建并安装",
                no="不创建",
            )
            if choice == "cancel":
                return
            create = choice == "yes"
            # 「不创建」必须留 None：占位成 .venv 会让后面拼出不存在的解释器路径，
            # 源码运行时也会报「找不到程序」。
            venv = self.root / ".venv" if create else None

        if create:
            if not self.interp or not Path(self.interp).exists():
                msg_warn(self, "找不到可用的本机 Python，无法创建虚拟环境。", missing, title="缺少 Python")
                return
            py = venv_python(venv)
        else:
            py = venv_python(venv) if venv else self.interp
            if not py or not Path(py).exists():
                msg_warn(self, "找不到可用的 Python 解释器。", missing, title="缺少 Python")
                return
        py = Path(py)
        args = self.build_args(py)
        req = self.root / "requirements.txt"
        need_pyi = True
        if not create:
            need_pyi = not module_available(py, "PyInstaller")

        def vpy(*extra):
            return [str(py)] + list(extra)

        self.venv = venv
        pkgs = self.specs()
        steps = []
        if create:
            steps.append(("创建虚拟环境", lambda: [str(self.interp), "-m", "venv", str(venv)]))
        if pkgs:
            steps.append(("安装依赖", lambda: vpy("-m", "pip", "install", *pkgs)))
        elif req.exists():
            steps.append(("安装依赖", lambda: vpy("-m", "pip", "install", "-r", str(req))))
        if need_pyi:
            steps.append(("安装 PyInstaller", lambda: vpy("-m", "pip", "install", "pyinstaller")))
        steps.append(("PyInstaller 打包", lambda: vpy(*args)))

        detail = "\n".join("  " + " ".join(s[1]()) for s in steps)
        if not pkgs:
            detail += "\n\n注意：依赖清单为空，本次不会安装任何第三方包。"
        if not msg_ask(
            self,
            "工作目录：%s\n解释器：%s\n\n%s" % (self.root, py, detail),
            "开始打包？",
            title="确认执行",
            yes="开始打包",
        ):
            return

        env = os.environ.copy()
        env["PYTHONUTF8"] = "1"
        env["PYTHONIOENCODING"] = "utf-8"
        self.log.clear()
        self.btn_cancel.setVisible(True)
        self.btn_cancel.setEnabled(True)
        self.fit_buttons()
        self.btn_run.setEnabled(False)
        self.btn_req.setEnabled(False)
        self.btn_bat.setEnabled(False)
        self.status.setText("打包中...")
        self.runner = Runner(steps, self.root, env)
        self.runner.line.connect(self.append)
        self.runner.done.connect(self.on_done)
        self.runner.start()

    def show_help(self):
        dlg = QDialog(self)
        dlg.setWindowTitle("关于 / 帮助")
        dlg.setMinimumSize(600, 620)
        lay = QVBoxLayout(dlg)
        lay.setContentsMargins(18, 16, 18, 14)
        lay.setSpacing(12)
        title = QLabel("Python 一键打包")
        title.setObjectName("cardTitle")
        lay.addWidget(title)
        view = QTextBrowser()
        view.setHtml(HELP_HTML)
        view.setOpenExternalLinks(True)
        lay.addWidget(view, 1)
        bar = QHBoxLayout()
        bar.addStretch(1)
        ok = QPushButton("知道了")
        ok.setFixedWidth(96)
        ok.setMinimumHeight(32)
        ok.clicked.connect(dlg.accept)
        bar.addWidget(ok)
        lay.addLayout(bar)
        dlg.exec()

    def cancel_build(self):
        if not (self.runner and self.runner.isRunning()):
            return
        if not msg_ask(
            self,
            "当前步骤会被强制结束，dist 里可能留下不完整的产物。",
            "确定中止这次打包？",
            title="取消打包",
            yes="中止",
            no="继续打包",
        ):
            return
        self.btn_cancel.setEnabled(False)
        self.status.setText("正在取消...")
        self.append(">>> 正在中止子进程…")
        self.runner.cancel()

    def closeEvent(self, ev):
        if self.runner is not None and self.runner.isRunning():
            if not msg_ask(
                self,
                "打包还在进行中。直接退出会留下后台进程和不完整的产物。",
                "中止打包并退出？",
                title="正在打包",
                yes="中止并退出",
                no="继续等待",
            ):
                ev.ignore()
                return
            self.append(">>> 关窗，正在中止子进程…")
            self.runner.cancel()
            if not self.runner.wait(5000):
                self.runner.terminate()
                self.runner.wait(1000)
        ev.accept()

    def on_done(self, code, seconds):
        # done 是在 run() 里 emit 的，此刻线程尚未完全退出；必须先等它结束，
        # 否则丢掉最后一个引用会析构仍在运行的 QThread（Qt 会直接终止进程）。
        runner, self.runner = self.runner, None
        if runner is not None:
            if not runner.wait(3000):
                runner.terminate()
                runner.wait(1000)
        self.btn_cancel.setVisible(False)
        self.btn_cancel.setEnabled(True)
        self.fit_buttons()
        self.btn_run.setEnabled(True)
        self.btn_req.setEnabled(True)
        self.btn_bat.setEnabled(True)
        name = self.name_edit.text().strip() or "app"
        exe = self.root / "dist" / (name + ".exe")
        folder = self.root / "dist" / name
        if code == 0:
            if exe.exists():
                msg = "成功：%s（%.1f MB）" % (exe, exe.stat().st_size / 1048576)
            elif folder.exists():
                msg = "成功：%s\\" % folder
            else:
                msg = "命令执行成功，但未在 dist 找到产物，请查看日志。"
            self.status.setText("打包完成，耗时 %.0f 秒" % seconds)
            msg_info(self, msg, "耗时 %.0f 秒。" % seconds, title="打包完成")
        elif code == -9:
            self.status.setText("已取消打包")
            msg_info(self, "打包已中止。\n\n提示：dist 里可能留下不完整的产物，重新打包会覆盖。",
                     title="已取消")
        else:
            self.status.setText("打包失败（退出码 %d）" % code)
            msg_warn(self, "退出码 %d，详见下方日志。" % code,
                     "常见原因：\n1. 依赖未装全（看 ModuleNotFoundError）\n2. 图标格式或路径不对\n3. 文件被占用（先关掉正在运行的旧 exe）",
                     title="打包失败")

    def open_dist(self):
        if not self.root:
            return
        d = self.root / "dist"
        if d.exists():
            os.startfile(str(d)) if hasattr(os, "startfile") else subprocess.Popen(["xdg-open", str(d)])
        else:
            msg_info(self, "还没有 dist 目录，先打包一次。")

    def append(self, text):
        self.log.appendPlainText(text)
        self.log.verticalScrollBar().setValue(self.log.verticalScrollBar().maximum())


def app_icon():
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    p = os.path.join(base, "pack.ico")
    return p if os.path.exists(p) else ""


def main():
    if os.name == "nt":
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("pack.pytool")
        except Exception:
            pass
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    app.setStyleSheet(QSS)
    ico = app_icon()
    if ico:
        app.setWindowIcon(QIcon(ico))
    win = MainWindow()
    if ico:
        win.setWindowIcon(QIcon(ico))
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
