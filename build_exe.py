# build_exe.py
# -*- coding: utf-8 -*-

from pathlib import Path
import ast
import json
import shutil
import subprocess
import sys

ROOT = Path(__file__).resolve().parent

DEFAULT_CONFIG = {
    "MODEL_DIR": "",
    "APPLY_CHANGES": True,
    "VISIBLE_INVENTOR": True,
    "HYPERPARAM_TEST": False,
    "AUTO_RESOLVE_AMBIGUOUS": True,
    "SHEET_NAME": None,
    "USE_TWO_PHASE": True,
    "MAX_ACTIVE_PARAMS": 60,
    "MATCH_TOL_MM": 0.02,
    "RESULT_TOL_MM": 0.02,
    "EPS_MM": 0.1,
    "MAX_ITER": 3,
    "MAX_PARAM_STEP_MM": 0.5,
}

CONFIG_KEYS = set(DEFAULT_CONFIG.keys())


def extract_config_from_main() -> dict:
    main_path = ROOT / "main.py"

    if not main_path.exists():
        return {}

    try:
        tree = ast.parse(main_path.read_text(encoding="utf-8"))
    except Exception as exc:
        print(f"Не удалось разобрать main.py автоматически: {exc}")
        return {}

    result = {}

    for node in ast.walk(tree):
        if not isinstance(node, ast.Assign):
            continue

        for target in node.targets:
            if isinstance(target, ast.Name) and target.id in CONFIG_KEYS:
                try:
                    result[target.id] = ast.literal_eval(node.value)
                except Exception:
                    pass

    return result


def ensure_config() -> Path:
    cfg_path = ROOT / "config.json"

    if cfg_path.exists():
        return cfg_path

    cfg = DEFAULT_CONFIG.copy()
    extracted = extract_config_from_main()
    cfg.update(extracted)

    cfg_path.write_text(
        json.dumps(cfg, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    print(f"Создан config.json: {cfg_path}")

    return cfg_path


SPEC = r'''# -*- mode: python ; coding: utf-8 -*-

from PyInstaller.utils.hooks import collect_all, collect_submodules

datas = []
binaries = []
hiddenimports = [
    "app",
    "app_logging",
    "report_output",
    "report_ui",
    "inventor_rebuild",
    "openpyxl",
    "win32com.client",
    "pythoncom",
    "pywintypes",
    
]

packages = [
    "win32com",
    "pythoncom",
    "pywintypes",
    "win32api",
    "win32con",
    "win32timezone",
    "openpyxl",
    "numpy",
    "tkinter",
    "matplotlib",
]

for pkg in packages:
    try:
        d, b, h = collect_all(pkg)
        datas += d
        binaries += b
        hiddenimports += h
    except Exception:
        try:
            hiddenimports += collect_submodules(pkg)
        except Exception:
            pass

hiddenimports = sorted(set(hiddenimports))

a = Analysis(
    ["bootstrap.py"],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["IPython", "jupyter", "matplotlib", "pandas"],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="InventorUpdater",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=True,
)
'''


def main() -> int:
    try:
        import PyInstaller  # noqa: F401
    except ImportError:
        print("Не установлен PyInstaller.")
        print("Выполните: python -m pip install pyinstaller")
        return 1

    cfg_path = ensure_config()

    spec_path = ROOT / "InventorUpdater.spec"
    spec_path.write_text(SPEC, encoding="utf-8")

    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--clean",
        "--noconfirm",
        str(spec_path),
    ]

    print("Запуск сборки:", " ".join(cmd))
    subprocess.check_call(cmd)

    dist_dir = ROOT / "dist"
    dist_cfg = dist_dir / "config.json"

    if dist_dir.exists():
        shutil.copy2(cfg_path, dist_cfg)
        print(f"config.json скопирован в: {dist_cfg}")

    exe_path = dist_dir / "InventorUpdater.exe"
    print(f"Готово: {exe_path}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())