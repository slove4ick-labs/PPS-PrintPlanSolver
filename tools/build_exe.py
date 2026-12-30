"""PyInstaller onedir build (release or console DEBUG). Run from the dedicated venv on Windows.
Usage: python tools/build_exe.py [--debug]
Short unique TEMP staging; previous dist\\<name> is replaced only after a successful build and resource check;
no --collect-all: standard hooks + pulp data (CBC) + runtime dist-info metadata."""
import os, sys, shutil, time, uuid, tempfile, subprocess
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
DEBUG = '--debug' in sys.argv
NAME = 'PrintPlanSolver_DEBUG' if DEBUG else 'PrintPlanSolver'
RUNTIME_META = ['ortools', 'highspy', 'pulp', 'numpy', 'babel', 'cryptography']
RESOURCES = ['settings.json', 'templates', 'input', 'docs', 'locales', 'CHANGELOG.md', 'README_UA.md',
             'LICENSE', 'NOTICE', 'third_party_licenses', '04_run_exe_diagnostic.bat']


def long_path(p):
    p = str(Path(p).resolve())
    return '\\\\?\\' + p if os.name == 'nt' and not p.startswith('\\\\?\\') else p


def safe_rmtree(p):
    p = Path(p).resolve()
    tmp = Path(tempfile.gettempdir()).resolve()
    if p in (ROOT, tmp) or (ROOT not in p.parents and tmp not in p.parents):
        raise RuntimeError(f'Небезпечний шлях для видалення: {p}')
    if p.exists():
        shutil.rmtree(long_path(p))


def main():
    import PyInstaller.__main__
    from PyInstaller.utils.hooks import copy_metadata, collect_data_files, collect_dynamic_libs, collect_submodules
    from engine.processor import VERSION
    stage = Path(tempfile.gettempdir()) / f'PPS_{"dbg" if DEBUG else "rel"}_{uuid.uuid4().hex[:6]}'
    work, spec, dist = stage / 'w', stage / 's', stage / 'd'
    updater_work, updater_spec, updater_dist = stage / 'uw', stage / 'us', stage / 'ud'
    for d in (work, spec, dist, updater_work, updater_spec, updater_dist):
        d.mkdir(parents=True, exist_ok=True)
    args = [str(ROOT / 'src' / 'main_gui.py'), '--name', NAME, '--onedir', '--noconfirm', '--clean',
            '--workpath', str(work), '--specpath', str(spec), '--distpath', str(dist), '--paths', str(ROOT),
            '--console' if DEBUG else '--windowed']
    datas = []
    for pkg in RUNTIME_META:
        datas += copy_metadata(pkg)
    datas += collect_data_files('pulp', excludes=['**/tests/**'])
    datas += collect_data_files('babel')
    datas.append((str(ROOT / 'engine' / 'update_keys.json'), 'engine'))
    for src, dst in datas:
        args += ['--add-data', f'{src}{os.pathsep}{dst}']
    # v3.0.7: OR-Tools CP-SAT — точково: нативні DLL пакета і підмодулі, які імпортуються з .pyd (статичний аналіз
    # PyInstaller їх не бачить). Без цього EXE працює лише на запасних PuLP/HiGHS/CBC (так було в збірці 3.0.6).
    for src, dst in collect_dynamic_libs('ortools'):
        args += ['--add-binary', f'{src}{os.pathsep}{dst}']
    for src, dst in collect_dynamic_libs('highspy'):          # v3.0.8: PuLP/HiGHS — нативна бібліотека highspy
        args += ['--add-binary', f'{src}{os.pathsep}{dst}']
    hidden = collect_submodules('ortools.sat') + collect_submodules('ortools.util') + collect_submodules('highspy')
    # v3.9.6: HarfBuzz-шейпінг для PDF (uharfbuzz — нативний модуль; fontTools завантажує таблиці шрифтів динамічно)
    hidden += ['uharfbuzz']
    for src, dst in collect_dynamic_libs('uharfbuzz'):
        args += ['--add-binary', f'{src}{os.pathsep}{dst}']
    for pkg in ('fontTools.ttLib', 'fontTools.pens', 'fontTools.misc', 'fontTools.cu2qu', 'fontTools.fontBuilder'):
        try:
            hidden += collect_submodules(pkg)
        except Exception:
            pass
    for pkg in ('pybind11_abseil', 'immutabledict', 'absl'):
        try:
            hidden += collect_submodules(pkg)
        except Exception:
            pass
    for h in sorted(set(hidden)):
        args += ['--hidden-import', h]
    print(f'[INFO] Print Plan Solver {VERSION}: {NAME} -> {stage}')
    PyInstaller.__main__.run(args)
    built = dist / NAME
    exe = built / (NAME + '.exe' if os.name == 'nt' else NAME)
    if not exe.exists():
        raise SystemExit(f'[ERROR] EXE не створено: {exe}')
    updater_cmd = [
        sys.executable, '-m', 'PyInstaller', str(ROOT / 'updater.py'),
        '--name', 'PrintPlanSolverUpdater', '--onefile', '--noconfirm', '--clean', '--noconsole',
        '--workpath', str(updater_work), '--specpath', str(updater_spec), '--distpath', str(updater_dist),
        '--paths', str(ROOT),
    ]
    subprocess.run(updater_cmd, check=True, cwd=ROOT)
    updater_exe = updater_dist / 'PrintPlanSolverUpdater.exe'
    if not updater_exe.is_file():
        raise SystemExit(f'[ERROR] EXE updater не створено: {updater_exe}')
    shutil.copy2(updater_exe, built / updater_exe.name)
    for r in RESOURCES:
        s = ROOT / r
        if s.is_dir():
            shutil.copytree(long_path(s), long_path(built / r), dirs_exist_ok=True)
        elif s.exists():
            shutil.copy2(s, built / r)
    for d in ('output', 'logs'):
        (built / d).mkdir(exist_ok=True)
    missing = [r for r in RESOURCES if (ROOT / r).exists() and not (built / r).exists()]
    missing += [m for m in RUNTIME_META if not any((built / '_internal').glob(f'{m}-*.dist-info'))]
    cbc_license_dir = built / '_internal' / 'pulp' / 'solverdir' / 'cbc'
    if not any(cbc_license_dir.rglob('coin-license.txt')):
        missing.append('PuLP CBC license (coin-license.txt)')
    required_solver_licenses = (
        'OR-Tools-Apache-2.0.txt',
        'PuLP-MIT.txt',
        'HiGHS-MIT.txt',
        'HiGHS-THIRD-PARTY-NOTICES.md',
        'CBC-EPL-1.0.txt',
    )
    missing += [
        f'third_party_licenses/{name}'
        for name in required_solver_licenses
        if not (built / 'third_party_licenses' / name).is_file()
    ]
    if not (built / 'PrintPlanSolverUpdater.exe').is_file():
        missing.append('PrintPlanSolverUpdater.exe')
    if not (built / '_internal' / 'engine' / 'update_keys.json').is_file():
        missing.append('engine/update_keys.json (trusted update keys)')
    if missing:
        raise SystemExit(f'[ERROR] у збірці бракує: {", ".join(missing)}')
    # v3.0.7: зібраний EXE сам перевіряє розв’язувачі (main_gui --check-solvers); без CP-SAT збірка не приймається
    try:
        rc = subprocess.run([str(exe), '--check-solvers'], cwd=str(built), timeout=180).returncode
    except Exception as e:
        rc = f'{type(e).__name__}: {e}'
    try:                                                      # v3.9.6: шейпінг PDF у зібраному EXE (збій не блокує збірку: PDF тоді англійською)
        rc_sh = subprocess.run([str(exe), '--check-pdf-shaping'], cwd=str(built), timeout=120).returncode
    except Exception as e:
        rc_sh = f'{type(e).__name__}: {e}'
    sh_log = built / 'logs' / 'shaping_check.txt'
    print('[INFO] PDF shaping (hi, mr, bn, te, ta, th):', 'OK' if rc_sh == 0 else
          f'[WARN] код {rc_sh}: {sh_log.read_text(encoding="utf-8") if sh_log.exists() else "немає logs/shaping_check.txt"}')
    log = built / 'logs' / 'solver_check.txt'
    detail = log.read_text(encoding='utf-8') if log.exists() else 'немає logs/solver_check.txt'
    if rc != 0:
        raise SystemExit(f'[ERROR] у зібраному EXE не працює OR-Tools CP-SAT або жоден PuLP-розв’язувач (код {rc}): {detail}. '
                         f'Попередня dist не змінена. Тимчасова збірка: {stage}')
    print(f'[OK] Розв’язувачі в EXE: {detail}')
    if "'highs'" not in detail.split('status=')[0]:
        print('[WARN] PuLP/HiGHS у зібраному EXE недоступний (див. status вище) — працюватимуть OR-Tools CP-SAT і PuLP/CBC')
    log.unlink()
    target = ROOT / 'dist' / NAME
    target.parent.mkdir(exist_ok=True)
    old = None
    if target.exists():
        old = target.with_name(NAME + f'_old_{int(time.time())}')
        target.rename(old)
    shutil.move(long_path(built), long_path(target))
    if old:
        try:
            safe_rmtree(old)
        except OSError as e:
            print(f'[WARN] build succeeded, but previous build could not be removed: {old} ({e})')
    try:
        safe_rmtree(stage)
    except OSError as e:
        print(f'[WARN] build succeeded, but temporary files could not be removed: {stage} ({e})')
    print(f'[OK] {target / exe.name}')
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
