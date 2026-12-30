"""Environment check for install / run / build. Exit code 0 = OK.
Usage: python tools/check_env.py [--build] [--write-env]"""
import sys, json, platform, hashlib, importlib
from pathlib import Path

APP_ID = 'PrintPlanSolver'
ROOT = Path(__file__).resolve().parents[1]
RUNTIME = ['PySide6', 'openpyxl', 'ortools', 'pulp', 'highspy', 'reportlab', 'babel', 'arabic_reshaper', 'bidi',
           'uharfbuzz', 'fontTools', 'cryptography']
FONTS = ['DejaVuSans.ttf', 'DejaVuSans-Bold.ttf', 'NotoSerifDevanagari-Regular.otf', 'NotoSerifBengali-Regular.otf',
         'NotoSerifTelugu-Regular.otf', 'NotoSerifTamil-Regular.otf', 'NotoSerifThai-Regular.otf']   # v3.9.6: шрифти поруч із програмою


def main():
    build = '--build' in sys.argv
    errors, versions = [], {}
    if sys.version_info < (3, 10):
        errors.append(f'Python {platform.python_version()} — потрібен 3.10 або новіший')
    if platform.architecture()[0] != '64bit':
        errors.append('потрібен 64-бітний Python (OR-Tools, HiGHS)')
    for m in RUNTIME + (['PyInstaller'] if build else []):
        try:
            versions[m] = getattr(importlib.import_module(m), '__version__', '?')
        except Exception as e:
            errors.append(f'{m}: {type(e).__name__}: {e}')
    try:
        import pulp
        if not hasattr(pulp, 'PULP_CBC_CMD'):
            errors.append(f'pulp {pulp.__version__}: потрібна версія < 4')
    except Exception:
        pass
    try:
        sys.path.insert(0, str(ROOT))
        from engine import processor
        versions['engine'] = processor.VERSION
    except Exception as e:
        errors.append(f'engine: {type(e).__name__}: {e}')
    fonts_dir = ROOT / 'templates' / 'fonts'
    for f in FONTS:
        if not (fonts_dir / f).is_file():
            errors.append(f'шрифт {f} відсутній у templates/fonts (PDF-схеми для відповідних мов не будуть створені власною мовою)')
    for k, v in versions.items():
        print(f'[OK] {k} {v}')
    if '--write-env' in sys.argv and not errors:
        fp = hashlib.sha256(json.dumps(versions, sort_keys=True).encode()).hexdigest()[:16]
        env = dict(app_id=APP_ID, python=platform.python_version(), arch=platform.architecture()[0],
                   executable=sys.executable, packages=versions, fingerprint=fp)
        (Path(sys.prefix) / 'app_environment.json').write_text(json.dumps(env, ensure_ascii=False, indent=2), encoding='utf-8')
    for e in errors:
        print('[ERROR]', e)
    return 1 if errors else 0


if __name__ == '__main__':
    raise SystemExit(main())
