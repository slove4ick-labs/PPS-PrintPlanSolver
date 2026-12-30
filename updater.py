"""Standalone updater entry point; packaged as a one-file Windows executable."""
import argparse
import ctypes
import logging
import os
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
from pathlib import PurePosixPath


APP_FILES = ("PrintPlanSolver.exe",)
UPDATE_FILES = APP_FILES + (
    "PrintPlanSolverUpdater.exe",
    "CHANGELOG.md",
    "README_UA.md",
    "LICENSE",
    "NOTICE",
)
UPDATE_DIRS = ("_internal", "locales", "third_party_licenses")
ALLOWED_TOP_LEVEL = set(UPDATE_FILES) | set(UPDATE_DIRS)
SYNCHRONIZE = 0x00100000
WAIT_OBJECT_0 = 0
WAIT_TIMEOUT = 258
WAIT_FAILED = 0xFFFFFFFF


def _log_path():
    root = os.environ.get("LOCALAPPDATA", tempfile.gettempdir())
    directory = os.path.join(root, "PrintPlanSolver", "logs")
    os.makedirs(directory, exist_ok=True)
    return os.path.join(directory, "updater.log")


def configure_logging():
    logging.basicConfig(
        filename=_log_path(),
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
        encoding="utf-8",
    )


def _show_message(text, error=False):
    try:
        flags = 0x10 if error else 0x40
        message_box = ctypes.windll.user32.MessageBoxW
        message_box.argtypes = (ctypes.c_void_p, ctypes.c_wchar_p, ctypes.c_wchar_p, ctypes.c_uint)
        message_box.restype = ctypes.c_int
        message_box(None, text, "Print Plan Solver — автооновлення", flags)
    except (AttributeError, OSError):
        print(text, file=sys.stderr if error else sys.stdout)


def wait_for_process(pid, timeout_seconds=120):
    if os.name != "nt":
        raise RuntimeError("Updater підтримує лише Windows")
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel32.OpenProcess.argtypes = (ctypes.c_ulong, ctypes.c_int, ctypes.c_ulong)
    kernel32.OpenProcess.restype = ctypes.c_void_p
    kernel32.WaitForSingleObject.argtypes = (ctypes.c_void_p, ctypes.c_ulong)
    kernel32.WaitForSingleObject.restype = ctypes.c_ulong
    kernel32.CloseHandle.argtypes = (ctypes.c_void_p,)
    kernel32.CloseHandle.restype = ctypes.c_int
    handle = kernel32.OpenProcess(SYNCHRONIZE, False, pid)
    if not handle:
        error = ctypes.get_last_error()
        if error == 87:
            return
        raise OSError(error, "Не вдалося дочекатися закриття програми")
    try:
        deadline = time.monotonic() + timeout_seconds
        while True:
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                raise TimeoutError("Програма не закрилася за відведений час")
            result = kernel32.WaitForSingleObject(handle, min(int(remaining * 1000), 1000))
            if result == WAIT_OBJECT_0:
                return
            if result == WAIT_FAILED:
                raise ctypes.WinError(ctypes.get_last_error())
            if result != WAIT_TIMEOUT:
                raise RuntimeError(f"Невідомий результат очікування процесу: {result}")
    finally:
        kernel32.CloseHandle(handle)


def _validated_members(archive):
    members = []
    found = set()
    for info in archive.infolist():
        name = info.filename
        if "\\" in name or not name:
            raise ValueError(f"Небезпечний шлях у пакеті: {name!r}")
        path = PurePosixPath(name)
        parts = path.parts
        if path.is_absolute() or any(part in ("", ".", "..") for part in parts):
            raise ValueError(f"Небезпечний шлях у пакеті: {name!r}")
        if parts[0] not in ALLOWED_TOP_LEVEL:
            raise ValueError(f"Пакет містить неочікуваний файл: {name!r}")
        if parts[0] in UPDATE_FILES and len(parts) != 1:
            raise ValueError(f"Некоректний шлях у пакеті: {name!r}")
        if parts[0] in UPDATE_DIRS and len(parts) == 1 and not info.is_dir():
            raise ValueError(f"Очікувалася папка: {name!r}")
        if info.external_attr >> 16 & 0o170000 == 0o120000:
            raise ValueError(f"Символічні посилання у пакеті заборонені: {name!r}")
        found.add(parts[0])
        members.append((info, parts))
    if not set(UPDATE_FILES).issubset(found) or not set(UPDATE_DIRS).issubset(found):
        raise ValueError("Пакет не містить усі виконувані файли, локалі та _internal")
    for directory in UPDATE_DIRS:
        if not any(parts[0] == directory and len(parts) > 1
                   for _, parts in members):
            raise ValueError(f"Папка {directory} у пакеті порожня")
    return members


def _extract_package(package_path, stage_dir, expected_sha256):
    import hashlib

    digest = hashlib.sha256()
    with open(package_path, "rb") as stream:
        while True:
            block = stream.read(1024 * 1024)
            if not block:
                break
            digest.update(block)
    if digest.hexdigest() != expected_sha256.lower():
        raise ValueError("Контрольна сума пакета не збігається")

    with zipfile.ZipFile(package_path, "r") as archive:
        members = _validated_members(archive)
        for info, parts in members:
            target = os.path.join(stage_dir, *parts)
            if os.path.commonpath((stage_dir, os.path.abspath(target))) != stage_dir:
                raise ValueError(f"Шлях виходить за межі папки оновлення: {info.filename!r}")
            if info.is_dir():
                os.makedirs(target, exist_ok=True)
                continue
            os.makedirs(os.path.dirname(target), exist_ok=True)
            with archive.open(info, "r") as source, open(target, "wb") as destination:
                shutil.copyfileobj(source, destination)
    return os.path.join(stage_dir, "_internal")


def _install(stage_dir, install_dir):
    staged_dirs = [os.path.join(stage_dir, name) for name in UPDATE_DIRS]
    staged_files = [os.path.join(stage_dir, name) for name in UPDATE_FILES]
    for path in staged_dirs:
        if not os.path.isdir(path):
            raise ValueError(f"У пакеті немає папки {os.path.basename(path)}")
    for path in staged_files:
        if not os.path.isfile(path):
            raise ValueError(f"У пакеті немає файла {os.path.basename(path)}")

    backup_dir = tempfile.mkdtemp(prefix=".pps-update-backup-", dir=install_dir)
    moved_dirs = []
    installed_dirs = []
    replaced_files = []
    try:
        for name in UPDATE_FILES:
            current = os.path.join(install_dir, name)
            if os.path.isfile(current):
                shutil.copy2(current, os.path.join(backup_dir, name))
        for name in UPDATE_DIRS:
            current = os.path.join(install_dir, name)
            backup = os.path.join(backup_dir, name)
            if os.path.isdir(current):
                os.replace(current, backup)
                moved_dirs.append(name)

        for name, staged in zip(UPDATE_FILES, staged_files):
            os.replace(staged, os.path.join(install_dir, name))
            replaced_files.append(name)
        for name, staged in zip(UPDATE_DIRS, staged_dirs):
            os.replace(staged, os.path.join(install_dir, name))
            installed_dirs.append(name)
    except Exception:
        for name in reversed(installed_dirs):
            current = os.path.join(install_dir, name)
            if os.path.isdir(current):
                shutil.rmtree(current)
        for name in reversed(moved_dirs):
            backup = os.path.join(backup_dir, name)
            current = os.path.join(install_dir, name)
            if os.path.isdir(backup):
                os.replace(backup, current)
        for name in reversed(replaced_files):
            backup = os.path.join(backup_dir, name)
            current = os.path.join(install_dir, name)
            if os.path.isfile(backup):
                os.replace(backup, current)
            elif os.path.exists(current):
                os.remove(current)
        raise
    return backup_dir


def _cleanup_old_backups(install_dir, keep):
    keep = os.path.normcase(os.path.abspath(keep))
    try:
        entries = list(os.scandir(install_dir))
    except OSError:
        logging.warning("Не вдалося перевірити старі резервні копії в %s", install_dir, exc_info=True)
        return
    for entry in entries:
        if (entry.name.startswith(".pps-update-backup-") and entry.is_dir(follow_symlinks=False)
                and os.path.normcase(os.path.abspath(entry.path)) != keep):
            try:
                shutil.rmtree(entry.path)
            except OSError:
                logging.warning("Не вдалося видалити стару резервну копію %s", entry.path, exc_info=True)


def apply_update(pid, install_dir, package_path, expected_sha256, launch_path):
    install_dir = os.path.abspath(install_dir)
    launch_path = os.path.abspath(launch_path)
    if os.path.normcase(os.path.dirname(launch_path)) != os.path.normcase(install_dir):
        raise ValueError("Шлях запуску має бути в папці встановлення програми")
    if os.path.basename(launch_path).casefold() not in {name.casefold() for name in APP_FILES}:
        raise ValueError("Некоректний шлях до EXE програми")
    if not os.path.isdir(install_dir):
        raise ValueError("Папку програми не знайдено")

    wait_for_process(pid)
    stage_dir = tempfile.mkdtemp(prefix=".pps-update-stage-", dir=install_dir)
    try:
        _extract_package(package_path, stage_dir, expected_sha256)
        backup_dir = _install(stage_dir, install_dir)
        logging.info("Оновлення встановлено; попередня версія збережена в %s", backup_dir)
        _cleanup_old_backups(install_dir, backup_dir)
    finally:
        if os.path.isdir(stage_dir):
            try:
                shutil.rmtree(stage_dir)
            except OSError:
                logging.warning("Не вдалося прибрати тимчасові файли %s", stage_dir, exc_info=True)

    subprocess.Popen([launch_path], cwd=install_dir, close_fds=True)


def main(argv=None):
    parser = argparse.ArgumentParser(description="Безпечне встановлення оновлення Print Plan Solver")
    parser.add_argument("--pid", type=int, required=True)
    parser.add_argument("--install-dir", required=True)
    parser.add_argument("--package", required=True)
    parser.add_argument("--sha256", required=True)
    parser.add_argument("--launch", required=True)
    args = parser.parse_args(argv)
    configure_logging()
    try:
        apply_update(args.pid, args.install_dir, args.package, args.sha256, args.launch)
    except Exception as exc:
        logging.exception("Не вдалося встановити оновлення")
        _show_message(
            f"Не вдалося встановити оновлення.\n\n{exc}\n\n"
            f"Поточну версію збережено. Докладніше: {_log_path()}",
            error=True,
        )
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
