"""Prepare GitHub update assets or publish a build to a configured legacy share."""
import argparse
import hashlib
import json
import os
import shutil
import sys
import tempfile
import zipfile


ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from engine.history import release_summary  # noqa: E402
from engine.i18n_keys import available_locales  # noqa: E402
from engine.processor import VERSION  # noqa: E402
from engine.updates import GITHUB_UPDATE_MANIFEST, version_key  # noqa: E402


DEFAULT_PACKAGE_DIR = os.path.join(ROOT, "dist", "PrintPlanSolver")
DEFAULT_SHARE_ROOT = ""
PACKAGE_FILES = (
    "PrintPlanSolver.exe", "PrintPlanSolverUpdater.exe", "CHANGELOG.md", "README_UA.md",
    "LICENSE", "NOTICE",
)
PACKAGE_DIRS = ("_internal", "locales", "third_party_licenses")


def _sha256(path):
    digest = hashlib.sha256()
    with open(path, "rb") as stream:
        while True:
            block = stream.read(1024 * 1024)
            if not block:
                break
            digest.update(block)
    return digest.hexdigest()


def _add_tree(archive, source_root, relative_root):
    for directory, subdirs, filenames in os.walk(source_root, followlinks=False):
        subdirs[:] = sorted(name for name in subdirs
                            if not os.path.islink(os.path.join(directory, name)))
        for filename in sorted(filenames):
            source = os.path.join(directory, filename)
            if os.path.islink(source):
                raise ValueError(f"Збірка містить символічне посилання: {source}")
            relative = os.path.relpath(source, relative_root)
            archive.write(source, relative.replace(os.sep, "/"))


def _share_root_from_settings():
    settings_path = os.path.join(ROOT, "settings.json")
    try:
        with open(settings_path, "r", encoding="utf-8-sig") as stream:
            settings = json.load(stream)
        manifest_path = settings.get("updates", {}).get("manifest_path", "")
    except (OSError, json.JSONDecodeError, AttributeError):
        manifest_path = ""
    if not isinstance(manifest_path, str) or not manifest_path.strip():
        return ""
    return os.path.dirname(manifest_path)


def publish(package_dir=DEFAULT_PACKAGE_DIR, share_root=DEFAULT_SHARE_ROOT, version=VERSION):
    version_key(version)
    if not share_root:
        share_root = _share_root_from_settings()
    if not share_root:
        raise ValueError("Не задано updates.manifest_path у settings.json")
    summaries = {
        locale: release_summary(version, locale)
        for _, locale in available_locales()
    }
    missing_summaries = [locale for locale, summary in summaries.items() if not summary.strip()]
    if missing_summaries:
        raise ValueError(
            f"Для версії {version} немає короткого опису для локалей: "
            f"{', '.join(missing_summaries)}"
        )
    if not os.path.isdir(package_dir):
        raise FileNotFoundError(f"Не знайдено збірку: {package_dir}")
    for name in PACKAGE_FILES:
        path = os.path.join(package_dir, name)
        if not os.path.isfile(path):
            raise FileNotFoundError(f"Немає файла збірки: {path}")
    for name in PACKAGE_DIRS:
        path = os.path.join(package_dir, name)
        if not os.path.isdir(path) or not os.listdir(path):
            raise FileNotFoundError(f"Немає повної папки збірки: {path}")

    share_root = os.path.abspath(share_root)
    latest_path = os.path.join(share_root, "latest.json")
    if os.path.isfile(latest_path):
        try:
            with open(latest_path, "r", encoding="utf-8-sig") as stream:
                latest_version = json.load(stream)["version"]
            if version_key(version) <= version_key(latest_version):
                raise ValueError(f"Версія {version} не новіша за опубліковану {latest_version}")
        except (OSError, ValueError, KeyError, TypeError) as exc:
            raise ValueError(f"Не вдалося перевірити поточний latest.json: {exc}") from exc

    releases_dir = os.path.join(share_root, "releases")
    release_dir = os.path.join(releases_dir, version)
    os.makedirs(releases_dir, exist_ok=True)
    temporary_release = tempfile.mkdtemp(prefix=f".{version}-", dir=releases_dir)
    try:
        package_path = os.path.join(temporary_release, "PrintPlanSolver.zip")
        with zipfile.ZipFile(package_path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as archive:
            for name in PACKAGE_FILES:
                archive.write(os.path.join(package_dir, name), name)
            for name in PACKAGE_DIRS:
                _add_tree(archive, os.path.join(package_dir, name), package_dir)
        checksum = _sha256(package_path)
        if os.path.exists(release_dir):
            existing_package = os.path.join(release_dir, "PrintPlanSolver.zip")
            if not os.path.isfile(existing_package) or _sha256(existing_package) != checksum:
                raise FileExistsError(
                    f"Реліз {version} уже існує з іншим пакетом; номер версії має бути унікальним"
                )
            shutil.rmtree(temporary_release)
        else:
            os.replace(temporary_release, release_dir)
    except Exception:
        if os.path.isdir(temporary_release):
            shutil.rmtree(temporary_release)
        raise

    manifest = {
        "version": version,
        "summaries": summaries,
        "package": f"releases/{version}/PrintPlanSolver.zip",
        "sha256": checksum,
    }
    os.makedirs(share_root, exist_ok=True)
    fd, temporary_manifest = tempfile.mkstemp(prefix="latest-", suffix=".tmp", dir=share_root)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as stream:
            json.dump(manifest, stream, ensure_ascii=False, indent=2)
            stream.write("\n")
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temporary_manifest, latest_path)
    except Exception:
        if os.path.exists(temporary_manifest):
            os.remove(temporary_manifest)
        raise
    return os.path.join(release_dir, "PrintPlanSolver.zip")


def build_github_release_assets(package_dir=DEFAULT_PACKAGE_DIR, output_dir="", version=VERSION):
    if not output_dir:
        raise ValueError("Потрібно задати папку для GitHub-артефактів")
    os.makedirs(output_dir, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="pps-github-release-") as temporary_share:
        package_path = publish(package_dir, temporary_share, version)
        manifest_path = os.path.join(temporary_share, "latest.json")
        with open(manifest_path, "r", encoding="utf-8-sig") as stream:
            manifest = json.load(stream)

        package_name = f"PrintPlanSolver-{version}-update.zip"
        output_package = os.path.join(output_dir, package_name)
        shutil.copy2(package_path, output_package)
        manifest["package"] = package_name
        output_manifest = os.path.join(output_dir, GITHUB_UPDATE_MANIFEST)
        with open(output_manifest, "w", encoding="utf-8", newline="\n") as stream:
            json.dump(manifest, stream, ensure_ascii=False, indent=2)
            stream.write("\n")
    return output_manifest, output_package


def main(argv=None):
    parser = argparse.ArgumentParser(description="Підготувати пакет GitHub-оновлення або опублікувати його у сховищі")
    parser.add_argument("--package-dir", default=DEFAULT_PACKAGE_DIR, help="Папка dist\\PrintPlanSolver")
    parser.add_argument("--share-root", default=DEFAULT_SHARE_ROOT, help="Корінь спільної папки")
    parser.add_argument("--github-release-assets-dir", help="Папка вихідних GitHub-артефактів оновлення")
    args = parser.parse_args(argv)
    if args.github_release_assets_dir:
        try:
            manifest, package = build_github_release_assets(
                args.package_dir, args.github_release_assets_dir
            )
        except (OSError, ValueError) as exc:
            print(f"[ПОМИЛКА] {exc}", file=sys.stderr)
            return 1
        print(f"Підготовлено GitHub-маніфест: {manifest}")
        print(f"Підготовлено пакет оновлення: {package}")
        return 0
    try:
        package = publish(args.package_dir, args.share_root)
    except (OSError, ValueError) as exc:
        print(f"[ПОМИЛКА] {exc}", file=sys.stderr)
        return 1
    resolved_share_root = args.share_root or _share_root_from_settings()
    print(f"Опубліковано Print Plan Solver {VERSION}: {package}")
    print(f"Маніфест оновлено: {os.path.join(resolved_share_root, 'latest.json')}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
