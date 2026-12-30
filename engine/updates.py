"""Update manifest and package download helpers."""
import hashlib
import json
import os
import re
import tempfile
from pathlib import PurePosixPath
from urllib.parse import urlparse
from urllib.request import Request, urlopen

from engine.i18n_keys import canonical_locale


DEFAULT_MANIFEST_PATH = ""
GITHUB_UPDATE_MANIFEST = "update-manifest.json"
_GITHUB_REPOSITORY_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9-]{0,38}/[A-Za-z0-9][A-Za-z0-9_.-]{0,98}$")
_VERSION_RE = re.compile(r"^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)$")
_SHA256_RE = re.compile(r"^[0-9a-fA-F]{64}$")


class UpdateError(Exception):
    """An update manifest or package could not be safely processed."""


def version_key(version):
    match = _VERSION_RE.fullmatch(str(version))
    if not match:
        raise UpdateError(f"Некоректний номер версії: {version!r}")
    return tuple(int(part) for part in match.groups())


def _package_path(manifest_path, relative_path):
    if not isinstance(relative_path, str) or not relative_path or "\\" in relative_path:
        raise UpdateError("Некоректний шлях до пакета оновлення")
    relative = PurePosixPath(relative_path)
    if relative.is_absolute() or any(part in ("", ".", "..") for part in relative.parts):
        raise UpdateError("Шлях до пакета має бути відносним і залишатися в папці релізів")
    root = os.path.abspath(os.path.dirname(manifest_path))
    package = os.path.abspath(os.path.join(root, *relative.parts))
    try:
        common = os.path.commonpath((root, package))
    except ValueError as exc:
        raise UpdateError("Пакет оновлення має бути на тому самому мережевому ресурсі") from exc
    if os.path.normcase(common) != os.path.normcase(root):
        raise UpdateError("Шлях до пакета виходить за межі папки оновлень")
    return package


def _read_manifest(manifest_path):
    try:
        with open(manifest_path, "r", encoding="utf-8-sig") as stream:
            manifest = json.load(stream)
    except (OSError, ValueError) as exc:
        raise UpdateError(f"Не вдалося прочитати маніфест оновлень: {exc}") from exc
    update = _validate_manifest(manifest)
    update["package_path"] = _package_path(manifest_path, update.pop("package"))
    return update


def _validate_manifest(manifest):
    if not isinstance(manifest, dict):
        raise UpdateError("Маніфест оновлень має бути JSON-об'єктом")

    version = manifest.get("version")
    version_key(version)
    checksum = manifest.get("sha256")
    if not isinstance(checksum, str) or not _SHA256_RE.fullmatch(checksum):
        raise UpdateError("У маніфесті вказано некоректну SHA-256 контрольну суму")
    if "summaries" in manifest:
        raw_summaries = manifest["summaries"]
        if not isinstance(raw_summaries, dict) or not raw_summaries:
            raise UpdateError("У маніфесті вказано некоректні описи оновлення за локалями")
        summaries = {}
        for locale, value in raw_summaries.items():
            if not isinstance(locale, str):
                raise UpdateError(f"Некоректна локаль опису оновлення: {locale!r}")
            try:
                locale_code = canonical_locale(locale)
            except (TypeError, ValueError) as exc:
                raise UpdateError(f"Некоректна локаль опису оновлення: {locale!r}") from exc
            if locale_code in summaries or not isinstance(value, str) or len(value) > 500:
                raise UpdateError("У маніфесті вказано некоректний короткий опис оновлення")
            summaries[locale_code] = value.strip()
    else:
        legacy_summaries = {
            "uk": manifest.get("summary", ""),
            "en": manifest.get("summary_en", ""),
        }
        if any(not isinstance(value, str) or len(value) > 500
               for value in legacy_summaries.values()):
            raise UpdateError("У маніфесті вказано некоректний короткий опис оновлення")
        summaries = {locale: value.strip() for locale, value in legacy_summaries.items()}
    if any(not isinstance(value, str) or len(value) > 500 for value in summaries.values()):
        raise UpdateError("У маніфесті вказано некоректний короткий опис оновлення")
    package = manifest.get("package")
    if not isinstance(package, str) or not package:
        raise UpdateError("У маніфесті не вказано пакет оновлення")
    return {
        "version": version,
        "sha256": checksum.lower(),
        "package": package,
        "summaries": summaries,
        "summary": summaries.get("uk", ""),
        "summary_en": summaries.get("en", ""),
    }


def _fetch_github_bytes(url, host, accept):
    parsed = urlparse(url)
    if parsed.scheme != "https" or parsed.netloc != host:
        raise UpdateError("GitHub повернув небезпечне посилання на дані оновлення")
    request = Request(url, headers={
        "Accept": accept,
        "User-Agent": "PrintPlanSolver",
    })
    try:
        with urlopen(request, timeout=30) as response:
            content = response.read(2_000_001)
            if len(content) > 2_000_000:
                raise UpdateError("Відповідь GitHub перевищує допустимий розмір")
            return content
    except (OSError, ValueError) as exc:
        raise UpdateError(f"Не вдалося отримати дані GitHub: {exc}") from exc


def _github_asset_url(asset, repository, tag):
    if not isinstance(asset, dict):
        raise UpdateError("GitHub повернув некоректний опис файла релізу")
    url = asset.get("browser_download_url")
    parsed = urlparse(url or "")
    release_prefix = f"/{repository}/releases/download/{tag}/"
    if (parsed.scheme != "https" or parsed.netloc != "github.com"
            or parsed.path != f"{release_prefix}{asset.get('name', '')}"):
        raise UpdateError("Посилання на файл релізу не відповідає налаштованому GitHub-репозиторію")
    return url


def _github_release_update(current, repository):
    if not isinstance(repository, str) or not _GITHUB_REPOSITORY_RE.fullmatch(repository):
        raise UpdateError("Некоректний updates.github_repository; очікується owner/repository")
    api_url = f"https://api.github.com/repos/{repository}/releases/latest"
    raw_release = _fetch_github_bytes(api_url, "api.github.com", "application/vnd.github+json")
    try:
        release = json.loads(raw_release.decode("utf-8"))
    except (UnicodeDecodeError, ValueError) as exc:
        raise UpdateError(f"GitHub повернув некоректний опис релізу: {exc}") from exc
    if not isinstance(release, dict) or release.get("draft") or release.get("prerelease"):
        raise UpdateError("GitHub не повернув опублікований стабільний реліз")
    tag = release.get("tag_name")
    if not isinstance(tag, str) or not tag.startswith("v"):
        raise UpdateError("Тег GitHub-релізу має починатися з v")
    version = tag[1:]
    release_version = version_key(version)
    if release_version <= current:
        return None

    assets = release.get("assets")
    if not isinstance(assets, list):
        raise UpdateError("GitHub-реліз не містить списку файлів")
    asset_map = {}
    for asset in assets:
        if not isinstance(asset, dict) or not isinstance(asset.get("name"), str):
            raise UpdateError("GitHub повернув некоректний список файлів релізу")
        if asset["name"] in asset_map:
            raise UpdateError("У GitHub-релізі є дублікати імен файлів")
        asset_map[asset["name"]] = asset

    manifest_asset = asset_map.get(GITHUB_UPDATE_MANIFEST)
    if manifest_asset is None:
        raise UpdateError(f"У релізі немає {GITHUB_UPDATE_MANIFEST}")
    manifest_url = _github_asset_url(manifest_asset, repository, tag)
    raw_manifest = _fetch_github_bytes(manifest_url, "github.com", "application/octet-stream")
    try:
        manifest = json.loads(raw_manifest.decode("utf-8-sig"))
    except (UnicodeDecodeError, ValueError) as exc:
        raise UpdateError(f"Маніфест GitHub-релізу некоректний: {exc}") from exc
    update = _validate_manifest(manifest)
    if update["version"] != version:
        raise UpdateError("Версія в маніфесті не збігається з тегом GitHub-релізу")
    expected_package = f"PrintPlanSolver-{version}-update.zip"
    if update["package"] != expected_package:
        raise UpdateError("Маніфест указує неочікуване ім’я пакета оновлення")
    package_asset = asset_map.get(expected_package)
    if package_asset is None:
        raise UpdateError(f"У релізі немає пакета оновлення {expected_package}")
    update["package_url"] = _github_asset_url(package_asset, repository, tag)
    update.pop("package")
    return update


def get_available_update(current_version, manifest_path=DEFAULT_MANIFEST_PATH, github_repository=""):
    """Return a newer release description, or None when the current build is up to date."""
    current = version_key(current_version)
    if github_repository and str(github_repository).strip():
        return _github_release_update(current, github_repository)
    if manifest_path is None or not str(manifest_path).strip():
        return None
    update = _read_manifest(manifest_path)
    if version_key(update["version"]) <= current:
        return None
    return update


def _open_update_package(update):
    package_url = update.get("package_url")
    if package_url:
        parsed = urlparse(package_url)
        if parsed.scheme != "https" or parsed.netloc != "github.com":
            raise UpdateError("Посилання на пакет оновлення не є безпечним HTTPS-посиланням GitHub")
        request = Request(package_url, headers={"User-Agent": "PrintPlanSolver"})
        return urlopen(request, timeout=120)
    return open(update["package_path"], "rb")


def download_update(update, staging_dir=None):
    """Download the update archive and verify its SHA-256 before returning its local path."""
    staging_dir = staging_dir or os.path.join(
        os.environ.get("LOCALAPPDATA", tempfile.gettempdir()), "PrintPlanSolver", "updates"
    )
    os.makedirs(staging_dir, exist_ok=True)
    fd, temporary_path = tempfile.mkstemp(prefix="pps-update-", suffix=".part", dir=staging_dir)
    os.close(fd)
    target_path = os.path.join(staging_dir, f"PrintPlanSolver-{update['version']}.zip")
    digest = hashlib.sha256()
    try:
        with _open_update_package(update) as source, open(temporary_path, "wb") as target:
            while True:
                block = source.read(1024 * 1024)
                if not block:
                    break
                digest.update(block)
                target.write(block)
            target.flush()
            os.fsync(target.fileno())
        if digest.hexdigest() != update["sha256"]:
            raise UpdateError("Контрольна сума пакета не збігається. Оновлення скасовано.")
        os.replace(temporary_path, target_path)
        return target_path
    except OSError as exc:
        raise UpdateError(f"Не вдалося скопіювати пакет оновлення: {exc}") from exc
    finally:
        if os.path.exists(temporary_path):
            try:
                os.remove(temporary_path)
            except OSError:
                pass
