"""Focused tests for update manifests, package integrity, and safe installation."""
from pathlib import Path
import hashlib
import io
import json
import shutil
import sys
import tempfile
import zipfile
from unittest.mock import patch


def run_all(root, tmp):
    root, tmp = Path(root), Path(tmp)
    if str(root) not in sys.path:
        sys.path.insert(0, str(root))
    tmp.mkdir(parents=True, exist_ok=True)

    from engine.processor import VERSION
    from engine.i18n_keys import available_locales
    from engine.updates import (
        GITHUB_UPDATE_MANIFEST, UpdateError, download_update, get_available_update, version_key,
    )
    from tools.publish_update import (
        PACKAGE_DIRS, PACKAGE_FILES, build_github_release_assets, publish,
    )
    from updater import _install, _validated_members, apply_update

    results = []

    def safe(name, fn):
        try:
            ok, detail = fn()
        except Exception as exc:
            ok, detail = False, f'{type(exc).__name__}: {exc}'
        results.append(('auto-update', name, bool(ok), str(detail)[:400]))

    def disabled_when_manifest_is_empty():
        from engine.processor import default_settings
        disabled = get_available_update(VERSION, "")
        defaults = default_settings()
        return (
            disabled is None
            and defaults.get('updates', {}).get('manifest_path') == ""
            and defaults.get('updates', {}).get('github_repository') == ""
        ), {'disabled': disabled is None, 'default_manifest': defaults.get('updates', {}).get('manifest_path')}

    safe('empty manifest disables updates', disabled_when_manifest_is_empty)

    def build_package(package_dir):
        package_dir.mkdir(parents=True, exist_ok=True)
        for name in PACKAGE_FILES:
            (package_dir / name).write_bytes((name + '-new').encode('utf-8'))
        for folder in PACKAGE_DIRS:
            path = package_dir / folder
            path.mkdir(parents=True, exist_ok=True)
            (path / ('uk.json' if folder == 'locales' else 'runtime.bin')).write_bytes(b'new')

    def versions_and_publish():
        package_dir, share = tmp / 'build', tmp / 'share'
        build_package(package_dir)
        package_path = Path(publish(package_dir, share))
        manifest_path = share / 'latest.json'
        manifest = json.loads(manifest_path.read_text(encoding='utf-8'))
        update = get_available_update('3.7.0', manifest_path)
        locale_codes = {code for _, code in available_locales()}
        legacy_manifest = dict(manifest)
        legacy_manifest.pop('summaries')
        legacy_manifest['summary'] = manifest['summaries']['uk']
        legacy_manifest['summary_en'] = manifest['summaries']['en']
        manifest_path.write_text(json.dumps(legacy_manifest), encoding='utf-8')
        legacy_update = get_available_update('3.7.0', manifest_path)
        ok = (
            version_key('3.10.0') > version_key('3.8.0')
            and manifest['version'] == VERSION
            and set(manifest['summaries']) == locale_codes
            and all(manifest['summaries'].values())
            and package_path.is_file()
            and update is not None
            and update['version'] == VERSION
            and legacy_update['summaries'] == {
                'uk': legacy_manifest['summary'],
                'en': legacy_manifest['summary_en'],
            }
            and get_available_update(VERSION, manifest_path) is None
        )
        return ok, {'published': manifest['version'], 'package': package_path.name,
                    'locales': sorted(locale_codes), 'legacy_manifest': legacy_update is not None}

    safe('version comparison and localized release manifest', versions_and_publish)

    def verified_download_and_user_data_exclusion():
        package_dir, share, staging = tmp / 'build-download', tmp / 'share-download', tmp / 'staging'
        build_package(package_dir)
        package_path = Path(publish(package_dir, share))
        update = get_available_update('3.7.0', share / 'latest.json')
        staged_path = Path(download_update(update, staging))
        with zipfile.ZipFile(staged_path) as archive:
            names = set(archive.namelist())
        safe_names = (
            'settings.json' not in names and 'input/' not in names and 'output/' not in names
            and any(name.startswith('_internal/') for name in names)
            and any(name.startswith('locales/') for name in names)
            and any(name.startswith('third_party_licenses/') for name in names)
            and 'LICENSE' in names and 'NOTICE' in names
        )
        digest_matches = hashlib.sha256(package_path.read_bytes()).digest() == hashlib.sha256(
            staged_path.read_bytes()
        ).digest()
        return digest_matches and safe_names, {'digest_matches': digest_matches, 'entries': len(names)}

    safe('download verifies SHA-256 and excludes user data', verified_download_and_user_data_exclusion)

    def github_release_assets_download_and_verify():
        package_dir, release_dir = tmp / 'build-github', tmp / 'github-release'
        build_package(package_dir)
        manifest_path, package_path = (
            Path(path) for path in build_github_release_assets(package_dir, release_dir, VERSION)
        )
        manifest_bytes = manifest_path.read_bytes()
        package_bytes = package_path.read_bytes()
        tag = f'v{VERSION}'
        api_url = 'https://api.github.com/repos/example/repo/releases/latest'
        manifest_url = f'https://github.com/example/repo/releases/download/{tag}/{GITHUB_UPDATE_MANIFEST}'
        package_url = f'https://github.com/example/repo/releases/download/{tag}/{package_path.name}'
        release = {
            'tag_name': tag,
            'draft': False,
            'prerelease': False,
            'assets': [
                {'name': GITHUB_UPDATE_MANIFEST, 'browser_download_url': manifest_url},
                {'name': package_path.name, 'browser_download_url': package_url},
            ],
        }

        def fake_urlopen(request, timeout):
            if request.full_url == api_url:
                return io.BytesIO(json.dumps(release).encode('utf-8'))
            if request.full_url == manifest_url:
                return io.BytesIO(manifest_bytes)
            if request.full_url == package_url:
                return io.BytesIO(package_bytes)
            raise AssertionError(f'Unexpected GitHub URL: {request.full_url}')

        with patch('engine.updates.urlopen', side_effect=fake_urlopen):
            update = get_available_update('3.7.0', github_repository='example/repo')
            staged_path = Path(download_update(update, tmp / 'github-staging'))
        return (
            update['version'] == VERSION
            and update['summaries']['uk']
            and update['summaries']['en']
            and hashlib.sha256(staged_path.read_bytes()).digest()
            == hashlib.sha256(package_bytes).digest()
        ), {
            'version': update['version'],
            'hash_verified': hashlib.sha256(staged_path.read_bytes()).digest()
            == hashlib.sha256(package_bytes).digest(),
            'package': package_path.name,
        }

    safe('GitHub release manifest downloads and verifies update package',
         github_release_assets_download_and_verify)

    def rejects_bad_manifest_and_package_hash():
        package_dir, share = tmp / 'build-invalid', tmp / 'share-invalid'
        build_package(package_dir)
        publish(package_dir, share)
        manifest_path = share / 'latest.json'
        manifest = json.loads(manifest_path.read_text(encoding='utf-8'))
        manifest['package'] = '../outside.zip'
        manifest_path.write_text(json.dumps(manifest), encoding='utf-8')
        traversal_rejected = False
        try:
            get_available_update('3.7.0', manifest_path)
        except UpdateError:
            traversal_rejected = True

        manifest_path.unlink()
        publish(package_dir, share)
        update = get_available_update('3.7.0', manifest_path)
        update['sha256'] = '0' * 64
        hash_rejected = False
        try:
            download_update(update, tmp / 'bad-staging')
        except UpdateError:
            hash_rejected = True
        return traversal_rejected and hash_rejected, {
            'path_traversal_rejected': traversal_rejected,
            'bad_hash_rejected': hash_rejected,
        }

    safe('manifest path traversal and package hash mismatches are rejected',
         rejects_bad_manifest_and_package_hash)

    def rejects_unsafe_archives():
        unsafe_path = tmp / 'unsafe.zip'
        with zipfile.ZipFile(unsafe_path, 'w') as archive:
            archive.writestr('../outside.txt', 'unsafe')
        traversal_rejected = False
        with zipfile.ZipFile(unsafe_path) as archive:
            try:
                _validated_members(archive)
            except ValueError:
                traversal_rejected = True

        unexpected_path = tmp / 'unexpected.zip'
        with zipfile.ZipFile(unexpected_path, 'w') as archive:
            archive.writestr('settings.json', '{}')
        unexpected_rejected = False
        with zipfile.ZipFile(unexpected_path) as archive:
            try:
                _validated_members(archive)
            except ValueError:
                unexpected_rejected = True
        return traversal_rejected and unexpected_rejected, {
            'traversal_rejected': traversal_rejected,
            'unexpected_file_rejected': unexpected_rejected,
        }

    safe('updater rejects traversal and unexpected archive members', rejects_unsafe_archives)

    def applies_update_and_preserves_user_files():
        package_dir, share = tmp / 'build-apply', tmp / 'share-apply'
        install_dir = tmp / 'install'
        build_package(package_dir)
        package_path = Path(publish(package_dir, share))
        manifest = json.loads((share / 'latest.json').read_text(encoding='utf-8'))
        install_dir.mkdir()
        for name in PACKAGE_FILES:
            (install_dir / name).write_bytes((name + '-old').encode('utf-8'))
        for folder in PACKAGE_DIRS:
            path = install_dir / folder
            path.mkdir()
            (path / 'old.bin').write_bytes(b'old')
        (install_dir / 'settings.json').write_text('{"keep": true}', encoding='utf-8')
        (install_dir / 'templates').mkdir()
        (install_dir / 'templates' / 'makeready_norms.xlsx').write_bytes(b'user norms')
        (install_dir / 'output').mkdir()
        (install_dir / 'output' / 'result.xlsx').write_bytes(b'user result')
        launch_path = install_dir / 'PrintPlanSolver.exe'

        with patch('updater.wait_for_process'), patch('updater.subprocess.Popen') as launch:
            apply_update(1234, install_dir, package_path, manifest['sha256'], launch_path)

        preserved = (
            (install_dir / 'settings.json').read_text(encoding='utf-8') == '{"keep": true}'
            and (install_dir / 'templates' / 'makeready_norms.xlsx').read_bytes() == b'user norms'
            and (install_dir / 'output' / 'result.xlsx').read_bytes() == b'user result'
        )
        installed = (
            (install_dir / 'PrintPlanSolver.exe').read_bytes() == b'PrintPlanSolver.exe-new'
            and (install_dir / '_internal' / 'runtime.bin').read_bytes() == b'new'
            and (install_dir / 'locales' / 'uk.json').read_bytes() == b'new'
            and (install_dir / 'third_party_licenses' / 'runtime.bin').read_bytes() == b'new'
            and (install_dir / 'LICENSE').read_bytes() == b'LICENSE-new'
            and (install_dir / 'NOTICE').read_bytes() == b'NOTICE-new'
        )
        backups = list(install_dir.glob('.pps-update-backup-*'))
        return preserved and installed and launch.called and bool(backups), {
            'user_files_preserved': preserved,
            'new_runtime_installed': installed,
            'relaunch_requested': launch.called,
        }

    safe('verified update installs atomically and preserves user data',
         applies_update_and_preserves_user_files)

    return results


if __name__ == '__main__':
    root = Path(__file__).resolve().parents[1]
    temp = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(tempfile.mkdtemp(prefix='pps_update_test_'))
    try:
        results = run_all(root, temp)
    finally:
        if len(sys.argv) <= 1:
            shutil.rmtree(temp, ignore_errors=True)
    failures = [row for row in results if not row[2]]
    for _, name, ok, detail in results:
        print(('OK      ' if ok else 'ПОМИЛКА ') + name + ('' if ok else ' | ' + detail))
    print(f'Усього: {len(results)}, OK: {len(results) - len(failures)}, ПОМИЛКА: {len(failures)}')
    sys.exit(1 if failures else 0)
