"""Focused tests for update manifests, package integrity, and safe installation."""
from pathlib import Path
import base64
import hashlib
import io
import json
import shutil
import sys
import tempfile
import zipfile
from unittest.mock import patch
from cryptography.hazmat.primitives import serialization
from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey


def run_all(root, tmp):
    root, tmp = Path(root), Path(tmp)
    if str(root) not in sys.path:
        sys.path.insert(0, str(root))
    tmp.mkdir(parents=True, exist_ok=True)

    from engine.processor import VERSION
    from engine.i18n_keys import available_locales
    from engine.updates import (
        GITHUB_UPDATE_MANIFEST, GITHUB_UPDATE_SIGNATURE, UpdateError, download_update,
        get_available_update, key_id, load_trusted_keys, verify_signature, version_key,
    )
    from tools.publish_update import (
        PACKAGE_DIRS, PACKAGE_FILES, build_github_release_assets, publish,
    )
    from tools.gen_update_keys import generate as generate_update_key
    from tools.sign_update import sign_bytes, sign_manifest
    from tools.verify_update import verify_release_assets
    from updater import _install, _validated_members, apply_update

    results = []
    test_key = Ed25519PrivateKey.generate()
    test_public_key = test_key.public_key().public_bytes(
        serialization.Encoding.Raw, serialization.PublicFormat.Raw
    )
    test_key_id = key_id(test_public_key)
    private_key_path = tmp / f"test-update-{test_key_id}.pem"
    private_key_path.write_bytes(test_key.private_bytes(
        serialization.Encoding.PEM,
        serialization.PrivateFormat.PKCS8,
        serialization.NoEncryption(),
    ))
    keyring_path = tmp / "test-update-keys.json"
    keyring_path.write_text(json.dumps({
        "keys": [{"id": test_key_id, "public_key": base64.b64encode(test_public_key).decode("ascii")}],
    }), encoding="utf-8")
    trusted_keys = load_trusted_keys(keyring_path)

    def safe(name, fn):
        try:
            with patch("engine.updates.load_trusted_keys", return_value=trusted_keys):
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

    def publish_signed(package_dir, share):
        return publish(package_dir, share, key_path=str(private_key_path))

    def sign_existing_manifest(manifest_path):
        manifest_bytes = manifest_path.read_bytes()
        Path(f"{manifest_path}.sig").write_bytes(sign_bytes(manifest_bytes, test_key))

    def ed25519_signature_validation():
        manifest_bytes = b'{"version":"3.10.4","sha256":"signed"}'
        signature_bytes = sign_bytes(manifest_bytes, test_key)
        valid_key = verify_signature(manifest_bytes, signature_bytes, trusted_keys)
        tampered_rejected = unknown_key_rejected = malformed_rejected = False
        try:
            verify_signature(manifest_bytes + b" ", signature_bytes, trusted_keys)
        except UpdateError:
            tampered_rejected = True
        try:
            verify_signature(manifest_bytes, signature_bytes, {})
        except UpdateError:
            unknown_key_rejected = True
        try:
            verify_signature(manifest_bytes, b"not-json", trusted_keys)
        except UpdateError:
            malformed_rejected = True
        return (
            valid_key == test_key_id and tampered_rejected and unknown_key_rejected and malformed_rejected
        ), {
            "trusted_key": valid_key,
            "tampered_rejected": tampered_rejected,
            "no_trusted_key_rejected": unknown_key_rejected,
            "malformed_signature_rejected": malformed_rejected,
        }

    safe('Ed25519 manifest signatures reject tampering and untrusted keys',
         ed25519_signature_validation)

    def offline_key_generation_is_encrypted_and_outside_repository():
        private_dir = tmp / "publisher-keys"
        keyring = tmp / "generated-keyring.json"
        key_name, generated_private, generated_public = generate_update_key(
            private_dir, "test-only-passphrase", keyring, repo_root=root
        )
        header = generated_private.read_bytes().splitlines()[0]
        keys = load_trusted_keys(keyring)
        inside_repo_rejected = False
        try:
            generate_update_key(root / "private-keys", "test-only-passphrase", keyring, repo_root=root)
        except ValueError:
            inside_repo_rejected = True
        return (
            key_name in keys and header == b"-----BEGIN ENCRYPTED PRIVATE KEY-----"
            and generated_public.is_file() and inside_repo_rejected
        ), {
            "encrypted_pem": header == b"-----BEGIN ENCRYPTED PRIVATE KEY-----",
            "public_key_registered": key_name in keys,
            "repo_path_rejected": inside_repo_rejected,
        }

    safe('offline key generation encrypts PEM and refuses repository paths',
         offline_key_generation_is_encrypted_and_outside_repository)

    def local_manifest_requires_signature():
        package_dir, share = tmp / "build-no-signature", tmp / "share-no-signature"
        build_package(package_dir)
        publish_signed(package_dir, share)
        (share / "latest.json.sig").unlink()
        rejected = False
        try:
            get_available_update("3.7.0", share / "latest.json")
        except UpdateError:
            rejected = True
        return rejected, {"unsigned_local_manifest_rejected": rejected}

    safe("local update manifests without signatures are rejected", local_manifest_requires_signature)

    def versions_and_publish():
        package_dir, share = tmp / 'build', tmp / 'share'
        build_package(package_dir)
        package_path = Path(publish_signed(package_dir, share))
        manifest_path = share / 'latest.json'
        manifest = json.loads(manifest_path.read_text(encoding='utf-8'))
        update = get_available_update('3.7.0', manifest_path)
        locale_codes = {code for _, code in available_locales()}
        legacy_manifest = dict(manifest)
        legacy_manifest.pop('summaries')
        legacy_manifest['summary'] = manifest['summaries']['uk']
        legacy_manifest['summary_en'] = manifest['summaries']['en']
        manifest_path.write_text(json.dumps(legacy_manifest), encoding='utf-8')
        sign_existing_manifest(manifest_path)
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
        package_path = Path(publish_signed(package_dir, share))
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
        signature_path = Path(sign_manifest(manifest_path, private_key_path))
        signature_bytes = signature_path.read_bytes()
        tag = f'v{VERSION}'
        api_url = 'https://api.github.com/repos/example/repo/releases/latest'
        manifest_url = f'https://github.com/example/repo/releases/download/{tag}/{GITHUB_UPDATE_MANIFEST}'
        signature_url = f'https://github.com/example/repo/releases/download/{tag}/{GITHUB_UPDATE_SIGNATURE}'
        package_url = f'https://github.com/example/repo/releases/download/{tag}/{package_path.name}'
        release = {
            'tag_name': tag,
            'draft': False,
            'prerelease': False,
            'assets': [
                {'name': GITHUB_UPDATE_MANIFEST, 'browser_download_url': manifest_url},
                {'name': GITHUB_UPDATE_SIGNATURE, 'browser_download_url': signature_url},
                {'name': package_path.name, 'browser_download_url': package_url},
            ],
        }

        def fake_urlopen(request, timeout):
            if request.full_url == api_url:
                return io.BytesIO(json.dumps(release).encode('utf-8'))
            if request.full_url == manifest_url:
                return io.BytesIO(manifest_bytes)
            if request.full_url == signature_url:
                return io.BytesIO(signature_bytes)
            if request.full_url == package_url:
                return io.BytesIO(package_bytes)
            raise AssertionError(f'Unexpected GitHub URL: {request.full_url}')

        unsigned_release = dict(release)
        unsigned_release['assets'] = [
            asset for asset in release['assets'] if asset['name'] != GITHUB_UPDATE_SIGNATURE
        ]
        release.update(unsigned_release)
        unsigned_rejected = False
        with patch('engine.updates.urlopen', side_effect=fake_urlopen):
            try:
                get_available_update('3.7.0', github_repository='example/repo')
            except UpdateError:
                unsigned_rejected = True
        release['assets'] = [
            {'name': GITHUB_UPDATE_MANIFEST, 'browser_download_url': manifest_url},
            {'name': GITHUB_UPDATE_SIGNATURE, 'browser_download_url': signature_url},
            {'name': package_path.name, 'browser_download_url': package_url},
        ]
        with patch('engine.updates.urlopen', side_effect=fake_urlopen):
            update = get_available_update('3.7.0', github_repository='example/repo')
            staged_path = Path(download_update(update, tmp / 'github-staging'))
        release_dir = tmp / 'github-release'
        release_dir.mkdir(exist_ok=True)
        manifest_path_copy = release_dir / GITHUB_UPDATE_MANIFEST
        manifest_path_copy.write_bytes(manifest_bytes)
        (release_dir / GITHUB_UPDATE_SIGNATURE).write_bytes(signature_bytes)
        (release_dir / package_path.name).write_bytes(package_bytes)
        verified_version, verified_key, verified_package = verify_release_assets(release_dir)
        (release_dir / package_path.name).write_bytes(b"tampered")
        package_tamper_rejected = False
        try:
            verify_release_assets(release_dir)
        except UpdateError:
            package_tamper_rejected = True
        return (
            update['version'] == VERSION
            and update['summaries']['uk']
            and update['summaries']['en']
            and hashlib.sha256(staged_path.read_bytes()).digest()
            == hashlib.sha256(package_bytes).digest()
            and (verified_version, verified_key, verified_package)
            == (VERSION, test_key_id, package_path.name)
            and unsigned_rejected
            and package_tamper_rejected
        ), {
            'version': update['version'],
            'hash_verified': hashlib.sha256(staged_path.read_bytes()).digest()
            == hashlib.sha256(package_bytes).digest(),
            'package': package_path.name,
            'offline_verification': verified_key,
            'unsigned_release_rejected': unsigned_rejected,
            'offline_verifier_rejects_tampered_package': package_tamper_rejected,
        }

    safe('GitHub release manifest downloads and verifies update package',
         github_release_assets_download_and_verify)

    def rejects_bad_manifest_and_package_hash():
        package_dir, share = tmp / 'build-invalid', tmp / 'share-invalid'
        build_package(package_dir)
        publish_signed(package_dir, share)
        manifest_path = share / 'latest.json'
        manifest = json.loads(manifest_path.read_text(encoding='utf-8'))
        manifest['package'] = '../outside.zip'
        manifest_path.write_text(json.dumps(manifest), encoding='utf-8')
        sign_existing_manifest(manifest_path)
        traversal_rejected = False
        try:
            get_available_update('3.7.0', manifest_path)
        except UpdateError:
            traversal_rejected = True

        manifest_path.unlink()
        publish_signed(package_dir, share)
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
        package_path = Path(publish_signed(package_dir, share))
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
