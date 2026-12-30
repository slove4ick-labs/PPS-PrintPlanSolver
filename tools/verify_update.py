"""Verify an offline update release directory using the application's trusted Ed25519 keys."""
import argparse
import hashlib
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from engine import updates


def verify_release_assets(directory):
    directory = Path(directory).resolve()
    manifest_path = directory / updates.GITHUB_UPDATE_MANIFEST
    signature_path = directory / updates.GITHUB_UPDATE_SIGNATURE
    manifest_bytes = manifest_path.read_bytes()
    signature_bytes = signature_path.read_bytes()
    key_name = updates.verify_signature(manifest_bytes, signature_bytes)
    try:
        manifest = json.loads(manifest_bytes.decode("utf-8-sig"))
    except (UnicodeDecodeError, ValueError) as exc:
        raise updates.UpdateError(f"Invalid signed update manifest: {exc}") from exc
    update = updates._validate_manifest(manifest)
    expected_package = f"PrintPlanSolver-{update['version']}-update.zip"
    if update["package"] != expected_package:
        raise updates.UpdateError(f"Unexpected update package name: {update['package']}")
    package_path = Path(updates._package_path(str(manifest_path), update["package"]))
    digest = _sha256_file(package_path)
    if digest != update["sha256"]:
        raise updates.UpdateError("Update package SHA-256 does not match the signed manifest")
    return update["version"], key_name, package_path.name


def _sha256_file(path):
    digest = hashlib.sha256()
    with open(path, "rb") as stream:
        while True:
            block = stream.read(1024 * 1024)
            if not block:
                break
            digest.update(block)
    return digest.hexdigest()


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", help="folder containing the update ZIP, manifest, and .sig")
    args = parser.parse_args(argv)
    try:
        version, key_name, package = verify_release_assets(args.directory)
    except (OSError, ValueError, TypeError, updates.UpdateError) as exc:
        print(f"FAIL: {exc}")
        return 1
    print(f"PASS: version {version}, Ed25519 key {key_name}, SHA-256 verified for {package}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
