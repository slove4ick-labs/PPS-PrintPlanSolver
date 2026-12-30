"""Sign a GitHub update manifest offline with an Ed25519 private key outside the repository."""
import argparse
import base64
import getpass
import hashlib
import json
import os
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from cryptography.hazmat.primitives import serialization
from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey

from engine import updates


def _sha256_file(path):
    digest = hashlib.sha256()
    with open(path, "rb") as stream:
        while True:
            block = stream.read(1024 * 1024)
            if not block:
                break
            digest.update(block)
    return digest.hexdigest()


def _inside(path, root):
    path = os.path.normcase(os.path.realpath(path))
    root = os.path.normcase(os.path.realpath(root))
    try:
        return os.path.commonpath((path, root)) == root
    except ValueError:
        return False


def load_private_key(path, passphrase=None, repo_root=ROOT):
    if _inside(path, repo_root):
        raise ValueError("The private key must be stored outside the source repository")
    with open(path, "rb") as stream:
        key = serialization.load_pem_private_key(
            stream.read(),
            password=passphrase.encode("utf-8") if passphrase else None,
        )
    if not isinstance(key, Ed25519PrivateKey):
        raise ValueError("The signing key is not Ed25519")
    return key


def sign_bytes(data, key):
    public_key = key.public_key().public_bytes(
        serialization.Encoding.Raw,
        serialization.PublicFormat.Raw,
    )
    signature = {
        "format": 1,
        "key_id": updates.key_id(public_key),
        "signature": base64.b64encode(key.sign(data)).decode("ascii"),
    }
    return (json.dumps(signature, indent=2) + "\n").encode("ascii")


def sign_manifest(manifest_path, key_path, passphrase=None, repo_root=ROOT):
    manifest_path = Path(manifest_path).resolve()
    manifest_bytes = manifest_path.read_bytes()
    try:
        manifest = json.loads(manifest_bytes.decode("utf-8-sig"))
    except (UnicodeDecodeError, ValueError) as exc:
        raise ValueError(f"Invalid update manifest: {exc}") from exc
    update = updates._validate_manifest(manifest)
    expected_package = f"PrintPlanSolver-{update['version']}-update.zip"
    if update["package"] != expected_package:
        raise ValueError(f"Unexpected update package name: {update['package']}")
    package_path = Path(updates._package_path(str(manifest_path), update["package"]))
    digest = _sha256_file(package_path)
    if digest != update["sha256"]:
        raise ValueError("Update package SHA-256 does not match the manifest")

    key = load_private_key(key_path, passphrase, repo_root)
    public_key = key.public_key().public_bytes(
        serialization.Encoding.Raw,
        serialization.PublicFormat.Raw,
    )
    key_name = updates.key_id(public_key)
    trusted_keys = updates.load_trusted_keys()
    if trusted_keys.get(key_name) != public_key:
        raise ValueError(f"Public key {key_name} is not in engine/update_keys.json")
    signature_bytes = sign_bytes(manifest_bytes, key)
    updates.verify_signature(manifest_bytes, signature_bytes, trusted_keys)

    output_path = Path(f"{manifest_path}.sig")
    fd, temporary = tempfile.mkstemp(prefix=f".{output_path.name}-", suffix=".tmp", dir=output_path.parent)
    try:
        with os.fdopen(fd, "wb") as stream:
            stream.write(signature_bytes)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temporary, output_path)
    finally:
        if os.path.exists(temporary):
            os.remove(temporary)
    return output_path


def _get_passphrase(env_name):
    if env_name:
        passphrase = os.environ.get(env_name)
        if not passphrase:
            raise ValueError(f"Environment variable {env_name} is empty")
        return passphrase
    passphrase = getpass.getpass("Private-key passphrase: ")
    if not passphrase:
        raise ValueError("A non-empty private-key passphrase is required")
    return passphrase


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("manifest", help="downloaded update-manifest.json")
    parser.add_argument("--key", required=True, help="encrypted Ed25519 private PEM outside the repository")
    parser.add_argument("--passphrase-env", help="read the passphrase from this environment variable; otherwise prompt")
    args = parser.parse_args(argv)
    try:
        signature_path = sign_manifest(args.manifest, args.key, _get_passphrase(args.passphrase_env))
    except (OSError, ValueError, TypeError, updates.UpdateError) as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 1
    print(f"Signed update manifest: {signature_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
