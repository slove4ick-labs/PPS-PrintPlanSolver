"""Generate an Ed25519 update-signing key offline; keep the encrypted PEM outside the repository."""
import argparse
import base64
import getpass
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

KEYS_FILE = ROOT / "engine" / "update_keys.json"


def _inside(path, root):
    path = os.path.normcase(os.path.realpath(path))
    root = os.path.normcase(os.path.realpath(root))
    try:
        return os.path.commonpath((path, root)) == root
    except ValueError:
        return False


def _write_atomic(path, data):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, temporary = tempfile.mkstemp(prefix=f".{path.name}-", suffix=".tmp", dir=path.parent)
    try:
        with os.fdopen(fd, "wb") as stream:
            stream.write(data)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temporary, path)
    finally:
        if os.path.exists(temporary):
            os.remove(temporary)


def register_public_key(public_key, keys_file=KEYS_FILE, comment=""):
    keys_file = Path(keys_file)
    if keys_file.is_file():
        with keys_file.open("r", encoding="utf-8-sig") as stream:
            keyring = json.load(stream)
    else:
        keyring = {"keys": []}
    if not isinstance(keyring, dict) or not isinstance(keyring.get("keys"), list):
        raise ValueError(f"Invalid trusted-key file: {keys_file}")

    key_name = updates.key_id(public_key)
    encoded_key = base64.b64encode(public_key).decode("ascii")
    for entry in keyring["keys"]:
        if not isinstance(entry, dict):
            raise ValueError(f"Invalid trusted-key entry in {keys_file}")
        if entry.get("id") == key_name:
            if entry.get("public_key") != encoded_key:
                raise ValueError(f"Key ID collision in {keys_file}: {key_name}")
            return key_name

    keyring["keys"].append({"id": key_name, "public_key": encoded_key, "comment": comment})
    _write_atomic(keys_file, (json.dumps(keyring, ensure_ascii=False, indent=2) + "\n").encode("utf-8"))
    return key_name


def generate(private_dir, passphrase, keys_file=KEYS_FILE, repo_root=ROOT, comment="Print Plan Solver publisher"):
    if not isinstance(passphrase, str) or not passphrase:
        raise ValueError("A non-empty passphrase is required for the private key")
    if _inside(private_dir, repo_root):
        raise ValueError("The private-key directory must be outside the source repository")

    private_dir = Path(private_dir).resolve()
    private_dir.mkdir(parents=True, exist_ok=True)
    key = Ed25519PrivateKey.generate()
    public_key = key.public_key().public_bytes(
        serialization.Encoding.Raw,
        serialization.PublicFormat.Raw,
    )
    key_name = updates.key_id(public_key)
    private_path = private_dir / f"printplansolver-update-{key_name}.pem"
    public_path = private_dir / f"printplansolver-update-{key_name}.pub"
    if private_path.exists() or public_path.exists():
        raise FileExistsError(f"Key files already exist for key ID {key_name}")

    encrypted_pem = key.private_bytes(
        serialization.Encoding.PEM,
        serialization.PrivateFormat.PKCS8,
        serialization.BestAvailableEncryption(passphrase.encode("utf-8")),
    )
    fd = os.open(private_path, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
    with os.fdopen(fd, "wb") as stream:
        stream.write(encrypted_pem)
        stream.flush()
        os.fsync(stream.fileno())
    try:
        fd = os.open(public_path, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
        with os.fdopen(fd, "w", encoding="ascii", newline="\n") as stream:
            stream.write(base64.b64encode(public_key).decode("ascii") + "\n")
            stream.flush()
            os.fsync(stream.fileno())
        register_public_key(public_key, keys_file, comment)
    except Exception as exc:
        raise RuntimeError(
            f"Private key was created at {private_path}, but key registration failed: {exc}"
        ) from exc
    return key_name, private_path, public_path


def _get_passphrase(env_name):
    if env_name:
        passphrase = os.environ.get(env_name)
        if not passphrase:
            raise ValueError(f"Environment variable {env_name} is empty")
        return passphrase
    first = getpass.getpass("New private-key passphrase: ")
    second = getpass.getpass("Repeat private-key passphrase: ")
    if not first or first != second:
        raise ValueError("Passphrases must be non-empty and match")
    return first


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--private-dir", required=True, help="directory outside the repository for the encrypted PEM")
    parser.add_argument("--passphrase-env", help="read the passphrase from this environment variable; otherwise prompt")
    parser.add_argument("--keys-file", default=str(KEYS_FILE), help="trusted public-key ring to append to")
    parser.add_argument("--comment", default="Print Plan Solver publisher")
    args = parser.parse_args(argv)
    try:
        passphrase = _get_passphrase(args.passphrase_env)
        key_name, private_path, public_path = generate(
            args.private_dir, passphrase, args.keys_file, comment=args.comment
        )
    except (OSError, ValueError, TypeError, RuntimeError) as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 1
    print(f"Registered Ed25519 public key {key_name} in {args.keys_file}.")
    print(f"Encrypted private key: {private_path}")
    print(f"Public-key backup: {public_path}")
    print("Keep the private PEM and its passphrase separate; never commit or release them.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
