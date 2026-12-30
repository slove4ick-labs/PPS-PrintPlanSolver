# Print Plan Solver Desktop 3.10.4

This release adds cryptographic authentication for automatic updates. The application verifies the Ed25519 signature over the exact update-manifest bytes before accepting a local or GitHub update. It also verifies the update ZIP with SHA-256 before installation.

Update signing is performed offline with an encrypted private key stored outside the repository. GitHub Actions never receives the private key. Before publishing a draft release, the publisher must sign `update-manifest.json`, upload `update-manifest.json.sig`, and verify the manifest, signature, and update ZIP with `tools/verify_update.py`. An unsigned release is rejected by the updater.

The layout solver and benchmark baseline are unchanged.
