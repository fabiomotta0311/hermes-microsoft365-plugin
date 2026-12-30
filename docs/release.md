# Release procedure

This repository prepares reproducible release evidence. The current alpha
[`v0.1.0a7`](https://github.com/fabiomotta0311/hermes-microsoft365-plugin/releases/tag/v0.1.0a7)
was published on 2026-12-30 at commit `702a2e8987aceb85d8fd309b7e635f52fcb1775a`.
Its [four-configuration CI](https://github.com/fabiomotta0311/hermes-microsoft365-plugin/actions/runs/52845516098)
and [release artifacts workflow](https://github.com/fabiomotta0311/hermes-microsoft365-plugin/actions/runs/52845690595)
passed. The wheel, CycloneDX SBOM and SHA256SUMS are attached to the release. No tenant
was contacted. The catalog still pins `0.1.0a4` and every later release needs its own SHA-bump
pull request so reviewers can examine the commit range being adopted. All prior tags remain
immutable. This workflow does not sign artifacts or generate a GitHub artifact attestation.

## Before a release candidate

1. Confirm the capability registry and manifest describe only the verified surface.
2. Run the full local gates from `CONTRIBUTING.md`.
3. Review `CHANGELOG.md` and set the intended version in both `pyproject.toml` and
   `microsoft365/plugin.yaml`.
4. Regenerate `uv.lock` when a dependency changes *and after every version bump* -- the
   lock records the project version as well, so `uv lock --check` fails until it is
   regenerated. Review the resulting lockfile diff.
5. Confirm the working tree is clean except for the reviewed release commit.

## Build and verify locally

From the repository root:

```bash
rm -rf /tmp/hermes-m365-build-a /tmp/hermes-m365-build-b dist
python -m pip wheel . --no-deps --no-cache-dir --wheel-dir /tmp/hermes-m365-build-a
python -m pip wheel . --no-deps --no-cache-dir --wheel-dir /tmp/hermes-m365-build-b
sha256sum /tmp/hermes-m365-build-a/*.whl /tmp/hermes-m365-build-b/*.whl
python scripts/release_smoke.py /tmp/hermes-m365-build-a/*.whl
python scripts/generate_sbom.py --output /tmp/hermes-m365-sbom.json
```

The two wheel hashes must match. The smoke test installs the wheel into a fresh
virtual environment, then checks import, distribution
metadata, and manifest/package version agreement. The SBOM is deterministic for a
given `uv.lock` and contains the locked Python components and their recorded SHA-256
artifact hashes.

## CI evidence workflow

Run **Actions → Release artifacts → Run workflow** on the reviewed commit. The
workflow builds the wheel twice, compares hashes, runs the isolated install smoke
test, emits the lockfile-derived CycloneDX JSON, writes `SHA256SUMS`, and uploads
these files as a short-lived workflow artifact. Download and retain that evidence
with the release review if policy requires it.

The workflow's artifact upload is not a publication step. No credentials, tenant
configuration, Microsoft Graph calls, signing keys, or provenance attestations are
used. A future signing/attestation change must add an explicit trust policy and
verification instructions rather than implying provenance from this workflow.

## Catalog hand-off

A release becomes installable from the catalog only through a SHA-bump pull request to
`NousResearch/hermes-agent` that updates `plugin-catalog/microsoft365.yaml` to the tagged
commit. Open it only after:

1. **capability truth** -- the manifest matches what `register()` declares (`hermes plugins
   validate` green at the pinned commit, which is also the admission gate itself);
2. **host compatibility** -- `hermes plugins doctor` green on the pinned Hermes release;
3. **tenant status stated honestly** -- no release claims remote verification it does not have;
4. **release evidence retained** -- the wheel hashes and SBOM from the workflow above.

The tag and the catalog pull request are deliberately manual steps.
