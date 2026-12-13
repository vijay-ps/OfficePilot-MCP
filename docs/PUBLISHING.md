# Publishing releases

The `Publish to PyPI` workflow uploads the wheel and source archive already attached to a published GitHub release. It uses short-lived OIDC credentials; no PyPI API token is stored in GitHub.

## One-time PyPI setup

Sign in to [PyPI publishing settings](https://pypi.org/manage/account/publishing/) and add a pending GitHub publisher with these exact values:

| Field | Value |
| --- | --- |
| PyPI project name | `office-suite-mcp` |
| Owner | `vijay-ps` |
| Repository | `Office-Suite-MCP` |
| Workflow filename | `release.yml` |
| Environment | `pypi` |

If the project already exists in your account, add the same publisher through its project publishing settings instead. Pending publishers do not reserve project names. See [PyPI's setup guide](https://docs.pypi.org/trusted-publishers/creating-a-project-through-oidc/).

## Release steps

1. Update the package version, lockfile, changelog, and documentation.
2. Run unit tests and the relevant local desktop checks; require Windows CI to pass.
3. Build the wheel and source archive with `uv build`. Inspect the archive file lists before uploading.
4. Create and publish a GitHub release with the two version-matched artifacts.
5. Run `Publish to PyPI` on `main`, supplying the published tag (for example, `v0.4.1`).
6. Verify the PyPI version and both artifact hashes before advertising the PyPI install command.

Run the workflow using the Actions UI or:

```powershell
gh workflow run release.yml --repo vijay-ps/Office-Suite-MCP --ref main -f tag=v0.4.1
```
