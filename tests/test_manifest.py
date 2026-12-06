import importlib.metadata as md
import json
import tomllib
from pathlib import Path
from urllib.parse import unquote, urlparse

import pytest
import yaml
from packaging.version import Version

MANIFEST_DISTRIBUTION = "hermes-microsoft365-plugin"


def _manifest_version() -> str:
    manifest = yaml.safe_load(Path("microsoft365/plugin.yaml").read_text(encoding="utf-8"))
    return manifest["version"]


def _declared_package_version() -> str:
    project = tomllib.loads(Path("pyproject.toml").read_text(encoding="utf-8"))["project"]
    return project["version"]


def _package_dependencies() -> list[str]:
    project = tomllib.loads(Path("pyproject.toml").read_text(encoding="utf-8"))["project"]
    return list(project["dependencies"])


def _manifest_dependencies() -> list[str]:
    manifest = yaml.safe_load(Path("microsoft365/plugin.yaml").read_text(encoding="utf-8"))
    return list(manifest["python_dependencies"])


def _installed_distribution_is_this_checkout(distribution: md.Distribution) -> bool:
    direct_url = distribution.read_text("direct_url.json")
    if not direct_url:
        return False
    try:
        source_url = json.loads(direct_url)["url"]
        source_path = Path(unquote(urlparse(source_url).path)).resolve()
    except (KeyError, TypeError, ValueError):
        return False
    return source_path == Path.cwd().resolve()


def test_manifest_is_standalone_complete_and_secret_safe():
    manifest = yaml.safe_load(Path("microsoft365/plugin.yaml").read_text(encoding="utf-8"))

    assert manifest["kind"] == "standalone"
    assert manifest["provides_tools"] == [
        "microsoft365_preflight",
        "microsoft365_outlook",
        "microsoft365_sharepoint",
        "microsoft365_onedrive",
        "microsoft365_calendar",
        "microsoft365_teams",
        "microsoft365_todo",
        "microsoft365_planner",
    ]
    assert manifest["provides_hooks"] == ["pre_tool_call"]
    assert manifest["requires_env"] == [{
        "name": "MICROSOFT365_CLIENT_SECRET",
        "description": "Microsoft Entra application client secret",
        "url": "https://entra.microsoft.com/",
        "secret": True,
    }]
    assert "client_secret" not in manifest["config_schema"]
    assert manifest["python_dependencies"][0] == "msgraph-sdk==1.64.0"


def test_manifest_tools_match_registration_without_capability_configuration():
    from microsoft365 import register

    class RecordingContext:
        def __init__(self):
            self.config = {}
            self.tools = set()

        def get_config(self, key, default=None):
            return self.config.get(key, default)

        def register_tool(self, name, **kwargs):
            self.tools.add(name)

        def register_hook(self, name, callback):
            pass

    context = RecordingContext()
    register(context)
    manifest = yaml.safe_load(Path("microsoft365/plugin.yaml").read_text(encoding="utf-8"))

    assert context.tools == {"microsoft365_preflight"}
    assert context.tools <= set(manifest["provides_tools"])


def test_manifest_declares_the_union_of_default_and_maximum_registrations():
    from microsoft365 import register
    from microsoft365.contract import OPERATIONS

    class RecordingContext:
        def __init__(self, config):
            self.config = config
            self.tools = set()

        def get_config(self, key, default=None):
            return self.config.get(key, default)

        def register_tool(self, name, **kwargs):
            self.tools.add(name)

        def register_hook(self, name, callback):
            pass

    default = RecordingContext({})
    register(default)
    maximum = RecordingContext({"capabilities": {service: True for service in OPERATIONS}})
    register(maximum)
    manifest = yaml.safe_load(Path("microsoft365/plugin.yaml").read_text(encoding="utf-8"))

    assert default.tools == {"microsoft365_preflight"}
    assert maximum.tools == set(manifest["provides_tools"])
    assert maximum.tools - default.tools == {
        "microsoft365_outlook",
        "microsoft365_sharepoint",
        "microsoft365_onedrive",
        "microsoft365_calendar",
        "microsoft365_teams",
        "microsoft365_todo",
        "microsoft365_planner",
    }


def test_manifest_dependency_pins_match_the_package_dependencies():
    """The manifest and the package must declare the same runtime dependencies.

    The manifest is what the host reads to install the plugin's runtime
    dependencies, and ``pyproject.toml`` is what the wheel is built from. When the two
    disagree, the plugin is installed with one set of pins and shipped with another --
    a drift that no version-pinning assertion catches, because each file is correct on
    its own. Asserting the *relationship* rather than a literal version is what makes
    the class of drift fail: the next bump has to move both files together.
    """
    package = _package_dependencies()
    manifest = _manifest_dependencies()

    assert set(manifest) == set(package), (
        "microsoft365/plugin.yaml and pyproject.toml declare different runtime "
        f"dependencies; manifest-only={sorted(set(manifest) - set(package))}, "
        f"package-only={sorted(set(package) - set(manifest))}"
    )


def test_declared_versions_agree_with_package_metadata():
    declared = _declared_package_version()
    wheel = str(Version(declared))

    # The wheel records the PEP 440 canonical spelling of the project version. Equal-looking
    # spellings (``0.1.0-alpha.1`` vs ``0.1.0a1``) would still leave the installed metadata and
    # the manifest disagreeing, so the declaration itself must already be canonical.
    assert wheel == declared, (
        f"pyproject version {declared!r} is not the PEP 440 canonical form ({wheel!r}) "
        "that the built wheel records"
    )
    assert _manifest_version() == wheel


def test_manifest_version_matches_installed_distribution_metadata():
    try:
        installed = md.version(MANIFEST_DISTRIBUTION)
    except md.PackageNotFoundError:
        pytest.skip(f"{MANIFEST_DISTRIBUTION} is not installed in this environment")
    if not _installed_distribution_is_this_checkout(installed_distribution := md.distribution(MANIFEST_DISTRIBUTION)):
        pytest.skip("installed distribution is not linked to this checkout")

    assert _manifest_version() == installed_distribution.version


def test_ci_runs_the_real_plugin_validator_not_a_module_without_an_entry_point():
    """The catalog admission gate runs `hermes plugins validate`; this repository must too.

    `python -m hermes_cli.plugin_validate` imports a module that has no ``__main__`` block, so
    it exits 0 without validating the manifest or the declared-vs-registered capabilities. A CI
    step built on it reports success while checking nothing -- which is what this repository's
    workflow did until the admission gate surfaced it. The guard below fails on any line that
    *invokes* that module, while still allowing prose about why it must not be used.
    """
    workflow = (Path(".github") / "workflows" / "ci.yml").read_text(encoding="utf-8")
    contributing = Path("CONTRIBUTING.md").read_text(encoding="utf-8")

    invocations = [
        line.strip()
        for text in (workflow, contributing)
        for line in text.splitlines()
        if line.strip().startswith("python -m hermes_cli.plugin_validate")
    ]
    assert not invocations, invocations
    assert "hermes plugins validate" in workflow
    assert "hermes plugins validate" in contributing
