"""Keep package metadata, the CLI version and the README's release pins in sync for patch releases."""

import re
from pathlib import Path

# A README hook (`rev: vX.Y.Z`) or Action (`omertekin2002/Pilcrow@vX.Y.Z`) pin. The tag runs
# to the next space, quote or backtick, so a pin naming another release is never a partial match.
README_PIN = re.compile(r"(rev: |omertekin2002/Pilcrow@)v([^\s\"'`]+)")


def bump_version(root: Path) -> str:
    metadata_path = root / "pyproject.toml"
    module_path = root / "src/pilcrow/__init__.py"
    readme_path = root / "README.md"
    metadata = metadata_path.read_text(encoding="utf-8")
    module = module_path.read_text(encoding="utf-8")
    readme = readme_path.read_text(encoding="utf-8")
    versions = re.findall(r'^version = "([^"]+)"$', metadata, flags=re.MULTILINE)
    if len(versions) != 1:
        raise ValueError("Expected one package version declaration")
    current = versions[0]
    if not re.fullmatch(r"\d+\.\d+\.\d+", current):
        raise ValueError(f"Expected a stable major.minor.patch version, got {current!r}")

    major, minor, patch = map(int, current.split("."))
    version = f"{major}.{minor}.{patch + 1}"
    metadata, metadata_count = re.subn(
        rf'^version = "{re.escape(current)}"$',
        f'version = "{version}"', metadata, flags=re.MULTILINE,
    )
    module, module_count = re.subn(
        rf'^__version__ = "{re.escape(current)}"$',
        f'__version__ = "{version}"', module, flags=re.MULTILINE,
    )
    if metadata_count != 1 or module_count != 1:
        raise ValueError("Expected one matching version declaration in each file")

    pins = {match.group(2) for match in README_PIN.finditer(readme)}
    if not pins:
        raise ValueError("Expected README.md to pin a release in its hook and Action snippets")
    if pins != {current}:
        others = ", ".join(sorted(f"v{pin}" for pin in pins - {current}))
        raise ValueError(f"Expected every README.md pin to name v{current}, found {others}")
    readme = README_PIN.sub(lambda match: f"{match.group(1)}v{version}", readme)

    metadata_path.write_text(metadata, encoding="utf-8")
    module_path.write_text(module, encoding="utf-8")
    readme_path.write_text(readme, encoding="utf-8")
    return version


if __name__ == "__main__":
    print(bump_version(Path(__file__).resolve().parents[1]))
