"""Package the published AutoCAD plug-in as a manual-install ZIP."""

import argparse
from filecmp import cmp
from pathlib import Path, PurePosixPath
import re
import uuid
from xml.etree import ElementTree
from zipfile import ZIP_DEFLATED, ZipFile


def build_bundle(version: str, publish_dirs: list[Path], output_dir: Path) -> Path:
    match = re.fullmatch(r"([0-9]+(?:\.[0-9]+){0,3})(?:-[A-Za-z0-9.-]+)?(?:\+[A-Za-z0-9.-]+)?", version)
    if not match:
        raise ValueError(f"Invalid release version: {version}")

    source = Path(__file__).resolve().parent
    package = ElementTree.parse(source / "PackageContents.xml").getroot()
    app_version = match[1] if "." in match[1] else f"{match[1]}.0"
    package.set("AppVersion", app_version)
    package.set("ProductCode", f"{{{uuid.uuid5(uuid.UUID(package.attrib['UpgradeCode']), version)}}}")
    locations = (PurePosixPath(entry.attrib["ModuleName"]) for entry in package.findall("./Components/ComponentEntry"))
    modules = {module.name: module for module in locations}
    installed_modules = set()
    runtime_files = {}
    host_assemblies = {"accoremgd.dll", "acdbmgd.dll", "acmgd.dll"}
    for publish_dir in publish_dirs:
        published_modules = [module for name, module in modules.items() if (publish_dir / name).is_file()]
        if len(published_modules) != 1:
            raise ValueError(f"Expected one AutoCAD module in {publish_dir}.")
        module = published_modules[0]
        installed_modules.add(module.name)
        required = {module.name, "AncadXlsx.Core.dll", "ClosedXML.dll"}
        if module.parent == PurePosixPath("Contents"):
            required.add(f"{module.name}.config")
        else:
            required.add(f"{module.stem}.deps.json")
        for path in [*publish_dir.glob("*.dll"), *(publish_dir / name for name in sorted(required) if not name.endswith(".dll"))]:
            if path.name.lower() in host_assemblies:
                raise ValueError(f"{path.name} is supplied by AutoCAD.")
            if not path.is_file():
                raise ValueError(f"Missing runtime file: {path}.")
            member = module.with_name(path.name)
            previous = runtime_files.setdefault(member, path)
            if previous != path and not cmp(previous, path, shallow=False):
                raise ValueError(f"The builds contain different copies of {member}.")
            required.discard(path.name)
        if required:
            raise ValueError(f"Missing runtime files from {publish_dir}: {', '.join(sorted(required))}.")

    if missing := modules.keys() - installed_modules:
        raise ValueError(f"Missing AutoCAD builds: {', '.join(sorted(missing))}.")

    output_dir.mkdir(parents=True, exist_ok=True)
    archive_path = output_dir / f"ANCAD_XLSX-manual-install-v{version}.zip"
    bundle = "ANCAD_XLSX.bundle"
    with ZipFile(archive_path, "w", compression=ZIP_DEFLATED) as archive:
        archive.write(source / "INSTALL.md", "INSTALL.md")
        archive.write(source.parents[1] / "LICENSE", f"{bundle}/LICENSE")
        for notice in sorted((source / "licenses").iterdir()):
            archive.write(notice, f"{bundle}/licenses/{notice.name}")
        archive.writestr(
            f"{bundle}/PackageContents.xml",
            ElementTree.tostring(package, encoding="utf-8", xml_declaration=True),
        )
        for member, path in sorted(runtime_files.items()):
            archive.write(path, f"{bundle}/{member}")

    return archive_path


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--version", required=True)
    parser.add_argument("--publish-dir", required=True, type=Path, action="append")
    parser.add_argument("--output-dir", required=True, type=Path)
    args = parser.parse_args()
    print(build_bundle(args.version, args.publish_dir, args.output_dir))
