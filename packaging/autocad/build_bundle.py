"""Package the published AutoCAD plug-in as a manual-install ZIP."""

import argparse
from filecmp import cmp
from pathlib import Path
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
    runtime_files = {}
    for publish_dir in publish_dirs:
        for path in [*publish_dir.glob("*.dll"), *publish_dir.glob("AncadXlsx.AutoCAD.*.dll.config")]:
            previous = runtime_files.setdefault(path.name, path)
            if previous != path and not cmp(previous, path, shallow=False):
                raise ValueError(f"The two builds contain different copies of {path.name}.")

    modules = {Path(entry.attrib["ModuleName"]).name for entry in package.findall("./Components/ComponentEntry")}
    required = modules | {f"{name}.config" for name in modules} | {"AncadXlsx.Core.dll", "ClosedXML.dll"}
    if missing := required - runtime_files.keys():
        raise ValueError(f"Missing runtime files: {', '.join(sorted(missing))}")
    if {"accoremgd.dll", "acdbmgd.dll", "acmgd.dll"} & {name.lower() for name in runtime_files}:
        raise ValueError("The publish directory contains Autodesk assemblies supplied by AutoCAD.")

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
        for name, path in sorted(runtime_files.items()):
            archive.write(path, f"{bundle}/Contents/{name}")

    return archive_path


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--version", required=True)
    parser.add_argument("--publish-dir", required=True, type=Path, action="append")
    parser.add_argument("--output-dir", required=True, type=Path)
    args = parser.parse_args()
    print(build_bundle(args.version, args.publish_dir, args.output_dir))
