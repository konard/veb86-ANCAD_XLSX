"""Package the published AutoCAD plug-in as a manual-install ZIP."""

import argparse
from pathlib import Path
import re
import uuid
from xml.etree import ElementTree
from zipfile import ZIP_DEFLATED, ZipFile


def build_bundle(version: str, publish_dir: Path, output_dir: Path) -> Path:
    match = re.fullmatch(r"([0-9]+(?:\.[0-9]+){2,3})(?:-[A-Za-z0-9.-]+)?(?:\+[A-Za-z0-9.-]+)?", version)
    if not match:
        raise ValueError(f"Invalid release version: {version}")

    source = Path(__file__).resolve().parent
    package = ElementTree.parse(source / "PackageContents.xml").getroot()
    package.set("AppVersion", match[1])
    package.set("ProductCode", f"{{{uuid.uuid5(uuid.UUID(package.attrib['UpgradeCode']), version)}}}")
    module = package.find("./Components/ComponentEntry").attrib["ModuleName"]
    libraries = sorted(publish_dir.glob("*.dll"))
    names = {path.name for path in libraries}
    for required in (Path(module).name, "AncadXlsx.Core.dll", "ClosedXML.dll"):
        if required not in names:
            raise ValueError(f"{required} is missing from {publish_dir}")
    if {"accoremgd.dll", "acdbmgd.dll", "acmgd.dll"} & {name.lower() for name in names}:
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
        for library in libraries:
            archive.write(library, f"{bundle}/Contents/{library.name}")

    return archive_path


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--version", required=True)
    parser.add_argument("--publish-dir", required=True, type=Path)
    parser.add_argument("--output-dir", required=True, type=Path)
    args = parser.parse_args()
    print(build_bundle(args.version, args.publish_dir, args.output_dir))
