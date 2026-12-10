"""Build deterministic MSI components from the verified Windows release manifest."""
import hashlib
import json
import sys
import uuid
from pathlib import Path
import xml.etree.ElementTree as ET

UPGRADE_CODE = uuid.UUID("672baec6-ce6f-4ebb-b6b0-c8f93be89aba")


def identity(kind, path):
    return uuid.uuid5(UPGRADE_CODE, kind + ":" + path.casefold())


def main(source, destination, wix_source, jsc_notices):
    release = json.loads((source / "release.json").read_text("utf-8-sig"))
    wix = ET.Element("Wix", xmlns="http://wixtoolset.org/schemas/v4/wxs")
    fragment = ET.SubElement(wix, "Fragment")
    directories = {"": ET.SubElement(fragment, "DirectoryRef", Id="INSTALLFOLDER")}
    groups = {name: ET.SubElement(fragment, "ComponentGroup", Id=name) for name in ["DesktopFiles", "CliFiles"]}
    cli_files = {"bin/quickxl-cli.exe", "bin/quickexcel-scripts.vsix"}
    installer_notices = {
        Path("JSC-Licenses/JSC-CORRESPONDING-SOURCE.zip"): jsc_notices / "JSC-SOURCE.txt",
        Path("JSC-Licenses/JSC-REBUILD.txt"): jsc_notices / "JSC-REBUILD.txt",
        Path("JSC-Licenses/JSC-THIRD-PARTY-NOTICES.txt"): jsc_notices / "JSC-THIRD-PARTY-NOTICES.txt",
    }
    for item in release["files"]:
        path = Path(item["path"])
        file = (source / path).resolve()
        if not file.is_relative_to(source) or not file.is_file():
            raise ValueError(f"Invalid manifest path: {path}")
        with file.open("rb") as stream:
            if file.stat().st_size != item["size"] or hashlib.file_digest(stream, "sha256").hexdigest() != item["sha256"].lower():
                raise ValueError(f"Payload mismatch: {path}")
        if path in installer_notices:
            file = installer_notices.pop(path)
            path = path.with_name(file.name)
        elif path.name.casefold() == "jsc-corresponding-source.zip":
            raise ValueError(f"Unexpected JSC source archive: {path}")
        parent = ""
        for directory in path.parts[:-1]:
            key = parent + "/" + directory
            if key not in directories:
                directories[key] = ET.SubElement(directories[parent], "Directory", Id="D" + identity("dir", key).hex, Name=directory)
            parent = key
        rel = path.as_posix()
        guid = identity("file", rel)
        component = "C" + guid.hex
        node = ET.SubElement(directories[parent], "Component", Id=component, Guid=str(guid))
        ET.SubElement(node, "File", Id="F" + guid.hex, Name=path.name, Source=str(file), KeyPath="yes")
        group = groups["CliFiles" if rel in cli_files else "DesktopFiles"]
        ET.SubElement(group, "ComponentRef", Id=component)
    if installer_notices:
        raise ValueError(f"Missing JSC entries in release manifest: {list(installer_notices)}")
    if len(groups["CliFiles"]) != len(cli_files):
        raise ValueError("Verified package must include the CLI and VS Code extension")
    licenses = next(node for path, node in directories.items() if path.casefold() == "/licenses")
    component = ET.SubElement(licenses, "Component", Id="WixSource", Guid=str(identity("file", "Licenses/WIX-SOURCE.zip")))
    ET.SubElement(component, "File", Name="WIX-SOURCE.zip", Source=str(wix_source), KeyPath="yes")
    ET.SubElement(groups["DesktopFiles"], "ComponentRef", Id="WixSource")
    ET.indent(wix)
    ET.ElementTree(wix).write(destination, encoding="utf-8", xml_declaration=True)
    print(str(identity("product", release["version"])))


if __name__ == "__main__":
    main(Path(sys.argv[1]).resolve(), Path(sys.argv[2]), Path(sys.argv[3]).resolve(strict=True), Path(sys.argv[4]).resolve(strict=True))
