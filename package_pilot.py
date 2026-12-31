"""Package the local Windows pilot after building and running the tests."""
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
import hashlib
import os
import xml.etree.ElementTree as ET

os.chdir(Path(__file__).resolve().parent)
out=Path("bin/S3-Excel-Pilot-x64.zip")
inventory=[]
with ZipFile(out,"w",ZIP_DEFLATED) as archive:
    archive.write("bin/desktop/Sales.Runner.exe","desktop/Sales.Runner.exe")
    for f in [Path("bin/Setup.exe"),Path("bin/Sales.Runner.exe"),Path("bin/Sales.Core.dll.config"),*sorted(Path("bin").glob("*.dll"))]:
        archive.write(f,f.name)
    for f in [Path("README.md"),Path("docs/s3-to-excel-workflow.drawio"),Path("Install or Update.cmd"),Path("aws-demo/discovery.json"),*sorted(Path("samples").glob("*.csv"))]:
        archive.write(f)
    for pkg in sorted(Path(".tools/packages").glob("*/*.nupkg")):
        with ZipFile(pkg) as package:
            spec=next(name for name in package.namelist() if name.endswith(".nuspec"))
            root=ET.fromstring(package.read(spec))
            def field(name):
                return root.findtext(".//{*}"+name) or ""
            inventory.append(" | ".join([field("id"),field("version"),field("authors"),field("license"),field("licenseUrl")]))
            for name in package.namelist():
                if Path(name).name.upper().startswith(("LICENSE","NOTICE","THIRD-PARTY-NOTICES")):
                    archive.writestr("dependencies/"+pkg.stem+"/"+Path(name).name,package.read(name))
    archive.writestr("dependencies/inventory.txt","\n".join(inventory)+"\n")
with ZipFile(out) as archive:
    assert archive.testzip() is None
    assert {'Sales.Core.dll','Sales.Excel.dll','Sales.Runner.exe','desktop/Sales.Runner.exe','AWSSDK.S3.dll','Setup.exe','Sales.Core.dll.config','README.md','docs/s3-to-excel-workflow.drawio','samples/initial.csv'} <= set(archive.namelist())
    print(out,len(archive.namelist()),"entries",hashlib.sha256(out.read_bytes()).hexdigest())
