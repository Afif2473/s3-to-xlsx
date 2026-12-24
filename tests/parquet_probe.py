"""Optional isolated .NET Framework compatibility probe after python build.py."""
from pathlib import Path
import os, shutil, subprocess
os.chdir(Path(__file__).resolve().parents[1])
libs=Path('.tools/parquet-probe')
out=Path('.tools/parquet-test')
out.mkdir(exist_ok=True)
if not (libs/'Parquet.Net.5.2.0').exists():
    subprocess.run(['.tools/nuget.exe','install','Parquet.Net','-Version','5.2.0','-Framework','net48','-Source','https://api.nuget.org/v3/index.json','-OutputDirectory',libs,'-NonInteractive'],check=True)
for package in libs.iterdir():
    for target in ['net47','net462','net461','netstandard2.0']:
        lib=package/'lib'/target
        if lib.exists():
            for dll in lib.glob('*.dll'):
                shutil.copyfile(dll,out/dll.name)
            break
framework=Path(os.environ['WINDIR'])/'Microsoft.NET/Framework64/v4.0.30319'
exe=out/'probe.exe'
subprocess.run([framework/'csc.exe','/nologo','/platform:x64','/out:'+str(exe),'/r:'+str(framework/'netstandard.dll'),'/r:'+str(out/'Parquet.dll'),str(Path('tests/ParquetProbe.cs'))],check=True)
import sys
sys.path.insert(0,str(Path.cwd()))
from binding import redirects
redirects(out,"probe.exe.config")
subprocess.run([exe],check=True)
