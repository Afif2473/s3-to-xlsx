from pathlib import Path
import os, subprocess, shutil
os.chdir(Path(__file__).resolve().parent)
win=Path(os.environ['WINDIR'])
tools=Path('.tools')
packages=tools/'packages'
tools.mkdir(exist_ok=True)
Path('bin').mkdir(exist_ok=True)
version='4.1.100.2'
def run(*args):
    subprocess.run(args,check=True)
if not (packages/('AWSSDK.S3.'+version)/'lib/net472/AWSSDK.S3.dll').exists():
    nuget=tools/'nuget.exe'
    if not nuget.exists():
        run('curl.exe','-fsSL','https://dist.nuget.org/win-x86-commandline/latest/nuget.exe','-o',nuget)
    run('powershell.exe','-NoProfile','-Command',"$s=Get-AuthenticodeSignature .tools/nuget.exe; if ($s.Status -ne 'Valid' -or $s.SignerCertificate.Subject -notmatch 'Microsoft Corporation') {exit 1}")
    run(nuget,'install','AWSSDK.S3','-Version',version,'-Framework','net48','-Source','https://api.nuget.org/v3/index.json','-OutputDirectory',packages,'-NonInteractive')
for pkg in packages.iterdir():
    for target in ['net48','net472','net47','net462','net461']:
        lib=pkg/'lib'/target
        if lib.exists():
            for dll in lib.glob('*.dll'):
                shutil.copyfile(dll,Path('bin')/dll.name)
            break
def compile_cs(name,src,*refs,windowed=False):
    kind='library' if name.endswith('.dll') else ('winexe' if windowed else 'exe')
    run(win/'Microsoft.NET/Framework64/v4.0.30319/csc.exe','/nologo','/platform:x64','/optimize+',
        '/target:'+kind,'/out:'+str(Path('bin')/name),*('/r:'+str(Path(r)) for r in refs),*(Path(f) for f in src.split()))
compile_cs('Sales.Core.dll','src/Core.cs src/Batch.cs src/ColumnMap.cs','bin/AWSSDK.Core.dll','bin/AWSSDK.S3.dll','Microsoft.VisualBasic.dll')
office=next((win/'assembly/GAC_MSIL/office').rglob('Office.dll'))
ext=next((win/'assembly/GAC/Extensibility').rglob('Extensibility.dll'))
compile_cs('Sales.Excel.dll','src/Excel.cs src/Picker.cs src/Template.cs src/DailyRoute.cs src/DailySheet.cs src/DailySource.cs src/ColumnEditor.cs src/DailyTask.cs src/AutomationPlan.cs src/AutomationForm.cs src/LiveReport.cs src/AutomationCredential.cs',office,ext,'bin/Sales.Core.dll')
report_refs=('bin/Sales.Core.dll','bin/Sales.Excel.dll','System.IO.Compression.dll','System.IO.Compression.FileSystem.dll')
compile_cs('PilotTests.exe','tests/PilotTests.cs src/ReportFile.cs',*report_refs)
# Same runner logic and assembly identity. Only the desktop build omits the console.
Path('bin/desktop').mkdir(exist_ok=True)
for target in ('Sales.Runner.exe','desktop/Sales.Runner.exe'):
    compile_cs(target,'src/Runner.cs src/ReportFile.cs',*report_refs,windowed=target.startswith('desktop/'))
Path('bin/host').mkdir(exist_ok=True)
compile_cs('host/ExternalHost.exe','tests/ExternalHost.cs')

# Keep binding redirects local to the short-lived S3 AppDomain.
from binding import redirects
redirects("bin","Sales.Core.dll.config")
compile_cs('Setup.exe','src/Setup.cs src/DailyTask.cs')
