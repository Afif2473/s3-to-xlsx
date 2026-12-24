import os, subprocess

def redirects(folder,name):
    subprocess.run(["powershell.exe","-NoProfile","-Command",r"""
$ErrorActionPreference='Stop'
$rules = foreach($dll in Get-ChildItem System*.dll,Microsoft.Bcl*.dll) {
    $id=[Reflection.AssemblyName]::GetAssemblyName($dll.FullName)
    $token=[BitConverter]::ToString($id.GetPublicKeyToken()).Replace('-','').ToLower()
    "<dependentAssembly><assemblyIdentity name='$($id.Name)' publicKeyToken='$token' culture='neutral'/><bindingRedirect oldVersion='0.0.0.0-$($id.Version)' newVersion='$($id.Version)'/></dependentAssembly>"
}
"<configuration><runtime><assemblyBinding xmlns='urn:schemas-microsoft-com:asm.v1'>$rules</assemblyBinding></runtime></configuration>" | Set-Content $env:CONFIG_FILE -Encoding UTF8
"""],check=True,cwd=folder,env=dict(os.environ,CONFIG_FILE=name))
