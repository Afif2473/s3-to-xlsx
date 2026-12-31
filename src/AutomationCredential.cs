using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;

namespace Sales {
    // One generic credential owned by this app under the signed-in Windows account.
    internal sealed class AutomationCredential {
        const string Target="Sales.S3Excel/DailyAutomation/v1";
        const int Generic=1, LocalMachine=2, NotFound=1168, MaxBytes=2560;
        readonly string name;
        internal static readonly AutomationCredential Current=new AutomationCredential(Target);
        AutomationCredential(string target) {name=target;}
        internal static AutomationCredential NewTestEntry() {
            return new AutomationCredential(Target+"/test-"+Guid.NewGuid().ToString("N"));
        }

        [StructLayout(LayoutKind.Sequential,CharSet=CharSet.Unicode)]
        struct Credential {
            internal int Flags,Type;
            internal string TargetName,Comment;
            internal System.Runtime.InteropServices.ComTypes.FILETIME LastWritten;
            internal int Size;
            internal IntPtr Blob;
            internal int Persist,AttributeCount;
            internal IntPtr Attributes,Alias;
            internal string UserName;
        }
        [DllImport("advapi32.dll",CharSet=CharSet.Unicode,SetLastError=true)]
        static extern bool CredWriteW(ref Credential value,int flags);
        [DllImport("advapi32.dll",CharSet=CharSet.Unicode,SetLastError=true)]
        static extern bool CredReadW(string target,int type,int flags,out IntPtr data);
        [DllImport("advapi32.dll",CharSet=CharSet.Unicode,SetLastError=true)]
        static extern bool CredDeleteW(string target,int type,int flags);
        [DllImport("advapi32.dll")]
        static extern void CredFree(IntPtr data);

        internal void Save(Login login) {
            string[] fields={login.Id,login.Secret,login.Token??""};
            if(String.IsNullOrWhiteSpace(login.Id) || String.IsNullOrWhiteSpace(login.Secret) ||
               fields.Any(v=>v.Any(Char.IsControl))) throw new InvalidDataException("Check the automation key fields.");
            byte[] bytes=Encoding.UTF8.GetBytes(String.Join("\n",fields));
            GCHandle handle=default(GCHandle);
            try {
                if(bytes.Length>MaxBytes) throw new InvalidDataException("These credentials exceed Windows storage limits. Choose an AWS profile.");
                handle=GCHandle.Alloc(bytes,GCHandleType.Pinned);
                var value=new Credential{Type=Generic,TargetName=name,UserName="S3 Excel automation",
                    Persist=LocalMachine,Size=bytes.Length,Blob=handle.AddrOfPinnedObject()};
                if(!CredWriteW(ref value,0)) throw new InvalidDataException("Windows Credential Manager could not save the automation keys.");
            } finally {
                Array.Clear(bytes,0,bytes.Length);
                if(handle.IsAllocated) handle.Free();
            }
        }

        internal Login Read() {
            IntPtr data;
            if(!CredReadW(name,Generic,0,out data)) {
                if(Marshal.GetLastWin32Error()==NotFound) return null;
                throw new InvalidDataException("Windows Credential Manager is unavailable for this user.");
            }
            try {
                var entry=(Credential)Marshal.PtrToStructure(data,typeof(Credential));
                if(entry.Size<1 || entry.Size>MaxBytes || entry.Blob==IntPtr.Zero)
                    throw new InvalidDataException("Invalid automation credential. Save the keys again.");
                var bytes=new byte[entry.Size];
                try {
                    Marshal.Copy(entry.Blob,bytes,0,bytes.Length);
                    string[] values=Encoding.UTF8.GetString(bytes).Split('\n');
                    if(values.Length!=3 || values[0]=="" || values[1]=="")
                        throw new InvalidDataException("Invalid automation credential. Save the keys again.");
                    return new Login{Id=values[0],Secret=values[1],Token=values[2]};
                } finally {
                    Array.Clear(bytes,0,bytes.Length);
                    Marshal.Copy(bytes,0,entry.Blob,bytes.Length);
                }
            } finally {CredFree(data);}
        }

        internal void Forget() {
            if(!CredDeleteW(name,Generic,0) && Marshal.GetLastWin32Error()!=NotFound)
                throw new InvalidDataException("Windows Credential Manager could not remove the automation keys.");
        }
    }
}
