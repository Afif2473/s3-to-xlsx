using System;
using System.IO;
using System.Reflection;
using Microsoft.Win32;
class Setup {
    const string prog="Sales.S3Excel";
    const string guid="{2AA89EA9-E601-4EE8-99A9-7419B3834C16}";
    const string cls=@"Software\Classes\CLSID\"+guid;
    const string app=@"Software\Classes\"+prog;
    const string excel=@"Software\Microsoft\Office\Excel\Addins\"+prog;
    static readonly string folder=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"Sales.S3Excel.Pilot");
    static void Set(string key,string name,object value) {
        using(var k=Registry.CurrentUser.CreateSubKey(key)) k.SetValue(name,value);
    }
    static int Main(string[] args) {
        try {Apply(args);return Environment.ExitCode;}
        catch(Exception error) {Console.Error.WriteLine(error.Message);return 1;}
    }
    static void Apply(string[] args) {
        bool remove=args.Length==1 && args[0]=="uninstall";
        if(!remove && !(args.Length==1 && args[0]=="install")) {
            Console.WriteLine("Close Excel, then use Setup.exe install or Setup.exe uninstall.");
            Environment.ExitCode=2;return;
        }
        for(int i=0; i<10 && System.Diagnostics.Process.GetProcessesByName("EXCEL").Length!=0; i++)
            System.Threading.Thread.Sleep(500);
        if(System.Diagnostics.Process.GetProcessesByName("EXCEL").Length!=0) throw new Exception("Close Excel first.");
        string dll=Path.Combine(folder,"Sales.Excel.dll");
        string key=cls+@"\InprocServer32";
        string uri=new Uri(dll).AbsoluteUri;
        using(var existing=Registry.CurrentUser.OpenSubKey(key)) {
            if(existing!=null && (string)existing.GetValue("CodeBase")!=uri)
                throw new Exception("This class ID is already registered elsewhere.");
        }
        if(remove) {
            string runner=Path.Combine(folder,"Sales.Runner.exe");
            if(File.Exists(runner)) new Sales.DailyTask(runner).Remove();
            foreach(string k in new[]{excel,app,cls}) Registry.CurrentUser.DeleteSubKeyTree(k,false);
            if(Directory.Exists(folder)) {
                foreach(var f in Directory.GetFiles(folder)) {
                    string name=Path.GetFileName(f);
                    if((name.EndsWith(".dll") && (name.StartsWith("Sales.") || name.StartsWith("System.") ||
                        name.StartsWith("AWSSDK.") || name.StartsWith("Microsoft.Bcl."))) || name=="Sales.Core.dll.config" || name=="Sales.Runner.exe")
                        File.Delete(f);
                }
                if(Directory.GetFileSystemEntries(folder).Length==0) Directory.Delete(folder);
            }
            Console.WriteLine("Removed current-user pilot.");return;
        }
        string source=AppDomain.CurrentDomain.BaseDirectory;
        Directory.CreateDirectory(folder);
        File.Copy(Path.Combine(source,"desktop","Sales.Runner.exe"),Path.Combine(folder,"Sales.Runner.exe"),true);
        foreach(var f in Directory.GetFiles(source,"*.dll"))
            File.Copy(f,Path.Combine(folder,Path.GetFileName(f)),true);
        File.Copy(Path.Combine(source,"Sales.Core.dll.config"),Path.Combine(folder,"Sales.Core.dll.config"),true);
        Set(app+@"\CLSID","",guid);
        Set(cls+@"\ProgID","",prog);
        Set(key,"","mscoree.dll");
        Set(key,"ThreadingModel","Both");
        Set(key,"Class","Sales.AddIn");
        Set(key,"RuntimeVersion","v4.0.30319");
        Set(key,"Assembly",AssemblyName.GetAssemblyName(dll).FullName);
        Set(key,"CodeBase",uri);
        Set(excel,"FriendlyName","S3 Sales CSV (pilot)");
        Set(excel,"Description","Read one private CSV into S3Sales");
        Set(excel,"LoadBehavior",3);
        Console.WriteLine("Installed for current user at "+folder);
    }
}
