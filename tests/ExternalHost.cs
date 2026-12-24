using System;
using System.Reflection;

// Excel's application base does not contain Sales.Core.dll. Keep the host
// executable separate and load the entire test assembly by path.
class ExternalHost {
    [STAThread]
    static int Main(string[] args) {
        var tests=Assembly.LoadFrom(args[0]);
        var input=new string[args.Length-1];
        Array.Copy(args,1,input,0,input.Length);
        return (int)tests.EntryPoint.Invoke(null,new object[]{input});
    }
}
