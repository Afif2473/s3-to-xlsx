using System;
using System.IO;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Principal;

namespace Sales {
    // Shared by the add-in and uninstaller. Never update or remove an unrelated task.
    internal sealed class DailyTask {
        const string Owner="Sales.S3Excel.Daily.v1";
        readonly string runner,name;
        readonly dynamic service,root;

        internal DailyTask(string runnerPath,string testSuffix="") {
            runner=runnerPath;
            name="S3 Excel Daily "+WindowsIdentity.GetCurrent().User.Value+testSuffix;
            service=Activator.CreateInstance(Type.GetTypeFromProgID("Schedule.Service"));
            service.Connect();
            root=service.GetFolder(@"\");
        }

        dynamic Existing() {
            dynamic task;
            try {task=root.GetTask(name);}
            catch(FileNotFoundException) {return null;}
            catch(DirectoryNotFoundException) {return null;}
            catch(COMException e) {
                if(e.ErrorCode==unchecked((int)0x80070002)) return null;
                throw;
            }
            dynamic def=task.Definition;
            if(def.RegistrationInfo.Source!=Owner || def.Actions.Count!=1 ||
               !String.Equals((string)def.Actions.Item(1).Path,runner,StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("An unrelated task uses this name. It was left unchanged.");
            return task;
        }

        internal void Remove() {
            if(Existing()!=null) root.DeleteTask(name,0);
        }

        internal string Status() {
            dynamic task=Existing();
            if(task==null) return "No daily task";
            if(!task.Enabled) return "Task disabled";
            DateTime next=task.NextRunTime;
            return (task.State==4?"Running":"Enabled")+"   |   Next (PC time) "+
                next.ToString("yyyy-MM-dd HH:mm",CultureInfo.InvariantCulture);
        }

        internal void Register(string start,string version,bool enabled=true) {
            if(!File.Exists(runner)) throw new InvalidDataException("Update the add-in to install Sales.Runner.exe.");
            bool update=Existing()!=null;
            dynamic def=service.NewTask(0);
            def.RegistrationInfo.Source=Owner;
            def.RegistrationInfo.Description="S3 to Excel daily report for the signed-in user";
            string user=WindowsIdentity.GetCurrent().Name;
            def.Principal.UserId=user;
            def.Principal.LogonType=3; // TASK_LOGON_INTERACTIVE_TOKEN
            def.Principal.RunLevel=0;
            def.Settings.Enabled=enabled;
            def.Settings.StartWhenAvailable=true;
            def.Settings.MultipleInstances=2; // ignore overlapping triggers
            def.Settings.DisallowStartIfOnBatteries=false;
            def.Settings.StopIfGoingOnBatteries=false;
            def.Settings.ExecutionTimeLimit="PT2H";
            dynamic trigger=def.Triggers.Create(2); // daily
            trigger.StartBoundary=start;
            trigger.DaysInterval=1;
            trigger.Enabled=enabled;
            dynamic action=def.Actions.Create(0);
            action.Path=runner;
            action.WorkingDirectory=Path.GetDirectoryName(runner);
            action.Arguments="--scheduled "+version;
            root.RegisterTaskDefinition(name,def,update?4:2,user,null,3,null);
        }
    }
}
