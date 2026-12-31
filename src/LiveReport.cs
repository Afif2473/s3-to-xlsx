using System;
using System.IO;
using System.IO.MemoryMappedFiles;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace Sales {
    // Only request metadata crosses the process boundary. The runner owns the
    // mapping for one attempt. A fresh nonce prevents a late worker publishing
    // into a subsequent retry, even for the same sales date.
    internal sealed class LiveReport : IDisposable {
        const int Pending=-1,Fetching=-2,Writing=-3;
        static string Name(string version) {return @"Local\Sales.S3Excel-"+version;}
        static void Exchange(string version,Func<MemoryMappedViewAccessor,int,int> update) {
            using(var gate=new Mutex(false,Name(version)+"-gate")) {
                try {if(!gate.WaitOne(2000)) throw new TimeoutException();}
                catch(AbandonedMutexException) {}
                try {
                    using(var map=MemoryMappedFile.OpenExisting(Name(version)))
                    using(var view=map.CreateViewAccessor()) {
                        int state=view.ReadInt32(0);
                        int next=update(view,state);
                        if(next!=state) view.Write(0,next);
                    }
                } finally {gate.ReleaseMutex();}
            }
        }

        internal static int Request(string version,DateTime day,bool manual) {
            using(var map=MemoryMappedFile.CreateNew(Name(version),64))
            using(var view=map.CreateViewAccessor()) {
                view.Write(8,day.Ticks);
                view.Write(16,manual);
                view.Write(24,BitConverter.ToInt64(Guid.NewGuid().ToByteArray(),0));
                view.Write(0,Pending);
                var clock=System.Diagnostics.Stopwatch.StartNew();
                while(true) {
                    Thread.Sleep(200);
                    int result=-1;
                    Exchange(version,(v,state)=>{
                        double seconds=clock.Elapsed.TotalSeconds;
                        if((state==Pending && seconds>6) || (state==Fetching && seconds>300))
                            state=AutomationPlan.Locked;
                        if(state==Writing && seconds>600) state=5;
                        result=state;
                        return state;
                    });
                    if(result>=0) return result;
                }
            }
        }

        internal static int Fetch(AutomationPlan plan,DailySource source,DateTime day,Login login,out Data data) {
            data=null;
            int detail=3;
            try {
                if(plan.UseVault) {
                    try {login=AutomationCredential.Current.Read();}
                    catch(Exception) {return 14;}
                    if(login==null) return 13;
                } else if(plan.Profile!="") login=new Login{Profile=plan.Profile};
                if(String.IsNullOrEmpty(login.Profile)) {
                    if(String.IsNullOrWhiteSpace(login.Id) || String.IsNullOrWhiteSpace(login.Secret)) return 12;
                    if(!System.Text.RegularExpressions.Regex.IsMatch(login.Id,@"\A[A-Z0-9]{20}\z")) return 25;
                }
                var keys=Reader.Files(login,source.Region,source.Bucket,source.Prefix);
                detail=15;
                string key=DailyRoute.FindFile(keys,source.Prefix,day,true);
                if(key==null) return 7;
                detail=22;
                var raw=Reader.FetchText("s3://"+source.Bucket+"/"+key,source.Region,login,null);
                detail=23;
                new DailyRoute(day,"",source.Column).Validate(raw);
                detail=24;
                var map=source.Map??new ColumnMap(raw.Headers,raw.Headers,Enumerable.Repeat("Auto",raw.Headers.Length).ToArray());
                data=map.Apply(raw);
                return 0;
            } catch(Exception e) {return AutomationPlan.AwsFailure(e,detail);}
        }

        static object Find(object application,string path) {
            dynamic app=application;
            foreach(dynamic book in app.Workbooks)
                if(String.Equals((string)book.FullName,Path.GetFullPath(path),StringComparison.OrdinalIgnoreCase)
                    && !book.ReadOnly) return book;
            return null;
        }

        internal static int Apply(object workbook,DailyRoute route,Data data,Func<string,bool> approve) {
            dynamic book=workbook,app=book.Application;
            dynamic priorBook=app.ActiveWorkbook,previous=app.ActiveWindow,original=book.ActiveSheet;
            if(priorBook==null || previous==null || book.Windows.Count!=1 || !book.Windows[1].Visible ||
                book.Windows[1].SelectedSheets.Count!=1 || previous.SelectedSheets.Count!=1)
                return AutomationPlan.Locked;
            bool events=app.EnableEvents,screen=app.ScreenUpdating;
            int result=33;
            try {
                app.EnableEvents=false;
                app.ScreenUpdating=false;
                book.Activate();
                Template.Daily(workbook,route,data,message=>{
                    if(approve==null) {result=35;return false;}
                    if(!approve(message)) {result=37;return false;}
                    return true;
                },true,()=>result=34);
                if(result==33) Template.VerifyDaily(workbook,route,data);
                return result;
            } catch(InvalidDataException) {return 36;}
            catch(Exception) {return 5;}
            finally {
                try {original.Activate();priorBook.Activate();if(priorBook.Windows.Count>1) previous.Activate();}
                finally {app.ScreenUpdating=screen;app.EnableEvents=events;}
            }
        }

        readonly object application;
        readonly System.Windows.Forms.Timer timer=new System.Windows.Forms.Timer{Interval=1000};
        Task<int> refresh;
        internal void Refresh() {
            if(refresh!=null) {MessageBox.Show("Refresh already running.");return;}
            var saved=AutomationPlan.Load(settings);
            if(saved==null) throw new InvalidDataException("Save your Automation settings first.");
            saved.Validate();
            var date=saved.RefreshDate(DateTime.UtcNow);
            dynamic app=application;
            string file=saved.Output(date);
            if(app.ActiveWorkbook==null || !Object.ReferenceEquals((object)app.ActiveWorkbook,Find(application,file)))
                throw new InvalidDataException("Open and activate the saved report for "+DailyRoute.Expand("{date}",date)+"\n"+file);
            refresh=Task.Run(()=>saved.Execute(root,date,true,()=>Request(saved.Version,date,true),
                ()=>AutomationPlan.Identify(DailySource.Load(sourceFile))==saved.SourceId &&
                    AutomationPlan.Load(settings).Version==saved.Version,System.Threading.Thread.Sleep));
        }
        bool busy;
        Task<int> worker;
        AutomationPlan plan;
        DailySource source;
        DateTime day;
        long nonce;
        bool manual;
        Data data;
        object target;
        readonly string root,settings,sourceFile;
        readonly Func<Data> testInput;
        internal LiveReport(object app,string directory=null,Func<Data> fixture=null) {
            root=directory??AutomationPlan.Root;
            settings=Path.Combine(root,Path.GetFileName(AutomationPlan.FileName));
            sourceFile=Path.Combine(root,Path.GetFileName(DailySource.DefaultFile));
            testInput=fixture;
            application=app;
            timer.Tick+=delegate {Poll();};
            timer.Start();
        }
        public void Dispose() {timer.Dispose();}

        internal void Poll() {
            if(busy) return;
            busy=true;
            try {
                if(refresh!=null && refresh.IsCompleted) {
                    int code=refresh.IsFaulted?5:refresh.Result;
                    refresh=null;
                    MessageBox.Show(AutomationPlan.Result(code),"S3 | Refresh Daily Report");
                }
                if(worker!=null) {
                    if(!worker.IsCompleted) return;
                    int result=worker.IsFaulted?4:worker.Result;
                    try {Finish(result);}
                    finally {worker=null;data=null;target=null;}
                    return;
                }
                if(!File.Exists(Path.Combine(root,"automation.lock"))) return;
                plan=AutomationPlan.Load(settings);
                if(plan==null) return;
                bool offered=false;
                Exchange(plan.Version,(v,state)=>{
                    if(state==Pending) {
                        nonce=v.ReadInt64(24);
                        day=new DateTime(v.ReadInt64(8));
                        manual=v.ReadBoolean(16);
                        offered=true;
                    }
                    return state;
                });
                if(!offered || (!manual && !plan.Enabled) || !Ready()) return;
                plan.Validate();
                source=DailySource.Load(sourceFile);
                if(source==null || AutomationPlan.Identify(source)!=plan.SourceId) return;
                target=Find(application,plan.Output(day));
                if(target==null) return;
                if(!Transition(Pending,Fetching)) return;
                worker=Task.Run(()=>{
                    if(testInput!=null) {data=testInput();return 0;}
                    return Fetch(plan,source,day,new Login{
                    Id=Environment.GetEnvironmentVariable("AWS_ACCESS_KEY_ID"),
                    Secret=Environment.GetEnvironmentVariable("AWS_SECRET_ACCESS_KEY"),
                    Token=Environment.GetEnvironmentVariable("AWS_SESSION_TOKEN")},out data);});
            } catch(Exception) {
                // No live request, Excel busy, or the runner has already exited.
                // A missing acknowledgement leaves the runner's bounded retry in control.
            } finally {busy=false;}
        }
        bool Ready() {
            dynamic app=application;
            return app.Ready && app.Interactive && app.Visible && Convert.ToInt32(app.CutCopyMode)==0;
        }
        bool Transition(int from,int to) {
            bool changed=false;
            Exchange(plan.Version,(v,state)=>{
                if(v.ReadInt64(24)!=nonce || state!=from) return state;
                changed=true;
                return to;
            });
            return changed;
        }
        void Finish(int result) {
            if(result!=0) {Transition(Fetching,result);return;}
            if(!Transition(Fetching,Writing)) return;
            result=5;
            try {
                var latest=AutomationPlan.Load(settings);
                if(latest==null || latest.Version!=plan.Version || (!manual && !latest.Enabled) ||
                    AutomationPlan.Identify(DailySource.Load(sourceFile))!=plan.SourceId) result=2;
                else if(!Ready() || !Object.ReferenceEquals(target,Find(application,plan.Output(day))))
                    result=AutomationPlan.Locked;
                else {
                    Func<string,bool> confirm=null;
                    if(manual) confirm=message=>MessageBox.Show(message,"S3 | Review daily correction",
                        MessageBoxButtons.YesNo,MessageBoxIcon.Warning,MessageBoxDefaultButton.Button2)==DialogResult.Yes;
                    result=Apply(target,new DailyRoute(day,"",source.Column),data,confirm);
                }
            } finally {Transition(Writing,result);}
        }
    }
}
