using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;

namespace Sales {
    internal static class Runner {
        const string Usage=@"Sales.Runner.exe (--check | --workbook PATH.xlsx) [--date yyyy-MM-dd]
  Default: saved Daily Import folder, yesterday on this PC.
  --settings FILE     Alternate saved folder and column rules
  --csv FILE          Local CSV (no AWS). Add --settings to test saved rules.
  --s3 URI --region REGION   Exact object without listing or saved rules
  --date-column NAME  CSV date header for local or exact input (default SaleDate)
  Workbook names accept {yyyy}, {MM}, {MMMM}, {dd} and {date}.
  S3 reads AWS_ACCESS_KEY_ID, AWS_SECRET_ACCESS_KEY and optional AWS_SESSION_TOKEN.
  Exit 0 success, 2 configuration, 3 credentials/listing, 4 input, 5 workbook, 6 publication.";

        static readonly string[] Messages={
            "", "", "Invalid options or missing daily settings. See --help.",
            "Check AWS credentials, listing permission and the number of files matching the date.",
            "Cannot read or validate the CSV. Check object access, date, headers and column types.",
            "Cannot prepare and verify the workbook. Check Excel, file access, month and managed cells.",
            "Cannot publish the verified workbook. Check file locks and destination permissions."
        };

        static int Fail(int stage) {
            Console.Error.WriteLine("ERROR "+stage+" "+Messages[stage]);
            return stage;
        }

        static string TakeEnvironment(string name) {
            string value=Environment.GetEnvironmentVariable(name);
            // Do not pass runner credentials on to child processes.
            if(value!=null) Environment.SetEnvironmentVariable(name,null);
            return value;
        }

        [STAThread]
        static int Main(string[] args) {
            if(args.Length==1 && args[0]=="--help") {Console.WriteLine(Usage);return 0;}
            try {
                var login=new Login{Id=TakeEnvironment("AWS_ACCESS_KEY_ID"),Secret=TakeEnvironment("AWS_SECRET_ACCESS_KEY"),
                    Token=TakeEnvironment("AWS_SESSION_TOKEN")};
                if(args.Length>0 && (args[0]=="--scheduled" || args[0]=="--run-now"))
                    return Scheduled(args,login);
                return Run(args,login);
            } catch(Exception) {return Fail(2);}
        }

        static int Scheduled(string[] args,Login login) {
            bool manual=args[0]=="--run-now";
            if(args.Length!=(manual?3:2)) return Fail(2);
            var plan=AutomationPlan.Load(AutomationPlan.FileName);
            if(plan==null || plan.Version!=args[1] || (!manual && !plan.Enabled)) return Fail(2);
            if(plan.Profile!="") login=new Login{Profile=plan.Profile};
            DateTime day=plan.DueDate(DateTime.UtcNow);
            if(manual && !DateTime.TryParseExact(args[2],"yyyy-MM-dd",CultureInfo.InvariantCulture,DateTimeStyles.None,out day))
                return Fail(2);
            DailySource source=null;
            Func<bool> current=()=>{
                try {
                    var latest=AutomationPlan.Load(AutomationPlan.FileName);
                    if(latest==null || latest.Version!=plan.Version || (!manual && !latest.Enabled)) return false;
                    plan.Validate();
                    source=DailySource.Load(DailySource.DefaultFile);
                    return source!=null && AutomationPlan.Identify(source)==plan.SourceId;
                } catch(Exception) {return false;}
            };
            int outcome=plan.Execute(AutomationPlan.Root,day,manual,()=>{
                string output=plan.Output(day);
                try {ReportFile.CheckAvailability(output);}
                catch(Exception e) {
                    int code=AutomationPlan.OutputFailure(e,5);
                    if(code!=AutomationPlan.Locked) return code;
                    try {return LiveReport.Request(plan.Version,day,manual);}
                    catch(Exception) {return AutomationPlan.Locked;}
                }
                Data data;
                int result=LiveReport.Fetch(plan,source,day,login,out data);
                if(result!=0) return result;
                if(!current()) return 2;
                int stage=5;
                try {
                    ReportFile.Write(output,new DailyRoute(day,"",source.Column),data,()=>stage=6);
                    return 0;
                } catch(Exception e) {return AutomationPlan.OutputFailure(e,stage);}
            },current,System.Threading.Thread.Sleep);
            // Keep the detailed live result for Run now and history. Windows
            // Task Scheduler needs exit code zero for a completed occurrence.
            return !manual && (outcome==33 || outcome==34)?0:outcome;
        }

        static int Run(string[] args,Login login) {
            int stage=2;
            try {
                var options=new Dictionary<string,string>(StringComparer.Ordinal);
                string[] allowed={"--check","--workbook","--date","--settings","--csv","--s3","--region","--date-column"};
                for(int i=0;i<args.Length;i++) {
                    string key=args[i];
                    if(!allowed.Contains(key) || options.ContainsKey(key)) return Fail(2);
                    if(key=="--check") {options.Add(key,"yes");continue;}
                    if(++i>=args.Length || String.IsNullOrWhiteSpace(args[i]) || args[i].StartsWith("--")) return Fail(2);
                    options.Add(key,args[i]);
                }
                bool check=options.ContainsKey("--check"),local=options.ContainsKey("--csv"),
                    direct=options.ContainsKey("--s3"),settings=options.ContainsKey("--settings");
                if(check==options.ContainsKey("--workbook") || direct!=options.ContainsKey("--region") ||
                   (direct && (local || settings)) || (options.ContainsKey("--date-column") && (settings || (!direct && !local))))
                    return Fail(2);
                DateTime day=DailyRoute.Yesterday(DateTime.Now);
                if(options.ContainsKey("--date") && !DateTime.TryParseExact(options["--date"],"yyyy-MM-dd",
                    CultureInfo.InvariantCulture,DateTimeStyles.None,out day)) return Fail(2);
                string output=null;
                if(!check) {
                    output=Path.GetFullPath(DailyRoute.Expand(options["--workbook"],day));
                    if(!String.Equals(Path.GetExtension(output),".xlsx",StringComparison.OrdinalIgnoreCase) ||
                        !Directory.Exists(Path.GetDirectoryName(output))) return Fail(2);
                }
                DailySource source=null;
                if(settings || (!local && !direct)) {
                    source=DailySource.Load(settings?options["--settings"]:DailySource.DefaultFile);
                    if(source==null) return Fail(2);
                }
                string column=source!=null?source.Column:options.ContainsKey("--date-column")?options["--date-column"]:"SaleDate";
                Data data;
                if(local) {
                    stage=4;
                    using(var stream=File.OpenRead(options["--csv"])) {
                        if(stream.Length>64*1024*1024) return Fail(4);
                        data=Reader.ParseText(stream);
                    }
                } else {
                    stage=3;
                    if(String.IsNullOrEmpty(login.Profile)) {
                        if(String.IsNullOrWhiteSpace(login.Id) || String.IsNullOrWhiteSpace(login.Secret))
                            return Fail(3);
                        if(!System.Text.RegularExpressions.Regex.IsMatch(login.Id,@"\A[A-Z0-9]{20}\z"))
                            return Fail(3);
                    }
                    string path,region;
                    if(direct) {
                        path=options["--s3"];
                        region=options["--region"];
                    } else {
                        region=source.Region;
                        var keys=Reader.Files(login,region,source.Bucket,source.Prefix);
                        string key=DailyRoute.FindFile(keys,source.Prefix,day);
                        if(key==null) return 7;
                        path="s3://"+source.Bucket+"/"+key;
                    }
                    stage=4;
                    data=Reader.FetchText(path,region,login,null);
                }
                var route=new DailyRoute(day,"",column);
                route.Validate(data);
                var map=source==null?null:source.Map;
                if(map==null) map=new ColumnMap(data.Headers,data.Headers,Enumerable.Repeat("Auto",data.Headers.Length).ToArray());
                data=map.Apply(data);
                if(!check) {
                    stage=5;
                    ReportFile.Write(output,route,data,()=>stage=6);
                }
                Console.WriteLine((check?"CHECKED":"SAVED")+" date="+route.Date+" sheet="+route.Tab+
                    " rows="+data.Count+" columns="+data.Headers.Length);
                return 0;
            } catch(Exception) {
                // Neither exception messages nor user arguments are safe for unattended logs.
                return Fail(stage);
            }
        }
    }
}
