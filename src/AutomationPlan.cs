using System;
using System.IO;
using System.Linq;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;

namespace Sales {
    internal sealed class AutomationPlan {
        static readonly CultureInfo Inv=CultureInfo.InvariantCulture;
        internal static string Root { get {return Path.GetDirectoryName(DailySource.DefaultFile);} }
        internal static string FileName { get {return Path.Combine(Root,"schedule-v1.txt");} }
        internal static string RunnerPath { get {return Path.Combine(Path.GetDirectoryName(typeof(AutomationPlan).Assembly.Location),"Sales.Runner.exe");} }
        internal string Version=Guid.NewGuid().ToString("N"),SourceId="",Folder="",Pattern="Sales-{yyyy}-{MM}.xlsx";
        internal string Profile="";
        internal bool Enabled,Malaysia=true,UseVault;
        internal int Minutes=190,Offset=1,Attempts=6,Interval=10;

        internal static string Identify(DailySource source) {
            if(source==null) return "";
            using(var sha=SHA256.Create())
                return Convert.ToBase64String(sha.ComputeHash(Encoding.UTF8.GetBytes(String.Join("\n",source.Lines()))));
        }

        internal DateTime Clock(DateTime utc) {
            return Malaysia?utc.AddHours(8):utc.ToLocalTime();
        }
        internal string Start(DateTime utc) {
            var now=Clock(utc);
            var start=now.Date.AddMinutes(Minutes);
            if(start<=now) start=start.AddDays(1);
            return start.ToString("yyyy-MM-dd'T'HH:mm:ss",Inv)+(Malaysia?"+08:00":"");
        }
        internal DateTime RefreshDate(DateTime utc) {return Clock(utc).Date.AddDays(-Offset);}
        internal DateTime DueDate(DateTime utc) {
            var now=Clock(utc);
            // A delayed start processes the most recent due slot, not every missed day.
            return now.Date.AddDays((now.TimeOfDay.TotalMinutes<Minutes?-1:0)-Offset);
        }
        internal string Output(DateTime day) {
            return Path.Combine(Folder,DailyRoute.Expand(Pattern,day));
        }

        internal void Validate() {
            if((UseVault && Profile!="") || Profile.Length>255 || Profile.Any(Char.IsControl))
                throw new InvalidDataException("Choose a valid AWS profile.");
            Guid guid;
            if(!Guid.TryParseExact(Version,"N",out guid) || Minutes<0 || Minutes>=1440 || Offset<0 || Offset>2 ||
                Attempts<1 || Attempts>12 || Interval<1 || Interval>60 || (Attempts-1)*Interval>90)
                throw new InvalidDataException("Choose a schedule with at most 90 minutes of retry delays.");
            if(!System.Text.RegularExpressions.Regex.IsMatch(Folder,@"^[A-Za-z]:[\\/]") ||
               Folder.IndexOfAny(new[]{'{','}'})>=0 || !Directory.Exists(Folder))
                throw new InvalidDataException("Choose an existing local report folder.");
            if(Pattern.IndexOfAny(Path.GetInvalidFileNameChars())>=0 ||
               !Pattern.EndsWith(".xlsx",StringComparison.OrdinalIgnoreCase) ||
               !(Pattern.Contains("{date}") || (Pattern.Contains("{yyyy}") &&
                (Pattern.Contains("{MM}") || Pattern.Contains("{MMMM}")))))
                throw new InvalidDataException("Use a monthly .xlsx filename such as Sales-{yyyy}-{MM}.xlsx.");
            Output(DateTime.Today);
            if(SourceId=="") throw new InvalidDataException("Save a source folder in Daily Import first.");
        }

        internal string[] Lines() {
            return new[]{Version,Enabled?"1":"0",Malaysia?"1":"0",Minutes.ToString(Inv),Offset.ToString(Inv),
                Attempts.ToString(Inv),Interval.ToString(Inv),Folder,Pattern,SourceId,Profile,UseVault?"1":"0"};
        }
        internal static AutomationPlan Load(string file) {
            if(!File.Exists(file)) return null;
            var lines=File.ReadAllLines(file);
            if((lines.Length!=11 && lines.Length!=12) || (lines.Length==12 && lines[11]!="0" && lines[11]!="1") ||
                (lines[1]!="0" && lines[1]!="1") || (lines[2]!="0" && lines[2]!="1"))
                throw new InvalidDataException("Invalid automation settings.");
            return new AutomationPlan{Version=lines[0],Enabled=lines[1]=="1",Malaysia=lines[2]=="1",
                Minutes=Int32.Parse(lines[3],Inv),Offset=Int32.Parse(lines[4],Inv),
                Attempts=Int32.Parse(lines[5],Inv),Interval=Int32.Parse(lines[6],Inv),
                Folder=lines[7],Pattern=lines[8],SourceId=lines[9],Profile=lines[10],UseVault=lines.Length==12 && lines[11]=="1"};
        }

        internal void Save() {
            Validate();
            var task=new DailyTask(RunnerPath);
            string[] previous=File.Exists(FileName)?File.ReadAllLines(FileName):null;
            DailySource.WriteSettings(FileName,Lines());
            try {
                if(Enabled) task.Register(Start(DateTime.UtcNow),Version);
                else task.Remove();
            } catch {
                if(previous==null) File.Delete(FileName);
                else DailySource.WriteSettings(FileName,previous);
                throw;
            }
        }

        internal static int AwsFailure(Exception e,int fallback) {
            // Only known categories can reach the history. Never log an SDK message or response.
            switch(e.Data["S3Code"] as string) {
                case "InvalidAccessKeyId":return 16;
                case "SignatureDoesNotMatch":return 17;
                case "InvalidToken":case "ExpiredToken":return 18;
                case "AccessDenied":return fallback==22?20:19;
                case "AuthorizationHeaderMalformed":case "PermanentRedirect":return 21;
                case "NoSuchBucket":return 26;
                case "RequestTimeTooSkewed":return 27;
                case "NoSuchKey":return 28;
                default:return fallback;
            }
        }
        internal const int Locked=30, LockStopped=31, AccessBlocked=32;

        internal static int OutputFailure(Exception error,int stage) {
            // Win32 sharing and byte-range lock violations are transient. Never retry arbitrary I/O errors.
            if(error is IOException && (error.HResult==unchecked((int)0x80070020) ||
                error.HResult==unchecked((int)0x80070021))) return Locked;
            if(error is UnauthorizedAccessException) return AccessBlocked;
            return stage==5 && error is IOException?29:stage;
        }

        internal static string Result(int code) {
            switch(code) {
                case 0:return "Success";
                case 2:return "Check schedule or saved source";
                case 3:return "Folder listing failed. Check network, AWS profile, region and prefix.";
                case 4:return "Read or CSV validation failed";
                case 5:return "Workbook unavailable or verification failed";
                case 6:return "Publication failed";
                case 7:return "Waiting for file";
                case 8:return "Another run is active";
                case 9:return "Already completed";
                case 10:return "No CSV filename matched the selected date in the saved folder.";
                case 11:return "Started";
                case 12:return "AWS environment credentials missing. Choose Windows Credential Manager or a profile.";
                case 13:return "No saved automation keys for this Windows user. Use Manage keys.";
                case 14:return "Windows Credential Manager unavailable or entry invalid. Save keys again.";
                case 15:return "Multiple matching CSVs. Select a narrower daily folder.";
                case 16:return "AWS InvalidAccessKeyId. Verify the access key is active.";
                case 17:return "AWS SignatureDoesNotMatch. Check the secret key and PC clock.";
                case 18:return "AWS token invalid or expired. Replace all temporary credentials.";
                case 19:return "AWS AccessDenied listing the folder. Check s3:ListBucket and prefix.";
                case 20:return "AWS AccessDenied reading the CSV. Check s3:GetObject and decryption access.";
                case 21:return "AWS region mismatch. Check the saved bucket region.";
                case 22:return "CSV download or parsing failed. Check object access and CSV structure.";
                case 23:return "Sales date column missing or a row has the wrong date.";
                case 24:return "Column mapping or conversion failed. Review headers and types in Daily Import.";
                case 25:return "Invalid access key format. Check the 20-character key ID.";
                case 26:return "AWS NoSuchBucket. Check the saved source.";
                case 27:return "AWS clock skew. Synchronize the PC clock.";
                case 28:return "AWS NoSuchKey. The file disappeared after listing.";
                case 29:return "Output I/O error. Check the report folder, disk space and other running jobs.";
                case 33:return "Updated in Excel. Save the open report to keep the import.";
                case 34:return "The open sheet already matches the CSV.";
                case 35:return "CSV changed. Review the correction with Run now.";
                case 36:return "Existing sheet blocked. Check edits, layout, filters and protection.";
                case 37:return "Replacement cancelled. The sheet was left unchanged.";
                case Locked:return "Report busy. A retry is pending.";
                case LockStopped:return "Report busy. Check Excel and use Run now when ready.";
                case AccessBlocked:return "Output access denied. Check read-only status, local file type and folder permissions.";
                default:return "Runner error";
            }
        }

        internal static string[] History(string root) {
            string file=Path.Combine(root,"automation-history.txt");
            return File.Exists(file)?File.ReadAllLines(file):new string[0];
        }
        internal static void Record(string root,DateTime day,bool manual,int attempt,int code) {
            string line=DateTime.UtcNow.ToString("yyyy-MM-dd HH:mm:ss",Inv)+" UTC   |   "+
                day.ToString("yyyy-MM-dd",Inv)+"   |   "+(manual?"Manual":"Daily")+" "+attempt+"   |   ["+code+"] "+Result(code);
            var rows=new[]{line}.Concat(History(root)).Take(200).ToArray();
            DailySource.WriteSettings(Path.Combine(root,"automation-history.txt"),rows);
        }

        internal int Execute(string root,DateTime day,bool manual,Func<int> run,Func<bool> current,Action<int> pause) {
            string done=Path.Combine(root,"last-daily-success.txt");
            string key=Version+" "+day.ToString("yyyy-MM-dd",Inv);
            FileStream guard;
            try {guard=new FileStream(Path.Combine(root,"automation.lock"),FileMode.CreateNew,FileAccess.Write,
                FileShare.None,4096,FileOptions.DeleteOnClose);}
            catch(IOException) {return 8;}
            using(guard) {
                if(!manual && File.Exists(done) && File.ReadAllText(done).Trim()==key) {
                    Record(root,day,false,0,9);
                    return 0;
                }
                int limit=manual?1:Attempts;
                for(int i=1;i<=limit;i++) {
                    if(!current()) {Record(root,day,manual,i,2);return 2;}
                    Record(root,day,manual,i,11);
                    int code=run();
                    if(code==0 && !manual) DailySource.WriteSettings(done,new[]{key});
                    if(code==7 && i==limit) code=10;
                    if(code==Locked && i==limit) code=LockStopped;
                    Record(root,day,manual,i,code);
                    if(code!=7 && code!=Locked) return code;
                    for(int seconds=0;seconds<Interval*60;seconds+=5) {
                        if(!current()) {Record(root,day,manual,i,2);return 2;}
                        pause(5000);
                    }
                }
                return 10;
            }
        }
    }
}
