using System;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace Sales {
    internal sealed class AutomationForm : Form {
        readonly CheckBox enabled=new CheckBox{Text="Enable daily schedule"};
        readonly DateTimePicker time=new DateTimePicker{Format=DateTimePickerFormat.Custom,CustomFormat="HH:mm",ShowUpDown=true};
        readonly ComboBox zone=new ComboBox{DropDownStyle=ComboBoxStyle.DropDownList};
        readonly ComboBox offset=new ComboBox{DropDownStyle=ComboBoxStyle.DropDownList};
        readonly ComboBox auth=new ComboBox{DropDownStyle=ComboBoxStyle.DropDownList};
        readonly NumericUpDown attempts=new NumericUpDown{Minimum=1,Maximum=12};
        readonly NumericUpDown interval=new NumericUpDown{Minimum=1,Maximum=60};
        readonly TextBox folder=new TextBox(),pattern=new TextBox();
        readonly DateTimePicker salesDay=new DateTimePicker{Format=DateTimePickerFormat.Custom,CustomFormat="yyyy-MM-dd"};
        readonly Label state=new Label(),notice=new Label();
        readonly TextBox last=new TextBox{Multiline=true,ReadOnly=true,ScrollBars=ScrollBars.Vertical};
        readonly Button run=new Button(),save=new Button();
        readonly Timer watch=new Timer{Interval=1000};
        Process process;
        AutomationPlan saved;
        string sourceId;
        static readonly CultureInfo Inv=CultureInfo.InvariantCulture;

        void Put(Control c,int x,int y,int width,int height=29) {
            c.SetBounds(x,y,width,height);
            Controls.Add(c);
        }
        void Caption(string text,int x,int y,int width,bool heading=false) {
            var label=new Label{Text=text,UseMnemonic=false};
            if(heading) {label.Font=new Font(Font,FontStyle.Bold);label.ForeColor=Color.FromArgb(17,93,77);}
            Put(label,x,y,width,23);
        }
        void Command(Button b,string title,int x,int y,int width,Action action) {
            b.Text=title;
            Put(b,x,y,width,34);
            b.Click+=delegate {
                try {action();}
                catch(InvalidDataException e) {MessageBox.Show(this,e.Message,Text);}
                catch(Exception) {MessageBox.Show(this,"Operation failed. Check Windows Task Scheduler, file permissions and the installed runner.",Text);}
            };
        }

        internal AutomationForm() {
            Text="S3  |  Daily automation";
            Font=new Font("Segoe UI",9);
            AutoScaleMode=AutoScaleMode.Dpi;
            BackColor=Color.White;
            ClientSize=new Size(700,663);
            AutoScroll=true;
            StartPosition=FormStartPosition.CenterScreen;
            MaximizeBox=false;
            Caption("Daily report",20,16,260,true);
            Put(enabled,462,12,218);
            Caption("Source from Daily Import",20,48,650);
            var sourceBox=new TextBox{ReadOnly=true};
            Put(sourceBox,20,72,658);
            DailySource source=null;
            try {source=DailySource.Load(DailySource.DefaultFile);} catch(Exception) {}
            sourceId=AutomationPlan.Identify(source);
            sourceBox.Text=source==null?"Save a folder in Daily Import first.":source.Display;
            try {saved=AutomationPlan.Load(AutomationPlan.FileName);}
            catch(Exception) {saved=null;}
            var plan=saved??new AutomationPlan();
            enabled.Checked=plan.Enabled;
            Caption("Daily at",20,113,100);
            Caption("Time zone",145,113,210);
            Caption("Sales date",431,113,240);
            zone.Items.AddRange(new[]{"Malaysia (UTC+8)","PC local time"});
            offset.Items.AddRange(new[]{"Today","Previous day","Two days earlier"});
            time.Value=DateTime.Today.AddMinutes(Math.Max(0,Math.Min(plan.Minutes,1439)));
            zone.SelectedIndex=plan.Malaysia?0:1;
            offset.SelectedIndex=Math.Max(0,Math.Min(2,plan.Offset));
            Put(time,20,137,105);Put(zone,145,137,264);Put(offset,431,137,247);
            Caption("Destination",20,184,260,true);
            folder.Text=plan.Folder;
            pattern.Text=plan.Pattern;
            Put(folder,20,210,542);
            Command(new Button(),"Browse",573,205,105,()=>{
                using(var dialog=new FolderBrowserDialog{Description="Choose a local folder for monthly reports",SelectedPath=folder.Text})
                    if(dialog.ShowDialog(this)==DialogResult.OK) folder.Text=dialog.SelectedPath;
            });
            Put(pattern,20,248,320);
            Caption("Example: Sales-{yyyy}-{MM}.xlsx",351,251,327);
            Caption("Late CSVs and locked reports",20,294,380,true);
            Caption("Retry interval (minutes)",20,321,180);
            Caption("Total attempts",350,321,155);
            attempts.Value=Math.Max(1,Math.Min(12,plan.Attempts));
            interval.Value=Math.Max(1,Math.Min(60,plan.Interval));
            Put(interval,211,318,100);Put(attempts,519,318,100);
            Caption("AWS authentication",20,356,160);
            auth.Items.Add("Runner environment variables");
            auth.Items.Add("Windows Credential Manager");
            try {
                foreach(string name in Reader.ProfileNames()) auth.Items.Add(name);
            } catch(Exception) {}
            if(plan.Profile!="" && !auth.Items.Contains(plan.Profile)) auth.Items.Add(plan.Profile);
            auth.SelectedIndex=plan.UseVault?1:plan.Profile==""?0:auth.Items.IndexOf(plan.Profile);
            Put(auth,208,352,312);
            Command(new Button(),"Manage keys",535,348,143,ManageKeys);
            auth.SelectedIndexChanged+=delegate{RefreshStatus();};
            notice.ForeColor=Color.FromArgb(115,69,10);
            notice.Text="Stay signed in. Save open reports yourself after a live import.";
            Put(notice,20,385,658,23);
            Caption("Run status",20,417,150,true);
            Command(new Button(),"View history",535,408,143,ShowHistory);
            Put(state,20,444,658,23);Put(last,20,468,658,49);
            Caption("Run once for this sales date using saved settings",20,520,650);
            salesDay.Value=plan.Clock(DateTime.UtcNow).Date.AddDays(-offset.SelectedIndex);
            Put(salesDay,20,544,200);
            Command(run,"Run now",232,540,135,RunNow);
            Command(new Button(),"Disable schedule",20,608,168,Disable);
            Command(new Button(),"Close",395,608,110,Close);
            Command(save,"Save schedule",515,608,163,Save);
            save.BackColor=Color.FromArgb(15,100,78);save.ForeColor=Color.White;
            watch.Tick+=delegate {
                if(process==null || !process.HasExited) return;
                watch.Stop();
                int code=process.ExitCode;
                process.Dispose();process=null;
                RefreshStatus();
                state.Text="Run now   |   "+AutomationPlan.Result(code);
            };
            RefreshStatus();
        }

        void RefreshStatus() {
            try {state.Text=new DailyTask(AutomationPlan.RunnerPath).Status();}
            catch(Exception) {state.Text="Windows Task Scheduler status unavailable.";}
            try {last.Text=AutomationPlan.History(AutomationPlan.Root).FirstOrDefault()??"No runs recorded.";}
            catch(Exception) {last.Text="History unavailable.";}
            bool mismatch=saved!=null && saved.SourceId!=sourceId;
            if(mismatch) state.Text="Source changed. Check the source and save again before running.";
            bool changed=saved!=null && (saved.UseVault!=(auth.SelectedIndex==1) ||
                saved.Profile!=(auth.SelectedIndex>1?(string)auth.SelectedItem:""));
            if(changed) state.Text="Authentication changed. Click Save schedule before Run now.";
            run.Enabled=saved!=null && !mismatch && !changed && process==null;
        }

        void ManageKeys() {
            using(var dialog=new Form{Text="Automation keys  |  Windows Credential Manager",
                StartPosition=FormStartPosition.CenterParent,Font=Font,AutoScaleMode=AutoScaleMode.Dpi,
                ClientSize=new Size(570,382),FormBorderStyle=FormBorderStyle.FixedDialog,MaximizeBox=false,MinimizeBox=false}) {
                var fields=new TextBox[3];
                string[] labels={"Access key ID","Secret access key","Session token (optional)"};
                for(int i=0;i<3;i++) {
                    dialog.Controls.Add(new Label{Text=labels[i],Left=16,Top=12+i*57,Width=530});
                    fields[i]=new TextBox{Left=16,Top=34+i*57,Width=538,UseSystemPasswordChar=true,MaxLength=4096};
                    dialog.Controls.Add(fields[i]);
                }
                var note=new Label{Left=16,Top=185,Width=540,Height=62,Text=
                    "Test and save checks listing access to the saved S3 folder. Saving replaces the automation keys for this Windows account on this PC. Programs running as this user can read them. Temporary tokens still expire."};
                var consent=new CheckBox{Left=16,Top=246,Width=540,Height=29,Text="Remember these keys in Windows Credential Manager for automation"};
                var result=new Label{Left=16,Top=279,Width=538,Height=48,ForeColor=Color.DarkSlateBlue};
                var store=new Button{Left=16,Top=332,Width=145,Height=34,Text="Test and save",Enabled=false};
                var test=new Button{Left=169,Top=332,Width=135,Height=34,Text="Test saved keys"};
                var forget=new Button{Left=312,Top=332,Width=126,Height=34,Text="Forget keys"};
                var close=new Button{Left=446,Top=332,Width=108,Height=34,Text="Close",DialogResult=DialogResult.Cancel};
                dialog.Controls.AddRange(new Control[]{note,consent,result,store,test,forget,close});
                dialog.CancelButton=close;
                consent.CheckedChanged+=delegate{store.Enabled=consent.Checked;};
                Action<bool> check=write=>{
                    int fallback=14;
                    try {
                        var login=write?new Login{Id=fields[0].Text.Trim(),Secret=fields[1].Text.Trim(),Token=fields[2].Text.Trim()}:
                            AutomationCredential.Current.Read();
                        if(login==null) {result.Text=AutomationPlan.Result(13);return;}
                        if(!System.Text.RegularExpressions.Regex.IsMatch(login.Id,@"\A[A-Z0-9]{20}\z") || String.IsNullOrEmpty(login.Secret)) {
                            result.Text="Enter a 20-character access key ID and the corresponding secret.";return;
                        }
                        fallback=2;
                        var source=DailySource.Load(DailySource.DefaultFile);
                        if(source==null || AutomationPlan.Identify(source)!=sourceId) {result.Text=AutomationPlan.Result(2);return;}
                        fallback=3;
                        Work.Run("Checking S3 folder access",0,p=>Reader.Files(login,source.Region,source.Bucket,source.Prefix));
                        if(write) {
                            fallback=14;
                            AutomationCredential.Current.Save(login);
                            foreach(var field in fields) field.Clear();
                            consent.Checked=false;
                        }
                        auth.SelectedIndex=1;
                        result.Text=write?"Folder access verified. Keys saved. Close this dialog and click Save schedule.":"Saved keys can list the daily folder.";
                    } catch(OperationCanceledException) {result.Text="Test cancelled. Keys unchanged.";}
                    catch(Exception e) {result.Text=AutomationPlan.Result(AutomationPlan.AwsFailure(e,fallback));}
                };
                store.Click+=delegate{if(consent.Checked) check(true);};
                test.Click+=delegate{check(false);};
                forget.Click+=delegate {
                    if(MessageBox.Show(dialog,"Remove the automation keys? Jobs using these keys will fail until they are replaced.",
                        "Forget keys",MessageBoxButtons.YesNo,MessageBoxIcon.Warning,MessageBoxDefaultButton.Button2)!=DialogResult.Yes) return;
                    try {
                        AutomationCredential.Current.Forget();
                        foreach(var field in fields) field.Clear();
                        consent.Checked=false;
                        result.Text="Automation keys removed. Other AWS credentials are unchanged.";
                    } catch(Exception) {result.Text="Windows could not remove the saved automation keys.";}
                };
                dialog.ShowDialog(this);
            }
        }

        void Save() {
            if(sourceId!=AutomationPlan.Identify(DailySource.Load(DailySource.DefaultFile)))
                throw new InvalidDataException("Source changed. Reopen Automation to review it.");
            var plan=new AutomationPlan{Enabled=enabled.Checked,SourceId=sourceId,Malaysia=zone.SelectedIndex==0,
                Minutes=time.Value.Hour*60+time.Value.Minute,Offset=offset.SelectedIndex,
                Folder=folder.Text.Trim(),Pattern=pattern.Text.Trim(),Interval=(int)interval.Value,Attempts=(int)attempts.Value,
                UseVault=auth.SelectedIndex==1,Profile=auth.SelectedIndex<2?"":(string)auth.SelectedItem};
            plan.Validate();
            if(plan.UseVault && AutomationCredential.Current.Read()==null)
                throw new InvalidDataException(AutomationPlan.Result(13));
            if(plan.Enabled && !Confirm("Enable daily imports at "+time.Text+" ("+zone.Text+")?\n"+
                "This creates or updates your Windows task. Managed rows will be replaced without prompting.\n"+
                "AWS authentication: "+auth.Text+"\n"+
                plan.Output(plan.Clock(DateTime.UtcNow).Date.AddDays(-plan.Offset)))) return;
            plan.Save();
            saved=plan;
            salesDay.Value=plan.Clock(DateTime.UtcNow).Date.AddDays(-plan.Offset);
            RefreshStatus();
            if(!saved.Enabled) state.Text="Settings saved. Scheduling is off. Run now is available.";
        }

        void Disable() {
            if(!Confirm("Remove this daily task? A write already in progress may finish.")) return;
            new DailyTask(AutomationPlan.RunnerPath).Remove();
            if(saved!=null) {
                saved.Enabled=false;
                saved.Version=Guid.NewGuid().ToString("N");
                DailySource.WriteSettings(AutomationPlan.FileName,saved.Lines());
            }
            enabled.Checked=false;
            RefreshStatus();
        }
        bool Confirm(string text) {
            return MessageBox.Show(this,text,Text,MessageBoxButtons.YesNo,MessageBoxIcon.Question,
                MessageBoxDefaultButton.Button2)==DialogResult.Yes;
        }
        void RunNow() {
            string date=salesDay.Value.ToString("yyyy-MM-dd",Inv);
            if(!Confirm("Import "+date+"? Closed reports replace managed rows. Open reports ask before corrections.\n"+
                saved.Output(salesDay.Value))) return;
            process=Process.Start(new ProcessStartInfo(AutomationPlan.RunnerPath,"--run-now "+saved.Version+" "+date){
                UseShellExecute=false,CreateNoWindow=true,WorkingDirectory=Path.GetDirectoryName(AutomationPlan.RunnerPath)});
            run.Enabled=false;
            state.Text="Run started. You can close this dialog and check history later.";
            watch.Start();
        }
        internal static void ShowHistory() {
            using(var dialog=new Form{Text="Automation history  |  Latest first",StartPosition=FormStartPosition.CenterParent,
                ClientSize=new Size(800,420)}) {
                dialog.Controls.Add(new TextBox{Multiline=true,ReadOnly=true,Dock=DockStyle.Fill,ScrollBars=ScrollBars.Vertical,
                    WordWrap=true,Text=String.Join(Environment.NewLine+Environment.NewLine,AutomationPlan.History(AutomationPlan.Root))});
                dialog.ShowDialog();
            }
        }
        protected override void Dispose(bool disposing) {
            if(disposing) {watch.Dispose();if(process!=null) process.Dispose();}
            base.Dispose(disposing);
        }
    }
}
