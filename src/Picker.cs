using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace Sales {
    // Use a modal progress window so Excel's UI thread is free to pump events.
    // Only the network and CSV parsing work runs on the background thread.
    internal static class Work {
        internal static T Run<T>(string title,int total,Func<Action<int>,T> operation) {
            using(var dialog=new Form{Text=title,ClientSize=new Size(450,120),StartPosition=FormStartPosition.CenterParent,
                FormBorderStyle=FormBorderStyle.FixedDialog,MinimizeBox=false,MaximizeBox=false}) {
                var label=new Label{Left=18,Top=15,Width=410,Text=title+"..."};
                var bar=new ProgressBar{Left=18,Top=42,Width=414,Height=16,Maximum=Math.Max(1,total),
                    Style=total>0 ? ProgressBarStyle.Continuous : ProgressBarStyle.Marquee};
                var cancel=new Button{Left=330,Top=74,Width=102,Height=30,Text="Cancel"};
                dialog.Controls.AddRange(new Control[]{label,bar,cancel});
                int stopped=0;
                bool done=false;
                T value=default(T);
                Exception error=null;
                cancel.Click+=delegate {
                    Interlocked.Exchange(ref stopped,1);
                    label.Text="Cancelling after this request...";
                    cancel.Enabled=false;
                };
                dialog.FormClosing+=(s,e)=>{if(!done){e.Cancel=true;cancel.PerformClick();}};
                dialog.Shown+=async delegate {
                    try {
                        value=await Task.Run(()=>operation(i=>{
                            if(Volatile.Read(ref stopped)!=0) throw new OperationCanceledException();
                            dialog.BeginInvoke((Action)delegate {
                                if(stopped==0) {bar.Value=i;label.Text=String.Format("{0} of {1} files checked",i,total);}
                            });
                        }));
                    } catch(Exception ex){error=ex;}
                    finally {done=true;dialog.Close();}
                };
                dialog.ShowDialog();
                if(stopped!=0) throw new OperationCanceledException();
                if(error!=null) throw error;
                return value;
            }
        }
    }

    internal enum ImportMode { Table, Refresh, Selection, DatedTemplate, Daily }

    internal sealed class SourcePicker : Form {
        readonly TextBox id=new TextBox(),secret=new TextBox(),token=new TextBox(),region=new TextBox(),prefix=new TextBox(),path=new TextBox();
        readonly ComboBox bucket=new ComboBox();
        internal readonly TreeView Tree=new TreeView{CheckBoxes=true,HideSelection=false,ShowNodeToolTips=true};
        readonly Button preview=new Button(),import=new Button();
        readonly Label status=new Label(),summary=new Label();
        readonly DataGridView grid=new DataGridView();
        readonly List<TreeNode> leaves=new List<TreeNode>();
        bool checking;
        string[][] discovered=new string[0][];
        internal string TrackedFolder {get;private set;}
        readonly Label direct;
        const string DirectHint="Or paste one exact S3 path and enter its region to skip discovery";
        internal Data Ready {get;private set;}
        internal string[] Sources {
            get {
                if(path.Text.Trim().Length>0) return new[]{path.Text.Trim()};
                return leaves.Where(t=>t.Checked).Select(t=>"s3://"+bucket.Text.Trim()+"/"+(string)t.Tag).ToArray();
            }
        }
        internal string RegionCode {get{return region.Text.Trim();}}
        internal Login Credentials {get{return new Login{Id=id.Text.Trim(),Secret=secret.Text,Token=token.Text.Trim()};}}

        Label LabelAt(string text,int x,int y,int w) {
            var l=new Label{Text=text,Left=x,Top=y,Width=w,Height=20,UseMnemonic=false};
            Controls.Add(l);return l;
        }
        void Field(string title,Control box,int x,int y,int w) {
            LabelAt(title,x,y,w);
            box.SetBounds(x,y+21,w,26);
            Controls.Add(box);
        }
        void Command(Button b,string title,int x,int y,int w,Action action) {
            b.SetBounds(x,y,w,33);
            b.Text=title;
            if(action!=null) b.Click+=delegate{Request(action);};
            Controls.Add(b);
        }
        readonly bool template;
        readonly bool daily;
        readonly bool automatic;
        internal readonly DateTimePicker SalesDay=new DateTimePicker{Format=DateTimePickerFormat.Custom,
            CustomFormat="yyyy-MM-dd",Value=DailyRoute.Yesterday(DateTime.Now)};
        readonly TextBox dateHeader=new TextBox{Text="SaleDate"};
        TreeNode dailyNode;
        string dailyError;
        internal DailyRoute Route {get;private set;}
        string preferenceFile;
        DailySource saved;
        readonly Button saveFolder=new Button(),useFolder=new Button(),forgetFolder=new Button();
        readonly Button columns=new Button();
        readonly TextBox savedLabel=new TextBox{ReadOnly=true,TabStop=false};
        internal SourcePicker(ImportMode mode=ImportMode.Table,string sourceFile=null) {
            automatic=mode==ImportMode.Daily;
            daily=mode==ImportMode.DatedTemplate;
            template=mode==ImportMode.Selection || daily || automatic;
            Text=automatic?"S3  |  Daily Import":daily?"S3  |  Import by Date":"S3  |  Import CSV files";
            AutoScaleMode=AutoScaleMode.Dpi;
            Font=new Font("Segoe UI",9);
            BackColor=Color.White;
            StartPosition=FormStartPosition.CenterScreen;
            ClientSize=new Size(1010,644);
            MinimumSize=new Size(840,550);
            AutoScroll=true;
            id.UseSystemPasswordChar=secret.UseSystemPasswordChar=token.UseSystemPasswordChar=true;
            Field("Access key ID",id,18,12,218);
            Field("Secret key",secret,250,12,294);
            Field("Session token (optional)",token,558,12,284);
            if(!daily) {
                Command(new Button(),"Connect",855,28,136,Discover);
                Field("Bucket",bucket,18,73,340);
                Field("Region",region,372,73,154);
                Field("Folder prefix (optional)",prefix,540,73,302);
                Command(new Button(),"Browse folders",855,89,136,Browse);
                if(automatic) {
                    Tree.CheckBoxes=false;
                    Tree.HideSelection=false;
                    Field("Sales date",SalesDay,18,127,172);
                    Field("Date column",dateHeader,205,127,175);
                    Tree.AfterSelect+=(s,e)=>{if(!checking) SelectDaily(e.Node);};
                    SalesDay.ValueChanged+=delegate{SelectDaily(dailyNode);};
                    dateHeader.TextChanged+=delegate{SelectDaily(dailyNode);};
                } else {
                    Command(new Button(),"Track selected folder",18,145,180,()=>Track(Tree.SelectedNode));
                    Command(new Button(),"Select all",206,145,98,()=>CheckAll(true));
                    Command(new Button(),"Clear",310,145,70,()=>CheckAll(false));
                }
                Tree.SetBounds(18,185,362,288);
                Tree.Anchor=AnchorStyles.Top|AnchorStyles.Left|AnchorStyles.Bottom;
                Tree.ItemHeight=23;
                Controls.Add(Tree);
            }
            summary=LabelAt("Preview the selected files before importing.",395,153,596);
            grid.SetBounds(395,185,596,288);
            grid.Anchor=AnchorStyles.Top|AnchorStyles.Left|AnchorStyles.Right|AnchorStyles.Bottom;
            grid.ReadOnly=true;grid.AllowUserToAddRows=false;grid.AllowUserToDeleteRows=false;
            grid.RowHeadersVisible=false;grid.BackgroundColor=Color.WhiteSmoke;
            grid.AlternatingRowsDefaultCellStyle.BackColor=Color.AliceBlue;
            grid.ClipboardCopyMode=DataGridViewClipboardCopyMode.Disable;
            Controls.Add(grid);
            if(automatic) {
                Command(saveFolder,"Save folder",395,132,135,SaveFolder);
                Command(useFolder,"Use saved folder",540,132,165,UseFolder);
                Command(forgetFolder,"Forget folder",715,132,135,ForgetFolder);
                Command(columns,"Columns",860,132,131,EditColumns);
                savedLabel.SetBounds(395,171,596,26);
                savedLabel.Anchor=AnchorStyles.Top|AnchorStyles.Left|AnchorStyles.Right;
                Controls.Add(savedLabel);
                summary.Top=204;
                grid.SetBounds(395,230,596,243);
                try {
                    preferenceFile=sourceFile ?? DailySource.DefaultFile;
                    saved=DailySource.Load(preferenceFile);
                    ShowPreference();
                } catch(Exception e) {
                    if(!PreferenceError(e)) throw;
                    savedLabel.Text="Cannot read saved folder. Forget it or save another folder.";
                    useFolder.Enabled=false;
                    forgetFolder.Enabled=preferenceFile!=null;
                }
            }
            direct=LabelAt(DirectHint,18,488,973);
            direct.AutoEllipsis=true;
            path.Name="DirectPath";
            path.SetBounds(18,511,973,26);Controls.Add(path);
            status=LabelAt("",18,557,635);
            status.Height=70;
            status.ForeColor=Color.FromArgb(24,75,105);
            Command(preview,"Preview",666,573,135,Preview);
            Command(import,this.template?"Review destination":"Import into Excel",813,573,178,null);
            import.DialogResult=DialogResult.OK;
            import.BackColor=Color.FromArgb(15,100,78);import.ForeColor=Color.White;
            foreach(Control c in new Control[]{direct,path,status}) c.Anchor=AnchorStyles.Bottom|AnchorStyles.Left;
            path.Anchor|=AnchorStyles.Right;
            foreach(Control c in new Control[]{preview,import}) c.Anchor=AnchorStyles.Bottom|AnchorStyles.Right;
            Tree.AfterCheck+=(s,e)=>{
                if(checking) return;
                checking=true;
                try {
                    CheckBranch(e.Node,e.Node.Checked);
                    for(TreeNode parent=e.Node.Parent;parent!=null;parent=parent.Parent)
                        parent.Checked=parent.Nodes.Cast<TreeNode>().All(n=>n.Checked);
                    path.Clear();
                } finally {checking=false;}
                Changed();
            };
            path.TextChanged+=delegate {
                if(checking) return;
                if(automatic) {
                    Tree.SelectedNode=null;
                    SelectDaily(null);
                    return;
                }
                if(path.Text.Length>0) CheckAll(false);
                Changed();
            };
            bucket.TextChanged+=delegate {
                ClearFiles();
                var row=discovered.FirstOrDefault(r=>r[0]==bucket.Text);
                region.Text=row==null?"":row[1];
                status.Text="Check the region and choose Browse folders.";
            };
            prefix.TextChanged+=delegate{ClearFiles();};
            region.TextChanged+=delegate{Changed();};
            foreach(var input in new[]{id,secret,token}) input.TextChanged+=delegate{
                if(discovered.Length>0) {
                    discovered=new string[0][];
                    bucket.Items.Clear();bucket.Text="";
                    ClearFiles();
                }
                Changed();
            };
            if(daily) DailyFields();
            else Changed();
        }
        static bool PreferenceError(Exception e) {
            return e is IOException || e is InvalidDataException || e is UnauthorizedAccessException ||
                e is System.Security.SecurityException;
        }
        void ShowPreference() {
            useFolder.Enabled=forgetFolder.Enabled=saved!=null;
            savedLabel.Text=saved==null?"No saved folder. Select a folder to remember it on this PC.":"Saved: "+saved.Display;
        }
        internal void SaveFolder() {
            if(dailyNode==null || dailyNode.Tag!=null ||
               !dailyNode.Name.StartsWith(prefix.Text,StringComparison.Ordinal))
                throw new InvalidDataException("Select a folder within the listing, not a single CSV.");
            var source=new DailySource(bucket.Text.Trim(),RegionCode,dailyNode.Name,dateHeader.Text.Trim(),
                SameFolder ? saved.Map : null);
            SavePreference(source);
            Changed();
            status.Text="Folder saved for this Windows user. Credentials and sales date are excluded.";
        }
        bool SameFolder {
            get {return saved!=null && dailyNode!=null && dailyNode.Tag==null &&
                saved.Bucket==bucket.Text.Trim() && saved.Region==RegionCode &&
                saved.Prefix==dailyNode.Name && saved.Column==dateHeader.Text.Trim();}
        }
        internal ColumnMap ActiveMap {
            get {return saved!=null && Route!=null && dailyNode!=null && saved.Region==RegionCode &&
                Route.Path.StartsWith("s3://"+saved.Bucket+"/"+saved.Prefix,StringComparison.Ordinal)
                ? saved.Map : null;}
        }
        void SavePreference(DailySource source) {
            try {source.Save(preferenceFile);}
            catch(Exception e) {
                if(!PreferenceError(e)) throw;
                throw new InvalidDataException("Cannot save the daily folder. Check access to local application data.");
            }
            saved=source;
            ShowPreference();
        }
        internal void ForgetFolder() {
            try {System.IO.File.Delete(preferenceFile);}
            catch(Exception e) {
                if(!PreferenceError(e)) throw;
                throw new InvalidDataException("Cannot remove the saved daily folder. Check local file permissions.");
            }
            saved=null;
            ShowPreference();
            Changed();
            status.Text="Saved folder removed. The current selection is unchanged.";
        }
        void UseFolder() {
            var login=Credentials;
            LoadSaved(source=>Work.Run("Listing saved daily folder",0,
                p=>Reader.Files(login,source.Region,source.Bucket,source.Prefix)));
        }
        internal void LoadSaved(Func<DailySource,string[]> list) {
            ClearFiles();
            var source=saved;
            if(source==null) throw new InvalidDataException("Save a daily folder first.");
            bucket.Text=source.Bucket;
            region.Text=source.Region;
            prefix.Text=source.Prefix;
            dateHeader.Text=source.Column;
            var keys=list(source);
            if(keys.Any(key=>!key.StartsWith(source.Prefix,StringComparison.Ordinal)))
                throw new InvalidDataException("Listing returned files outside the saved folder.");
            ShowFiles(keys);
            if(keys.Length==0) return;
            TreeNode node=Tree.Nodes.Find(source.Prefix,true).Single(n=>n.Name==source.Prefix);
            Tree.SelectedNode=node;
            node.EnsureVisible();
            if(dailyNode!=node) SelectDaily(node);
        }
        internal void SelectDaily(TreeNode node) {
            dailyNode=node;
            checking=true;
            Route=null;
            dailyError=null;
            try {
                if(node!=null) {
                    path.Clear();
                    if(node.Tag==null && !node.Name.StartsWith(prefix.Text,StringComparison.Ordinal))
                        throw new InvalidDataException("Choose a folder within the listed prefix.");
                    string key=(string)node.Tag ?? DailyRoute.FindFile(leaves.Select(t=>(string)t.Tag).ToArray(),node.Name,SalesDay.Value);
                    path.Text="s3://"+bucket.Text.Trim()+"/"+key;
                }
                if(path.Text.Trim()!="") Route=new DailyRoute(SalesDay.Value,path.Text.Trim(),dateHeader.Text);
            } catch(InvalidDataException e) {dailyError=e.Message;}
            finally {checking=false;}
            Changed();
        }
        void DailyFields() {
            path.ReadOnly=true;
            var day=new DateTimePicker{Format=DateTimePickerFormat.Custom,CustomFormat="yyyy-MM-dd",
                Value=DailyRoute.Yesterday(DateTime.Now)};
            var source=new TextBox{Text=DailyRoute.DemoPath};
            var book=new TextBox{Text="{MMMM} {yyyy}.xlsx"};
            var tab=new TextBox{Text="{dd}"};
            var address=new TextBox{Text="A4:K3004"};
            var column=new TextBox{Text="SaleDate"};
            Field("Region",region,855,12,136);
            Field("S3 path pattern   |   Replace YOUR-BUCKET and adjust the key if needed",source,18,73,973);
            Field("Sales date (defaults to yesterday on this PC)",day,18,145,360);
            Field("Active workbook pattern including extension",book,18,207,360);
            Field("Sheet pattern",tab,18,269,150);
            Field("Range with headers",address,185,269,193);
            Field("CSV date column (yyyy-MM-dd)",column,18,331,360);
            LabelAt("{date} = yyyy-MM-dd     {MMMM} = January",18,404,360);
            LabelAt("{yyyy} = 2026   {MM} = 01   {dd} = 08   {d} = 8",18,428,360);
            Action update=delegate {
                Route=null;
                try {
                    Route=new DailyRoute(day.Value,source.Text,book.Text,tab.Text,address.Text,column.Text);
                    path.Text=Route.Path;
                    Changed();
                } catch(InvalidDataException e) {
                    path.Clear();
                    Changed();
                    status.Text=e.Message;
                }
            };
            day.ValueChanged+=delegate{update();};
            foreach(var input in new[]{source,book,tab,address,column}) input.TextChanged+=delegate{update();};
            update();
        }
        static void CheckBranch(TreeNode node,bool value) {
            node.Checked=value;
            foreach(TreeNode child in node.Nodes) CheckBranch(child,value);
        }
        void CheckAll(bool value) {
            checking=true;
            Tree.BeginUpdate();
            try {
                if(value) path.Clear();
                foreach(TreeNode node in Tree.Nodes) CheckBranch(node,value);
            } finally {Tree.EndUpdate();checking=false;}
            Changed();
        }
        void ClearFiles() {
            if(automatic) {dailyNode=null;Route=null;dailyError=null;}
            leaves.Clear();Tree.Nodes.Clear();path.Clear();Changed();
        }
        internal void Track(TreeNode node) {
            if(node==null || node.Tag!=null)
                throw new InvalidDataException("Click a folder name in the tree, then choose Track selected folder.");
            if(!node.Name.StartsWith(prefix.Text,StringComparison.Ordinal))
                throw new InvalidDataException("Browse a broader prefix before tracking this parent folder.");
            CheckAll(false);
            path.Clear();
            node.Checked=true;
            TrackedFolder="s3://"+bucket.Text.Trim()+"/"+node.Name;
            direct.Text="Tracking all CSVs under "+TrackedFolder+" on refresh. Changing checkboxes switches to fixed files.";
        }
        void Changed(bool keepFolder=false) {
            if(!keepFolder) {TrackedFolder=null;direct.Text=DirectHint;}
            Ready=null;import.Enabled=false;
            grid.Rows.Clear();grid.Columns.Clear();
            int count=Sources.Length;
            preview.Enabled=count>0 && count<=Reader.MaxFiles && RegionCode!="";
            summary.Text="Preview shows up to 100 rows from the combined table.";
            if(automatic) {
                direct.Text="Selected CSV or direct S3 path (enter its region to skip discovery)";
                saveFolder.Enabled=preferenceFile!=null && dailyNode!=null && dailyNode.Tag==null &&
                    dailyNode.Name.StartsWith(prefix.Text,StringComparison.Ordinal) && RegionCode!="";
                preview.Enabled=Route!=null && RegionCode!="";
                columns.Enabled=preview.Enabled;
                if(ActiveMap!=null) summary.Text="Saved column order and types will be applied. Choose Columns to review.";
                status.Text=dailyError ?? (Route==null?"Click a folder or CSV, or paste one S3 path. Yesterday is based on this PC.":
                    "Sales date "+Route.Date+"   |   Worksheet "+Route.Tab+" in the active workbook. Preview to check all rows.");
                return;
            }
            if(daily) {
                direct.Text="Resolved S3 path";
                preview.Enabled=Route!=null && RegionCode!="";
                status.Text=Route==null?"Check the date and patterns.":
                    Route.Workbook+" / "+Route.Tab+" / "+Route.Address+"\nEnter credentials and region, then preview.";
                return;
            }
            status.Text=count==0?"Connect and browse, or enter a direct path. Credentials stay in this Excel session.":
                count>Reader.MaxFiles?"Choose up to 1,000 files.":count+" selected. Click Preview to validate every row. Paths and data are saved in the workbook.";
        }
        void Request(Action action) {
            try {action();}
            catch(OperationCanceledException){status.Text="Cancelled. No changes were made.";}
            catch(InvalidDataException e){status.Text=e.Message;MessageBox.Show(this,e.Message,"Check the selection");}
            catch(Exception e){status.Text="Could not complete the request ("+e.GetType().Name+"). Check the connection.";}
        }
        void Discover() {
            var login=Credentials;
            var endpoint=RegionCode==""?"ap-southeast-2":RegionCode;
            ShowBuckets(Work.Run("Discovering buckets",0,p=>Reader.Buckets(login,endpoint)));
        }
        internal void ShowBuckets(string[][] rows) {
            discovered=rows;
            bucket.Items.Clear();bucket.Text="";ClearFiles();
            foreach(var row in rows) bucket.Items.Add(row[0]);
            status.Text=rows.Length==0?"No owned buckets found. Type a bucket name and region.":"Select a bucket, then choose Browse folders.";
            if(rows.Length==1) bucket.SelectedIndex=0;
            else if(Visible && rows.Length>1) bucket.DroppedDown=true;
        }
        void Browse() {
            var login=Credentials;
            string name=bucket.Text.Trim(),code=RegionCode,folder=prefix.Text;
            ShowFiles(Work.Run("Listing CSV files",0,p=>Reader.Files(login,code,name,folder)));
        }
        internal void ShowFiles(string[] keys) {
            ClearFiles();
            Tree.BeginUpdate();
            try {
                var folders=new Dictionary<string,TreeNode>(StringComparer.Ordinal);
                foreach(string key in keys.OrderBy(k=>k,StringComparer.Ordinal)) {
                    var parent=Tree.Nodes;
                    var segments=key.Split('/');
                    string full="";
                    for(int i=0;i<segments.Length-1;i++) {
                        full+=segments[i]+"/";
                        TreeNode node;
                        if(!folders.TryGetValue(full,out node)) {
                            node=parent.Add(segments[i]+"/");
                            node.Name=full;node.ToolTipText=full;
                            folders.Add(full,node);
                        }
                        parent=node.Nodes;
                    }
                    var leaf=parent.Add(segments.Last());
                    leaf.Tag=key;leaf.ToolTipText=key;
                    leaves.Add(leaf);
                }
                foreach(var node in folders.Values)
                    if(node.Nodes.Cast<TreeNode>().Any(n=>n.Tag==null)) node.Expand();
                if(!automatic && leaves.Count==1) {leaves[0].Checked=true;leaves[0].EnsureVisible();}
            } finally {Tree.EndUpdate();}
            if(automatic) {
                status.Text=keys.Length==0?"No CSV files found. Check the prefix.":"Click a folder to find the selected date, or choose a specific CSV.";
                return;
            }
            if(keys.Length!=1) status.Text=keys.Length==0?"No CSV files found. Check the prefix.":keys.Length+" files found. Check boxes for fixed files, or click a folder name and choose Track selected folder.";
        }
        void EditColumns() {
            var route=Route;
            var login=Credentials;
            string code=RegionCode;
            Changed(true);
            var raw=Work.Run("Reading daily CSV as text",1,p=>{
                var data=Reader.FetchText(route.Path,code,login,p);
                route.Validate(data);
                return data;
            });
            using(var editor=new ColumnEditor(raw,ActiveMap,SameFolder)) {
                var action=editor.ShowDialog(this);
                if(action==DialogResult.Retry) {
                    SaveMap(null);
                    Changed();
                    status.Text="Saved mapping cleared. Preview to use the original CSV headers and automatic types.";
                    return;
                }
                if(action!=DialogResult.OK) return;
                if(editor.Save) SaveMap(editor.Result);
                Display(editor.Preview);
                status.Text=(editor.Save?"Column mapping saved. ":"One-time mapping. ")+route.Date+
                    " verified. Review worksheet "+route.Tab+" before writing.";
            }
        }
        internal void SaveMap(ColumnMap map) {
            if(!SameFolder) throw new InvalidDataException("Select the saved folder before saving columns.");
            SavePreference(new DailySource(saved.Bucket,saved.Region,saved.Prefix,saved.Column,map));
        }
        void Preview() {
            var login=Credentials;
            var paths=Sources;
            if(template && (paths.Length!=1 || TrackedFolder!=null))
                throw new InvalidDataException("Choose one daily CSV without folder tracking.");
            string code=RegionCode;
            Changed(true);
            var route=Route;
            var map=ActiveMap;
            var data=Work.Run("Checking selected files",paths.Length,p=>{
                if(map!=null) {
                    var raw=Reader.FetchText(route.Path,code,login,p);
                    route.Validate(raw);
                    return map.Apply(raw);
                }
                var result=Reader.FetchMany(paths,code,login,null,null,p);
                if(route!=null) route.Validate(result);
                return result;
            });
            Display(data);
        }
        internal void Display(Data data) {
            grid.Rows.Clear();grid.Columns.Clear();
            foreach(var name in data.Headers) grid.Columns.Add(name,name);
            int shown=Math.Min(data.Count,100);
            for(int i=0;i<shown;i++) {
                var row=new object[data.Headers.Length];
                for(int j=0;j<row.Length;j++) row[j]=data.Values[i,j];
                grid.Rows.Add(row);
            }
            summary.Text=String.Format("{0:N0} files   |   {1:N0} rows   |   {2} columns   |   First {3} rows",Sources.Length,data.Count,data.Headers.Length,shown);
            status.Text=data.DifferentColumns?"Column sets differ. Matched by name and left missing values blank.":"All files validated. Import writes this selection into one new S3Sales table.";
            if(template) status.Text="Choose one daily CSV. Review the selected destination before writing.";
            if(daily) status.Text=Route.Date+" verified for all rows. Review "+Route.Workbook+" / "+Route.Tab+" / "+Route.Address;
            if(automatic) status.Text=Route.Date+" verified for all rows. Review worksheet "+Route.Tab+" before writing.";
            if(ActiveMap!=null) status.Text="Saved columns applied. "+status.Text;
            Ready=data;import.Enabled=true;
        }
    }
}
