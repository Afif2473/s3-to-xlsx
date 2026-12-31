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
        internal SourcePicker(bool template=false) {
            this.template=template;
            Text="S3  |  Import CSV files";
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
            var connect=new Button();
            Command(connect,"Connect",855,28,136,Discover);
            Field("Bucket",bucket,18,73,340);
            Field("Region",region,372,73,154);
            Field("Folder prefix (optional)",prefix,540,73,302);
            Command(new Button(),"Browse folders",855,89,136,Browse);
            Command(new Button(),"Track selected folder",18,145,180,()=>Track(Tree.SelectedNode));
            Command(new Button(),"Select all",206,145,98,()=>CheckAll(true));
            Command(new Button(),"Clear",310,145,70,()=>CheckAll(false));
            Tree.SetBounds(18,185,362,288);
            Tree.Anchor=AnchorStyles.Top|AnchorStyles.Left|AnchorStyles.Bottom;
            Tree.ItemHeight=23;
            Controls.Add(Tree);
            summary=LabelAt("Preview the selected files before importing.",395,153,596);
            grid.SetBounds(395,185,596,288);
            grid.Anchor=AnchorStyles.Top|AnchorStyles.Left|AnchorStyles.Right|AnchorStyles.Bottom;
            grid.ReadOnly=true;grid.AllowUserToAddRows=false;grid.AllowUserToDeleteRows=false;
            grid.RowHeadersVisible=false;grid.BackgroundColor=Color.WhiteSmoke;
            grid.AlternatingRowsDefaultCellStyle.BackColor=Color.AliceBlue;
            grid.ClipboardCopyMode=DataGridViewClipboardCopyMode.Disable;
            Controls.Add(grid);
            direct=LabelAt(DirectHint,18,488,973);
            direct.AutoEllipsis=true;
            path.SetBounds(18,511,973,26);Controls.Add(path);
            status=LabelAt("",18,557,635);
            status.Height=70;
            status.ForeColor=Color.FromArgb(24,75,105);
            Command(preview,"Preview",666,573,135,Preview);
            Command(import,template?"Review destination":"Import into Excel",813,573,178,null);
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
            Changed();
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
                if(leaves.Count==1) {leaves[0].Checked=true;leaves[0].EnsureVisible();}
            } finally {Tree.EndUpdate();}
            if(keys.Length!=1) status.Text=keys.Length==0?"No CSV files found. Check the prefix.":keys.Length+" files found. Check boxes for fixed files, or click a folder name and choose Track selected folder.";
        }
        void Preview() {
            var login=Credentials;
            var paths=Sources;
            if(template && (paths.Length!=1 || TrackedFolder!=null))
                throw new InvalidDataException("Choose one daily CSV without folder tracking.");
            string code=RegionCode;
            Changed(true);
            var data=Work.Run("Checking selected files",paths.Length,p=>Reader.FetchMany(paths,code,login,null,null,p));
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
            Ready=data;import.Enabled=true;
        }
    }
}
