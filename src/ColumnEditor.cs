using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace Sales {
    internal sealed class ColumnEditor : Form {
        readonly Data raw;
        internal readonly DataGridView Grid=new DataGridView();
        internal ColumnMap Result {get;private set;}
        internal Data Preview {get;private set;}
        internal bool Save {get;private set;}

        internal ColumnEditor(Data raw,ColumnMap prior,bool canSave) {
            this.raw=raw;
            Text="Daily Import  |  Columns";
            AutoScaleMode=AutoScaleMode.Dpi;
            Font=new Font("Segoe UI",9);
            StartPosition=FormStartPosition.CenterParent;
            ClientSize=new Size(800,500);
            MinimumSize=new Size(740,420);
            var help=new Label{Left=16,Top=12,Width=768,Height=42,Anchor=AnchorStyles.Top|AnchorStyles.Left|AnchorStyles.Right};
            help.Text=prior!=null && !prior.Matches(raw.Headers)
                ?"CSV headers changed. Review all fields before replacing the saved mapping. The grid shows the current CSV order."
                :"All fields are required. Edit Excel headers and types, then move rows to set the Excel column order. Use Text for IDs.";
            Controls.Add(help);
            Grid.SetBounds(16,56,768,344);
            Grid.Anchor=AnchorStyles.Top|AnchorStyles.Bottom|AnchorStyles.Left|AnchorStyles.Right;
            Grid.AllowUserToAddRows=Grid.AllowUserToDeleteRows=Grid.AllowUserToResizeRows=false;
            Grid.MultiSelect=false;
            Grid.RowHeadersVisible=false;
            Grid.AutoSizeColumnsMode=DataGridViewAutoSizeColumnsMode.Fill;
            Grid.Columns.Add("source","CSV header");
            Grid.Columns.Add("sample","First row");
            Grid.Columns.Add("output","Excel header");
            var type=new DataGridViewComboBoxColumn{HeaderText="Type",FillWeight=60};
            type.Items.AddRange("Auto","Text","Number");
            Grid.Columns.Add(type);
            Grid.Columns[0].ReadOnly=Grid.Columns[1].ReadOnly=true;
            foreach(DataGridViewColumn column in Grid.Columns) {
                column.SortMode=DataGridViewColumnSortMode.NotSortable;
                if(column.ReadOnly) column.DefaultCellStyle.BackColor=Color.AliceBlue;
            }
            Controls.Add(Grid);
            bool restore=prior!=null && prior.Matches(raw.Headers);
            for(int i=0;i<raw.Headers.Length;i++) {
                string name=restore?prior.Source[i]:raw.Headers[i];
                Grid.Rows.Add(name,raw.Values[0,Array.IndexOf(raw.Headers,name)],
                    restore?prior.Output[i]:name,restore?prior.Types[i]:"Auto");
            }
            ButtonAt("Move up",16,410,92,()=>MoveRow(-1));
            ButtonAt("Move down",114,410,102,()=>MoveRow(1));
            if(canSave && prior!=null)
                ButtonAt("Clear saved mapping",16,450,180,()=>{
                    if(MessageBox.Show(this,"Remove the saved column mapping and keep the folder?",
                        "Clear mapping",MessageBoxButtons.YesNo,MessageBoxIcon.Question,
                        MessageBoxDefaultButton.Button2)==DialogResult.Yes) DialogResult=DialogResult.Retry;
                });
            ButtonAt("Cancel",674,450,110,()=>DialogResult=DialogResult.Cancel);
            ButtonAt("Preview once",362,450,135,()=>Accept(false));
            ButtonAt("Save and preview",504,450,162,()=>Accept(true)).Enabled=canSave;
            Controls.Add(new Label{Left=234,Top=416,Width=540,Height=30,Anchor=AnchorStyles.Bottom|AnchorStyles.Left,
                Text=canSave?"Save replaces the column settings for the selected daily folder.":
                    "To enable saving, select a folder and use Save folder first."});
        }

        Button ButtonAt(string title,int x,int y,int width,Action action) {
            var button=new Button{Text=title,Left=x,Top=y,Width=width,Height=32,
                Anchor=AnchorStyles.Bottom|(y==450?AnchorStyles.Right:AnchorStyles.Left)};
            button.Click+=delegate{action();};
            Controls.Add(button);
            return button;
        }

        internal void MoveRow(int delta) {
            if(Grid.CurrentCell==null || !Grid.EndEdit()) return;
            int index=Grid.CurrentCell.RowIndex, next=index+delta;
            if(next<0 || next>=Grid.Rows.Count) return;
            var row=Grid.Rows[index];
            Grid.Rows.RemoveAt(index);
            Grid.Rows.Insert(next,row);
            Grid.CurrentCell=Grid.Rows[next].Cells[2];
        }

        internal ColumnMap ReadMap() {
            if(!Grid.EndEdit()) throw new InvalidDataException("Finish editing the current column.");
            Func<int,string[]> values=index=>Grid.Rows.Cast<DataGridViewRow>()
                .Select(row=>Convert.ToString(row.Cells[index].Value)).ToArray();
            return new ColumnMap(values(0),values(2),values(3));
        }

        void Accept(bool save) {
            try {
                Result=ReadMap();
                Preview=Work.Run("Checking column types",1,p=>Result.Apply(raw));
                Save=save;
                DialogResult=DialogResult.OK;
            } catch(OperationCanceledException) {return;}
            catch(InvalidDataException e) {MessageBox.Show(this,e.Message,"Check columns");}
        }
    }
}
