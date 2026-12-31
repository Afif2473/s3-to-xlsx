using System;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using Extensibility;
using Microsoft.Office.Core;

[assembly:System.Runtime.CompilerServices.InternalsVisibleTo("PilotTests")]
[assembly:System.Runtime.CompilerServices.InternalsVisibleTo("Sales.Runner")]
namespace Sales {
    public static class Sheet {
        public const string Name="S3Sales";
        public static string[] Headers(dynamic table) {
            int cols=table.ListColumns.Count;
            string[] names=new string[cols];
            for(int i=0;i<cols;i++) names[i]=table.ListColumns[i+1].Name;
            return names;
        }

        public static dynamic Create(dynamic book,string path,string region,Data data) {
            return CreateMany(book,new[]{path},region,data);
        }
        public static string[] SavedPaths(dynamic sheet) {
            string first=Convert.ToString(sheet.Cells[1,1].Value2);
            string marker=Convert.ToString(sheet.Cells[1,4].Value2);
            if(marker=="") return new[]{first}; // v0.1
            int count;
            if(!marker.StartsWith("files=") || !Int32.TryParse(marker.Substring(6),out count) ||
               count<1 || count>Reader.MaxFiles) throw new InvalidDataException("Invalid saved file selection.");
            var paths=new string[count];
            paths[0]=first;
            for(int i=1;i<count;i++) paths[i]=Convert.ToString(sheet.Cells[1,4+i].Value2);
            if(paths.Any(p=>!p.StartsWith("s3://") || p.Split('/').Length<4 || p.Split('/')[2]!=first.Split('/')[2]))
                throw new InvalidDataException("The saved paths must refer to one bucket.");
            return paths;
        }
        public static string SavedFolder(dynamic sheet) {
            if(Convert.ToString(sheet.Cells[1,4].Value2)!="folder=v1") return null;
            return Convert.ToString(sheet.Cells[1,1].Value2);
        }
        public static dynamic CreateMany(dynamic book,string[] paths,string region,Data data,string folder=null) {
            if(book.ReadOnly || book.ProtectStructure) throw new InvalidDataException("Use a writable workbook.");
            foreach(dynamic ws in book.Worksheets)
                foreach(dynamic tbl in ws.ListObjects)
                    if(String.Equals((string)tbl.Name,Name,StringComparison.OrdinalIgnoreCase))
                        throw new InvalidDataException("This workbook already has S3Sales. Refresh it instead.");
            dynamic sheet=book.Worksheets.Add();
            try {
                int cols=data.Headers.Length;
                sheet.Range["A1:C1"].NumberFormat="@";
                sheet.Cells[1,1].Value2=folder??paths[0];
                sheet.Cells[1,4].NumberFormat="@";
                sheet.Cells[1,4].Value2=folder==null?"files="+paths.Length:"folder=v1";
                if(folder==null && paths.Length>1) {
                    var rest=new object[1,paths.Length-1];
                    for(int i=1;i<paths.Length;i++) rest[0,i-1]=paths[i];
                    dynamic saved=sheet.Cells[1,5].Resize[1,paths.Length-1];
                    saved.NumberFormat="@";
                    saved.Value2=rest;
                }
                sheet.Cells[1,2].Value2=region;
                sheet.Cells[1,3].Value2=String.Concat(data.Numeric.Select(n=>n?"N":"T"));
                for(int i=0;i<cols;i++) {
                    sheet.Cells[3,i+1].NumberFormat="@";
                    sheet.Cells[3,i+1].Value2=data.Headers[i];
                }
                dynamic range=sheet.Cells[3,1].Resize[data.Count+1,cols];
                dynamic table=sheet.ListObjects.Add(1,range,Type.Missing,1);
                table.Name=Name;
                table.TableStyle="TableStyleMedium2";
                if(!Enumerable.SequenceEqual<string>(Headers(table),data.Headers))
                    throw new InvalidDataException("Excel changed the header names.");
                Write(table,data);
                table.Range.Columns.ColumnWidth=20;
                sheet.Rows[1].Hidden=true;
                return table;
            } catch {
                bool alerts=book.Application.DisplayAlerts;
                try {book.Application.DisplayAlerts=false;sheet.Delete();}
                finally {book.Application.DisplayAlerts=alerts;}
                throw;
            }
        }
        static void Write(dynamic table,Data data) {
            for(int i=0;i<data.Headers.Length;i++)
                table.ListColumns[i+1].DataBodyRange.NumberFormat=data.Numeric[i]?"General":"@";
            // Bound the size of each Excel COM transfer.
            int step=Math.Max(1,100000/data.Headers.Length);
            for(int i=0;i<data.Count;i+=step) {
                int length=Math.Min(step,data.Count-i);
                var part=new object[length,data.Headers.Length];
                Array.Copy(data.Values,i*data.Headers.Length,part,0,part.Length);
                table.DataBodyRange.Cells[i+1,1].Resize[length,data.Headers.Length].Value2=part;
            }
            if(!Object.Equals(table.DataBodyRange.HasFormula,false))
                throw new InvalidDataException("Unexpected formula in imported data.");
        }
        public static void Replace(dynamic table,Data data) {
            dynamic sheet=table.Parent;
            if(sheet.ProtectContents || sheet.Parent.ReadOnly || table.ShowTotals ||
               table.Range.Row!=3 || table.Range.Column!=1 ||
               !Object.Equals(table.DataBodyRange.HasFormula,false) ||
               !Enumerable.SequenceEqual<string>(Headers(table),data.Headers))
                throw new InvalidDataException("Expected unmodified pilot table at A3 without totals or formulas.");
            int oldCount=table.ListRows.Count, cols=data.Headers.Length;
            if(data.Count>oldCount) {
                dynamic extra=sheet.Cells[4+oldCount,1].Resize[data.Count-oldCount,cols];
                if(sheet.Application.WorksheetFunction.CountA(extra)>0 || !Object.Equals(extra.MergeCells,false)) {
                    extra.Select();
                    throw new InvalidDataException("Clear the highlighted area before expanding this table.");
                }
            }
            object snapshot=table.DataBodyRange.Value2;
            try {
                table.Resize(sheet.Cells[3,1].Resize[data.Count+1,cols]);
                Write(table,data);
                if(oldCount>data.Count) sheet.Cells[4+data.Count,1].Resize[oldCount-data.Count,cols].ClearContents();
            } catch {
                try {
                    table.Resize(sheet.Cells[3,1].Resize[oldCount+1,cols]);
                    table.DataBodyRange.Value2=snapshot;
                    if(data.Count>oldCount) sheet.Cells[4+oldCount,1].Resize[data.Count-oldCount,cols].ClearContents();
                } catch {throw new InvalidDataException("Recovery incomplete. Close without saving and reopen the last saved copy.");}
                throw;
            }
        }
    }

    [ComVisible(true),Guid("2AA89EA9-E601-4EE8-99A9-7419B3834C16"),ProgId("Sales.S3Excel"),
     ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class AddIn : IDTExtensibility2, IRibbonExtensibility {
        dynamic app;
        LiveReport live;
        Login session;
        string lastSource;
        public string GetCustomUI(string id) {
            return @"<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'><ribbon><tabs>
<tab id='s3PilotTab' label='S3'><group id='s3PilotGroup' label='Sales CSV'>
<button id='s3Read' label='Import CSVs' size='large' imageMso='FileOpen' onAction='ImportCsv'/>
<button id='s3Template' label='Import to Selection' size='large' imageMso='Paste' onAction='ImportTemplate'/>
<splitButton id='s3DailyMenu' size='large'>
<button id='s3Automatic' label='Daily Import' imageMso='FileOpen' onAction='AutomaticDaily'/>
<menu id='s3DailyOptions'>
<button id='s3Daily' label='Import by Date (prepared template)' onAction='ImportDaily'/>
</menu></splitButton>
<button id='s3Update' label='Refresh from S3' size='large' imageMso='RefreshAll' onAction='RefreshCsv'/>
<button id='s3DailyRefresh' label='Refresh Daily Report' size='large' imageMso='RefreshAll' onAction='RefreshDaily'/>
<button id='s3History' label='View History' imageMso='FileOpen' onAction='History'/>
<button id='s3Automation' label='Automation' size='large' imageMso='FileSave' onAction='ShowAutomation'/>
<button id='s3Forget' label='Forget credentials' onAction='Forget'/>
</group></tab></tabs></ribbon></customUI>";
        }
        public void OnConnection(object application,ext_ConnectMode mode,object instance,ref Array custom){app=application;live=new LiveReport(application);}
        public void OnDisconnection(ext_DisconnectMode mode,ref Array custom){StopLive();app=null;}
        public void OnStartupComplete(ref Array custom){}
        public void OnAddInsUpdate(ref Array custom){}
        public void OnBeginShutdown(ref Array custom){StopLive();}
        void StopLive(){
            if(live!=null) live.Dispose();
            live=null;session=null;
        }
        public void RefreshDaily(IRibbonControl control) {
            try {live.Refresh();}
            catch(InvalidDataException e) {MessageBox.Show(e.Message,"S3 | Refresh Daily Report");}
            catch(Exception) {MessageBox.Show("Check Automation settings and the destination workbook.");}
        }
        public void History(IRibbonControl control) {
            try {AutomationForm.ShowHistory();}
            catch(Exception) {MessageBox.Show("History unavailable.");}
        }
        public void Forget(IRibbonControl control){session=null;lastSource=null;}
        public void ShowAutomation(IRibbonControl control) {
            try {using(var form=new AutomationForm()) form.ShowDialog();}
            catch(Exception) {MessageBox.Show("Unable to open automation settings. Check the installation and local preferences.","S3 Automation");}
        }
        public void ImportCsv(IRibbonControl control){Run(ImportMode.Table);}
        public void RefreshCsv(IRibbonControl control){Run(ImportMode.Refresh);}
        public void ImportTemplate(IRibbonControl control){Run(ImportMode.Selection);}
        public void ImportDaily(IRibbonControl control){Run(ImportMode.DatedTemplate);}
        public void AutomaticDaily(IRibbonControl control){Run(ImportMode.Daily);}

        void Run(ImportMode mode) {
            string path="";
            string stage="opening the workbook";
            try {
                dynamic book=app.ActiveWorkbook;
                if(book==null) throw new InvalidDataException("Open a workbook first.");
                dynamic table=null;
                string region="";
                string[] headers=null;
                bool[] numeric=null;
                stage="opening the connection dialog";
                if(mode!=ImportMode.Refresh) {
                    object target=mode==ImportMode.Selection ? app.Selection : null;
                    using(var picker=new SourcePicker(mode)) {
                        if(picker.ShowDialog()!=DialogResult.OK) return;
                        var paths=picker.Sources;
                        path=paths[0];
                        region=picker.RegionCode;
                        var credentials=picker.Credentials;
                        var imported=picker.Ready;
                        if(mode==ImportMode.Daily) {
                            stage="preparing the daily worksheet";
                            Template.Daily((object)book,picker.Route,imported,message=>MessageBox.Show(message,
                                "Confirm daily import",MessageBoxButtons.YesNo,MessageBoxIcon.Question,
                                MessageBoxDefaultButton.Button2)==DialogResult.Yes);
                            return;
                        }
                        if(mode==ImportMode.Selection || mode==ImportMode.DatedTemplate) {
                            stage="checking the selected template area";
                            if(paths.Length!=1 || picker.TrackedFolder!=null)
                                throw new InvalidDataException("Choose one daily CSV without folder tracking.");
                            string details="";
                            if(mode==ImportMode.DatedTemplate) {
                                var route=picker.Route;
                                target=route.Destination((object)book);
                                details="Sales date "+route.Date+"\n"+route.Path+"\n";
                            }
                            Template.Import(target,imported,message=>MessageBox.Show(details+message,
                                "Confirm template import",MessageBoxButtons.YesNo,MessageBoxIcon.Question,
                                MessageBoxDefaultButton.Button2)==DialogResult.Yes);
                            return;
                        }
                        stage="creating the Excel table";
                        Sheet.CreateMany(book,paths,region,imported,picker.TrackedFolder);
                        session=credentials;
                        lastSource=region+"|"+(picker.TrackedFolder==null?String.Join("\n",paths):"folder:"+picker.TrackedFolder);
                    }
                    return;
                }
                dynamic ws=app.ActiveSheet;
                foreach(dynamic t in ws.ListObjects) if(t.Name==Sheet.Name) table=t;
                if(table==null) throw new InvalidDataException("Select the S3Sales sheet first.");
                string folder=Sheet.SavedFolder(ws);
                string[] savedPaths=folder==null?Sheet.SavedPaths(ws):new[]{folder};
                path=savedPaths[0];
                region=(string)ws.Cells[1,2].Value2;
                headers=Sheet.Headers(table);
                string kinds=(string)ws.Cells[1,3].Value2;
                numeric=kinds.Select(c=>c=='N').ToArray();
                string identity=region+"|"+(folder==null?String.Join("\n",savedPaths):"folder:"+folder);
                bool reuse=session!=null && lastSource==identity;
                using(var form=new Form { Text="Refresh S3Sales",Width=520,
                    Height=reuse?235:385,StartPosition=FormStartPosition.CenterScreen,MaximizeBox=false,MinimizeBox=false,
                    FormBorderStyle=FormBorderStyle.FixedDialog }) {
                    string[] labels={folder!=null?"Tracked folder":savedPaths.Length==1?"S3 path":"Selected paths","Region","Access key ID","Secret key","Session token (optional)"};
                    var boxes=new TextBox[5];
                    for(int i=0;i<(reuse?2:5);i++) {
                        form.Controls.Add(new Label{Text=labels[i],Left=16,Top=20+i*46,Width=145});
                        boxes[i]=new TextBox{Left=161,Top=17+i*46,Width=321,ReadOnly=i<2,UseSystemPasswordChar=i>=2};
                        form.Controls.Add(boxes[i]);
                    }
                    boxes[0].Text=path;boxes[1].Text=region;
                    if(savedPaths.Length>1) {
                        boxes[0].Visible=false;
                        var choices=new ComboBox{Left=161,Top=17,Width=321,DropDownWidth=700,DropDownStyle=ComboBoxStyle.DropDownList};
                        choices.Items.AddRange(savedPaths);
                        choices.SelectedIndex=0;
                        form.Controls.Add(choices);
                    }
                    int y=reuse?110:246;
                    form.Controls.Add(new Label{Left=16,Top=y,Width=470,Height=42,Text=folder!=null?"Replace all rows with current CSVs in this folder and subfolders. Deleted files and manual edits disappear.":"Reload "+savedPaths.Length+" saved file(s) and replace all rows, including manual edits. Confirm the sources are trusted."});
                    var go=new Button{Text="Refresh",Left=369,Top=y+44,Width=114,DialogResult=DialogResult.OK};
                    form.Controls.Add(go);form.AcceptButton=go;
                    if(form.ShowDialog()!=DialogResult.OK) return;
                    path=boxes[0].Text.Trim();region=boxes[1].Text.Trim();
                    var login=reuse?session:new Login{Id=boxes[2].Text.Trim(),Secret=boxes[3].Text,Token=boxes[4].Text};
                    stage="reading the CSV with the S3 library";
                    if(folder!=null)
                        savedPaths=Work.Run("Listing current CSV files",0,p=>Reader.ResolveFolder(folder,
                            (bucket,prefix)=>Reader.Files(login,region,bucket,prefix)));
                    var data=Work.Run("Refreshing CSV files",savedPaths.Length,
                        p=>Reader.FetchMany(savedPaths,region,login,numeric,headers,p));
                    if(data.DifferentColumns && MessageBox.Show("Column sets differ. Leave missing values blank and continue?",
                        "Check columns",MessageBoxButtons.OKCancel)!=DialogResult.OK) return;
                    session=login;lastSource=identity;
                    stage="refreshing the Excel table";
                    Sheet.Replace(table,data);
                }
            } catch(OperationCanceledException) {return;}
            catch(InvalidDataException e) {
                session=null;
                MessageBox.Show((path.Contains("?")?"CSV":path)+"\n"+e.Message,"S3 import stopped");
            } catch(Exception e) {
                session=null;
                MessageBox.Show("Failed while "+stage+" ("+e.GetType().Name+").","S3 import stopped");
            }
        }
    }
}
