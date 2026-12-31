using System;
using System.IO;
using System.Text;
using System.Linq;
using Sales;
class PilotTests {
    static void Check(bool ok,string what) {if(!ok) throw new Exception(what); Console.WriteLine("PASS "+what);}
    static Data Csv(string raw) {return Reader.Parse(new MemoryStream(Encoding.UTF8.GetBytes(raw)),null,null);}
    static void Reject(Action action,string expected) {
        try {action();} catch(InvalidDataException e) {Check(e.Message.Contains(expected),expected);return;}
        throw new Exception("Expected rejection: "+expected);
    }
    [STAThread]
    static int Main(string[] args) {
        try {Run(args);return 0;}
        catch(Exception error) {Console.Error.WriteLine(error);return 1;}
    }
    static void Run(string[] args) {
        var one=Csv("ID,Amount,Note\n00123,150,\"a,b\"\n00002,200,\"two\nlines\"");
        Check((string)one.Values[0,0]=="00123" && (string)one.Values[0,2]=="a,b" && one.Count==2,"CSV quoting and IDs");
        Reject(()=>Csv("A,A\n1,2"),"distinct");
        Reject(()=>Csv("A,B\n1"),"field count");
        Reject(()=>Csv("A\n"),"No sales");
        Reject(()=>Reader.Buckets(new Login{Id=new string('x',40),Secret=new string('A',20)},"ap-southeast-2"),"keys appear reversed");
        Reject(()=>Reader.Fetch("bad","ap-southeast-2",new Login{Id="short",Secret="dummy"},null,null),"20-character AWS access key ID");
        if(args.Length==0) return;
        int port=int.Parse(args[0]);
        Reject(()=>Reader.FixtureBuckets(port),"403 AccessDenied");
        Reject(()=>Reader.FixtureBuckets(port),"403 InvalidAccessKeyId");
        Reject(()=>Reader.FixtureBuckets(port),"403 SignatureDoesNotMatch");
        var buckets=Reader.FixtureBuckets(port);
        Check(buckets.Length==2 && buckets[1][0]=="sales-test" && buckets[1][1]=="ap-southeast-2","paginated bucket discovery and Sydney region");
        var keys=Reader.FixtureFiles(port,"sales-test","retail/");
        Check(keys.SequenceEqual(new[]{"retail/one.csv","retail/two.CSV"}),"paginated CSV listing with folder prefix");
        using(var picker=new SourcePicker()) {
            picker.ShowBuckets(buckets);
            var lists=picker.Controls.OfType<System.Windows.Forms.ComboBox>().ToArray();
            lists[0].SelectedIndex=1;
            picker.ShowFiles(keys);
            picker.Tree.Nodes[0].Nodes[0].Checked=true;
            Check(picker.RegionCode=="ap-southeast-2" && picker.Sources.Single()=="s3://sales-test/retail/one.csv","picker fills region and exact file path");
            picker.Tree.Nodes[0].Checked=true;
            Check(picker.Sources.Length==2 && picker.TrackedFolder==null,"checkbox alone keeps fixed files");
            Reject(()=>picker.Track(picker.Tree.Nodes[0].Nodes[0]),"Click a folder");
            picker.Track(picker.Tree.Nodes[0]);
            Check(picker.TrackedFolder=="s3://sales-test/retail/" && picker.Sources.Length==2,"explicit folder tracking");
            picker.Display(one);
            picker.Tree.Nodes[0].Nodes[0].Checked=false;
            Check(picker.TrackedFolder==null && picker.Sources.Length==1 && picker.Ready==null,"subset change invalidates preview");
            lists[0].SelectedIndex=0;
            Check(picker.RegionCode=="us-east-1" && picker.Sources.Length==0 && picker.Tree.Nodes.Count==0,"bucket change resets selected file");
        }
        Reject(()=>Reader.FixtureFiles(port,"other-test",""),"s3:ListBucket");
        string check="s3://sales-test/checks/";
        Reject(()=>Reader.ResolveFolder(check,(b,p)=>new string[0]),"No CSV");
        Reject(()=>Reader.ResolveFolder(check,(b,p)=>new[]{"checks-other/file.csv"}),"outside");
        Reject(()=>Reader.ResolveFolder("s3://sales-test/",(b,p)=>new string[0]),"Invalid saved folder");
        Reject(()=>Reader.ResolveFolder(check,(b,p)=>new string[1001]),"1,000");
        string[] mixed={check+"first.csv",check+"next.csv"};
        var union=Reader.FixtureMany(port,mixed,null,null);
        Check(union.DifferentColumns && union.Values[0,2]==null && (string)union.Values[1,0]=="0002"
            && (double)union.Values[1,1]==20 && (string)union.Values[1,2]=="West","merge reordered and absent columns");
        Reject(()=>Reader.FixtureMany(port,mixed.Concat(new[]{check+"last.csv"}).ToArray(),union.Numeric,union.Headers),"File 3 of 3");
        var data=Reader.LocalFixture(port,null,null);
        Check(data.Count==2 && (double)data.Values[0,1]+(double)data.Values[1,1]==350,"initial RM 350");
        var update=Reader.LocalFixture(port,data.Numeric,data.Headers);
        var again=Reader.LocalFixture(port,data.Numeric,data.Headers);
        Check(update.Count==2 && again.Count==2 && (double)again.Values[1,1]==250,"refresh twice");
        if(args.Contains("--excel")) Excel(data,update,again,port);
        else Failures(data,port,null);
        if(args.Contains("--quarter")) {
            string[] files=Reader.FixtureFiles(port,"sales-test","1/");
            Check(files.Length==92,"all 92 daily files discovered");
            var paths=files.Select(f=>"s3://sales-test/"+f).ToArray();
            Reject(()=>Reader.FixtureMany(port,new[]{paths[0],paths[0]},null,null),"distinct");
            Reject(()=>Reader.FixtureMany(port,new[]{paths[0],"s3://other-test"},null,null),"File 2 of 2");
            var all=Reader.FixtureMany(port,paths,null,null);
            Check(all.Count==245879 && all.Headers.Length==11,"245879 rows, 11 columns");
            Check(Enumerable.Range(0,all.Count).Select(i=>(string)all.Values[i,2]).Distinct().Count()==all.Count,"unique transactions");
            Check(Enumerable.Range(0,all.Count).Sum(i=>(decimal)(double)all.Values[i,9])==22625219.26m,"quarter total RM 22625219.26");
            using(var picker=new SourcePicker()) {
                picker.ShowBuckets(new[]{new[]{"sales-test","us-east-1"}});
                picker.ShowFiles(files);
                picker.Tree.Nodes[0].Checked=true;
                Check(picker.Sources.SequenceEqual(paths),"check all 92 files recursively");
                picker.Track(picker.Tree.Nodes[0].Nodes[0].Nodes[0].Nodes[0].Nodes[0].Nodes[0]);
                Check(picker.TrackedFolder.EndsWith("/month=10/") && picker.Sources.Length==31,"track October only");
                picker.Track(picker.Tree.Nodes[0]);
                picker.Display(all);
                Check(picker.Controls.OfType<System.Windows.Forms.DataGridView>().Single().Rows.Count==100,"combined preview sample");
            }
            if(args.Contains("--excel")) QuarterExcel(paths,all,port);
        }
    }
    static void QuarterExcel(string[] paths,Data all,int port) {
        dynamic app=Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
        dynamic book=null;
        string file=Path.Combine(Path.GetTempPath(),"QuarterTest-"+Guid.NewGuid()+".xlsx");
        try {
            app.Visible=false;app.DisplayAlerts=false;
            book=app.Workbooks.Add();
            dynamic table=Sheet.CreateMany(book,paths,"us-east-1",all);
            Check(table.ListRows.Count==245879 && table.ListColumns.Count==11,"Excel full quarter table dimensions");
            book.SaveAs(file,51);book.Close(false);book=app.Workbooks.Open(file);
            dynamic sheet=book.Worksheets[1];
            table=sheet.ListObjects[Sheet.Name];
            string[] restored=Sheet.SavedPaths(sheet);
            Check(Sheet.SavedFolder(sheet)==null && restored.SequenceEqual(paths),"saved 92 paths after reopening");
            string types=sheet.Cells[1,3].Value2;
            string[] names=Sheet.Headers(table);
            var reloaded=Reader.FixtureMany(port,restored,types.Select(c=>c=='N').ToArray(),names);
            Sheet.Replace(table,reloaded);
            double revenue=app.WorksheetFunction.Sum(table.ListColumns[10].DataBodyRange);
            Check(table.ListRows.Count==245879 && Math.Abs(revenue-22625219.26)<0.005,"Excel refresh of all 92 files with exact total to cents");
            book.Close(false);
            book=app.Workbooks.Add();
            string folder="s3://sales-test/1/";
            var first=new[]{paths[0]};
            var day=Reader.FixtureMany(port,first,null,null);
            Sheet.CreateMany(book,first,"us-east-1",day,folder);
            book.SaveAs(file,51);book.Close(false);book=app.Workbooks.Open(file);
            sheet=book.Worksheets[1];
            table=sheet.ListObjects[Sheet.Name];
            string saved=Sheet.SavedFolder(sheet);
            Check(saved==folder && table.ListRows.Count==day.Count,"one-day folder report reopened");
            var current=Reader.ResolveFolder(saved,(b,p)=>Reader.FixtureFiles(port,b,p));
            Check(current.SequenceEqual(paths),"rediscovered 92 current CSVs");
            Reject(()=>Sheet.Replace(table,Reader.FixtureMany(port,new[]{first[0],"s3://sales-test/checks/last.csv"},day.Numeric,day.Headers)),"File 2 of 2");
            Reject(()=>Sheet.Replace(table,Reader.FixtureMany(port,Reader.ResolveFolder(saved,(b,p)=>new string[0]),day.Numeric,day.Headers)),"No CSV");
            Check(table.ListRows.Count==day.Count,"failed folder reads preserve original rows");
            Sheet.Replace(table,Reader.FixtureMany(port,current,day.Numeric,day.Headers));
            Check(table.ListRows.Count==245879 && Math.Abs((double)app.WorksheetFunction.Sum(table.ListColumns[10].DataBodyRange)-22625219.26)<0.005,"tracked refresh expands one day to full quarter");
        } finally {
            try {if(book!=null) book.Close(false);} finally {app.Quit();}
            if(File.Exists(file)) File.Delete(file);
        }
    }

    static void Failures(Data data,int port,object table) {
        Action refresh=()=>{
            Data result=Reader.LocalFixture(port,data.Numeric,data.Headers);
            if(table!=null) Sheet.Replace(table,result);
        };
        Reject(refresh,"Record 3, column Revenue: expected decimal, found 'N/A'");
        Reject(refresh,"403");
    }
    static void Excel(Data data,Data update,Data again,int port) {
        dynamic app=Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
        dynamic book=null;
        string file=Path.Combine(Path.GetTempPath(),"SalesTest-"+Guid.NewGuid()+".xlsx");
        try {
            app.Visible=false;app.DisplayAlerts=false;
            book=app.Workbooks.Add();
            dynamic table=Sheet.Create(book,"s3://sales-test/sales.csv","us-east-1",data);
            dynamic sheet=table.Parent;
            Check(app.WorksheetFunction.Sum(table.ListColumns[2].DataBodyRange)==350,"Excel total 350");
            Check(sheet.Cells[4,1].Value2=="00123" && sheet.Cells[4,3].HasFormula==false,"Excel literal text");
            Sheet.Replace(table,update);Sheet.Replace(table,again);
            Check(table.ListRows.Count==2 && app.WorksheetFunction.Sum(table.ListColumns[2].DataBodyRange)==400,"Excel refresh 400");
            Failures(data,port,(object)table);
            Check(table.ListRows.Count==2 && app.WorksheetFunction.Sum(table.ListColumns[2].DataBodyRange)==400,"failed refresh preserved RM 400");
            sheet.Cells[7,1].Value2="summary";
            Reject(()=>Sheet.Replace(table,Csv("ID,Revenue,Note\n001,1,a\n002,2,b\n003,3,c\n004,4,d")),"highlighted");
            Check(sheet.Cells[7,1].Value2=="summary","blocked expansion");
            sheet.Cells[7,1].ClearContents();
            Sheet.Replace(table,Csv("ID,Revenue,Note\n001,1,a\n002,2,b\n003,3,c"));
            Sheet.Replace(table,again);
            Check(sheet.Cells[6,1].Value2==null,"shrink clears obsolete rows");
            dynamic day=book.Worksheets.Add();
            day.Name="20";
            day.Range["B4:D4"].Value2=new object[,]{{"ID","Revenue","Note"}};
            day.Range["B5:B8"].NumberFormat="@";
            day.Range["D5:D8"].NumberFormat="@";
            day.Range["C5:C8"].NumberFormat="0.00";
            day.Range["C9"].Formula="=SUM(C5:C8)";
            object area=day.Range["B4:D8"];
            var daily=Csv("ID,Revenue,Note\n001,20,=1+1\n002,30,ok");
            Template.Import(area,daily,m=>false);
            Check(day.Range["B5"].Value2==null,"cancel template import");
            day.Range["B5"].Value2="occupied";
            Reject(()=>Template.Import(area,daily,m=>true),"must be empty");
            day.Range["B5"].ClearContents();
            Reject(()=>Template.Import(area,Csv("ID,Amount,Note\n001,1,x"),m=>true),"Expected header");
            day.Protect();
            Reject(()=>Template.Import(area,daily,m=>true),"unprotected");
            day.Unprotect();
            Template.Import(area,daily,m=>m.Contains("$B$5:$D$6"));
            Check(day.Range["C9"].Value2==50 && day.Range["D5"].Value2=="=1+1" &&
                day.Range["B5"].Value2=="001","template total and literal text");
            string tableSheet=sheet.Name;
            book.SaveAs(file,51);book.Close(false);book=app.Workbooks.Open(file);
            day=book.Worksheets["20"];
            area=day.Range["B4:D8"];
            Template.Import(area,daily,m=>true);
            // A deliberately inconsistent fixture forces Excel to coerce a numeric string.
            var bad=Csv("ID,Revenue,Note\n009,10,bad");
            bad.Values[0,1]="10";
            Reject(()=>Template.Import(area,bad,m=>true),"changed imported values");
            Check(day.Range["C9"].Value2==50 && day.Range["B5"].Value2=="001" &&
                app.EnableEvents,"template rollback restores cells and events");
            Template.Import(area,Csv("ID,Revenue,Note\n003,15,new"),m=>m.Contains("$B$6:$D$6"));
            Check(day.Range["C9"].Value2==15 && day.Range["B6"].Value2==null &&
                day.Range["C6"].NumberFormat=="0.00","template replace after reopen and shrink");
            day.Range["B5"].Value2="edited";
            Reject(()=>Template.Import(area,daily,m=>true),"have changed");
            sheet=book.Worksheets[tableSheet];table=sheet.ListObjects[Sheet.Name];
            Check(sheet.Cells[1,1].Value2=="s3://sales-test/sales.csv" && sheet.Cells[1,3].Value2=="TNT","reopen settings");
            Check(app.WorksheetFunction.Sum(table.ListColumns[2].DataBodyRange)==400,"reopen totals");
            if(Environment.GetEnvironmentVariable("SALES_REG_TEST")=="1")
                Check(app.COMAddIns.Item("Sales.S3Excel").Connect,"Excel connected add-in");
        } finally {
            try {if(book!=null) book.Close(false);}
            finally {app.Quit();}
            if(File.Exists(file)) File.Delete(file);
        }
    }
}
