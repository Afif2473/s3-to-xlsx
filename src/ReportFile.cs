using System;
using System.IO;
using System.IO.Compression;
using System.Xml;

namespace Sales {
    internal static class ReportFile {
        // Only plain local .xlsx reports are in scope for this desktop runner.
        static void CheckPackage(string file) {
            using(var package=ZipFile.OpenRead(file)) {
                var types=package.GetEntry("[Content_Types].xml");
                if(types==null || types.Length>4*1024*1024) throw new InvalidDataException();
                bool workbook=false;
                using(var stream=types.Open())
                using(var xml=XmlReader.Create(stream,new XmlReaderSettings{DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null})) {
                    while(xml.Read()) {
                        if(xml.NodeType!=XmlNodeType.Element) continue;
                        string kind=xml.GetAttribute("ContentType")??"";
                        if(xml.GetAttribute("PartName")=="/xl/workbook.xml" &&
                            kind=="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")
                            workbook=true;
                        string lower=kind.ToLowerInvariant();
                        if(lower.Contains("macro") || lower.Contains("vba") || lower.Contains("activex") ||
                           lower.Contains("connections") || lower.Contains("externallink") || lower.Contains("querytable"))
                            throw new InvalidDataException();
                    }
                }
                if(!workbook) throw new InvalidDataException();
            }
        }

        static FileStream OpenExisting(string output) {
            if(!File.Exists(output)) return null;
            if((File.GetAttributes(output)&(FileAttributes.ReadOnly|FileAttributes.ReparsePoint))!=0)
                throw new UnauthorizedAccessException();
            return File.Open(output,FileMode.Open,FileAccess.Read,FileShare.Read|FileShare.Delete);
        }

        internal static void CheckAvailability(string output) {
            // Avoid downloading a fresh CSV on every attempt while Excel holds the report.
            // Write acquires its own handle again, since availability can change during a download.
            using(OpenExisting(output)) {}
        }

        internal static void Write(string output,DailyRoute route,Data data,Action publishing) {
            string directory=Path.GetDirectoryName(output);
            string temp=Path.Combine(directory,"Daily-"+Guid.NewGuid().ToString("N")+".xlsx");
            // Lock competing runner jobs even when creating the first day of a month.
            using(var job=new FileStream(output+".daily.lock",FileMode.CreateNew,FileAccess.Write,
                FileShare.None,4096,FileOptions.DeleteOnClose)) {
                using(var input=OpenExisting(output)) {
                    bool exists=input!=null;
                    try {
                        if(exists) {
                            using(var copy=File.Open(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None))
                                input.CopyTo(copy);
                            CheckPackage(temp);
                        }
                        EditCopy(temp,exists,route,data);
                        publishing();
                        if(exists) File.Replace(temp,output,null);
                        else File.Move(temp,output);
                    } finally {
                        if(File.Exists(temp)) File.Delete(temp);
                    }
                }
            }
        }

        static object OpenCopy(dynamic app,string file,bool readOnly) {
            return app.Workbooks.Open(file,UpdateLinks:0,ReadOnly:readOnly,Password:"",
                WriteResPassword:"",IgnoreReadOnlyRecommended:true,Notify:false,AddToMru:false);
        }

        // Called only by the runner's STA main thread after the complete input validates.
        static void EditCopy(string file,bool exists,DailyRoute route,Data data) {
            dynamic app=Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
            dynamic book=null;
            try {
                app.Visible=false;
                app.DisplayAlerts=false;
                app.EnableEvents=false;
                app.AutomationSecurity=3; // msoAutomationSecurityForceDisable
                if(exists) book=OpenCopy(app,file,false);
                else {
                    book=app.Workbooks.Add(-4167); // xlWBATWorksheet
                    book.Worksheets[1].Name=route.Tab;
                }
                if(book.HasVBProject || book.ReadOnly) throw new InvalidDataException();
                Template.Daily((object)book,route,data,m=>true);
                app.CalculateFull();
                if(app.CalculationState!=0) throw new InvalidDataException();
                if(exists) book.Save();
                else book.SaveAs(file,51,AddToMru:false);
                book.Close(false);
                book=null;
                CheckPackage(file);
                book=OpenCopy(app,file,true);
                Template.VerifyDaily((object)book,route,data);
            } finally {
                try {if(book!=null) book.Close(false);}
                finally {app.Quit();}
            }
        }
    }
}
