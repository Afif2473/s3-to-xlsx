using System;
using System.IO;

namespace Sales {
    internal static partial class Template {
        // Automatic sheets share the template writer's checksum and rollback.
        // The date prefix prevents another month or a manual route claiming the rows.
        internal static void Daily(object workbook,DailyRoute route,Data data,Func<string,bool> confirm) {
            dynamic book=workbook, app=book.Application, sheet=null;
            if(book.ReadOnly || book.ProtectStructure || app.ActiveWindow.SelectedSheets.Count!=1)
                throw new InvalidDataException("Use a writable, unprotected workbook with one selected sheet.");
            int cols=data.Headers.Length, old=0;
            string month=route.Date.Substring(0,7);
            foreach(dynamic ws in book.Worksheets) {
                bool target=ws.Name==route.Tab;
                if(target) sheet=ws;
                foreach(dynamic property in ws.CustomProperties) {
                    if(property.Name!=Marker) continue;
                    string saved=(string)property.Value;
                    if(saved.StartsWith("daily:",StringComparison.Ordinal) &&
                       !saved.StartsWith("daily:"+month+"-",StringComparison.Ordinal))
                        throw new InvalidDataException("This workbook already contains another reporting month. Open the report for "+month+".");
                    if(!target) continue;
                    string[] parts=saved.Split('|');
                    if(parts.Length!=4 || parts[0]!="daily:"+route.Date+":$A$1" ||
                       !Int32.TryParse(parts[2],out old) || old<1 || old>1048573)
                        throw new InvalidDataException("This sheet belongs to another import. Use a blank day sheet.");
                }
            }
            bool create=sheet==null;
            if(!create) {
                if(sheet.Visible!=-1 || sheet.ProtectContents || sheet.ListObjects.Count!=0 || sheet.FilterMode)
                    throw new InvalidDataException("Use a visible, unprotected sheet without tables or active filters.");
                if(old==0 && (app.WorksheetFunction.CountA(sheet.UsedRange)>0 || sheet.AutoFilterMode ||
                    sheet.Shapes.Count>0 || sheet.PivotTables().Count>0 ||
                    !Object.Equals(sheet.Cells[1,1].Resize[data.Count+1,cols].MergeCells,false)))
                    throw new InvalidDataException("Worksheet "+route.Tab+" is not empty. Daily Import will not overwrite it.");
                if(old>0 && sheet.AutoFilterMode &&
                   sheet.AutoFilter.Range.Address!=sheet.Cells[1,1].Resize[old+1,cols].Address)
                    throw new InvalidDataException("The filter range has changed. Check the sheet before replacing it.");
            }
            string details=route.Date+"   |   "+route.Path+"\n"+book.Name+"   |   Worksheet "+route.Tab+"\n";
            if(old>0) {
                bool approved=false;
                object area=sheet.Cells[1,1].Resize[Math.Max(old,data.Count)+1,cols];
                Import(area,data,message=>approved=confirm(details+"Replace managed rows?\n"+message),route.Date);
                if(!approved) return;
            } else {
                string action=create?"Create worksheet ":"Fill empty worksheet ";
                if(!confirm(details+action+route.Tab+" with headers at A1 and "+data.Count+
                    " rows in "+cols+" columns.\nConfirm this is the "+month+" report.")) return;
                bool events=app.EnableEvents, alerts=app.DisplayAlerts;
                app.EnableEvents=false;
                try {
                    if(create) {
                        sheet=book.Worksheets.Add(Type.Missing,book.Sheets[book.Sheets.Count]);
                        sheet.Name=route.Tab;
                    }
                    dynamic headers=sheet.Cells[1,1].Resize[1,cols];
                    headers.NumberFormat="@";
                    object[,] names=new object[1,cols];
                    for(int j=0;j<cols;j++) names[0,j]=data.Headers[j];
                    headers.Value2=names;
                    object area=sheet.Cells[1,1].Resize[data.Count+1,cols];
                    Import(area,data,m=>true,route.Date);
                } catch {
                    try {
                        if(sheet!=null && create) {app.DisplayAlerts=false;sheet.Delete();}
                        else if(sheet!=null) sheet.Cells[1,1].Resize[data.Count+1,cols].ClearContents();
                    } catch {
                        throw new InvalidDataException("Recovery incomplete. Reopen the last saved copy without saving.");
                    }
                    throw;
                } finally {app.DisplayAlerts=alerts;app.EnableEvents=events;}
            }

            // A display error must not imply that the data write failed.
            bool enabled=app.EnableEvents;
            try {
                app.EnableEvents=false;
                sheet.Activate();
                dynamic used=sheet.Cells[1,1].Resize[data.Count+1,cols];
                if(sheet.AutoFilterMode) sheet.AutoFilterMode=false;
                used.AutoFilter();
                if(old==0) {
                    dynamic header=used.Rows[1];
                    header.Font.Bold=true;
                    header.Interior.Color=0x68531A;
                    header.Font.Color=0xFFFFFF;
                    used.Columns.AutoFit();
                    foreach(dynamic col in used.Columns)
                        if(col.ColumnWidth>48) col.ColumnWidth=48;
                    dynamic window=app.ActiveWindow;
                    window.FreezePanes=false;
                    window.SplitColumn=0;
                    window.SplitRow=1;
                    window.FreezePanes=true;
                }
            } catch(System.Runtime.InteropServices.COMException) {
                throw new InvalidDataException("Rows imported successfully. Check the filters, column widths and frozen header before saving.");
            } finally {app.EnableEvents=enabled;}
        }
    }
}
