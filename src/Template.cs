using System;
using System.IO;
using System.Security.Cryptography;
using System.Globalization;

namespace Sales {
    internal static partial class Template {
        const string Marker="S3TemplateV1";

        // Include cell types and boundaries so blank cells and numeric IDs remain distinct.
        static string Fingerprint(object values,string[] headers) {
            using(var hash=SHA256.Create())
            using(var stream=new CryptoStream(Stream.Null,hash,CryptoStreamMode.Write))
            using(var writer=new BinaryWriter(stream)) {
                foreach(string header in headers) writer.Write(header);
                foreach(object value in values as object[,] ?? new object[,]{{values}}) {
                    writer.Write((byte)Type.GetTypeCode(value==null?null:value.GetType()));
                    writer.Write(value is double ? ((double)value).ToString("R",CultureInfo.InvariantCulture)
                        : Convert.ToString(value,CultureInfo.InvariantCulture));
                }
                stream.FlushFinalBlock();
                return Convert.ToBase64String(hash.Hash);
            }
        }

        internal static void Import(object selection,Data data,Func<string,bool> confirm,string dailyDate=null) {
            dynamic area=selection;
            if(area==null || area.Areas.Count!=1)
                throw new InvalidDataException("Select one rectangle including the header row.");
            dynamic sheet=area.Worksheet, book=sheet.Parent, app=sheet.Application;
            int cols=data.Headers.Length, capacity=area.Rows.Count-1;
            if(book.ReadOnly || book.ProtectStructure || sheet.ProtectContents ||
               app.ActiveWindow.SelectedSheets.Count!=1)
                throw new InvalidDataException("Use one ungrouped, writable, unprotected sheet.");
            if(area.Columns.Count!=cols || capacity<data.Count || data.Count<1)
                throw new InvalidDataException("Select matching columns and enough rows including the headers.");
            foreach(dynamic table in sheet.ListObjects) {
                if(String.Equals((string)table.Name,Sheet.Name,StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("Choose a separate worksheet from S3Sales.");
                if(app.Intersect(area,table.Range)!=null)
                    throw new InvalidDataException("Choose a plain input range outside Excel tables.");
            }
            for(int j=0;j<cols;j++)
                if(!Object.Equals(area.Cells[1,j+1].Value2,data.Headers[j]))
                    throw new InvalidDataException("Expected header "+data.Headers[j]+" in column "+(j+1)+".");

            dynamic marker=null;
            foreach(dynamic item in sheet.CustomProperties)
                if(item.Name==Marker) marker=item;
            string anchor=(dailyDate==null?"":"daily:"+dailyDate+":")+area.Cells[1,1].Address+"|"+cols+"|";
            int old=0;
            string saved=null;
            if(marker!=null) {
                saved=(string)marker.Value;
                string[] parts=saved.Split('|');
                if(!saved.StartsWith(anchor,StringComparison.Ordinal) || parts.Length!=4 ||
                   !Int32.TryParse(parts[2],out old) || old<1 || old>capacity || (long)old*cols>4000000)
                    throw new InvalidDataException("Select the original headers and all previously imported rows.");
            }
            int count=Math.Max(old,data.Count);
            dynamic block=area.Cells[2,1].Resize[count,cols];
            dynamic target=block.Resize[data.Count,cols];
            dynamic used=area.Resize[count+1,cols];
            if(!Object.Equals(used.MergeCells,false) || !Object.Equals(used.HasFormula,false))
                throw new InvalidDataException("Merged cells and formulas cannot be overwritten.");
            for(int j=0;j<cols;j++) {
                if(dailyDate!=null && old==0) break;
                object format=block.Resize[dailyDate==null?count:old,cols].Columns[j+1].NumberFormat;
                bool text=Object.Equals(format,"@");
                if(!(format is string) || (data.Numeric[j] ? text : !text))
                    throw new InvalidDataException("Use a uniform "+(data.Numeric[j]?"numeric":"Text")+
                        " format for the input cells under "+data.Headers[j]+".");
            }
            if(old>0 && Fingerprint(block.Resize[old,cols].Value2,data.Headers)!=saved.Split('|')[3])
                throw new InvalidDataException("Previously imported cells have changed. Check the report before replacing them.");
            if(count>old && app.WorksheetFunction.CountA(block.Cells[old+1,1].Resize[count-old,cols])>0)
                throw new InvalidDataException("New input cells must be empty.");
            dynamic surplus=old>data.Count ? block.Cells[data.Count+1,1].Resize[old-data.Count,cols] : null;
            string message=book.Name+" / "+sheet.Name+"\nWrite "+data.Count+" rows to "+target.Address+
                (surplus==null?"":"\nClear previous rows in "+surplus.Address)+"\nContinue?";
            if(!confirm(message)) return;

            object snapshot=block.Value2;
            bool events=app.EnableEvents;
            app.EnableEvents=false;
            try {
                if(dailyDate!=null && data.Count>old)
                    for(int j=0;j<cols;j++)
                        block.Cells[old+1,j+1].Resize[data.Count-old,1].NumberFormat=data.Numeric[j]?"General":"@";
                string expected=Fingerprint(data.Values,data.Headers);
                target.Value2=data.Values;
                if(!Object.Equals(target.HasFormula,false) ||
                   Fingerprint(target.Value2,data.Headers)!=expected)
                    throw new InvalidDataException("Excel changed imported values. Check cell formats.");
                if(surplus!=null) surplus.ClearContents();
                string next=anchor+data.Count+"|"+expected;
                if(marker==null) sheet.CustomProperties.Add(Marker,next);
                else marker.Value=next;
            } catch {
                try {
                    block.Value2=snapshot;
                    if(marker!=null) marker.Value=saved;
                } catch {
                    throw new InvalidDataException("Recovery incomplete. Close without saving and reopen the saved copy.");
                }
                throw;
            } finally {app.EnableEvents=events;}
        }
    }
}
