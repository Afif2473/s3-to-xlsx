using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace Sales {
    internal sealed class DailyRoute {
        internal const string DemoPath="s3://YOUR-BUCKET/1/csv/daily-sales/day/year={yyyy}/month={MM}/dailysales_{date}_{date}.csv";
        internal readonly string Date,Path,Workbook,Tab,Address,DateColumn;

        internal static DateTime Yesterday(DateTime localTime) {
            return localTime.Date.AddDays(-1);
        }

        internal static string FindFile(string[] keys,string prefix,DateTime day,bool allowMissing=false) {
            string date=Expand("{date}",day);
            string[] matches=keys.Where(key=>{
                if(!key.StartsWith(prefix,StringComparison.Ordinal)) return false;
                string name=key.Substring(key.LastIndexOf('/')+1);
                var dates=Regex.Matches(name,@"(?<![0-9])[0-9]{4}-[0-9]{2}-[0-9]{2}(?![0-9])");
                return dates.Count>0 && dates.Cast<Match>().All(m=>m.Value==date);
            }).Take(2).ToArray();
            if(matches.Length==0 && allowMissing) return null;
            if(matches.Length==0) throw new InvalidDataException("No CSV filename matches "+date+". Select another folder, date or a specific file.");
            if(matches.Length>1) throw new InvalidDataException("Multiple CSVs match "+date+". Select one file or a narrower folder.");
            return matches[0];
        }

        internal DailyRoute(DateTime day,string path,string column) {
            Date=Expand("{date}",day);
            Tab=Expand("{dd}",day);
            Path=path;
            DateColumn=column.Trim();
            if(DateColumn=="") throw new InvalidDataException("Enter the CSV sales date header.");
        }

        internal static string Expand(string pattern,DateTime day) {
            string result=pattern.Trim();
            foreach(string token in new[]{"date","yyyy","MMMM","MM","dd","d"})
                result=result.Replace("{"+token+"}",day.ToString(token=="date"?"yyyy-MM-dd":
                    token=="d"?"%d":token,CultureInfo.InvariantCulture));
            if(result.Contains("{") || result.Contains("}"))
                throw new InvalidDataException("Unknown token. Use {date}, {yyyy}, {MMMM}, {MM}, {dd} or {d}.");
            return result;
        }

        static bool HasDay(string value) {
            return value.Contains("{dd}") || value.Contains("{d}") || value.Contains("{date}");
        }

        internal DailyRoute(DateTime day,string source,string book,string tab,string address,string column) {
            if(!source.Contains("{date}") && !(source.Contains("{yyyy}") &&
                (source.Contains("{MM}") || source.Contains("{MMMM}")) && HasDay(source)))
                throw new InvalidDataException("Include the full sales date in the S3 pattern.");
            if(!book.Contains("{date}") && !(book.Contains("{yyyy}") &&
                (book.Contains("{MM}") || book.Contains("{MMMM}"))))
                throw new InvalidDataException("Include the month and year in the workbook pattern.");
            if(!HasDay(tab)) throw new InvalidDataException("Include {dd} or {d} in the sheet pattern.");
            Date=Expand("{date}",day);
            Path=Expand(source,day);
            if(Path.Contains("YOUR-BUCKET") || !Regex.IsMatch(Path,@"\As3://[a-z0-9.-]+/[^?#]+\.[cC][sS][vV]\z"))
                throw new InvalidDataException("Enter a direct S3 CSV pattern with your bucket name.");
            Workbook=Expand(book,day);
            Tab=Expand(tab,day);
            Address=address.Trim().ToUpperInvariant();
            DateColumn=column.Trim();
            if(!Regex.IsMatch(Address,@"\A[A-Z]{1,3}[1-9][0-9]{0,6}:[A-Z]{1,3}[1-9][0-9]{0,6}\z"))
                throw new InvalidDataException("Specify a rectangle such as A4:K3004 including the headers.");
            if(DateColumn=="") throw new InvalidDataException("Enter the CSV sales date header.");
        }

        internal void Validate(Data data) {
            int index=Array.IndexOf(data.Headers,DateColumn);
            if(index<0) throw new InvalidDataException("Missing date header: "+DateColumn);
            for(int i=0;i<data.Count;i++)
                if(!Object.Equals(data.Values[i,index],Date))
                    throw new InvalidDataException("CSV record "+(i+2)+" must contain "+Date+" in "+DateColumn+".");
        }

        internal object Destination(object workbook) {
            dynamic book=workbook;
            if(!String.Equals((string)book.Name,Workbook,StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("Open and activate "+Workbook+" for "+Date+".");
            foreach(dynamic sheet in book.Worksheets) {
                if(!String.Equals((string)sheet.Name,Tab,StringComparison.OrdinalIgnoreCase)) continue;
                if(sheet.Visible!=-1) throw new InvalidDataException("Unhide worksheet "+Tab+" before importing.");
                try {
                    dynamic range=sheet.Range[Address];
                    if(((string)range.Address).Replace("$","")==Address) return range;
                } catch(System.Runtime.InteropServices.COMException) {}
                throw new InvalidDataException("Choose a valid top-left to bottom-right Excel range.");
            }
            throw new InvalidDataException("Missing worksheet "+Tab+" in "+Workbook+".");
        }
    }
}
