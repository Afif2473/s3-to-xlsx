using System;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace Sales {
    // One explicit, per-user preference. Never serialize Login or the picker.
    internal sealed class DailySource {
        internal readonly string Bucket,Region,Prefix,Column;
        internal readonly ColumnMap Map;
        internal string Display {get{return "s3://"+Bucket+"/"+Prefix+"   ("+Region+", "+Column+
            (Map==null?"":", "+Map.Source.Length+" mapped columns")+")";}}

        internal DailySource(string bucket,string region,string prefix,string column,ColumnMap map=null) {
            if(!Regex.IsMatch(bucket,@"\A[a-z0-9][a-z0-9.-]{1,61}[a-z0-9]\z") ||
               !Regex.IsMatch(region,@"\A[a-z0-9-]{1,64}\z") ||
               !prefix.EndsWith("/",StringComparison.Ordinal) || prefix.Length>1024 ||
               prefix.IndexOfAny(new[]{'?','#'})>=0 || prefix.Any(Char.IsControl) ||
               String.IsNullOrWhiteSpace(column) || column.Length>255 || column.Any(Char.IsControl))
                throw new InvalidDataException("Check the daily bucket, region, folder and date column.");
            if(map!=null && !map.Source.Contains(column))
                throw new InvalidDataException("The mapping must include the CSV date column.");
            Bucket=bucket; Region=region; Prefix=prefix; Column=column; Map=map;
        }

        internal static string DefaultFile {
            get {
                string root=Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                if(String.IsNullOrEmpty(root)) throw new IOException("Local application data is unavailable.");
                return Path.Combine(root,"Sales.S3Excel","daily-source-v1.txt");
            }
        }

        internal static DailySource Load(string file) {
            if(!File.Exists(file)) return null;
            if(new FileInfo(file).Length>524288) throw new InvalidDataException("Invalid saved daily folder.");
            string[] values=File.ReadAllLines(file);
            if(values.Length==4) return new DailySource(values[0],values[1],values[2],values[3]);
            int count;
            if(values.Length<8 || !Int32.TryParse(values[4],out count) || count<1 || count>256 ||
               values.Length!=5+3*count) throw new InvalidDataException("Invalid saved daily folder.");
            var map=new ColumnMap(values.Skip(5).Take(count).ToArray(),values.Skip(5+count).Take(count).ToArray(),
                values.Skip(5+2*count).ToArray());
            return new DailySource(values[0],values[1],values[2],values[3],map);
        }

        internal string[] Lines() {
            var values=new[]{Bucket,Region,Prefix,Column};
            if(Map!=null) values=values.Concat(new[]{Map.Source.Length.ToString()})
                .Concat(Map.Source).Concat(Map.Output).Concat(Map.Types).ToArray();
            return values;
        }

        internal void Save(string file) {WriteSettings(file,Lines());}
        internal static void WriteSettings(string file,string[] values) {
            string folder=Path.GetDirectoryName(file);
            Directory.CreateDirectory(folder);
            string temp=Path.Combine(folder,Path.GetRandomFileName());
            try {
                File.WriteAllLines(temp,values);
                if(File.Exists(file)) File.Replace(temp,file,null);
                else File.Move(temp,file);
            } finally {if(File.Exists(temp)) File.Delete(temp);}
        }
    }
}
