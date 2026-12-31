using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace Sales {
    public static partial class Reader {
        public const int MaxFiles=1000;
        public static string[] ResolveFolder(string folder,Func<string,string,string[]> list) {
            int slash=folder.Length<6 ? -1 : folder.IndexOf('/',5);
            if(!folder.StartsWith("s3://",StringComparison.Ordinal) || slash<=5 ||
               slash==folder.Length-1 || !folder.EndsWith("/",StringComparison.Ordinal))
                throw new InvalidDataException("Invalid saved folder. Choose a folder below the bucket root.");
            string bucket=folder.Substring(5,slash-5),prefix=folder.Substring(slash+1);
            string[] keys=list(bucket,prefix);
            if(keys.Length==0) throw new InvalidDataException("No CSV files found. The table was left unchanged.");
            if(keys.Length>MaxFiles) throw new InvalidDataException("More than 1,000 CSV files. Choose a narrower folder.");
            if(keys.Any(k=>!k.StartsWith(prefix,StringComparison.Ordinal) || !k.EndsWith(".csv",StringComparison.OrdinalIgnoreCase)))
                throw new InvalidDataException("Unexpected file outside the selected CSV folder.");
            return keys.OrderBy(k=>k,StringComparer.Ordinal).Select(k=>"s3://"+bucket+"/"+k).ToArray();
        }

        static void CheckSize(int rows,int cols) {
            if(rows>1048573 || cols>256 || (long)rows*cols>4000000)
                throw new InvalidDataException("Choose fewer files. Limit: 4 million cells, 256 columns and 1,048,573 data rows.");
        }

        public static Data FetchMany(string[] paths,string region,Login login,bool[] types,string[] headers,Action<int> progress) {
            return Batch(paths,region,login,types,headers,progress,null);
        }
        public static Data FixtureMany(int port,string[] paths,bool[] types,string[] headers) {
            return Batch(paths,"us-east-1",null,types,headers,null,port);
        }

        public static Data FetchText(string path,string region,Login login,Action<int> progress) {
            return Batch(new[]{path},region,login,null,null,progress,null,true);
        }
        public static Data FixtureText(int port,string path) {
            return Batch(new[]{path},"us-east-1",null,null,null,null,port,true);
        }

        static Data Batch(string[] paths,string region,Login login,bool[] types,string[] headers,Action<int> progress,int? port,bool textOnly=false) {
            if(paths.Length<1 || paths.Length>MaxFiles || paths.Distinct(StringComparer.Ordinal).Count()!=paths.Length)
                throw new InvalidDataException("Choose 1 to 1,000 distinct CSV files.");
            return Isolated(worker=>{
                worker.Open(region,login,port);
                try {
                    return Combine(paths,(path,remaining)=>worker.ReadFile(path,remaining),types,headers,progress,textOnly);
                } finally { worker.Close(); }
            });
        }

        // Keep parsed columns in the host domain. Each isolated SDK call returns
        // just the current file's bytes. No Excel writes occur until all validate.
        static Data Combine(string[] paths,Func<string,int,byte[]> read,bool[] types,string[] headers,Action<int> progress,bool textOnly) {
            int remaining=64*1024*1024, count=0;
            var parts=new List<Data>();
            var names=new List<string>();
            var formats=new Dictionary<string,bool>(StringComparer.Ordinal);
            for(int i=0;i<paths.Length;i++) {
                if(progress!=null) progress(i);
                try {
                    byte[] bytes=read(paths[i],remaining);
                    remaining-=bytes.Length;
                    Data part;
                    using(var input=new MemoryStream(bytes))
                        part=Parse(input,types,headers,textOnly);
                    count+=part.Count;
                    for(int j=0;j<part.Headers.Length;j++) {
                        string name=part.Headers[j];
                        if(!formats.ContainsKey(name)) {
                            if(names.Contains(name,StringComparer.OrdinalIgnoreCase))
                                throw new InvalidDataException("Inconsistent capitalization in column "+name);
                            names.Add(name);
                            formats.Add(name,part.Numeric[j]);
                        } else if(formats[name]!=part.Numeric[j]) {
                            if(Enumerable.Range(0,part.Count).All(r=>part.Values[r,j]==null)) continue;
                            bool priorValues=parts.Any(p=>{
                                int col=Array.IndexOf(p.Headers,name);
                                return col>=0 && Enumerable.Range(0,p.Count).Any(r=>p.Values[r,col]!=null);
                            });
                            if(priorValues) throw new InvalidDataException("Incompatible types in column "+name+". Check source values.");
                            formats[name]=part.Numeric[j];
                        }
                    }
                    CheckSize(count,names.Count);
                    parts.Add(part);
                } catch(OperationCanceledException) {throw;}
                catch(Exception e) {
                    string file=paths[i].Split('?','#')[0];
                    var failure=new InvalidDataException("File "+(i+1)+" of "+paths.Length+" ("+file+"): "+
                        (e is InvalidDataException ? e.Message : e.GetType().Name));
                    if(e.Data["S3Code"]!=null) failure.Data["S3Code"]=e.Data["S3Code"];
                    throw failure;
                }
            }
            if(progress!=null) progress(paths.Length);
            if(headers!=null && headers.Any(h=>!formats.ContainsKey(h)))
                throw new InvalidDataException("A saved column is missing from all files. The table was left unchanged.");
            if(parts.Count==1 && (headers==null || parts[0].Headers.SequenceEqual(headers))) return parts[0];
            var columns=headers??names.ToArray();
            var result=new Data{Headers=columns,Numeric=columns.Select(n=>formats[n]).ToArray(),
                Values=new object[count,columns.Length],DifferentColumns=parts.Any(p=>p.Headers.Length!=columns.Length)};
            int offset=0;
            foreach(var part in parts) {
                int[] map=part.Headers.Select(h=>Array.IndexOf(columns,h)).ToArray();
                for(int r=0;r<part.Count;r++)
                    for(int c=0;c<map.Length;c++)
                        result.Values[offset+r,map[c]]=part.Values[r,c];
                offset+=part.Count;
            }
            return result;
        }
    }
}
