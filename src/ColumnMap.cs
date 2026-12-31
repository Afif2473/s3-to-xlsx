using System;
using System.IO;
using System.Linq;

namespace Sales {
    // Rules are kept in destination order. Source names are matched exactly.
    public sealed class ColumnMap {
        public readonly string[] Source,Output,Types;
        public ColumnMap(string[] source,string[] output,string[] types) {
            if(source.Length<1 || source.Length>256 || source.Length!=output.Length || types.Length!=source.Length ||
               !ValidNames(source) || !ValidNames(output))
                throw new InvalidDataException("Use distinct, nonempty column names of up to 255 characters.");
            if(types.Any(t=>t!="Auto" && t!="Text" && t!="Number"))
                throw new InvalidDataException("Choose Auto, Text or Number for each column.");
            Source=source.ToArray(); Output=output.ToArray(); Types=types.ToArray();
        }

        static bool ValidNames(string[] names) {
            return names.All(n=>!String.IsNullOrWhiteSpace(n) && n.Length<=255 && !n.Any(Char.IsControl)) &&
                names.Distinct(StringComparer.OrdinalIgnoreCase).Count()==names.Length;
        }

        public bool Matches(string[] headers) {
            return headers.Length==Source.Length && Source.All(headers.Contains);
        }

        public Data Apply(Data raw) {
            string missing=Source.FirstOrDefault(h=>!raw.Headers.Contains(h));
            if(missing!=null) throw new InvalidDataException("Missing required CSV column "+missing+". Review Columns.");
            if(raw.Headers.Length!=Source.Length)
                throw new InvalidDataException("Unexpected CSV columns. Review Columns before importing.");
            var result=new Data{Headers=Output.ToArray(),Numeric=new bool[Source.Length],
                Values=new object[raw.Count,Source.Length]};
            for(int j=0;j<Source.Length;j++) {
                int input=Array.IndexOf(raw.Headers,Source[j]);
                bool? numeric=Types[j]=="Auto" ? (bool?)null : Types[j]=="Number";
                for(int i=0;i<raw.Count;i++) {
                    string value=(string)raw.Values[i,input];
                    if(value==null) continue;
                    double number;
                    if(!numeric.HasValue) numeric=Reader.Number(value,out number);
                    if(!numeric.Value) result.Values[i,j]=value;
                    else if(Reader.Number(value,out number)) result.Values[i,j]=number;
                    else throw new InvalidDataException("Record "+(i+2)+", column "+Source[j]+
                        ": expected a decimal. Use Text for identifiers or mixed values.");
                }
                result.Numeric[j]=numeric.GetValueOrDefault();
            }
            return result;
        }
    }
}
