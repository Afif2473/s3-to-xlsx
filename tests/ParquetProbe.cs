using System;
using System.IO;
using System.Linq;
using Parquet.Serialization;

public class Sale {
    public string Station {get;set;}
    public int Amount {get;set;}
}
class Probe {
    static int Main() {
        try {
            using(var stream=new MemoryStream()) {
                var sale=new Sale{Station="00123",Amount=350};
                ParquetSerializer.SerializeAsync(new[]{sale},stream).GetAwaiter().GetResult();
                stream.Position=0;
                var rows=ParquetSerializer.DeserializeAsync<Sale>(stream).GetAwaiter().GetResult();
                var row=rows.Single();
                if(row.Station!="00123" || row.Amount!=350) return 1;
                Console.WriteLine("PASS Parquet.Net x64 .NET Framework memory round trip");
                return 0;
            }
        } catch(Exception error) {Console.Error.WriteLine(error);return 1;}
    }
}
