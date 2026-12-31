using System;
using System.IO;
using System.Text;
using System.Linq;
using System.Globalization;
using System.Collections.Generic;
using Microsoft.VisualBasic.FileIO;
using Amazon.Runtime;
using Amazon.S3;
using Amazon.S3.Model;

namespace Sales {
    [Serializable] public sealed class Login { public string Id, Secret, Token, Profile; }
    [Serializable] public sealed class Data {
        public string[] Headers;
        public bool[] Numeric;
        public object[,] Values;
        public bool DifferentColumns;
        public int Count { get { return Values.GetLength(0); } }
    }

    public static partial class Reader {
        public static string[] ProfileNames() {
            return Isolated(w=>w.ProfileNames());
        }
        public static Data Fetch(string path,string region,Login login,bool[] types,string[] headers) {
            return FetchMany(new[]{path},region,login,types,headers,null);
        }
        public static Data LocalFixture(int port,bool[] types,string[] headers) {
            return FixtureMany(port,new[]{"s3://sales-test/sales.csv"},types,headers);
        }
        public static string[][] Buckets(Login login,string region) {
            return Isolated(w=>w.Buckets(login,region,null));
        }
        public static string[] Files(Login login,string region,string bucket,string prefix) {
            return Isolated(w=>w.Files(login,region,bucket,prefix,null));
        }
        public static string[][] FixtureBuckets(int port) {
            return Isolated(w=>w.Buckets(null,"ap-southeast-2",port));
        }
        public static string[] FixtureFiles(int port,string bucket,string prefix) {
            return Isolated(w=>w.Files(null,"ap-southeast-2",bucket,prefix,port));
        }
        static T Isolated<T>(Func<Worker,T> operation) {
            var assembly=typeof(Reader).Assembly;
            var setup=new AppDomainSetup {
                ApplicationBase=Path.GetDirectoryName(assembly.Location),
                ConfigurationFile=assembly.Location+".config"
            };
            var domain=AppDomain.CreateDomain("Sales CSV reader",null,setup);
            // Excel loads this library from the add-in directory, outside its
            // application base. Remoting resolves the proxy and returned Data
            // by assembly name, so bind only this exact identity to our copy.
            ResolveEventHandler resolveCore=(sender,args)=>
                args.Name==assembly.FullName ? assembly : null;
            AppDomain.CurrentDomain.AssemblyResolve+=resolveCore;
            try {
                var worker=(Worker)domain.CreateInstanceAndUnwrap(assembly.FullName,typeof(Worker).FullName);
                return operation(worker);
            } finally {
                AppDomain.CurrentDomain.AssemblyResolve-=resolveCore;
                AppDomain.Unload(domain);
            }
        }
        public sealed class Worker : MarshalByRefObject {
            public string[] ProfileNames() {
                try {
                    return new Amazon.Runtime.CredentialManagement.CredentialProfileStoreChain()
                        .ListProfiles().Select(p=>p.Name).OrderBy(n=>n).ToArray();
                } catch(Exception) {throw new InvalidDataException("Cannot list AWS profiles for this Windows account.");}
            }
            static AWSCredentials Credentials(Login login,int? port) {
                if(port.HasValue) return new BasicAWSCredentials("TESTONLY","synthetic-only");
                if(!String.IsNullOrEmpty(login.Profile)) {
                    AWSCredentials credentials;
                    if(new Amazon.Runtime.CredentialManagement.CredentialProfileStoreChain()
                        .TryGetAWSCredentials(login.Profile,out credentials)) return credentials;
                    throw new InvalidDataException("The selected AWS profile is unavailable.");
                }
                if (String.IsNullOrWhiteSpace(login.Id) || String.IsNullOrWhiteSpace(login.Secret))
                    throw new InvalidDataException("Enter a key pair for this session.");
                if(login.Id.Length==40 && login.Secret.Length==20)
                    throw new InvalidDataException("The keys appear reversed. Put the shorter access key ID first and the longer secret key second. Nothing was sent.");
                if(!System.Text.RegularExpressions.Regex.IsMatch(login.Id,@"\A[A-Z0-9]{20}\z"))
                    throw new InvalidDataException("Expected a 20-character AWS access key ID in the first field. Check the saved key pair. Nothing was sent.");
                return String.IsNullOrEmpty(login.Token)
                    ? (AWSCredentials)new BasicAWSCredentials(login.Id,login.Secret)
                    : new SessionAWSCredentials(login.Id,login.Secret,login.Token);
            }
            static AmazonS3Config Config(string region,int? port) {
                if(!System.Text.RegularExpressions.Regex.IsMatch(region,@"^[a-z][a-z0-9-]+-\d+$"))
                    throw new InvalidDataException("Check the AWS region.");
                var config=new AmazonS3Config { MaxErrorRetry=1, Timeout=TimeSpan.FromSeconds(30) };
                if(port.HasValue) {
                    config.ServiceURL="http://127.0.0.1:"+port;
                    config.AuthenticationRegion=region;
                    config.ForcePathStyle=true;
                } else {
                    config.RegionEndpoint=Amazon.RegionEndpoint.GetBySystemName(region);
                    config.IgnoreConfiguredEndpointUrls=true;
                }
                return config;
            }
            static InvalidDataException S3Failure(AmazonS3Exception e,string operation,string permission,string fallback) {
                string hint;
                switch(e.ErrorCode) {
                    case "AuthorizationHeaderMalformed": hint="Check that the access key ID is first and the secret key second. Verify the AWS region."; break;
                    case "InvalidAccessKeyId": hint="Check the access key ID and its Active status in IAM."; break;
                    case "SignatureDoesNotMatch": hint="Check the matching ID and secret, region and computer clock."; break;
                    case "InvalidToken":
                    case "ExpiredToken": hint="Enter a fresh set of temporary credentials including the session token."; break;
                    case "RequestTimeTooSkewed": hint="Sync the Windows clock and retry."; break;
                    case "AccessDenied": hint="Check effective "+permission+" permission. "+fallback; break;
                    default: hint="Check credentials, region and "+permission+". "+fallback; break;
                }
                // Do not show raw service messages, request headers or signed requests.
                string code=e.ErrorCode??"Unknown";
                if(!System.Text.RegularExpressions.Regex.IsMatch(code,@"^[a-zA-Z0-9]{1,60}$")) code="Unknown";
                var failure=new InvalidDataException(operation+" ("+(int)e.StatusCode+" "+code+"). "+hint);
                failure.Data["S3Code"]=code;
                return failure;
            }
            public string[][] Buckets(Login login,string region,int? port) {
                var rows=new List<string[]>();
                try {
                    using(var client=new AmazonS3Client(Credentials(login,port),Config(region,port))) {
                        var request=new ListBucketsRequest{MaxBuckets=1000};
                        do {
                            var page=client.ListBuckets(request);
                            foreach(var item in page.Buckets??new List<S3Bucket>())
                                rows.Add(new[]{item.BucketName,item.BucketRegion??""});
                            request.ContinuationToken=page.ContinuationToken;
                        } while(!String.IsNullOrEmpty(request.ContinuationToken));
                    }
                } catch(AmazonS3Exception e) {
                    throw S3Failure(e,"Bucket discovery failed","s3:ListAllMyBuckets","Try a bucket and region or a direct path.");
                }
                return rows.OrderBy(r=>r[0],StringComparer.Ordinal).ToArray();
            }
            public string[] Files(Login login,string region,string bucket,string prefix,int? port) {
                if(!ValidBucket(bucket)) throw new InvalidDataException("Choose a bucket or type its name.");
                var keys=new List<string>();
                try {
                    using(var client=new AmazonS3Client(Credentials(login,port),Config(region,port))) {
                        var request=new ListObjectsV2Request{BucketName=bucket,Prefix=prefix,MaxKeys=1000};
                        for(int i=0;i<10;i++) {
                            var page=client.ListObjectsV2(request);
                            foreach(var item in page.S3Objects??new List<S3Object>())
                                if(item.Key.EndsWith(".csv",StringComparison.OrdinalIgnoreCase)) keys.Add(item.Key);
                            if(page.IsTruncated!=true) return keys.ToArray();
                            if(String.IsNullOrEmpty(page.NextContinuationToken)) break;
                            request.ContinuationToken=page.NextContinuationToken;
                        }
                    }
                } catch(AmazonS3Exception e) {
                    throw S3Failure(e,"Cannot browse this bucket","s3:ListBucket","Check the prefix or enter a direct path.");
                }
                throw new InvalidDataException("Listing incomplete after up to 10 pages. Enter a narrower folder prefix.");
            }
            static bool ValidBucket(string name) {
                return System.Text.RegularExpressions.Regex.IsMatch(name,@"^[a-z0-9][a-z0-9.-]{1,61}[a-z0-9]$");
            }
            AmazonS3Client source;
            public void Open(string region,Login login,int? port) {
                source=new AmazonS3Client(Credentials(login,port),Config(region,port));
            }
            public void Close() { if(source!=null) source.Dispose(); }
            public byte[] ReadFile(string path,int remaining) {
                var parts=path.StartsWith("s3://",StringComparison.Ordinal)
                    ? path.Substring(5).Split(new[]{'/'},2) : new string[0];
                if(parts.Length!=2 || !ValidBucket(parts[0]) ||
                    parts[1].Length==0 || path.EndsWith("/") || path.IndexOfAny(new[]{'?','#','\r','\n'})>=0)
                    throw new InvalidDataException("Enter an exact s3://bucket/file.csv path without a query or fragment.");
                try {
                    using(var result=source.GetObject(parts[0],parts[1]))
                    using(var buffer=new MemoryStream()) {
                        byte[] block=new byte[65536];
                        int n;
                        while((n=result.ResponseStream.Read(block,0,block.Length))>0) {
                            if(buffer.Length+n>remaining) throw new InvalidDataException("Combined selection exceeds 64 MiB. Choose fewer files.");
                            buffer.Write(block,0,n);
                        }
                        if(result.ContentLength>=0 && result.ContentLength!=buffer.Length)
                            throw new InvalidDataException("Incomplete download. Retry.");
                        return buffer.ToArray();
                    }
                } catch(AmazonS3Exception e) {
                    throw S3Failure(e,"S3 read failed","s3:GetObject","Check the exact file path.");
                }
            }
        }

        internal static bool Number(string s,out double value) {
            value=0;
            var raw=s.TrimStart('+','-');
            return raw.Count(Char.IsDigit)<=15 && !(raw.Length>1 && raw[0]=='0' && Char.IsDigit(raw[1])) &&
                Double.TryParse(s,NumberStyles.AllowDecimalPoint|NumberStyles.AllowLeadingSign,CultureInfo.InvariantCulture,out value)
                && !Double.IsInfinity(value) && !Double.IsNaN(value);
        }

        public static Data Parse(Stream source,bool[] types,string[] expected) {
            return Parse(source,types,expected,false);
        }

        public static Data ParseText(Stream source) {
            return Parse(source,null,null,true);
        }

        static Data Parse(Stream source,bool[] types,string[] expected,bool textOnly) {
            using(var csv=new TextFieldParser(source,new UTF8Encoding(false,true),true,true)) {
                csv.SetDelimiters(",");
                csv.TrimWhiteSpace=false;
                var names=csv.ReadFields();
                if(names==null || names.Length>256 || names.Any(h=>String.IsNullOrWhiteSpace(h)||h.Length>255 || h.Any(Char.IsControl))
                    || names.Distinct(StringComparer.OrdinalIgnoreCase).Count()!=names.Length)
                    throw new InvalidDataException("Use 1-256 distinct nonempty CSV headers.");
                if(expected!=null) {
                    if(types==null || types.Length!=expected.Length || names.Any(n=>!expected.Contains(n)))
                        throw new InvalidDataException("Columns changed. Review the files before importing again.");
                    var saved=types;
                    types=names.Select(n=>saved[Array.IndexOf(expected,n)]).ToArray();
                }
                var rows=new List<string[]>();
                while(!csv.EndOfData) {
                    string[] row;
                    try { row=csv.ReadFields(); }
                    catch(MalformedLineException) {throw new InvalidDataException("Malformed CSV at record "+(rows.Count+2));}
                    if(row.Length!=names.Length || row.Any(v=>v.Length>32767 || v.Contains("\0")))
                        throw new InvalidDataException("Invalid field count or cell length at record "+(rows.Count+2));
                    rows.Add(row);
                    CheckSize(rows.Count,names.Length);
                }
                if(rows.Count==0) throw new InvalidDataException("No sales rows. Existing table retained.");
                var values=new object[rows.Count,names.Length];
                if(types!=null && types.Length!=names.Length) throw new InvalidDataException("Invalid type settings.");
                var numeric=types??new bool[names.Length];
                for(int j=0;j<names.Length;j++) {
                    double d;
                    if(types==null && !textOnly) {
                        var first=rows.Select(r=>r[j]).FirstOrDefault(v=>v.Length>0);
                        numeric[j]=first!=null && Number(first,out d);
                    }
                    for(int i=0;i<rows.Count;i++) {
                        var v=rows[i][j];
                        if(v=="") continue;
                        if(!numeric[j]) values[i,j]=v;
                        else if(Number(v,out d)) values[i,j]=d;
                        else throw new InvalidDataException(String.Format("Record {0}, column {1}: expected decimal, found '{2}'.",i+2,names[j],v.Substring(0,Math.Min(80,v.Length))));
                    }
                }
                return new Data {Headers=names,Numeric=numeric,Values=values};
            }
        }
    }
}
