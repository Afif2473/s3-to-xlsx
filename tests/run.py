"""Loopback S3 listing and download fixtures. Never uses real AWS credentials."""
from urllib.parse import urlsplit, parse_qs, unquote
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path
import subprocess, sys, threading

class Fixture(BaseHTTPRequestHandler):
    def log_message(self,*args):
        pass
    def do_GET(self):
        assert "Credential=TESTONLY/" in self.headers.get("Authorization","")
        url=urlsplit(self.path)
        query=parse_qs(url.query)
        if url.path.startswith('/sales-test/checks/'):
            fixtures={'first.csv':b'ID,Revenue\n0001,10\n',
                      'next.csv':b'Revenue,ID,Zone\n20,0002,West\n',
                      'last.csv':b'ID,Revenue\n0003,30\n0004,bad\n'}
            body=fixtures[url.path.split('/')[-1]]
            self.send_response(200)
            self.send_header('Content-Length',str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return
        if unquote(url.path) in self.server.data:
            body=self.server.data[unquote(url.path)].read_bytes()
            self.send_response(200)
            self.send_header('Content-Length',str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return
        if url.path=='/':
            assert query['max-buckets']==['1000']
            if self.server.errors:
                code=self.server.errors.pop(0)
                return self.xml(f'<Error><Code>{code}</Code><Message>Fixture only</Message></Error>',403)
            more=query.get('continuation-token')==['page2']
            name,region=('sales-test','ap-southeast-2') if more else ('other-test','us-east-1')
            token='' if more else '<ContinuationToken>page2</ContinuationToken>'
            return self.xml(f'<ListAllMyBucketsResult><Buckets><Bucket><Name>{name}</Name><BucketRegion>{region}</BucketRegion></Bucket></Buckets>{token}</ListAllMyBucketsResult>')
        if url.path.rstrip('/')=='/other-test':
            return self.xml('<Error><Code>AccessDenied</Code></Error>',403)
        if url.path.rstrip('/')=='/sales-test':
            if query.get('prefix')==['1/']:
                objects=''.join(f'<Contents><Key>{k[len("/sales-test/"):]}</Key></Contents>' for k in self.server.data)
                return self.xml(f'<ListBucketResult><IsTruncated>false</IsTruncated>{objects}</ListBucketResult>')
            assert query['list-type']==['2'] and query.get('prefix')==['retail/']
            more=query.get('continuation-token')==['files2']
            key='retail/two.CSV' if more else 'retail/one.csv'
            token='<IsTruncated>false</IsTruncated>' if more else '<IsTruncated>true</IsTruncated><NextContinuationToken>files2</NextContinuationToken>'
            return self.xml(f'<ListBucketResult>{token}<Contents><Key>{key}</Key></Contents><Contents><Key>retail/readme.txt</Key></Contents></ListBucketResult>')
        assert url.path=='/sales-test/sales.csv', self.path
        amount=self.server.steps.pop(0)
        if amount is None:
            body=b'<Error><Code>AccessDenied</Code><Message>Denied</Message></Error>'
        else:
            body=f'ID,Revenue,Note\n00123,150,=1+1\n00002,{amount},"test, sale"\n'.encode()
        self.send_response(403 if amount is None else 200)
        self.send_header("Content-Length",str(len(body)))
        self.send_header("Content-Type","application/xml" if amount is None else "text/csv")
        self.end_headers()
        self.wfile.write(body)
    def xml(self,xml,status=200):
        body=xml.encode()
        self.send_response(status)
        self.send_header("Content-Type","application/xml")
        self.send_header("Content-Length",str(len(body)))
        self.end_headers()
        self.wfile.write(body)

with HTTPServer(('127.0.0.1',0),Fixture) as server:
    data=Path(__file__).resolve().parents[1]/'aws-demo/sales-q4-2026'
    server.data={'/sales-test/'+f.relative_to(data).as_posix():f for f in sorted(data.rglob('*.csv'))}
    if '--quarter' in sys.argv:
        assert len(server.data)==92,'Run python aws-demo/generate_sales.py first'
    server.steps=[200,250,250,'N/A',None]
    server.errors=['AccessDenied','InvalidAccessKeyId','SignatureDoesNotMatch']
    threading.Thread(target=server.serve_forever,daemon=True).start()
    try:
        binaries=Path(__file__).resolve().parents[1]/'bin'
        subprocess.run([binaries/'host/ExternalHost.exe',binaries/'PilotTests.exe',str(server.server_port),*sys.argv[1:]],check=True,timeout=300)
        assert not server.steps
    finally:
        server.shutdown()

subprocess.run([sys.executable, Path(__file__).with_name('runner.py'), *sys.argv[1:]],check=True)
