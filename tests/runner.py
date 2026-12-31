"""Exercise the packaged CLI in separate processes without real AWS access."""
from pathlib import Path
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from zipfile import ZipFile
import os
import shutil
import struct
import subprocess
import sys


def run_tests(excel):
    exe = Path(__file__).resolve().parents[1] / 'bin' / 'Sales.Runner.exe'
    env = {k: v for k, v in os.environ.items() if not k.upper().startswith('AWS_')}

    def run(code, *args):
        result = subprocess.run([exe, *args], env=env, stdin=subprocess.DEVNULL,
                                capture_output=True, text=True, timeout=90)
        log = result.stdout + result.stderr
        assert result.returncode == code, (result.returncode, log)
        assert 'PRIVATE_FIXTURE' not in log and str(folder) not in log
        return log

    with TemporaryDirectory() as temp:
        folder = Path(temp)
        # PE subsystem values: 2 = Windows GUI (no console allocation), 3 = console.
        def subsystem(binary):
            image = binary.read_bytes()
            header = struct.unpack_from('<I', image, 0x3c)[0]
            assert image[header:header+4] == b'PE\0\0'
            return struct.unpack_from('<H', image, header + 24 + 68)[0]

        desktop = exe.parent / 'desktop' / exe.name
        assert subsystem(desktop) == 2 and subsystem(exe) == 3
        for name in ('Sales.Core.dll', 'Sales.Excel.dll'):
            shutil.copyfile(exe.parent / name, folder / name)
        shutil.copyfile(desktop, folder / exe.name)
        csv = folder / 'PRIVATE_FIXTURE.csv'
        settings = folder / 'settings.txt'
        settings.write_text('sales-test\nus-east-1\ndaily/\nSaleDate\n3\n'
                            'ID\nAmount\nSaleDate\nCode\nRevenue\nDay\nText\nNumber\nAuto\n')
        csv.write_text('Amount,SaleDate,ID\n42,2026-12-17,00123\n50,2026-12-17,=1+1\n')
        source = ['--csv', csv, '--settings', settings, '--date', '2026-12-17']
        run(2, '--date', '2026-02-29', '--check')
        run(2, '--unknown', 'PRIVATE_FIXTURE')
        run(2, *source, '--workbook', folder / 'unsupported.xlsm')
        run(3, '--settings', settings, '--check')
        run(3, '--s3', 's3://sales-test/file.csv', '--region', 'us-east-1', '--check')
        run(4, '--date', '2026-12-18', '--csv', csv, '--check')
        assert 'CHECKED date=2026-12-17 sheet=17 rows=2 columns=3' in run(0, *source, '--check')
        subprocess.run([folder / exe.name, *source, '--check'], env=env, stdin=subprocess.DEVNULL,
                       capture_output=True, check=True, timeout=30)
        print('PASS console CLI and windowless desktop runner input check')
        assert not list(folder.glob('*.xlsx'))
        print('PASS runner validation, mapping, exit codes and redacted output')
        if not excel:
            return

        pattern = folder / 'Sales {yyyy}-{MM}.xlsx'
        report = folder / 'Sales 2026-12.xlsx'
        job = [*source, '--workbook', pattern]
        assert 'SAVED' in run(0, *job)
        with ZipFile(report) as archive:
            xml = ET.fromstring(archive.read('xl/worksheets/sheet1.xml'))
            assert not xml.findall('.//{*}f')
            strings = archive.read('xl/sharedStrings.xml')
            assert b'00123' in strings and b'=1+1' in strings and b'Revenue' in strings

        # Change an imported amount to simulate an analyst edit. A retry must refuse it.
        edited = folder / 'edited.xlsx'
        with ZipFile(report) as original, ZipFile(edited, 'w') as copy:
            for name in original.namelist():
                content = original.read(name)
                if name == 'xl/worksheets/sheet1.xml':
                    assert b'<v>42</v>' in content
                    content = content.replace(b'<v>42</v>', b'<v>99</v>', 1)
                copy.writestr(name, content)
        snapshot = edited.read_bytes()
        run(5, *source, '--workbook', edited)
        assert edited.read_bytes() == snapshot
        snapshot = report.read_bytes()
        with report.open('r+b'):
            run(5, *job)
        csv.write_text('Amount,SaleDate,ID\n42,2026-12-17,1\nPRIVATE_FIXTURE,2026-12-17,2\n')
        run(4, *job)
        assert report.read_bytes() == snapshot
        print('PASS runner rejects edited or locked workbooks and invalid batches without replacing them')

        # Add a formula outside the managed block and verify its cached result after correction.
        formula_copy = folder / 'formula.xlsx'
        with ZipFile(report) as original, ZipFile(formula_copy, 'w') as copy:
            for name in original.namelist():
                content = original.read(name)
                if name == 'xl/worksheets/sheet1.xml':
                    content = content.replace(b'</row>', b'<c r="E1"><f>SUM(B2:B3)</f><v>92</v></c></row>', 1)
                    content = content.replace(b'A1:C3"', b'A1:E3"', 1)
                copy.writestr(name, content)
        formula_copy.replace(report)
        csv.write_text('SaleDate,ID,Amount\n2026-12-17,002,12\n')
        run(0, *job)
        csv.write_text('SaleDate,ID,Amount\n2026-12-19,003,20\n')
        run(0, '--date', '2026-12-19', '--csv', csv, '--settings', settings, '--workbook', pattern)
        with ZipFile(report) as archive:
            sheets = ET.fromstring(archive.read('xl/workbook.xml')).findall('.//{*}sheet')
            assert [s.get('name') for s in sheets] == ['17', '19']
            sheet = ET.fromstring(archive.read('xl/worksheets/sheet1.xml'))
            assert sheet.find(".//{*}c[@r='B2']/{*}v").text == '12'
            assert sheet.find(".//{*}c[@r='B3']/{*}v") is None
            assert sheet.find(".//{*}c[@r='E1']/{*}f").text == 'SUM(B2:B3)'
            assert sheet.find(".//{*}c[@r='E1']/{*}v").text == '12'
        assert not list(folder.glob('Daily-*.xlsx')) and not list(folder.glob('*.daily.lock'))
        print('PASS runner repeated day, shorter correction, recalculation, second day and temporary file cleanup')


if __name__ == '__main__':
    run_tests('--excel' in sys.argv)
