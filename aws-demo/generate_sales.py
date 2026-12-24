"""Create reproducible fictional CSVs. Only the 1 directory belongs in S3."""
import random
from datetime import date, timedelta
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED

base = Path(__file__).resolve().parent / "sales-q4-2026"
root = base / "1/csv/daily-sales/day/year=2026"
fields = "SaleDate SaleTime TransactionID StationID State Pump Product Litres UnitPriceMYR RevenueMYR PaymentMethod".split()
states = ["Selangor", "Johor", "Perak", "Penang", "Kedah", "Melaka", "Pahang", "Sabah"]
payments = ["Cash", "Debit", "Credit", "EWallet"]
products = ["RON95", "RON97", "Diesel"]
start = date(2026, 10, 1)


def decimal(n):
    return f"{n // 100}.{n % 100:02d}"


def generate(day):
    rng = random.Random(day.isoformat())
    folder = root / f"month={day.month:02d}"
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / f"dailysales_{day}_{day}.csv"
    lines = [",".join(fields) + "\r\n"]
    size = len(lines[0])
    target = rng.randint(212600, 214000) * 1024 // 1000
    # Fictional prices in sen per litre, varied weekly for reporting tests.
    shift = random.Random(day.isocalendar().week).randint(-6, 6)
    seconds = sorted(rng.randrange(86400) for _ in range(3000))
    for seq, t in enumerate(seconds, 1):
        station = rng.randrange(1, 25)
        fuel = rng.choices(products, [65, 10, 25])[0]
        price = {"RON95": 205, "RON97": 335 + shift, "Diesel": 307 + shift}[fuel]
        volume = rng.randint(500, 9500 if fuel == "Diesel" else 6000)
        revenue = (volume * price + 50) // 100
        row = [str(day), f"{t//3600:02d}:{t//60%60:02d}:{t%60:02d}",
               f"TX{day:%Y%m%d}-{seq:04d}", f"{station:05d}", states[(station-1)%8],
               str(rng.randint(1, 8)), fuel, decimal(volume), decimal(price),
               decimal(revenue), rng.choices(payments, [22, 34, 26, 18])[0]]
        line = ",".join(row) + "\r\n"
        if size + len(line) > target:
            break
        lines.append(line)
        size += len(line)
    path.write_bytes("".join(lines).encode("ascii"))
    return path


if __name__ == "__main__":
    files = [generate(start + timedelta(days=i)) for i in range(92)]
    with ZipFile(base.with_suffix(".zip"), "w", ZIP_DEFLATED) as archive:
        for file in files:
            archive.write(file, file.relative_to(base))
