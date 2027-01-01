"""Build offline sales and fuel fixtures from a synthetic day. No network access."""
import argparse
import csv
from pathlib import Path

from hourly import filename


def generate(folder):
    day = "2026-12-20"
    root = Path(__file__).resolve().parents[1] / "aws-demo/sales-q4-2026"
    daily = root / "1/csv/daily-sales/day/year=2026/month=12" / f"dailysales_{day}_{day}.csv"
    groups = [[] for _ in range(24)]
    with daily.open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.reader(stream)
        header = next(reader)
        for row in reader:
            groups[int(row[header.index("SaleTime")][:2])].append(row)
    folder.mkdir(parents=True, exist_ok=False)
    for hour, rows in enumerate(groups):
        with (folder / filename(day, hour)).open("x", newline="", encoding="utf-8") as out:
            writer = csv.writer(out)
            writer.writerow(header)
            writer.writerows(rows)
        for feed, litres in (("fuelreceiving", 500), ("fueldipping", 2500)):
            path = folder / filename(day, hour, feed)
            path.write_text(f"StationID,ObservedAt,Litres\n00008,{day} {hour:02}:30:00,{litres}\n",
                            encoding="utf-8")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("folder", type=Path, help="New directory for synthetic hourly CSVs")
    generate(parser.parse_args().folder)
