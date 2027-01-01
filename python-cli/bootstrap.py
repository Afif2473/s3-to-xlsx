"""Install the pilot locally without registering tasks or contacting S3."""
import argparse
import hashlib
from pathlib import Path
import platform
import subprocess
import sys

ROOT = Path(__file__).resolve().parent


def verified_wheels(folder):
    files = []
    for line in (ROOT / "wheelhouse.sha256").read_text("ascii").splitlines():
        digest, name = line.split()
        if Path(name).name != name or not name.endswith(".whl"):
            raise ValueError("Invalid wheel name")
        wheel = folder / name
        if hashlib.sha256(wheel.read_bytes()).hexdigest() != digest:
            raise ValueError(f"Unexpected checksum for {name}")
        files.append(wheel)
    if not files:
        raise ValueError("Empty wheel list")
    return files


def main():
    if sys.platform != "win32" or sys.version_info[:2] != (3, 13) or platform.architecture()[0] != "64bit":
        sys.exit("Use Windows x64 with standard 64-bit Python 3.13.")
    parser = argparse.ArgumentParser()
    parser.add_argument("--online", action="store_true", help="Install from the configured package index")
    if parser.parse_args().online:
        options = []
    else:
        wheels = ROOT / "wheels"
        if not wheels.is_dir():
            sys.exit("Extract the complete offline package or use --online for the source package.")
        options = ["--no-index", *verified_wheels(wheels)]
    python = ROOT / ".venv/Scripts/python.exe"
    if not python.exists():
        subprocess.run([sys.executable, "-m", "venv", ROOT / ".venv"], check=True)
    subprocess.run([python, "-m", "pip", "--disable-pip-version-check", "install",
                    "--only-binary=:all:", *options, "-r", "requirements.txt"], cwd=ROOT, check=True)
    subprocess.run([python, "-m", "pip", "check"], cwd=ROOT, check=True)
    subprocess.run([python, "automation.py", "init"], cwd=ROOT, check=True)
    print("Setup complete. Review automation settings before installing tasks.")


if __name__ == "__main__":
    main()
