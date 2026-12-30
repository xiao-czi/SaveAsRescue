import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))


def main() -> None:
    ico = os.path.join(HERE, "app.ico")
    args = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm",
        "--clean",
        "--onefile",
        "--noconsole",
        "--name", "SaveAsRescue",
        "--icon", ico,
        "--add-data", ico + ";.",
        "--collect-data", "customtkinter",
        "--exclude-module", "PIL",
        "--exclude-module", "numpy",
        "--hidden-import", "win32timezone",
        "--distpath", os.path.join(HERE, "dist"),
        "--workpath", os.path.join(HERE, "build"),
        "--specpath", HERE,
        os.path.join(HERE, "app.py"),
    ]
    subprocess.check_call(args, cwd=HERE)
    print("\nBuilt:", os.path.join(HERE, "dist", "SaveAsRescue.exe"))


if __name__ == "__main__":
    main()
