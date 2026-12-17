import argparse
from datetime import date, datetime
from itertools import combinations
from pathlib import Path

import pandas as pd


ROOT = Path(__file__).resolve().parent
DEFAULT_REPORT = "rapport_over_dato_kraesjer.txt"


def read_dates(path):
    table = pd.read_excel(path, engine="openpyxl")
    columns = [str(column).strip() for column in table.columns]
    if columns.count("Dato") != 1:
        raise ValueError(f"{path.name}: første regneark må ha én kolonne med tittelen Dato.")

    dates = set()
    for number, value in enumerate(table.iloc[:, columns.index("Dato")], start=2):
        if pd.isna(value) or (isinstance(value, str) and not value.strip()):
            continue
        if isinstance(value, datetime):
            dates.add(value.date())
        elif isinstance(value, date):
            dates.add(value)
        elif isinstance(value, str):
            for format in ("%Y-%m-%d", "%d.%m.%Y"):
                try:
                    dates.add(datetime.strptime(value.strip(), format).date())
                    break
                except ValueError:
                    continue
            else:
                raise ValueError(f"{path.name}, rad {number}: bruk en Excel-dato, ÅÅÅÅ-MM-DD eller DD.MM.ÅÅÅÅ.")
        else:
            raise ValueError(f"{path.name}, rad {number}: cellen inneholder ikke en Excel-dato eller datotekst.")
    return dates


def compare_dates(files, report=DEFAULT_REPORT):
    paths = [Path(file) for file in files]
    if len(paths) < 2:
        raise ValueError("Velg minst to Excel-filer.")
    if len({path.resolve() for path in paths}) != len(paths):
        raise ValueError("Velg ulike Excel-filer.")
    if any(path.suffix.lower() != ".xlsx" for path in paths):
        raise ValueError("Bruk Excel-filer med endelsen .xlsx.")

    report = Path(report)
    if report.resolve() in {path.resolve() for path in paths}:
        raise ValueError("Rapporten kan ikke overskrive en av Excel-filene.")
    dates = [read_dates(path) for path in paths]
    sections = []
    for first, second in combinations(range(len(paths)), 2):
        names = f"{paths[first].name} og {paths[second].name}"
        overlap = sorted(dates[first] & dates[second])
        if overlap:
            sections.append(f"Overlappende datoer mellom {names}:\n" + "\n".join(map(str, overlap)))
        else:
            sections.append(f"Ingen overlappende datoer mellom {names}.")
    report.write_text("\n\n".join(sections) + "\n", encoding="utf-8")
    return report.resolve()


def launch_gui(report):
    import tkinter as tk
    from tkinter import filedialog, messagebox

    from PIL import Image, ImageTk

    root = tk.Tk()
    root.title("CYDBYWYD")
    root.configure(bg="#9faba7")

    try:
        with Image.open(ROOT / "logo.png") as logo_img:
            logo = ImageTk.PhotoImage(logo_img.resize((180, 150)))
        tk.Label(root, image=logo, bg="#9faba7").grid(row=0, column=0, columnspan=3, pady=10)
    except OSError:
        pass

    def browse(file_var):
        file_path = filedialog.askopenfilename(parent=root, filetypes=[("Excel-filer", "*.xlsx")])
        if file_path:
            file_var.set(file_path)

    def start_comparison():
        files = [var.get().strip() for var in file_paths if var.get().strip()]
        try:
            path = compare_dates(files, report)
        except Exception as exc:
            messagebox.showerror("Feil", str(exc), parent=root)
        else:
            messagebox.showinfo("Resultat", f"Rapporten er lagret her:\n{path}", parent=root)

    file_paths = []
    for i in range(3):
        file_var = tk.StringVar(root)
        file_paths.append(file_var)
        tk.Label(root, text=f"Velg Excel-fil {i + 1}:", bg="#9faba7").grid(row=i + 1, column=0, padx=10, pady=10)
        tk.Entry(root, textvariable=file_var, width=50).grid(row=i + 1, column=1, padx=10, pady=10)
        tk.Button(root, text="Bla gjennom", command=lambda var=file_var: browse(var)).grid(
            row=i + 1, column=2, padx=10, pady=10
        )
    tk.Button(root, text="Sammenlign datoer", command=start_comparison, width=20).grid(row=4, column=1, pady=20)
    root.mainloop()


def main():
    parser = argparse.ArgumentParser(description="Finn overlappende datoer i Excel-arbeidsbøker.")
    parser.add_argument("files", nargs="*", help="Minst to .xlsx-filer. Uten filer åpnes filvelgeren.")
    parser.add_argument("--output", type=Path, default=Path(DEFAULT_REPORT))
    args = parser.parse_args()
    try:
        if args.files:
            print(compare_dates(args.files, args.output))
        else:
            launch_gui(args.output)
    except Exception as exc:
        parser.exit(1, f"Kunne ikke sammenligne datoer: {exc}\n")


if __name__ == "__main__":
    main()
