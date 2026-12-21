"""Desktop and command-line entry point for the spreadsheet formatter."""

import argparse
from datetime import datetime
from pathlib import Path
import sys

from aircraft_json import export_aircraft_json
from transformer import transform_workbook


def default_output() -> Path:
    timestamp = datetime.now().strftime("%Y_%m_%d [%H_%M_%S_%f]")
    return Path("Outputs") / f"Output - {timestamp}.xlsx"


def default_json_output() -> Path:
    return Path(__file__).resolve().parent / "acn_mapping.json"


def run_gui(debug: bool = False, airline: str = "SWA") -> None:
    import tkinter as tk
    from tkinter import filedialog, messagebox

    root = tk.Tk()
    root.title("TRANSFORM SPREADSHEET")
    root.geometry("500x320")
    tk.Label(root, text="Choose an Excel file to process").pack(pady=5)
    selected_airline = tk.StringVar(root, value=airline)
    tk.Label(root, text="Airline").pack()
    tk.OptionMenu(root, selected_airline, "SWA", "AAL", "SKW").pack(pady=5)
    notification = tk.Label(root, text="", wraplength=480)

    def select_file() -> None:
        filename = filedialog.askopenfilename(
            title="Select parent file", filetypes=[("Excel files", "*.xlsx")]
        )
        if not filename:
            return
        try:
            output = transform_workbook(
                filename, default_output(), debug=debug, airline=selected_airline.get()
            )
        except Exception as exc:
            notification.config(text="File processing was not completed")
            messagebox.showerror("Transformation failed", str(exc))
            return
        notification.config(text=f"Done - {output}")

    def select_aircraft_file() -> None:
        filename = filedialog.askopenfilename(
            title="Select aircraft file", filetypes=[("Excel files", "*.xlsx")]
        )
        if not filename:
            return
        try:
            result = export_aircraft_json(filename, default_json_output(), debug=debug)
        except Exception as exc:
            notification.config(text="JSON export was not completed")
            messagebox.showerror("JSON export failed", str(exc))
            return
        notification.config(
            text=f"Done - {result.path}\n"
            f"{result.records} records processed; skipped {result.incomplete_rows} incomplete "
            f"and {result.duplicate_rows} duplicate rows"
        )

    tk.Button(root, text="Open File", command=select_file).pack(pady=10)
    tk.Button(root, text="Create Aircraft JSON", command=select_aircraft_file).pack(pady=10)
    notification.pack(pady=5)
    root.mainloop()


def main() -> int:
    parser = argparse.ArgumentParser(description="Transform an airline event workbook.")
    parser.add_argument("input", nargs="?", help="Input .xlsx file; omit to open the desktop app")
    parser.add_argument("-o", "--output", help="Output .xlsx file")
    parser.add_argument("--debug", action="store_true", help="Save intermediate values as CSV files")
    parser.add_argument(
        "--airline", choices=["SWA", "AAL", "SKW"], default="SWA",
        help="Input format (AAL and SKW are placeholders)",
    )
    args = parser.parse_args()
    if not args.input:
        if args.output:
            parser.error("--output requires an input file")
        run_gui(debug=args.debug, airline=args.airline)
        return 0
    try:
        output = transform_workbook(
            args.input, args.output or default_output(), debug=args.debug, airline=args.airline
        )
        print(f"Done - {output}")
        if args.debug:
            print(f"Debug snapshots - {output.parent / (output.stem + '_debug')}")
    except Exception as exc:
        print(f"Transformation failed: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
