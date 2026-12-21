"""Python imports"""
import os
import logging
import tkinter as tk
from tkinter import filedialog
from datetime import datetime, date
from openpyxl.styles import Font, Alignment
from openpyxl import load_workbook, Workbook
from openpyxl.worksheet.worksheet import Worksheet

"""Local imports"""
from utils import (
    get_engine_position,
    clean_remarks,
    get_side_effect,
    add_spaces,
    get_col,
    format_ata,
    get_symptom_1,
    get_symptom_2,
    get_working_sheet,
    check_cowl_rev,
    cancellation_check
)



# Configure logging
logs_dir = os.path.join(os.getcwd(), 'LOGS')
os.makedirs(logs_dir, exist_ok=True)

timestamp = datetime.now().strftime("%d-%m-%Y %H.%M.%S")
filename = os.path.join(logs_dir, f'{timestamp}.log')
logging.basicConfig(
    filename=filename, 
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s"
)

class TransformApp:
    """Tkinter app that runs the selenium program in a separate thread which it can kill at any point by quitting the driver and cleaning up resources."""

    def __init__(self, root):
        logging.info('Initialising')
        self.root = root
        root.title("TRANSFORM SPREADSHEET")
        root.geometry("500x200")

        # Label and select file button
        self.label = tk.Label(root, text="Select parent file")
        self.label.pack(pady=5)

        # Open file button
        self.open_button = tk.Button(
            root, 
            text="Open File", 
            command=self.main
        )
        self.open_button.pack(pady=15)

        # Notifications label
        self.notification = tk.Label(root, text="")
        self.notification.pack(pady=5)

    def main(self):
        # Clear notification label
        self.notification.config(text="")

        # Open file dialog
        file_path = filedialog.askopenfilename(
            initialdir = ".",
            title = "Select parent file",
            filetypes = (("Excel files", "*.xlsx"),)
        )

        # Action on parent file
        if file_path:
            filename = self.transform(file_path)
            if not filename:
                logging.warning('Operation failed. Close app and check log file.')
                self.notification.config(text="File processing was not completed")
                return
            logging.info(f'Done - {filename}')
            self.notification.config(text=f'Done - {filename}')
        else:
            self.notification.config(text="Please select a valid file")

    def transform(self, parent_file: str) -> str:
        """Output file setup"""
        print("-> Creating output file and work sheets")
        # Resulting file
        result_wb = Workbook()
        # Output tabs (by engine name)
        leap_1b: Worksheet = result_wb.create_sheet('LEAP-1B')
        leap_1a33: Worksheet = result_wb.create_sheet('LEAP-1A33')
        cfm56_5b: Worksheet = result_wb.create_sheet('CFM56-5B')
        cfm56_7b: Worksheet = result_wb.create_sheet('CFM56-7B')
        ge90_115: Worksheet = result_wb.create_sheet('GE90-115')
        genx: Worksheet = result_wb.create_sheet('GENX')

        # Engine sheets mapping
        ENGINE_SHEETS = {
            leap_1b: ["LEAP-1B"],
            cfm56_7b: ["CFM56-7B"],
            ge90_115: ["GE90-115"],
            cfm56_5b: ["CFM56-5B", "CFM56-5B7"],
            leap_1a33: ["LEAP-1A", "LEAP-1A33"],
            genx: ["GENX1B70", "GENX1B74/75"],
        }

        # New headers
        new_headers = ["FDS Remarks 1", "FDS Remarks 2", "Event Type", 
                       "AC Tail", "Position", "Operator", "Event date YYYY-MM-DD", "Event Cause", "Station", "Remarks",
                       "Status", "Symptom 1", "Symptom 2", "Disruption Type", "Measurement Name", "Delay Time", "Side Effect", "ATA Code",
                        "Subject", "Std Name", "Part Class", "Category", "Action", "Part Number", "Serial Number",
                        "PSE Cause Code", "PSE Subject", "PSE Std Name", "PSE Part Class", "PSE Part Number", "PSE Serial Number", "PSE Number of Parts", "PSE Defect Name", "PSE Defect Location"
]


        # Write headers to sheets
        for engine_sheet in ENGINE_SHEETS.keys():
            engine_sheet.append(new_headers)

        # Format output sheets
        for engine_sheet in ENGINE_SHEETS.keys():
            for cell in engine_sheet[1]:
                # Center and bold all sheet headers in row 1
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal='center')

        # Delete default sheet
        result_wb.remove(result_wb.active)

        # Load parent file
        parent_wb = load_workbook(parent_file)
        sheet = get_working_sheet(parent_wb)

        # Header to column mapping
        HEADERS = {}
        for row in sheet.iter_rows(max_row=1):
            for cell in row:
                if cell.value:
                    # Map column letter to column header
                    HEADERS[cell.value.upper()] = cell.column - 1

        """Main data extraction and cleanup"""
        # Iterate all rows from 2
        print("-> Writing rows")
        for row in sheet.iter_rows(min_row=2):
            try:
                row_data = []
                # Get engine type and determine sheet to work with
                engine_cell = row[get_col(HEADERS, 'ENGINE')].value
                engine_sheet = None
                for sheet, names in ENGINE_SHEETS.items():
                    if engine_cell in names:
                        engine_sheet = sheet

                """Remarks operations"""
                remarks = row[get_col(HEADERS, 'REMARKS')].value

                # Get for engine position
                position = get_engine_position(remarks)
                if position is None:
                    position = ""

                # ATA code
                ata_code = row[get_col(HEADERS, 'ATA')].value
                ata_code = format_ata(str(ata_code))

                # Symptoms 1 and 2
                symptom_1 = get_symptom_1(remarks)
                symptom_2 = get_symptom_2(remarks, symptom_1)

                # Get side effect value
                side_effect = get_side_effect(remarks)

                # Remove all text after SUBMITTED BY VIANET
                vianet = "SUBMITTED BY VIANET"
                split_remarks = remarks.upper().split(vianet)
                if len(split_remarks) > 1:
                    remarks = split_remarks[0]

                # Add spaces between letters/numbers and numbers/letters
                remarks = add_spaces(remarks)

                # Clean remarks cell
                remarks = clean_remarks(remarks)

                # # Skip row if rev, thrust or cowl keywords are in remarks
                # if check_cowl_rev(remarks):
                #     continue

                fds_rem1 = check_cowl_rev(remarks)

                # Changes based on the cancellation logic and more to come
                disruption_type = 'DELAY'
                measurement_name = 'DELAY MINUTES'

                # If delay time < 15
                delay_time = int(row[get_col(HEADERS, 'TO_MINS')].value)
                if delay_time < 15:
                    # Perform cancellation check and skip if no cancellation was found
                    # cancelled = cancellation_check(remarks)
                    if delay_time == 0:
                        disruption_type = 'CANCELLATION'
                        measurement_name = 'CANCELLATION'
                        side_effect = 'CANCELLATION'
                    # Continue to next iteration if not a cancellation
                    else:
                        continue

                """Write formatted date to new sheet"""
                # Add data to list in order
                
                row_data.append(fds_rem1) # "FDS Remarks 1"
                row_data.append("") # "FDS Remarks 2"
                row_data.append(row[get_col(HEADERS, 'EVENTS')].value) #"Event Type"
                row_data.append(row[get_col(HEADERS, 'AIRCRAFT')].value) # "AC Tail"
                row_data.append(position) #"Position"
                row_data.append('AAL') #"Operator"
                # Format event date
                event_date = row[get_col(HEADERS, 'SKD_DT')].value
                event_date = (
                            event_date.strftime('%Y-%m-%d')
                            if isinstance(event_date, (datetime, date))
                            else 'NA'
                        )
                row_data.append(str(event_date)) # Event date YYYY-MM-DD
                row_data.append('') # "Event Cause" 
                row_data.append(row[get_col(HEADERS, 'DEP_STA')].value) # Station
                row_data.append(remarks) #Remarks
                row_data.append("Close") #Status
                row_data.append(symptom_1) # "Symptom 1"
                row_data.append(symptom_2) # "Symptom 2"
                row_data.append(disruption_type)
                row_data.append(measurement_name)
                row_data.append(delay_time)
                row_data.append(side_effect)
                row_data.append(ata_code)
                # Write to new sheet
                engine_sheet.append(row_data)
            except Exception as e:
                logging.error(f'An error has occured on a row: {e}')
                self.notification.config(text=f'Error. Please check row')
                continue

        # Save new results file
        print("Saving results file")
        try:
            timestamp = datetime.now().strftime("%Y_%m_%d [%H_%M_%S]")

            outputs_dir = os.path.join(os.getcwd(), 'Outputs')
            os.makedirs(outputs_dir, exist_ok=True)

            filename = f'Output - {timestamp}.xlsx'
            filepath = os.path.join(outputs_dir, filename)
            result_wb.save(filepath)

            return filepath
        except Exception as e:
            print(f"Failed to save file: {e}")
            self.notification.config(text="Failed to save file, check logs.")
            return


root = tk.Tk()
app = TransformApp(root)
root.mainloop()
