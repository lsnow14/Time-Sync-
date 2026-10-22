
# -----------------------------------------------------------------------------------------------------------------
#       Time Sync V13 - Multivariate Batch Processing with User Input Filenaming 
#------------------------------------------------------------------------------------------------------------------


# -------------------------------------------------------------------------------------------------------
#                              !!! READ !!!
# to run you must install tkfilebrowser AND pywin32 in your terminal/venv
#--------------------------------------------------------------------------------------------------------


# Import the necessary libraries
import subprocess
import sys
import os




#check if required 3rd party packages are installed...install if not
def install_packages(): 
    required = ["tkinter", "pywin32", "tkfilebrowser", "pandas", "numpy", "matplotlib", "scipy", "os", "openpyxl"]
    for package in required:
        try:
            __import__(package)
        except ImportError:
            subprocess.check_call([sys.executable, "-m", "pip", "install", package])

install_packages()

import tkinter as tk
from tkinter import filedialog, messagebox
import tkfilebrowser as tkf # using this instead of tkinter bc it allows for opening of multiple files and folders 
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from scipy import signal
import os
import csv
from openpyxl import Workbook, load_workbook




# -------------------------------------------------------------------------------
#        Function Definitions 
# ------------------------------------------------------------------------------


# Allows user to select MTS folders
# -- works but looks weird 
def select_MTS_folders():
    
    try:
        folder_paths = tkf.askopendirnames(
            title = 'Select MTS folders'
        )

        if folder_paths: 
            print (f"Selected folders: {folder_paths}")
            return folder_paths
        else:
            print("No folders selected")
    except Exception as e:
        messagebox.showerror("Error", f"An error occurred: {e}")



def select_save_folder():
    try: 
        folder_path = tkf.askopendirname(
            title = 'Select folder to save results'
        )
        if folder_path:
            print (f"Selected folder: {folder_path}")
            return folder_path
        else: 
            print("No folder selected")
    except Exception as e:
        messagebox.showerror("Error", f"An error occurred: {e}")

    

def get_mts_file_path(folder_path):
    
    #Returns the full path of the only file in the given folder.
    #Raises an error if there are no files or more than one file.
    
    try:
        # List only files (ignore subdirectories)
        files = [f for f in os.listdir(folder_path) if os.path.isfile(os.path.join(folder_path, f))]

        if not files:
            raise FileNotFoundError(f"No files found in folder: {folder_path}")
        if len(files) > 1:
            raise ValueError(f"More than one file found in folder: {folder_path}")

        # Return the absolute file path
        return os.path.abspath(os.path.join(folder_path, files[0]))

    except Exception as e:
        print(f"Error: {e}")
        return None
    

# tkf version
# Allows user to select a calculated variables files (CSV format) ---> convert for multiple files + return tuple 
def select_calc_files():
    try:
        # Open file explorer and allow user to select files ending with the term 'calculatedVariables'
        file_paths = tkf.askopenfilenames(
            title="Select calculated variable data files",
            filetypes=[("CSV Files", "*calculatedVariables.csv")]
        )
        if file_paths:  # If files were selected
            print(f"Selected files: {file_paths}")
            messagebox.showinfo("Files Selected", f"You selected:\n{file_paths}")
            return file_paths
        else:
            print("No files selected.")
    except Exception as e:
        messagebox.showerror("Error", f"An error occurred: {e}")


# Reads the calculated variables file into a dataframe (CSV format)
def read_calc_to_df(file_path): 
    try:
        # Read CSV into DataFrame
        df = pd.read_csv(file_path, skiprows=[0,1,2]) # skips first 3 rows that contain model number ect.
        print(f"Successfully loaded CSV: {file_path}")
        #print(df.head())  # Show first 5 rows
        return df
    except pd.errors.EmptyDataError:
        messagebox.showerror("Error", "The selected CSV file is empty.")
    except pd.errors.ParserError:
        messagebox.showerror("Error", "The selected file is not a valid CSV.")
    except Exception as e:
        messagebox.showerror("Error", f"An unexpected error occurred:\n{e}")

    return None


# Reads MTS file into dataframe (CSV format)
def read_mts_to_df(file_path):
    try:
        df = pd.read_csv(
            file_path,
            header=6,      # header row
            skiprows=[7]   # skip units row
        )

        # Remove trailing spaces from column names
        df.columns = df.columns.str.strip()

        print(f"Successfully loaded CSV: {file_path}")
        return df

    except Exception as e:
        messagebox.showerror("Error", f"An unexpected error occurred:\n{e}")
        return None


# Converts from clocktime to elapsed time 
# --- this function takes in a list of time strings in the format "HH:MM:SS.sss" and converts them to 
# --- relative time in seconds from the first timestamp, accounting for milliseconds if has_ms is True
def relative_time(times, has_ms= True): #working but needs clocktime conversion line before 

    times = np.array(times, dtype=str)  # Ensure NumPy array of strings
    
    # Split into components
    split_times = np.char.split(times, ':')
    
    # Extract hours, minutes, seconds
    hours = np.array([int(t[0]) for t in split_times])
    minutes = np.array([int(t[1]) for t in split_times])
    
    if has_ms:
        sec_ms = np.array([float(t[2]) for t in split_times])  # seconds + milliseconds
    else:
        sec_ms = np.array([int(t[2]) for t in split_times])
    
    # Compute total seconds
    total_seconds = hours * 3600 + minutes * 60 + sec_ms
    
    # Make relative to first timestamp
    return total_seconds - total_seconds[0]

def trim_calc_filename(filename):
    base = os.path.basename(filename)

    suffix = "_calculatedVariables.csv"

    if base.lower().endswith(suffix.lower()):
        return base[:-len(suffix)]

    return base

def get_filename_convention(filenames):
    """Prompt the user for the filename delimiter and category names.

    The filenames passed here have already had the
    "_calculatedVariables.csv" suffix removed.
    """
    dialog = tk.Toplevel(root)
    dialog.title("Filename Structure")
    dialog.resizable(False, False)

    tk.Label(dialog, text="Enter the filename structure:",
             font=("Arial", 10, "bold")).grid(row=0, column=0, columnspan=2, padx=15, pady=10)
    example_filename = os.path.basename(filenames[0]) if filenames else "R22_S230_T1"
    tk.Label(
        dialog,
        text=f"Example: {example_filename} -> Reader, Sensor, Test Index"
    ).grid(row=1, column=0, columnspan=2, padx=15, pady=(0, 10))

    tk.Label(dialog, text="Delimiter:").grid(row=2, column=0, sticky="e", padx=8, pady=5)
    delimiter_entry = tk.Entry(dialog, width=15)
    delimiter_entry.insert(0, "_")
    delimiter_entry.grid(row=2, column=1, sticky="w", padx=8, pady=5)

    tk.Label(dialog, text="Category names:").grid(row=3, column=0, sticky="e", padx=8, pady=5)
    categories_entry = tk.Entry(dialog, width=40)
    categories_entry.insert(0, "Reader, Sensor, Test Index")
    categories_entry.grid(row=3, column=1, sticky="w", padx=8, pady=5)

    result = {"delimiter": None, "categories": None}

    def submit():
        delimiter = delimiter_entry.get()
        categories = [x.strip() for x in categories_entry.get().split(",") if x.strip()]

        if not delimiter:
            messagebox.showerror("Invalid Input", "Please enter a delimiter.", parent=dialog)
            return
        if not categories:
            messagebox.showerror("Invalid Input", "Please enter at least one category.", parent=dialog)
            return

        result["delimiter"] = delimiter
        result["categories"] = categories
        dialog.destroy()

    tk.Button(dialog, text="OK", width=10, command=submit).grid(
        row=4, column=0, padx=5, pady=15)
    tk.Button(dialog, text="Cancel", width=10, command=dialog.destroy).grid(
        row=4, column=1, padx=5, pady=15)

    dialog.grab_set()
    dialog.wait_window()

    if result["delimiter"] is None:
        raise RuntimeError("Filename structure entry was cancelled.")

    return result["delimiter"], result["categories"]


def parse_filename_categories(filename, delimiter, category_names):
    """Split a filename into the user-defined categories."""
    base = os.path.basename(filename)
    if base.endswith("_Aligned.csv"):
        base = base[:-len("_Aligned.csv")]
    elif base.lower().endswith(".csv"):
        base = base[:-4]

    parts = base.split(delimiter)

    if len(parts) != len(category_names):
        raise ValueError(
            f'Filename "{base}" has {len(parts)} parts using "{delimiter}", '
            f'but you entered {len(category_names)} categories: {category_names}.'
        )

    return dict(zip(category_names, parts))


def save_to_excel(save_folder_path, excel_file,
                  sensor_number,
                  calc_filename, MTS_foldername,
                  elapsed_time, processed_load, processed_QF,
                  calc_df,
                  slope, intercept, r_squared,
                  index_i,
                  filename_categories,
                  category_names):

    import os
    from openpyxl import Workbook, load_workbook

    excel_path = os.path.join(save_folder_path, excel_file)

    # -----------------------------
    # CREATE OR LOAD WORKBOOK (SAFE)
    # -----------------------------
    if os.path.exists(excel_path):
        try:
            wb = load_workbook(excel_path)
        except Exception:
            # corrupted or not real xlsx → recreate
            os.remove(excel_path)
            wb = Workbook()
            wb.remove(wb.active)
    else:
        wb = Workbook()
        wb.remove(wb.active)

    # -----------------------------
    # PROCESSED DATA SHEET
    # -----------------------------
    if "Processed Data" in wb.sheetnames:
        ws_proc = wb["Processed Data"]
    else:
        ws_proc = wb.create_sheet("Processed Data")

    # check that headers exist
    if ws_proc.max_row == 1 and all(cell.value is None for cell in ws_proc[1]):
        ws_proc.delete_rows(1)
        ws_proc.append(
            ["Index"] + category_names + [
                "Sensor Number", "Reader Filename", "MTS filename", "Elapsed Time (s)",
                "Processed Load (N)", "Processed QF", "Area Ratio",
                "Peak Magnitude", "Resonance Frequency (MHz)", "Reader Load (N)"
            ]
        )

    # -----------------------------
    # WRITE PROCESSED DATA
    # -----------------------------
    for i_row in range(len(elapsed_time)):
        ws_proc.append(
            [index_i] + [filename_categories[x] for x in category_names] + [
                sensor_number,
                calc_filename,
                MTS_foldername,
                elapsed_time[i_row],
                processed_load[i_row],
                processed_QF[i_row],
                calc_df["Area Ratio"].iloc[i_row] if "Area Ratio" in calc_df.columns else None,
                calc_df["Peak Magnitude"].iloc[i_row] if "Peak Magnitude" in calc_df.columns else None,
                calc_df["Resonance Frequency (MHz)"].iloc[i_row] if "Resonance Frequency (MHz)" in calc_df.columns else None,
                calc_df["Reader Load (N)"].iloc[i_row] if "Reader Load (N)" in calc_df.columns else None
            ]
        )

    # -----------------------------
    # SENSITIVITY SHEET
    # -----------------------------
    if "Sensitivity" in wb.sheetnames:
        ws_sens = wb["Sensitivity"]
    else:
        ws_sens = wb.create_sheet("Sensitivity")

    # check that headers exist
    if ws_sens.max_row == 1 and all(cell.value is None for cell in ws_sens[1]):
        ws_sens.delete_rows(1)
        ws_sens.append(
            category_names + [
                "Sensor Number", "Reader Filename", "MTS filename",
                "Slope", "Intercept", "R^2"
            ]
        )

    # -----------------------------
    # WRITE SENSITIVITY DATA
    # -----------------------------
    ws_sens.append(
        [filename_categories[x] for x in category_names] + [
            sensor_number,
            calc_filename,
            MTS_foldername,
            slope,
            intercept,
            r_squared
        ]
    )

    # -----------------------------
    # SAVE
    # -----------------------------
    wb.save(excel_path)

def save_aligned_plot(save_folder, sensor, mts_name,
                      time_axis, qf, load):

    import os
    import numpy as np
    import matplotlib.pyplot as plt

    # -------------------------------
    # Create subfolder
    # -------------------------------
    plot_dir = os.path.join(save_folder, "plots")
    os.makedirs(plot_dir, exist_ok=True)

    # -------------------------------
    # Normalize signals
    # -------------------------------
    
    inverse_qf = 1-qf
    
    inverse_qf_norm = (inverse_qf - min(inverse_qf)) / (max(inverse_qf) - min(inverse_qf) + 1e-8)
    load_norm = (load - min(load)) / (max(load) - min(load) + 1e-8)

    # -------------------------------
    # Clean filename
    # -------------------------------
    def clean_name(s):
        return "".join(c for c in s if c.isalnum() or c in ("_", "-"))

    safe_sensor = clean_name(sensor)
    safe_mts = clean_name(mts_name)

    filename = f"{safe_sensor}_vs_{safe_mts[:12]}_norm.png"
    filepath = os.path.join(plot_dir, filename)

    # -------------------------------
    # Plot
    # -------------------------------
    plt.figure(figsize=(10, 5))

    plt.plot(time_axis, inverse_qf_norm, label="negative QF (normalized)")
    plt.plot(time_axis, load_norm, label="Load (normalized)")

    plt.xlabel("Time (s)")
    plt.ylabel("Normalized Amplitude")
    plt.title(f"{safe_sensor}: Normalized QF vs Load")
    plt.legend()
    plt.grid(True)

    plt.tight_layout()

    # -------------------------------
    # Save
    # -------------------------------
    plt.savefig(filepath, dpi=300)
    plt.close()

    print(f"Saved normalized plot: {filepath}")

# -----------------------------------------------------------------------------------------------------------
#            main 
# -----------------------------------------------------------------------------------------------------------

# create a hidden root window for the file dialog
root = tk.Tk()
root.withdraw()

#import the files we want to compare
calc_filepaths = select_calc_files()
MTS_folderpaths = select_MTS_folders()
save_folderpath = select_save_folder()

#trim the "_calculatedVariables.csv" suffix from the calc filenames
trimmed_filenames = [
    trim_calc_filename(filename)
    for filename in calc_filepaths
]


# Ask how the user wants filenames parsed.
delimiter, category_names = get_filename_convention(trimmed_filenames)

calc_filenames = [None] * len(calc_filepaths)
MTS_foldernames = [None] * len(MTS_folderpaths)
filename_categories_list = [None] * len(calc_filepaths)

for i in range(len(calc_filepaths)):
    calc_filenames[i] = os.path.basename(calc_filepaths[i])
    MTS_foldernames[i] = os.path.basename(MTS_folderpaths[i])

    try:
        filename_categories_list[i] = parse_filename_categories(
            trimmed_filenames[i],
            delimiter,
            category_names
        )
    except ValueError as e:
        messagebox.showerror("Filename Structure Error", str(e))
        raise

# Preserve Sensor Number for existing plot/naming code.
sensor_numbers = [None] * len(calc_filepaths)
for i in range(len(calc_filepaths)):
    sensor_category = next(
        (x for x in category_names
         if x.lower() in ("sensor", "sensor number")),
        None
    )
    sensor_numbers[i] = (
        filename_categories_list[i][sensor_category]
        if sensor_category
        else calc_filenames[i][:4]
    )



#print ("MTS type is: ", {type(MTS_folderpaths)})
#print(" MTS variable length is: ", len(MTS_folderpaths)) # maybe warn user if they arent same length!?



# Initializing lists to store processed data - unused for now 
processed_MTS = [None] *len(calc_filepaths)



# initializing some vars before the loop
target_fs = 10.0
dt = 1.0 / target_fs

first_category_value = filename_categories_list[0][category_names[0]]
last_category_value = filename_categories_list[-1][category_names[0]]
processed_filename = f"{first_category_value}_to_{last_category_value}_QF_processed_data.xlsx"
#sensitivity_filename = f"{sensor_numbers[0]}_to_{sensor_numbers[-1]}_sensitivity.xlsx"



# main processing loop
for i in range(len(MTS_folderpaths)): 
    
    #print(os.listdir(MTS_folderpaths[i])) # this is just to check that the folder paths are correct and we can access the files within them
    mts_filepath = get_mts_file_path(MTS_folderpaths[i])  # Opens the current MTS folder and selects the only file within the folder and opens it 
    mts_df = read_mts_to_df(mts_filepath) # reads the MTS file into a data frame 
    #print(mts_df.head()) 
    calc_df = read_calc_to_df(calc_filepaths[i]) #reads calc file into dataframe 
    calc_df = calc_df[1:-1] #remove first row in case BG scan isnt cleared 
    print(calc_df.head())
    calc_df["Time Stamp"] = pd.to_datetime(calc_df["Time Stamp"], errors="coerce")
    calc_df["Time Stamp"] = calc_df["Time Stamp"].dt.strftime("%H:%M:%S.%f") #.str[:-6] #changed from -3 to -5
    print (calc_df["Time Stamp"].head())  # Show first 5 entries of the "Time Stamp" column to verify the format is correct
    print({type(calc_df)})
    print({type(mts_df)})
    print(calc_df.columns.tolist())
    #print (calc_df["Time Stamp"].head())  # Show first 5 entries of the "Time Stamp" column to verify the format is correct

    # 2) apply the relative_time function to the "Time Stamp" column to create a new "Elapsed Time (s)" column with seconds from 0 - t(final)
    calc_df["Elapsed Time (s)"] = relative_time(calc_df["Time Stamp"], has_ms=True)
    #print(calc_df[["Time Stamp", "Elapsed Time (s)"]].head()) # Show first 5 rows of the "Time Stamp" and "Elapsed Time (s)" columns to verify the conversion to seconds from 0 is correct
    
    #now we need to select the two time series we want to compare from the dataframes
    
    calc_df["Reader QF"] = pd.to_numeric(calc_df["Reader QF"], errors="coerce").interpolate(method="linear",limit_direction='both') # Convert Reader QF to numeric, force errors to NaN, then replace with linear interpolation to fill nans 
    qf_series = calc_df.set_index("Elapsed Time (s)")["Reader QF"]
    qf_inverse_series = -qf_series
    load_series = mts_df.set_index("Time")["Load"]
    
    # 3) Create new time vectors (each keeps its own end time)
    qf_inverse_time_10hz = np.arange(0, qf_inverse_series.index.max(), dt)
    load_time_10hz = np.arange(0, load_series.index.max(), dt)

    # 4) Interpolate
    qf_inverse_interp = np.interp(
        qf_inverse_time_10hz,
        qf_inverse_series.index.values,
        qf_inverse_series.values
    )

    load_interp = np.interp(
        load_time_10hz,
        load_series.index.values,
        load_series.values
    )

    # 4.5) interpolate the rest of the calc_df variables to the same 10Hz time vector 

    # want this to be a dataframe instead 
    calc_interp_df = pd.DataFrame(index=qf_inverse_time_10hz)
    for col in calc_df.columns:
        if col not in ["Time Stamp", "Elapsed Time (s)", "Reader QF"]:  # Skip non-numeric and already processed columns
            calc_interp_df[col] = np.interp(
                qf_inverse_time_10hz,
                calc_df["Elapsed Time (s)"].values,
                pd.to_numeric(calc_df[col], errors="coerce").interpolate(method="linear", limit_direction='both').values
            )
    #change index to integer index for later processing and alignment with the qf_inverse_interp and load_interp arrays

    print(calc_interp_df.head())  # Print the first few rows of the interpolated dataframe to verify the interpolation worked correctly
    calc_interp_df.reset_index(drop = True, inplace=True)


    print(calc_interp_df.head())  # Print the first few rows of the interpolated dataframe to verify the interpolation worked correctly
    print(len(calc_interp_df['Peak Magnitude']))  # Print the length of the interpolated dataframe to verify it matches the expected number of samples at 10Hz
    #print(calc_interp_df.columns.tolist())  # Print the column names of the interpolated dataframe to verify they were processed correctly

    #print("length of qf_inverse_interp: ", len(qf_inverse_interp), "length of calc vars: ", len(calc_interp_df['Q-Factor'])) # just to check that the interpolation worked and we have the same number of samples for both signals at 10Hz


    # 5) Convert back to pandas Series
    qf_inverse_10hz = pd.Series(qf_inverse_interp) # , index=qf_inverse_time_10hz, name="QF 10Hz")
    load_10hz = pd.Series(load_interp) #, index=load_time_10hz, name="Load 10Hz")
    load_shorter = None #initalize to none to prevent weird looping errors 
    if len(load_10hz) < len(qf_inverse_10hz):
        shorter_series = load_10hz #right now not going to make shorter and longer series a list, just have them overwritten during each loop iteration.. 
        longer_series = qf_inverse_10hz
        load_shorter = True
    else:
        shorter_series = qf_inverse_10hz
        longer_series = load_10hz
        load_shorter = False

    shorter_signal = shorter_series.values
    longer_signal = longer_series.values

    # 6) Normalize both signals for better correlation results
    shorter_signal_norm = (shorter_signal - np.mean(shorter_signal)) / (np.std(shorter_signal) + 1e-8)
    longer_signal_norm = (longer_signal - np.mean(longer_signal)) / (np.std(longer_signal) + 1e-8)

    # **** maybe add a step to smooth the signals before correlation to reduce noise effects ****

    # 7) Compute cross-correlation
    correlation = signal.correlate(longer_signal_norm, shorter_signal_norm, mode='full') #  mode='full' allows for positive and negative lags
    correlation_offset = np.argmax(correlation) - (len(shorter_signal) - 1)  # Adjust for true lag (can be negative)

        
    # 8) Apply the offset to the shorter series' time index to align it with the longer series
    if load_shorter:
        load_10hz.index = load_10hz.index + correlation_offset # * dt
        # apply the same offset to the other calc variables we interpolated to keep them in sync with the qf_inverse_10hz series for later analysis
        #calc_interp_df.index = calc_interp_df.index - correlation_offset # * dt
    else:    
        qf_inverse_10hz.index = qf_inverse_10hz.index + correlation_offset # * dt
        calc_interp_df.index = calc_interp_df.index + correlation_offset


    qf_aligned = pd.Series(-qf_inverse_10hz.values, index=qf_inverse_10hz.index, name="QF Aligned")


    # 9) trim the series to the common time window/overlap after alignment 
    #   find common index 
    if load_shorter:
        common_index = qf_aligned.index.intersection(load_10hz.index)
       
    else:
        common_index = load_10hz.index.intersection(qf_aligned.index)
    #   trim all the series to the common index
    qf_trimmed = qf_aligned.loc[common_index]
    inverse_qf_trimmed = qf_inverse_10hz.loc[common_index]
    load_trimmed = load_10hz.loc[common_index]
    # also trim the other calc variables to the common index for later analysis
    calc_interp_df = calc_interp_df.loc[common_index]




    # check that trimming worked same 
    print("length of qf_trimmed: ", len(qf_trimmed), "length of load_trimmed: ", len(load_trimmed), "length of calc_interp_df: ", len(calc_interp_df), "length of common index: ", len(common_index)) # just to check that the trimming worked and we have the same number of samples for both signals after trimming to the common index

    print("eeeeeeee")
    save_aligned_plot(
    save_folderpath,
    sensor_numbers[i],
    MTS_foldernames[i],
    common_index * dt,
    qf_trimmed.values,
    load_trimmed.values,
    )
    #print(common_index)

    # 10) obtain values desired for export, could plot figures here too

    load_qf_ratio = load_trimmed / (qf_trimmed + 1e-8)  # Avoid division by zero
    z = np.polyfit(load_trimmed, qf_trimmed, 1)
    p = np.poly1d(z)

    load_qf_ratio_rsq = np.corrcoef(load_trimmed, qf_trimmed)[0, 1]
    load_qf_ratio_slope = z[0]
    load_qf_ratio_yintercept = z[1] 
    
    qf_load_ratio = qf_trimmed / (load_trimmed + 1e-8)  # Avoid division by zero

    z = np.polyfit(qf_trimmed, load_trimmed, 1)
    p = np.poly1d(z)

    qf_load_ratio_rsq = np.corrcoef(qf_trimmed, load_trimmed)[0, 1]
    qf_load_ratio_slope = z[0]
    qf_load_ratio_yintercept = z[1] 
 

    elapsed_time = qf_trimmed.index.values * dt #convert back to seconds from 0 - t(final) using the target sampling frequency (10Hz) and the index of the trimmed series after alignment
    '''
    #Plotting the aligned signals for visual verification of the alignment - can comment out if not needed
    qf_norm = (qf_trimmed - qf_trimmed.mean()) / (qf_trimmed.std() + 1e-8)
    load_norm = (load_trimmed - load_trimmed.mean()) / (load_trimmed.std() + 1e-8)

    plt.figure(figsize=(10, 5))
    plt.plot(common_index * dt, -qf_norm, label="negative QF (normalized)")
    plt.plot(common_index * dt, load_norm, label="Load (normalized)")
    plt.legend()
    plt.grid(True)
    plt.title(f"Aligned Signals (Normalized) for sensor {sensor_numbers[i]}")
    plt.show()
    '''
 
    write_header = (i == 0)
    # 11) Write to a single Excel file with two sheets: one for processed data and one for sensitivity results, appending to the same file for each sensor
    save_to_excel(
        save_folderpath,
        processed_filename,
        sensor_numbers[i],
        calc_filenames[i],
        MTS_foldernames[i],
        elapsed_time,
        load_trimmed.values,
        qf_trimmed.values,
        calc_interp_df,
        qf_load_ratio_slope,
        qf_load_ratio_yintercept,
        qf_load_ratio_rsq,
        i,
        filename_categories_list[i],
        category_names
    )
  

    #print(f"Finished processing {calc_filenames[i]} and {MTS_foldernames[i]}. Results saved to {save_folderpath} with filename prefix {sensor_numbers[i]}.")


