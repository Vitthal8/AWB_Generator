import tkinter as tk
from tkinter import messagebox, ttk

import openpyxl


# --- AWB Check Digit Logic (Unchanged) ---
def get_ip_check_digit(num_str):
    """
    Calculates the custom Check Digit based on the 8-digit base number.
    This function replicates the VBA Get_IP_CheckDigit logic.
    """
    weights = [8, 6, 4, 2, 3, 5, 9, 7]

    if len(num_str) != 8 or not num_str.isdigit():
        raise ValueError("Base number must be an 8-digit numeric string.")

    total_sum = 0
    for i in range(8):
        digit = int(num_str[i])
        weight = weights[i]
        total_sum += (digit * weight)

    check_digit = 11 - (total_sum % 11)

    if check_digit == 10:
        check_digit = 0
    elif check_digit == 11:
        check_digit = 5

    return check_digit


def save_to_excel(awb_numbers):
    """Saves the generated AWB numbers to an Excel file using openpyxl."""
    try:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Sheet1"

        ws['A1'] = "AWB Numbers"

        for row_index, awb in enumerate(awb_numbers, start=2):
            ws[f'A{row_index}'] = awb

        output_file = 'AWB_Series_Output.xlsx'
        wb.save(output_file)

    except Exception as e:
        raise Exception(f"Failed to save Excel file. Is the file open?\nDetail: {e}")


# --- Main Generation Function with Progress Bar ---
def generate_awb_series():
    """
    Reads inputs, generates AWB numbers, updates the progress bar, and saves to Excel.
    """
    try:
        # 1. Get User Input and Validation (same as before)
        prefix = prefix_var.get().upper().strip()
        start_no_str = start_no_var.get().strip()
        end_no_str = end_no_var.get().strip()

        if not prefix or not start_no_str or not end_no_str:
            messagebox.showerror("Error", "All fields must be filled.")
            return

        start_no = int(start_no_str)
        end_no = int(end_no_str)

        if start_no > end_no:
            messagebox.showerror("Error", "Start Number must be less than or equal to End Number.")
            return

        if len(start_no_str) != 8 or len(end_no_str) != 8:
            messagebox.showerror("Error", "Start and End Numbers must be exactly 8 digits long.")
            return

        # Calculate total steps for the progress bar
        total_range = end_no - start_no + 1
        progress_bar['maximum'] = total_range
        progress_bar['value'] = 0
        app.update_idletasks()  # Refresh the GUI immediately

        # 2. Processing and Generation with Progress Update
        awb_list = []
        for index, i in enumerate(range(start_no, end_no + 1)):
            base_number_str = str(i)

            # Calculate Check Digit
            check_digit = get_ip_check_digit(base_number_str)

            # Construct AWB
            awb = f"{prefix}{base_number_str}{check_digit}IN"
            awb_list.append(awb)

            # Update Progress Bar
            progress_bar['value'] = index + 1
            progress_label.config(text=f"Generating... {index + 1}/{total_range}")
            app.update_idletasks()

        # 3. Save to Excel
        save_to_excel(awb_list)

        # 4. Final Cleanup and Message
        progress_label.config(text="Generation Complete!")
        messagebox.showinfo("Success", f"AWB Series Generated Successfully!\nSaved to 'AWB_Series_Output.xlsx'")

        # Reset progress bar after success
        progress_bar['value'] = 0

    except ValueError as e:
        progress_bar['value'] = 0
        progress_label.config(text="Ready")
        messagebox.showerror("Input Error", f"Please ensure numbers are valid integers.\nDetail: {e}")
    except Exception as e:
        progress_bar['value'] = 0
        progress_label.config(text="Ready")
        messagebox.showerror("Error", f"An unexpected error occurred: {e}")


# --- GUI Setup ---
app = tk.Tk()
app.title("AWB Series Generator")
app.geometry("380x300")  # Increased height for the progress bar

# Variables to hold user input
prefix_var = tk.StringVar(value="JN")
start_no_var = tk.StringVar(value="87823001")
end_no_var = tk.StringVar(value="87823006")

# --- Input Fields ---
tk.Label(app, text="Prefix (Max 2 Chars):", anchor='w').grid(row=0, column=0, padx=10, pady=5, sticky='w')
prefix_entry = tk.Entry(app, textvariable=prefix_var, width=25)
prefix_entry.grid(row=0, column=1, padx=10, pady=5, sticky='w')

tk.Label(app, text="Start Number (8 Digits):", anchor='w').grid(row=1, column=0, padx=10, pady=5, sticky='w')
start_no_entry = tk.Entry(app, textvariable=start_no_var, width=25)
start_no_entry.grid(row=1, column=1, padx=10, pady=5, sticky='w')

tk.Label(app, text="End Number (8 Digits):", anchor='w').grid(row=2, column=0, padx=10, pady=5, sticky='w')
end_no_entry = tk.Entry(app, textvariable=end_no_var, width=25)
end_no_entry.grid(row=2, column=1, padx=10, pady=5, sticky='w')

# --- Generate Button ---
generate_button = tk.Button(app, text="Generate AWB Series & Save to Excel", command=generate_awb_series, bg="#4CAF50",
                            fg="white", font=('Arial', 10, 'bold'))
generate_button.grid(row=3, column=0, columnspan=2, pady=(20, 10), padx=10, sticky='we')

# --- Progress Bar and Label ---
progress_label = tk.Label(app, text="Ready", anchor='w')
progress_label.grid(row=4, column=0, columnspan=2, padx=10, pady=(5, 0), sticky='w')

# Use ttk for the modern Progressbar
progress_bar = ttk.Progressbar(app, orient='horizontal', length=350, mode='determinate')
progress_bar.grid(row=5, column=0, columnspan=2, padx=10, pady=5, sticky='we')

# Start the Tkinter event loop
app.mainloop()