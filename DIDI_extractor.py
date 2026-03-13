from tkinter import filedialog

from DTC_parser import get_did_df_from_questionary

if __name__ == '__main__':
    file_location = filedialog.askopenfilename(filetypes=[("Excel files", ".xlsx")])
    d_dict = get_did_df_from_questionary(file_location)
    print(d_dict)