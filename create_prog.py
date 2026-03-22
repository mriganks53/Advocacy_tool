########################################################################################################################
# Created by: Mrigank Saxena
# Date: 2025-08-01

import sys
from PyQt5 import uic
from PyQt5.QtWidgets import QApplication, QDialog, QComboBox, QDateEdit, QPushButton, QFileDialog, QLineEdit, QMessageBox
from PyQt5.QtCore import QDate, pyqtSignal
import pandas as pd
import resources_rc  # Ensure resources.py is generated from resources.qrc
import backend_eng
import os
import json

# Enable High DPI scaling
os.environ["QT_ENABLE_HIGHDPI_SCALING"] = "1"

try:
    ui_file_path = os.path.join(os.path.dirname(__file__), "ui")
except:
    ui_file_path = os.path.join(os.getcwd(), "ui")

# Loading json file
with open('port_conn.json', 'r') as file:
    data = json.load(file)

# Load the UI file
Ui_Dialog, _ = uic.loadUiType(os.path.join(ui_file_path, "Create_Prog.ui"))
# QResource.registerResource("resources.qrc")  # Register resources if needed

class CreateProgDialog(QDialog, Ui_Dialog):
    program_sub = pyqtSignal()
    def __init__(self, conn):
        super().__init__()

        self.setupUi(self)
        self.conn = conn

        # Storing file path
        self.selected_file_path = "" # Initialize to store the selected file path
        self.generated_id = "" # To store the ID retruned

        # Access the dropdown widget y its object name
        self.carrier_dropdown = self.findChild(QComboBox, "comboBox")
        self.date = self.findChild(QDateEdit,"dateEdit")
        self.place_assmt = self.findChild(QComboBox, "comboBox_3")
        self.browse_button = self.findChild(QPushButton, "pushButton")
        self.box = self.findChild(QLineEdit, "lineEdit")
        self.create_button = self.findChild(QPushButton, "create_btn")
        self.cancel_button = self.findChild(QPushButton, "cancel_btn")

        # Get the list from adv_eng
        self.pop_carrier_dropdown()
        self.pop_place_assmt_dropdown()

        # Date input widget
        self.date.setCalendarPopup(True)
        self._today_button = QPushButton("&Today", clicked=self.setToday)
        self.date.calendarWidget().layout().addWidget(self._today_button)

        # File browse button
        self.browse_button.clicked.connect(self.browse_file)

        # Create button
        self.create_button.clicked.connect(self.update_database)

        # Cancel button
        self.cancel_button.clicked.connect(self.close)

    # Function to populate the carrier dropdown
    def pop_carrier_dropdown(self):
        """
        Populate the carrier dropdown with unique carriers from the database.
        """
        carrier_list = backend_eng.carrier_count(conn=self.conn) or []
        # carrier_df = pd.read_excel("Resource_File.xlsx", sheet_name="Carrier List")
        # carrier_list = carrier_df.dropna().squeeze().tolist()

        # Clear existing items
        self.carrier_dropdown.clear()

        # Add new items
        self.carrier_dropdown.addItems(carrier_list)
        
        # Setting current Index
        self.carrier_dropdown.setCurrentIndex(-1)
    
    # Function to populate the placement assessment dropdown
    def pop_place_assmt_dropdown(self):

        place_list = data['Place_Dropdown']
        place_list = list(place_list)

        # Clear existing items
        self.place_assmt.clear()

        # Add
        self.place_assmt.addItems(place_list)
        self.place_assmt.setCurrentIndex(-1)

    # Setting up date
    def setToday(self):
        """
        Set the date edit to today's date.
        """
        today = QDate().currentDate()
        self.date.calendarWidget().setSelectedDate(today)

    # File browse function
    def browse_file(self):
        """
        Open a file dialog to browse and select a file.
        """
        options = QFileDialog.Options()
        file_name, _ = QFileDialog.getOpenFileName(self, "Select File", "", "Excel Files (*.xlsx;*.xls)", options=options)
        if file_name:
            print(f"Selected file: {file_name}")
            # You can add code here to handle the selected file
            self.box.setText(file_name)
        return file_name
    
    # Function to create the program (to be implemented)
    def update_database(self):
        """
        Update the database with the new program details.
        """
        carrier = self.carrier_dropdown.currentText()
        date = self.date.date().toString("yyyy-MM-dd")
        placement = self.place_assmt.currentText()
        file_path = self.box.text()

        # Storing the file path to be used in main UI 
        self.selected_file_path = file_path

        # Add code here to update the database with the above details
        print(f"Creating program with Carrier: {carrier}, Date: {date}, Placement: {placement}, File: {file_path}")
        
        # Uploading in SQL database
        # adv_eng.create_prog_table(carrier,date,placement,file_path)
        try:
            generated_and_upload = backend_eng.uploading_assmt_data(conn= self.conn, carrier=carrier, date=date, file_path=file_path, placement=placement)
            self.generated_id = generated_and_upload
            print(generated_and_upload)
            
            # uploading dataframe
            df = pd.read_excel(file_path, skiprows=1)
            df['Upload Record'] = generated_and_upload
            df['Carrier'] = carrier
            print(df.columns)
            call_data = backend_eng.upload_data(conn= self.conn, data_frame= df)
            if call_data == True:
                QMessageBox.information(self, "Success", "Program created successfully!")
                self.program_sub.emit()
                # self.accept() # Signal success and close the dialog
            else:
                backend_eng.del_assmt_record(conn= self.conn, record_id= generated_and_upload)

        except Exception as e:
            QMessageBox.critical(self, "Error", f"Failed to create program: {e}")
            return


        # Show a message box to confirm creation
        
        # Close the dialog after creation
        self.close()
        
if __name__ == "__main__":
    app = QApplication(sys.argv)
    dialog = CreateProgDialog()
    dialog.show()
    sys.exit(app.exec_())
