########################################################################################################################
# Created by: Mrigank Saxena
# Date: 2025-08-01

import sys
import os
import openpyxl
import pandas as pd
from PyQt5 import uic, QtCore
from PyQt5.QtWidgets import (QApplication, QMainWindow, QWidget, QPushButton, QStackedWidget, QTableWidget,
                            QTableWidgetItem, QDialog, QMessageBox, QCheckBox, QHBoxLayout, QHeaderView, QLineEdit,
                            QButtonGroup, QRadioButton, QComboBox, QDateEdit, QTextEdit, QVBoxLayout, QProgressBar, QFileDialog, QCalendarWidget,
                            QMenu,QWidgetAction)
from PyQt5.QtCore import QResource , Qt, QThread, pyqtSignal, QTimer
import traceback
import resources_rc  # Ensure resources.py is generated from resources.qrc
import backend_eng
import json
from create_prog import CreateProgDialog
import form

# Enable High DPI scaling
os.environ["QT_ENABLE_HIGHDPI_SCALING"] = "1"

try:
    ui_file_path = os.path.join(os.path.dirname(__file__), "ui")
except:
    ui_file_path = os.path.join(os.getcwd(), "ui")

# Loading json file
with open('port_conn.json', 'r') as file:
    data = json.load(file)

##################################################################################
#                             Load the UI file
##################################################################################

ui_path = os.path.join(ui_file_path,"login.ui")
ui_login, _ = uic.loadUiType(ui_path)

# Login Dialog Class

class LoginWindow(QDialog, ui_login):
    login_successful = pyqtSignal(str)
    def __init__(self):
        super().__init__()
        self.setupUi(self)
        
        # Define variable for the page
        self.user_name = self.findChild(QLineEdit, "lineEdit")
        self.password = self.findChild(QLineEdit, "lineEdit_2")
        self.login = self.findChild(QPushButton, "pushButton")
        self.forget_user = self.findChild(QPushButton, "forgot_info_link")

        # Connect the login button to the login function

        self.login.clicked.connect(self.handle_login)

        # Connect the forget user button to the forget user function
        self.forget_user.clicked.connect(self.forget_user_function)

    def handle_login(self):
        """
        Handle the login process by verifying the username and password.
        """
        # For demonstration purposes, we use hardcoded credentials.
        # In a real application, you should verify against a secure database.
        try:
            conn = backend_eng.build_connection(
                Host= data['host'], 
                Port= data['port'], 
                dbname= data['dbname'], 
                user= data['username'], 
                password= data['password'])
            if not conn:
                raise Exception("Connection to database failed.")
            else:
                user_type = backend_eng.login_check(str(self.user_name.text()), str(self.password.text()), conn)
                print(user_type)
                if user_type in ("admin", "user"):
                    self.login_successful.emit(user_type)
                    self.accept()
                else:
                    QMessageBox.warning(self, 'Error', 'Bad user or password')
        except Exception as e:
            # Handle exceptions such as connection errors
            QMessageBox.critical(self, 'Error', f'An error occurred: {str(e)}')
        finally:
            if conn:
                conn.close()
    def forget_user_function(self):
        """
        Handle the forget user process.
        """
        if self.user_name.text() == "":
            subject = "Forgot Username/Password for Advocacy Tool"
            body = f"""
            Dear Admin,
            I have forgotten my username/password for the Advocacy Tool. Please assist me in recovering my account.
            Please assist me in resetting my credentials.
            Thanks you""" 
            email_to = data['admin_email']

            # Generating email
            backend_eng.forgot_password(email_to, subject, body)

        else:
            subject = "Forgot Username/Password for Advocacy Tool"
            body = f"""
            Dear Admin,
            I have forgotten my password for the Advocacy Tool. Please assist me in recovering my account with username is {self.user_name.text()}.
            Please assist me in resetting my credentials.
            Thanks you"""

            email_to = data['admin_email']

            backend_eng.forgot_password(email_to, subject, body)
        
##################################################################################
#                                PPT creator
##################################################################################

# Worker thread to run backend process
class BackendWorker(QThread):
    finished = pyqtSignal()
    error = pyqtSignal(str)

    def __init__(self, data, ppt_template, conn, path_to_save):
        super().__init__()
        self.data = data
        self.ppt_template = ppt_template
        self.conn = conn
        self.path_to_save = path_to_save

    def run(self):
        try:
            # Call ppt function
            backend_eng.create_ppt(
                self.data,
                self.ppt_template,
                self.conn,
                self.path_to_save
            )
            self.finished.emit()
        except Exception as e:
            self.error.emit(str(e))

# Progress dialog with indeterminate progress bar
class BusyProgressDialog(QDialog):
    def __init__(self, parent = None):
        super().__init__(parent)
        self.setWindowTitle("Creating PPT ...")
        self.setModal(True)
        self.resize(300,100)

        layout = QVBoxLayout()
        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 0) # Indeterminate mode
        self.progress_bar.setTextVisible(False)

        self.cancel_button = QPushButton("Cancel")
        self.cancel_button.clicked.connect(self.reject)

        layout.addWidget(self.progress_bar)
        layout.addWidget(self.cancel_button)
        self.setLayout(layout)

##################################################################################
#                                 Main UI
##################################################################################

# Load the UI file for main application window
main_window = os.path.join(ui_file_path,"Advocacy.ui")
Ui_MainWindow, _ = uic.loadUiType(main_window)  # Ensure this path is correct

class MainWindow(QMainWindow, Ui_MainWindow):
    def __init__(self, user_type, *args, **kwargs):
        super().__init__()
        self.setupUi(self)
        
        # Additional setup for main window can be added here
        # Define variable for the pages
        self.stacked_widget = self.findChild(QStackedWidget, "stackedWidget")

        # Define buttons to access
        self.case = self.findChild(QPushButton,"case_notes_btn")
        self.prog = self.findChild(QPushButton,"prog_mgmt_btn")
        self.roll = self.findChild(QPushButton,"rollup_btn")
        self.admin = self.findChild(QPushButton,"admin_btn")
        self.create_new = self.findChild(QPushButton, "create_new_btn")
        self.my_table = self.findChild(QTableWidget, "carrier_table")
        self.edit = self.findChild(QPushButton, "pushButton_9")
        self.roll_up = self.findChild(QTableWidget, "tableWidget_2")
        self.carrier_dropdown = self.findChild(QComboBox, "comboBox_2")
        self.place_assmt = self.findChild(QComboBox, "comboBox_3")
        self.ppt_create = self.findChild(QPushButton,"pushButton_4")

        # Program mgmt
        self.program_file_path_display = self.findChild(QLineEdit, "lineEdit_2")
        self.carrier_dropdown = self.findChild(QComboBox, "comboBox_2")
        self.date_of_assmt = self.findChild(QDateEdit, "dateEdit")
        self.place_assmt = self.findChild(QComboBox, "comboBox_3")
        self.time_period_input = self.findChild(QLineEdit, "lineEdit_4")
        self.case_count_input = self.findChild(QLineEdit, "lineEdit_5")
        self.mercer_team_input = self.findChild(QTextEdit, "textEdit_2")
        self.carrier_team_input = self.findChild(QTextEdit, "textEdit_3")
        self.email_input = self.findChild(QTextEdit, "textEdit_4")
        self.carrier_app_input = self.findChild(QTextEdit, "textEdit_5")
        self.no_advocate = self.findChild(QTextEdit, "textEdit_6")

        # Connect the button to their respective page
        self.case.clicked.connect(lambda: self.stacked_widget.setCurrentIndex(0))
        self.prog.clicked.connect(lambda: self.stacked_widget.setCurrentIndex(1))
        self.roll.clicked.connect(lambda: self.stacked_widget.setCurrentIndex(2))

        # Admin rights
        self.user_type = user_type
        self.is_admin = (user_type == "admin")

        if self.admin:
            self.admin.setVisible(self.is_admin)
            self.admin.setEnabled(self.is_admin)
            if self.admin:
                self.admin.clicked.connect(lambda: self.stacked_widget.setCurrentIndex(3))
            else:
                self.admin.clicked.connect(self.admin_access_denied)
        
        # Default Page
        self.stacked_widget.setCurrentIndex(0)

        # Find Table widget
        self.tab_carrier = self.findChild(QTableWidget, "tab_carrier")

        # Get list of carrier from database and populate table
        self.carrier_checkboxes = []
        self.populate_carrier_table()
        self.load_table_data()
        
        # Connect create new button to open dialog
        self.create_new.clicked.connect(self.open_create_new_prog)
        
        # Selected row and creating a form
        self.selected_row_data = None
        self.edit_form = self.findChild(QPushButton, "pushButton_9")
        self.edit_form.clicked.connect(self.open_form_with_selected_data)

        # Search bar Page 1
        self.search_1 = self.findChild(QLineEdit, "lineEdit")
        self.search_1.textChanged.connect(self.filter_table_1)

        # Load table in Roll up and search bar
        self.roll_up_tb()
        # Search bar for roll up window
        self.search_2 = self.findChild(QLineEdit, "lineEdit_3")
        self.search_2.textChanged.connect(self.filter_table_2)
        # Selected row and opening form for edit
        self.edit_form_re = self.findChild(QPushButton, "pushButton_6")
        self.edit_form_re.clicked.connect(self.open_form_with_selected_data_resubmit)

        # Program mgmt drop down and submission button
        self.pop_carrier_dropdown_MI() # Carrier drop down
        self.pop_place_assmt_dropdown_MI() # Place of assessment
        self.submit_button = self.findChild(QPushButton, "pushButton_2")
        self.submit_button.clicked.connect(self.submit_data)

        self.date = self.findChild(QDateEdit, "dateEdit")
        self.date.setCalendarPopup(True)

        # Create PPT
        self.ppt_create = self.findChild(QPushButton, "pushButton_4")
        self.ppt_create.clicked.connect(self.create_ppt)

        # Initialize variables
        self.id_value = None

        # Admin window setting
        self.table_names() # Tables drop down

        # Table to populate
        self.table_admin = self.findChild(QTableWidget, "tableWidget")
        self.table_name.currentIndexChanged.connect(self.admin_table)

        # Button to track edits 
        self.btn_create = self.findChild(QPushButton,"create")
        self.btn_update = self.findChild(QPushButton,"update")
        self.btn_delete = self.findChild(QPushButton,"remove")

        # Track edits
        self.edited_cells = {}

        # First column has PK
        self.pk_col_index = 0
        # Connect signals
        self.table_admin.itemChanged.connect(self.handle_item_changed)

        # Button connection
        if self.btn_create:
            self.btn_create.clicked.connect(self.create_new_row)
        if self.btn_delete:
            self.btn_delete.clicked.connect(self.delete_selected_row)
        if self.btn_update:
            self.btn_update.clicked.connect(self.update_changed_rows)

    # Admin Access restriction
    def admin_access_denied(self):
        QMessageBox.warning(self, "Access Denied", "You do not have permission to access Admin features.")
    
    # =============================================================================
    #   Creating functions for carrier table
    # =============================================================================

    def conn(self):
        # Establish database connection
        conn = backend_eng.build_connection(
            Host= data['host'], 
            Port= data['port'], 
            dbname= data['dbname'], 
            user= data['username'], 
            password= data['password'])

        return conn

    def populate_carrier_table(self):
        """
        Populate the carrier table with unique carriers from the database,
        showing 4 columns: Select (checkbox), Carrier, Date, Place of Assessment.
        """

        conn = self.conn()
        df_carrier_list = backend_eng.upload_file(conn)

        if df_carrier_list is None or df_carrier_list.empty:
            self.tab_carrier.setRowCount(0)
            self.tab_carrier.setColumnCount(5)
            return

        # Set 4 columns: checkbox + Carrier + Date + Place of Assessment
        self.tab_carrier.setColumnCount(5)
        self.tab_carrier.setRowCount(len(df_carrier_list))

        # Show headers and set labels
        self.tab_carrier.verticalHeader().setVisible(False)
        self.tab_carrier.horizontalHeader().setVisible(True)
        self.tab_carrier.setHorizontalHeaderLabels(["Select", "Carrier", "Date", "Place of Assessment","ID"])

        # Clear existing checkboxes
        self.carrier_checkboxes.clear()

        # Assuming your DataFrame columns are exactly these or similar:
        # Adjust column names if different
        carrier_col = df_carrier_list.columns[0]  # Carrier column
        date_col = df_carrier_list.columns[1]     # Date column
        place_col = df_carrier_list.columns[2]    # Place of Assessment column
        id_col = df_carrier_list.columns[3]       # ID column

        for row in range(len(df_carrier_list)):
            # Create checkbox for selection
            checkbox = QCheckBox()
            checkbox.stateChanged.connect(lambda state, cb=checkbox: self.on_checkbox_state_changed(cb, state))

            # Container widget for checkbox alignment
            container = QWidget()
            layout = QHBoxLayout(container)
            layout.addWidget(checkbox)
            layout.setContentsMargins(0, 0, 0, 0)
            layout.setAlignment(Qt.AlignHCenter | Qt.AlignVCenter)
            self.tab_carrier.setCellWidget(row, 0, container)

            # Keep reference to checkbox
            self.carrier_checkboxes.append(checkbox)

            # Carrier name item
            carrier_item = QTableWidgetItem(str(df_carrier_list.at[row, carrier_col]))
            carrier_item.setFlags(carrier_item.flags() & ~Qt.ItemIsEditable)
            carrier_item.setTextAlignment(Qt.AlignHCenter | Qt.AlignVCenter)
            self.tab_carrier.setItem(row, 1, carrier_item)

            # Date item
            date_item = QTableWidgetItem(str(df_carrier_list.at[row, date_col]))
            date_item.setFlags(date_item.flags() & ~Qt.ItemIsEditable)
            date_item.setTextAlignment(Qt.AlignHCenter | Qt.AlignVCenter)
            self.tab_carrier.setItem(row, 2, date_item)

            # Place of Assessment item
            place_item = QTableWidgetItem(str(df_carrier_list.at[row, place_col]))
            place_item.setFlags(place_item.flags() & ~Qt.ItemIsEditable)
            place_item.setTextAlignment(Qt.AlignHCenter | Qt.AlignVCenter)
            self.tab_carrier.setItem(row, 3, place_item)

            # ID
            id_item = QTableWidgetItem(str(df_carrier_list.at[row, id_col]))
            id_item.setFlags(id_item.flags() & ~Qt.ItemIsEditable)
            id_item.setTextAlignment(Qt.AlignHCenter | Qt.AlignVCenter)
            self.tab_carrier.setItem(row, 4, id_item)

        # Set column widths and resize modes
        checkbox_col_width = 40  # narrow fixed width for checkbox column
        self.tab_carrier.setColumnWidth(0, checkbox_col_width)
        self.tab_carrier.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        # Stretch other columns evenly
        self.tab_carrier.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.tab_carrier.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.tab_carrier.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)

    def on_checkbox_state_changed(self, source_checkbox: QCheckBox, state: int):
        """
        Slot called when any checkbox's state changes.
        If a checkbox was checked, uncheck all other checkboxes.
        Avoids recursion by blocking signals while programmatically changing other checkboxes.
        """
        # We only care when a checkbox becomes checked
        if state == Qt.Checked:
            for cb in self.carrier_checkboxes:
                if cb is source_checkbox:
                    continue
                # If other checkbox is checked, uncheck it while blocking signals
                if cb.isChecked():
                    cb.blockSignals(True)
                    cb.setChecked(False)
                    cb.blockSignals(False)

        # After updating checkbox, print the checked carrier
        checked = self.get_checked_carriers()
        if checked:
            print("Checked: " + ", ".join(checked))
            print(f"Checked: {checked[0]} | Carrier ID: {self.selected_id}")
            try:
                self.id_value = self.selected_id
                path = backend_eng.file_name(self.conn(), self.id_value)
                self.program_file_path_display.setText(path)
            except Exception as e:
                print(f"error:{e}")
        else:
            print("Checked: (none)")
        
        # Call the filtering method to update
        try:
            self.filter_my_table_by_carrier(checked)
            print("running")
        except Exception as e:
            traceback.print_exc()
        
        # Re-filter the main table whenever a checkbox state changes
        self.apply_filters()

        return checked
    
    def get_checked_carriers(self):
        """
        Return a list of carrier names whose QCheckBox widgets are checked.
        """
        checked = []
        self.selected_id = None
        for row in range(self.tab_carrier.rowCount()):
            checkbox_widget = self.tab_carrier.cellWidget(row, 0)
            if checkbox_widget:
                checkbox = checkbox_widget.findChild(QCheckBox)
                if checkbox and checkbox.isChecked():
                    carrier_item = self.tab_carrier.item(row, 1)
                    id_value = self.tab_carrier.item(row, 4)
                    if carrier_item:
                        checked.append(carrier_item.text())
                    if id_value:
                        self.selected_id = id_value.text()
        
        return checked
    
    def on_get_checked(self):
        checked = self.get_checked_carriers()
        if hasattr(self, 'lbl_result'):
            self.lbl_result.setText("Checked: " + ", ".join(checked) if checked else "Checked: (none)")
        
        return checked
    
    # =============================================================================
    #   Dialog box for uploading data
    # =============================================================================

    def open_create_new_prog(self):
        # Load the UI
        create_prog_dialog = CreateProgDialog(self.conn())

        # Connect the program_sub signal to the refresh_all_data_tables slot
        create_prog_dialog.program_sub.connect(self.refresh_all_data_tables)

        # Make it window-modal (block parent window)
        # create_prog_dialog.setWindowModality(Qt.WindowModal)
        # create_prog_dialog.setModal(True)

        # Exec the dialog
        create_prog_dialog.exec_()

        # After dialog closes, check if it was accepted
        
            # Retrieve the file path from the dialog box
        if hasattr(create_prog_dialog, 'selected_file_path') and create_prog_dialog.selected_file_path:
            if self.program_file_path_display:
                self.program_file_path_display.setText(create_prog_dialog.selected_file_path)
            else:
                self.program_file_path_display.setText("")
            
            # Retrieve the generated ID from the dialog and store in main window
        if hasattr(create_prog_dialog, 'generated_id') and create_prog_dialog.generated_id:
            self.id_value = create_prog_dialog.generated_id
            print(f"ID {self.id_value} received in MainWindow from CreateProgDialog.")
    
    # =============================================================================
    #   Loading Case Table and returning selected value
    # =============================================================================
    
    def load_table_data(self):
        try:
            '''
            Load case table from the database
            '''
            conn = self.conn()

            # Import data from database
            data = backend_eng.place_assmt_count(conn)
            # print(f"Data received: {data}")

            # Clear existing content before repopulating
            self.my_table.clearContents()
            self.my_table.setRowCount(len(data))
            self.my_table.setColumnCount(len(data.columns))

            # Initialize button group
            self.radio_button_group = QButtonGroup(self.my_table)

            # Signal from the radio button
            self.radio_button_group.idClicked.connect(self.print_selected_row_data)

            # Use helper variables to store processed data
            headers = []
            table_values = []
            num_rows = 0
            num_cols = 0

            # Handle different data types returned by adv_eng.place_assmt_count()
            if isinstance(data, pd.DataFrame):
                num_rows = data.shape[0]
                num_cols = data.shape[1] + 1
                headers = ['Select'] + data.columns.tolist()
                table_values = data.values
            elif isinstance(data, list):
                # Check for a non-empty list of lists
                if data and all(isinstance(row, list) for row in data):
                    headers = ['Select'] + data
                    table_values = data[1:]
                    num_rows = len(table_values)
                    num_cols = len(headers)
                else:
                    # Handle empty or malformed list
                    print("Invalid or empty list data format. No table data will be loaded.")
                    return
            else:
                # Handle the "Unsupported data format" error
                print(f"Unsupported data format returned by adv_eng.place_assmt_count(): {type(data)}")
                return

            # Set number of rows and columns based on processed data
            self.my_table.setRowCount(num_rows)
            self.my_table.setColumnCount(num_cols)

            # Hide vertical header (row numbers)
            self.my_table.verticalHeader().setVisible(False)

            # Set the horizontal headers
            self.my_table.setHorizontalHeaderLabels(headers)
            self.my_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)

            # Populate the table with radio buttons and data
            for row_idx, row_data in enumerate(table_values):
                # Create a radio button in the first column
                radio_button = QRadioButton()

                # Create a widget and layout to center the radio button
                radio_container = QWidget()
                h_layout = QHBoxLayout(radio_container)
                h_layout.addWidget(radio_button)
                h_layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
                h_layout.setContentsMargins(0, 0, 0, 0)
                
                self.my_table.setCellWidget(row_idx, 0, radio_container)
                self.radio_button_group.addButton(radio_button, row_idx)

                # Populate the rest of the columns
                for col_idx, cell_data in enumerate(row_data):
                    item = QTableWidgetItem(str(cell_data))
                    self.my_table.setItem(row_idx, col_idx + 1, item)

        except Exception as e:
            traceback.print_exc()
    
    def print_selected_row_data(self, row_idx):
        """
        Slot to handle the buttonClicked signal from the QButtonGroup.
        Prints the data from the selected row.
        """
        selected_row_data = []
        
        # Iterate through the columns of the selected row
        for col_idx in range(self.my_table.columnCount()):
            item = self.my_table.item(row_idx, col_idx)
            # Check if the item exists (it won't for the radio button column)
            if item:
                selected_row_data.append(item.text())
        
        print(f"Selected row (ID: {row_idx}) data: {selected_row_data}")

        # String the selected row
        self.selected_row_data = selected_row_data

        return selected_row_data

    # =============================================================================
    #   Click on Edit Task and to open the form
    # =============================================================================

    def open_form_with_selected_data(self):
        """
        Open the form and pass the selected row data to it.
        """
        if not hasattr(self, 'selected_row_data') or self.selected_row_data is None:
            QMessageBox.warning(self, "No Selection", "Please select a row before editing.")
            return

        # Assuming you have a form class named DynamicForm that accepts data
        value = self.selected_row_data[0]
        if backend_eng.check_dynamic_form(data= value, conn= self.conn()) is True:
            form_prog = form.DynamicForm_resubmit(case_id= value, conn= self.conn(), parent= self)
        else:
            form_prog = form.DynamicForm(data=self.selected_row_data, parent=self, conn = self.conn())
        # Set window flags to make it a top level window
        form_prog.setWindowFlags(form_prog.windowFlags() | Qt.Window)

        # Connect the form's submitted signal to the table refresh
        form_prog.formSubmitted.connect(self.refresh_all_data_tables)
        
        # Show the form (use exec_() if it's a dialog)
        form_prog.show()
    
    def refresh_all_data_tables(self):
        """
        Refreshes the data in the 'Case Notes' and 'Roll Up' tables.
        This is used as a slot after a form submission.
        """
        print("Refreshing tables after form submission...")
        self.load_table_data()
        self.roll_up_tb()
        self.populate_carrier_table()

    # =============================================================================
    #   All search bar configuration on page 1
    # =============================================================================
    
    def filter_table_1(self):
        try:
            filter_text = self.search_1.text().lower()
            
            for row in range(self.my_table.rowCount()):
                match = False

                case_id = self.my_table.item(row, 1)
                if case_id and filter_text in case_id.text().lower():
                    match = True

                name = self.my_table.item(row, 2)
                if name and filter_text in name.text().lower():
                    match = True

                self.my_table.setRowHidden(row, not match)

        except Exception as e:
            traceback.print_exc()
    
    def filter_my_table_by_carrier(self, checked_carriers):
        """
        Filter the rows of my_table based on the checked carriers.
        If no carrier is checked, show all rows.
        """
        print(checked_carriers)
        if not checked_carriers:
            # No filter, show all rows
            for row in range(self.my_table.rowCount()):
                self.my_table.setRowHidden(row, False)
            return

        else:
            # show value
            for row in range(self.my_table.rowCount()):
                match = False

                carrier = self.my_table.item(row, 7)
                if carrier and carrier.text() in checked_carriers:
                    match = True

                self.my_table.setRowHidden(row, not match)


        # carrier_col_index = 8  # Adjust if needed


        # for row in range(self.my_table.rowCount()):
        #     item = self.my_table.item(row, carrier_col_index)
        #     if item:
        #         carrier_name = item.text()
        #         print(f"Checking carrier: {carrier_name}")
        #         if carrier_name in checked_carriers:
        #             self.my_table.setRowHidden(row, False)
        #             print()
        #         else:
        #             self.my_table.setRowHidden(row, True)
        #     else:
        #         # Hide row if no item found in carrier column
        #         self.my_table.setRowHidden(row, True)
    
    def apply_filters(self):
        """
        Apply both text search and carrier filters to the main table.
        """
        try:
            filter_text = self.search_1.text().lower()
            
            checked_carriers = self.get_checked_carriers()

            for row in range(self.my_table.rowCount()):
                match = False

                case_id = self.my_table.item(row, 1)
                if case_id and filter_text in case_id.text().lower():
                    match = True

                name = self.my_table.item(row, 2)
                if name and filter_text in name.text().lower():
                    match = True

                self.my_table.setRowHidden(row, not match)
                # Check for text match
                text_match = False
                if not filter_text:
                    text_match = True
                else:
                    # Search in 'Case ID' (col 1) and 'Agent Name' (col 2)
                    case_id_item = self.my_table.item(row, 1)
                    name_item = self.my_table.item(row, 2)
                    if (case_id_item and filter_text in case_id_item.text().lower()) or \
                        (name_item and filter_text in name_item.text().lower()):
                        text_match = True

                # Check for carrier match
                carrier_match = False
                if not checked_carriers:  # If no carrier is selected, all rows match
                    carrier_match = True
                else:
                    carrier_item = self.my_table.item(row, 7)  # Corrected index for 'Carrier'
                    if carrier_item and carrier_item.text() in checked_carriers:
                        carrier_match = True
                
                # A row is visible only if it matches BOTH filters
                self.my_table.setRowHidden(row, not (text_match and carrier_match))

        except Exception as e:
            traceback.print_exc()
    # =============================================================================
    #   Page Roll Up
    # =============================================================================
    
    def roll_up_tb(self):
        try:
            # Loading table
            '''
            Load case table from the database
            '''
            conn = self.conn()

            df = backend_eng.form_sub(conn)
        
            # Clear existing content before repopulating
            if df is not None:
                
                self.roll_up.clearContents()
                self.roll_up.setRowCount(len(df))
                self.roll_up.setColumnCount(len(df.columns) + 1)
                
                # Set Header: add a header for the radio button
                headers = list(df.columns)
                headers.insert(0, "Select")
                self.roll_up.setHorizontalHeaderLabels(headers)

                # Initialize button group
                self.radio_button_group = QButtonGroup(self.roll_up)
                self.radio_button_group.setExclusive(True)

                # Signal from the radio button
                self.radio_button_group.idClicked.connect(self.print_selected_row_data_1)

                for row in range(df.shape[0]):
                    # Create radio button
                    radio_button= QRadioButton()

                    # Create a QWidget container
                    container = QWidget()
                    # Create a horizontal box layout
                    layout = QHBoxLayout(container)
                    # Add the radio button to the layout
                    layout.addWidget(radio_button)
                    # Center the layout contents
                    layout.setAlignment(radio_button, Qt.AlignmentFlag.AlignCenter)
                    # Remove margins to avoid extra space
                    layout.setContentsMargins(0, 0, 0, 0)
                    
                    # Add radio button to the table cell
                    self.roll_up.setCellWidget(row, 0, container)
                    
                    # Add the radio button to the button group with id = row index
                    self.radio_button_group.addButton(radio_button, row)

                    # Populate the rest of the column 
                    for col in range(df.shape[1]):
                        item = QTableWidgetItem(str(df.iloc[row, col]))
                        self.roll_up.setItem(row, col +1, item)
            
            else:
                self.roll_up.setRowCount(0)
                self.roll_up.setColumnCount(0)

        except Exception as e:
            traceback.print_exc()
    
    def print_selected_row_data_1(self, row_idx):
        """
        Slot to handle the buttonClicked signal from the QButtonGroup.
        Prints the data from the selected row.
        """
        selected_row_data_resubmit = []
        
        # Iterate through the columns of the selected row
        for col_idx in range(self.roll_up.columnCount()):
            item = self.roll_up.item(row_idx, col_idx)
            # Check if the item exists (it won't for the radio button column)
            if item:
                selected_row_data_resubmit.append(item.text())
        
        print(f"Selected row (ID: {row_idx}) data: {selected_row_data_resubmit[3]}")

        # String the selected row
        self.selected_row_data_resubmit = selected_row_data_resubmit[3]

        return selected_row_data_resubmit
    
    def open_form_with_selected_data_resubmit(self):
        """
        Open the form and pass the selected row data to it.
        """
        if not hasattr(self, 'selected_row_data_resubmit') or self.selected_row_data_resubmit is None:
            QMessageBox.warning(self, "No Selection", "Please select a row before editing.")
            return

        # Assuming you have a form class named DynamicForm that accepts data
        form_prog = form.DynamicForm_resubmit(case_id=self.selected_row_data_resubmit, parent=self, conn = self.conn())

        # Set window flags to make it a top level window
        form_prog.setWindowFlags(form_prog.windowFlags() | Qt.Window)

        # Connect the form's submitted signal to the table Refresh
        form_prog.formSubmitted.connect(self.refresh_all_data_tables)
        
        # Show the form (use exec_() if it's a dialog)
        form_prog.show()

    def filter_table_2(self):
        try:
            filter_text = self.search_2.text().lower()

            for row in range(self.roll_up.rowCount()):
                match = False


                carrier = self.roll_up.item(row, 0)
                if carrier and filter_text in carrier.text().lower():
                    match = True

                date = self.roll_up.item(row, 2)
                if date and filter_text in date.text().lower():
                    match = True

                case_id = self.roll_up.item(row, 3)
                if case_id and filter_text in case_id.text().lower():
                    match = True

                name = self.roll_up.item(row, 4)
                if name and filter_text in name.text().lower():
                    match = True

                date_of_call = self.roll_up.item(row, 5)
                if date_of_call and filter_text in date_of_call.text().lower():
                    match = True

                reason = self.roll_up.item(row, 6)
                if reason and filter_text in reason.text().lower():
                    match = True
                
                self.roll_up.setRowHidden(row, not match)

        except Exception as e:
            traceback.print_exc()
    

    # =============================================================================
    #   Page Program mgmt
    # =============================================================================

    def pop_carrier_dropdown_MI(self):
        """
        Populate the carrier dropdown with unique carriers from the database.
        """
        try:
            carrier_list = backend_eng.carrier_count(conn=self.conn()) or []
            # carrier_df = pd.read_excel("Resource_File.xlsx", sheet_name="Carrier List")
            # carrier_list = carrier_df.dropna().squeeze().tolist()

            # Clear existing items
            self.carrier_dropdown.clear()

            # Add new items
            self.carrier_dropdown.addItems(carrier_list)
            
            # Setting current Index
            self.carrier_dropdown.setCurrentIndex(-1)
        except Exception as e:
            traceback.print_exc()

    def pop_place_assmt_dropdown_MI(self):

        place_list = data['Place_Dropdown']
        place_list = list(place_list)

        # Clear existing items
        self.place_assmt.clear()

        # Add
        self.place_assmt.addItems(place_list)
        self.place_assmt.setCurrentIndex(-1)

    def submit_data(self):
        """
        Update the database with the program detail.
        """
        
        if not self.id_value:
            QMessageBox.warning(self, "Warning", "No Carrier/File ID selected. Please select a carrier from the Case Notes page first.")
            return
            
        id_value = self.id_value
        file = self.program_file_path_display.text()
        carrier = self.carrier_dropdown.currentText()
        date = self.date_of_assmt.date().toString("yyyy-MM-dd")
        place = self.place_assmt.currentText()
        time_period = self.time_period_input.text()
        case_no = self.case_count_input.text()
        mercer_team = self.mercer_team_input.toPlainText()
        carrier_team = self.carrier_team_input.toPlainText()
        email = self.email_input.toPlainText()
        carrier_app = self.carrier_app_input.toPlainText()

        try:
            print(f"{id_value},{file}, {carrier}, {date}, {place}, {time_period}, {case_no}, {mercer_team}, {carrier_team}, {email}, {carrier_app}")
            upload_data = backend_eng.uploading_prog_mgt_data(self.conn(), id_value ,file, carrier, date, place, time_period, case_no, mercer_team, carrier_team, email, carrier_app)
            if upload_data:
                QMessageBox.information(self, "Success", "Program management data submitted successfully!")

                # Clear all the input fields
                self.program_file_path_display.clear()
                self.carrier_dropdown.setCurrentIndex(-1)
                self.date_of_assmt.clear()
                self.place_assmt.setCurrentIndex(-1)
                self.time_period_input.clear()
                self.case_count_input.clear()
                self.mercer_team_input.clear()
                self.carrier_team_input.clear()
                self.email_input.clear()
                self.carrier_app_input.clear()

            else:
                QMessageBox.critical(self, "Database Error", "Failed to submit program management data. As file detail already uploaded.")
        except Exception as e:
            traceback.print_exc()

        return

    # =============================================================================
    #   Create PPT
    # =============================================================================

    def create_ppt(self):
        """
        Creating PPT
        Step 1 :- It will ask for ppt template
        Step 2 :- Backend Program will run
        Step 3 :- Will ask where to save the file
        """
        try:
            if not hasattr(self, 'selected_row_data_resubmit') or self.selected_row_data_resubmit is None:
                QMessageBox.warning(self, "No Selection", "Please select a row before editing.")
                return

            # From backend picking all value
            data = self.selected_row_data_resubmit
            
            # PPT template pick up
            file_filter = "PowerPoint Presentations (*.pptx *.ppt);;All Files (*)"
            ppt_template, _ = QFileDialog.getOpenFileName(self,"Select PowerPoint Template","", filter= file_filter)

            if not ppt_template:
                QMessageBox.warning(self,"Input Needed","Please select the PPT template")
                return
            
            conn = self.conn()
            path_to_save = QFileDialog.getExistingDirectory(self,"Select Save Folder","", QFileDialog.Option.ShowDirsOnly)

            if not path_to_save:
                QMessageBox.warning(self,"Input Needed","Please select the folder to save the PPT")
                return

            # Show busy indicator
            self.progress_dialog = BusyProgressDialog(self)

            # Set up worker thread
            
            self.worker = BackendWorker(data, ppt_template, conn, path_to_save)
            self.worker.finished.connect(self.on_ppt_created)
            self.worker.error.connect(self.on_ppt_error)
            
            # Schedule the worker to start after 10 sec
            # QTimer.singleShot(10000, start_worker)
            # Start thread
            self.worker.start()

            self.progress_dialog.exec_()
            # Show dialog and wait
            # if self.progress_dialog.exec_() == QDialog.accepted:
            #     QMessageBox.information(self, "Success", f"PPT created successfully. Save at: {path_to_save}")
            # else:
            #     QMessageBox.warning(self, "Cancelled", "PPT creation was cancelled.")
        
        except Exception as e:
            # Close progress dialog if open
            try:
                self.progress_dialog.reject()
            except Exception:
                pass
            
            # Show error
            QMessageBox.critical(self, "Error", f"An unexpected error occurred: {str(e)}")

    def handle_error(self, error_message):
        QMessageBox.critical(self, "Error", f"An error occurred: {error_message}")
        
    def on_ppt_created(self):
        self.progress_dialog.accept()
        QMessageBox.information(self, "Success", "PPT created successfully")
    
    def on_ppt_error(self, error_message):
        self.progress_dialog.reject()
        QMessageBox.critical(self, "Error", f"Failed to create PPT: {error_message}")

    # =============================================================================
    #   Admin WIndow
    # =============================================================================

    def table_names(self):
        """
        Populate the table names that are there in database
        """
        try:
            table_list = backend_eng.table_name_db(self.conn()) or []

            # Clear existing items
            self.table_name = self.findChild(QComboBox, "comboBox")

            self.table_name.clear()
            # Add new items
            self.table_name.addItems(table_list)
            # setting current index
            self.table_name.setCurrentIndex(-1)

        except Exception as e:
            traceback.print_exc()

    def admin_table(self):
        """
        Populate all table with all the values,
        This is build so that admin can change que. and other data on the go
        """
        # Current table to select
        table_name = self.table_name.currentText()
        if not table_name:
            return
        print(table_name)
        try:
            conn = self.conn()

            table = backend_eng.populate_table(conn, table_name)

            # Set headers in QTableWidget
            self.table_admin.setColumnCount(len(table.columns))
            self.table_admin.setHorizontalHeaderLabels([str(col) for col in table.columns])

            # Set row count
            self.table_admin.setRowCount(len(table))

            # Populate table widget
            for row_idx, row in table.iterrows():
                for col_idx, value in enumerate(row):
                    item = QTableWidgetItem(str(value))
                    self.table_admin.setItem(row_idx, col_idx, item)
        
        except Exception as e:
            traceback.print_exc()

    def handle_item_changed(self, item):
        row = item.row()
        col = item.column()

        # Don't track PK edits
        if col == self.pk_col_index:
            return
        
        # Initialize dict for the row
        if row not in self.edited_cells:
            self.edited_cells[row] = {}

        # Record the new value
        self.edited_cells[row][col] = item.text()

    def get_pk_value(self, row):
        """Return the primary key value for a given row (assumes PK is in column 0)."""
        item = self.table_admin.item(row, self.pk_col_index)
        print(item)
        return item.text() if item else None

    def get_column_name(self, col_index):
        """Map a column index to the DB field name using the header text."""
        header_item = self.table_admin.horizontalHeaderItem(col_index)
        return header_item.text() if header_item else f"col_{col_index}"

    def create_new_row(self):
        """Append a new empty row for insertion. Mark it as a new row to be inserted later."""
        row_idx = self.table_admin.rowCount()
        self.table_admin.insertRow(row_idx)

        # Optional: initialize cells with empty strings
        for c in range(self.table_admin.columnCount()):
            self.table_admin.setItem(row_idx, c, QTableWidgetItem(""))

        # Mark this row as new
        self.edited_cells[row_idx] = {"__new__": True}
        # Scroll to the new row for convenience
        self.table_admin.scrollToItem(self.table_admin.item(row_idx, self.pk_col_index))

    def delete_selected_row(self):
        row = self.table_admin.currentRow()
        if row < 0:
            QMessageBox.warning(self, "No selection", "Please select a row to delete.")
            return

        pk_value = self.get_pk_value(row)
        if not pk_value:
            QMessageBox.warning(self, "Cannot delete", "Selected row has no primary key value.")
            return

        table_name = self.table_name.currentText() if hasattr(self, "table_name") else "your_table"

        try:
            conn = self.conn()  # your existing method to get a DB connection
            cur = conn.cursor()

            # Determine PK column name
            pk_col = "id"  # default
            header0 = self.get_column_name(self.pk_col_index)
            if header0:
                # If header appears to be an ID-like name, use it
                pk_col = header0

            sql = f'DELETE FROM "{table_name}" WHERE "{pk_col}" = %s'
            cur.execute(sql, (pk_value,))
            conn.commit()
            cur.close()
            conn.close()

            # Remove from UI
            self.table_admin.removeRow(row)
            # Also clear any tracking for this row
            if row in self.edited_cells:
                del self.edited_cells[row]

            QMessageBox.information(self, "Deleted", "Row deleted successfully.")

            # Optional: refresh to re-sync with DB
            self.refresh_admin_table()
            self.admin_table()

        except Exception as e:
            traceback.print_exc()
            QMessageBox.critical(self, "Error", f"Failed to delete row: {e}")
    
    def update_changed_rows(self):
        """Apply all tracked edits to the database."""
        if not self.edited_cells:
            QMessageBox.information(self, "No changes", "There are no changes to save.")
            return

        table_name = self.table_name.currentText() if hasattr(self, "table_name") else "your_table"
        conn = self.conn()
        cur = conn.cursor()

        # PK column name
        pk_col = self.get_column_name(self.pk_col_index)  # default; you can derive from header as in get_column_name(self.pk_col_index)

        try:
            for row, changes in list(self.edited_cells.items()):
                if changes.get("__new__"):
                    # New row insertion
                    fields = []
                    placeholders = []
                    values = []
                    for c in range(self.table_admin.columnCount()):
                        if c == self.pk_col_index:
                            # Skip PK for insert if it's auto-generated
                            continue
                        col_name = self.get_column_name(c)
                        fields.append(f'"{col_name}"')
                        placeholders.append("%s")
                        cell = self.table_admin.item(row, c)
                        values.append(cell.text().strip() if cell else None)

                    sql = f'INSERT INTO "{table_name}" ({", ".join(fields)}) VALUES ({", ".join(placeholders)})'
                    cur.execute(sql, values)
                else:
                    # Update existing row
                    updates = {}
                    for c, v in changes.items():
                        if c == self.pk_col_index:
                            continue
                        field = self.get_column_name(c)
                        updates[field] = v

                    if updates:
                        set_clause = ", ".join([f'"{k}" = %s' for k in updates.keys()])
                        values = list(updates.values())
                        pk_value = self.table_admin.item(row, self.pk_col_index).text().strip()
                        sql = f'UPDATE "{table_name}" SET {set_clause} WHERE "{pk_col}" = %s'
                        values.append(pk_value)
                        cur.execute(sql, values)

            conn.commit()
            cur.close()
            conn.close()

            # Clear tracked changes after successful commit
            self.edited_cells.clear()

            QMessageBox.information(self, "Success", "Changes saved to the database.")
            # Refresh UI to reflect the latest DB state
            self.refresh_admin_table()
            self.admin_table()

        except Exception as e:
            traceback.print_exc()
            QMessageBox.critical(self, "Error", f"Failed to update: {e}")
            try:
                cur.close()
                conn.close()
            except Exception:
                pass
        


# Main Application Window Class
if __name__ == "__main__":
    # Enable High DPI scaling before creating QApplication
    if hasattr(QtCore.Qt, 'AA_EnableHighDpiScaling'):
        QApplication.setAttribute(Qt.AA_EnableHighDpiScaling)
    if hasattr(QtCore.Qt, 'AA_UseHighDpiPixmaps'):
        QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps)

    # Create the application
    app = QApplication(sys.argv)
    
    # Create and display the login dialog
    login_dialog = LoginWindow()

    # Connect the login successful signal
    def show_main_window(user_type):

        # main window login
        main_window = MainWindow(user_type)
        main_window.setWindowTitle("Advocacy Tool")
        main_window.show()
        # Keep a reference to prevent garbage collection
        app.main_window = main_window

    # Connect the signal
    login_dialog.login_successful.connect(show_main_window)
    
    # Show login dialog
    result = login_dialog.exec_()

    # Execute the login dialog
    if result == QDialog.Accepted:
        sys.exit(app.exec_())
    else:
        print("Error in main window")
        sys.exit()
