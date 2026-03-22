########################################################################################################################
# Created by: Mrigank Saxena
# Date: 2025-08-01
# Calendar Widget

import os
import sys
from PyQt5 import uic
from PyQt5 import QtWidgets
from PyQt5.QtWidgets import QCalendarWidget, QLineEdit, QApplication
from PyQt5.QtCore import QDate, pyqtSignal

# Enable High DPI scaling
os.environ["QT_ENABLE_HIGHDPI_SCALING"] = "1"

# UI file path
try:
    ui_file_path = os.path.join(os.path.dirname(__file__), "ui")
except:
    ui_file_path = os.path.join(os.getcwd(), "ui")

# Load the UI file
cal_Dialog, _ = uic.loadUiType(os.path.join(ui_file_path, "calendar.ui"))

# Calling the calender UI
class CalenderDialog(QtWidgets.QDialog, cal_Dialog):
    program_sub = pyqtSignal()
    def __init__(self):
        super().__init__()

        self.setupUi(self)

        # Access the dropdown widget y its object name
        self.start_cal = self.findChild(QCalendarWidget, 'calendarWidget')
        self.end_cal = self.findChild(QCalendarWidget, 'calendarWidget_2')
        self.start_date = self.findChild(QLineEdit, 'lineEdit')
        self.end_date = self.findChild(QLineEdit, 'lineEdit_2')

        # Initialize selected dates as None
        self._start_selected = None
        self._end_selected = None

        # Connect calender clicked signals to update line edits
        self.start_cal.clicked.connect(self.updated_start_date)
        self.end_cal.clicked.connect(self.updated_end_date)

    def updated_start_date(self, date):
        # Date is a QDate object
        self.start_date.setText(date.toString("yyyy-MM-dd"))
    
    def updated_end_date(self, date):
        # Date is a QDate object
        self.end_date.setText(date.toString("yyyy-MM-dd"))

    def check_and_emit(self):
        # Check if both dates are selected
        if self._start_selected is not None and self._end_selected is not None:
            # Create the string
            date_range_str = f"{self._start_selected} - {self._end_selected}"
            # Emit the string
            self.program_sub.emit(date_range_str)
            # Close the dialog
            self.accept()

    def mousePressEvent(self, event):
        self.program_sub.emit()
        super().mousePressEvent(event)


if __name__ == "__main__":
    app = QApplication(sys.argv)
    dialog = CalenderDialog()
    dialog.show()
    sys.exit(app.exec_())



