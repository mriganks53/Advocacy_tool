# Form in which filled for first time 

from PyQt5.QtWidgets import (
    QWidget, QLabel, QVBoxLayout, QHBoxLayout, QFrame, QGroupBox, QSizePolicy,
    QTabWidget, QRadioButton, QButtonGroup, QPushButton, QScrollArea, QMessageBox, QTextEdit, QGridLayout, QLineEdit
)
from PyQt5.QtCore import Qt, pyqtSignal
import traceback
import os

# Enable High DPI scaling
os.environ["QT_ENABLE_HIGHDPI_SCALING"] = "0"

class DynamicForm(QWidget):
    formSubmitted = pyqtSignal()
    def __init__(self, data=None, conn=None, parent=None):
        super().__init__(parent)

        self.setWindowTitle("Dynamic Form")
        self.resize(700, 650)  # Smaller initial size for laptop screens

        self.conn = conn
        self.data = data
        # Dictionary to hold question ID -> QButtonGroup mapping
        self.question_button_groups = {}
        self.category_comment_boxes = {}

        # Define your column names here
        column_names = [
            "ID",
            "Representative Name",
            "Employer",
            "Date of call",
            "Reason for Call",
            "Level of Advocate",
            "Carrier"
        ]

        # Create a single group box to hold all fields vertically
        group_box = QGroupBox("Details")
        group_box.setStyleSheet("""
            QGroupBox {
                font-weight: bold;
                font-size: 11px;
                color: #2C3E50;
                border: 1px solid #BDC3C7;
                border-radius: 4px;
                margin-top: 10px;
                background-color: #FFFFFF;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                subcontrol-position: top left;
                padding: 0 5px;
            }
        """)
        group_box_layout = QGridLayout()
        group_box_layout.setSpacing(2)
        group_box_layout.setContentsMargins(8, 10, 8, 8)
        group_box.setLayout(group_box_layout)

        # Helper function to create label + value row
        # def create_field_row(label_text, value_text):
        #     h_layout = QHBoxLayout()
        #     h_layout.setSpacing(2)

        #     label = QLabel(label_text)
        #     label.setFixedWidth(120)
        #     label.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        #     label.setStyleSheet("font-weight: 400; font-size: 10px; color: #333333;")

        #     value = QLabel(value_text)
        #     value.setFrameShape(QFrame.Box)
        #     value.setFrameShadow(QFrame.Plain)
        #     value.setLineWidth(1)
        #     value.setMidLineWidth(0)
        #     value.setFixedHeight(26)
        #     value.setStyleSheet(
        #         "background-color: #ffffff; padding-left: 6px; font-size: 10px; border: 1px solid #bbbbbb; border-radius: 3px;"
        #     )
        #     value.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)

        #     h_layout.addWidget(label)
        #     h_layout.addWidget(value, stretch=1)

        #     return h_layout

        # Populate the group box with fields if data is valid
        # if data and len(data) == len(column_names):
        #     for label_text, value_text in zip(column_names, data):
        #         group_box_layout.addLayout(create_field_row(label_text, value_text))
        # else:
        #     no_data_label = QLabel("No data provided or data length mismatch.")
        #     no_data_label.setAlignment(Qt.AlignCenter)
        #     no_data_label.setStyleSheet("font-size: 10px; color: #666666;")
        #     group_box_layout.addWidget(no_data_label)


        if data and len(data) == len(column_names):
            # Each row can hold two fields: (Label, Value) x 2
            for idx, (label_text, value_text) in enumerate(zip(column_names, data)):
                # Create label and value widgets
                label = QLabel(label_text)
                label.setFixedWidth(120)
                label.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
                label.setStyleSheet("font-weight: 400; font-size: 10px; color: #333333;")

                value = QLabel(value_text)
                value.setFrameShape(QFrame.Box)
                value.setFrameShadow(QFrame.Plain)
                value.setLineWidth(1)
                value.setFixedHeight(26)
                value.setStyleSheet(
                    "background-color: #ffffff; padding-left: 6px; font-size: 10px; border: 1px solid #bbbbbb; border-radius: 3px;"
                )
                value.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)

                # Compute row and column
                row = idx // 2
                if idx % 2 == 0:
                    # First field in the row
                    group_box_layout.addWidget(label, row, 0)
                    group_box_layout.addWidget(value, row, 1)
                else:
                    # Second field in the same row
                    group_box_layout.addWidget(label, row, 2)
                    group_box_layout.addWidget(value, row, 3)

            # If there is an odd number of fields, add a spacer to fill the last cell
            if len(column_names) % 2 == 1:
                row = len(column_names) // 2
                group_box_layout.addWidget(QLabel(), row, 3)
        else:
            no_data_label = QLabel("No data provided or data length mismatch.")
            no_data_label.setAlignment(Qt.AlignCenter)
            no_data_label.setStyleSheet("font-size: 10px; color: #666666;")
            group_box_layout.addWidget(no_data_label, 0, 0, 1, 4)  # span across all columns

        # Create Tab Widget
        self.tab_widget = QTabWidget()
        self.tab_widget.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        self.tab_widget.setStyleSheet("""
            QTabBar::tab {
                font-size: 11px;
                padding: 6px 12px;
                margin-right: 2px;
                border: 1px solid #BDC3C7;
                border-bottom: none;
                border-top-left-radius: 4px;
                border-top-right-radius: 4px;
                background: #EAEDED;
                color: #2C3E50;
            }
            QTabBar::tab:selected {
                background: #ffffff;
                font-weight: 600;
                color: #222222;
            }
            QTabWidget::pane {
                border: 1px solid #BDC3C7;
                top: -1px;
                background: #ffffff;
                border-radius: 4px;
            }
        """)

        # Fetch categories from DB and create tabs with questions
        categories = self.fetch_categories()
        if categories:
            for category in categories:
                tab = self.create_category_tab(category)
                self.tab_widget.addTab(tab, category)
        else:
            no_data_label = QLabel("No categories found.")
            no_data_label.setAlignment(Qt.AlignCenter)
            no_data_label.setStyleSheet("font-size: 10px; color: #666666;")
            self.tab_widget.addTab(no_data_label, "No Data")

        # Submit and Cancel buttons
        btn_submit = QPushButton("Submit")
        btn_cancel = QPushButton("Cancel")

        btn_submit.setFixedWidth(90)
        btn_cancel.setFixedWidth(90)

        btn_submit.setStyleSheet("""
            QPushButton {
                background-color: #3498DB;
                color: white;
                font-weight: 600;
                font-size: 11px;
                border-radius: 4px;
                padding: 6px 12px;
            }
            QPushButton:hover {
                background-color: #2980B9;
            }
        """)
        btn_cancel.setStyleSheet("""
            QPushButton {
                background-color: #E74C3C;
                color: white;
                font-weight: 600;
                font-size: 11px;
                border-radius: 4px;
                padding: 6px 12px;
            }
            QPushButton:hover {
                background-color: #C0392B;
            }
        """)

        btn_submit.clicked.connect(self.submit_form)
        btn_cancel.clicked.connect(self.close)

        # Button layout
        button_layout = QHBoxLayout()
        button_layout.addStretch(1)
        button_layout.setSpacing(15)
        button_layout.addWidget(btn_submit)
        button_layout.addWidget(btn_cancel)

        # Main layout for the widget
        main_layout = QVBoxLayout()
        main_layout.setContentsMargins(15, 15, 15, 15)
        main_layout.setSpacing(15)
        main_layout.addWidget(group_box)
        main_layout.addWidget(self.tab_widget)
        main_layout.addLayout(button_layout)

        self.setLayout(main_layout)

    def fetch_categories(self):
        if not self.conn:
            return []

        try:
            cursor = self.conn.cursor()
            cursor.execute('SELECT DISTINCT "Category" FROM public.tbl_question ORDER BY "Category";')
            rows = cursor.fetchall()
            categories = [row[0] for row in rows if row[0] is not None]
            cursor.close()
            return categories
        except Exception as e:
            print(f"Error fetching categories: {e}")
            return []

    def fetch_questions_for_category(self, category):
        if not self.conn:
            return []

        try:
            cursor = self.conn.cursor()
            query = '''
                SELECT "ID", "Meets Expectations", "Options" 
                FROM public.tbl_question 
                WHERE "Category" = %s;
            '''
            cursor.execute(query, (category,))
            rows = cursor.fetchall()
            cursor.close()
            return rows
        except Exception as e:
            print(f"Error fetching questions for category '{category}': {e}")
            return []

    def create_category_tab(self, category):
        tab = QWidget()
        tab_layout = QVBoxLayout()
        tab_layout.setContentsMargins(10, 10, 10, 10)
        tab_layout.setSpacing(10)

        scroll_area = QScrollArea()
        scroll_area.setWidgetResizable(True)

        scroll_content = QWidget()
        scroll_layout = QVBoxLayout()
        scroll_layout.setSpacing(12)
        scroll_content.setLayout(scroll_layout)

        questions = self.fetch_questions_for_category(category)
        if not questions:
            no_q_label = QLabel("No questions found for this category.")
            no_q_label.setAlignment(Qt.AlignCenter)
            no_q_label.setStyleSheet("font-size: 10px; color: #666666;")
            scroll_layout.addWidget(no_q_label)
        else:
            for idx, (question_id, question_text, options_type) in enumerate(questions):
                question_label = QLabel(question_text)
                question_label.setWordWrap(True)
                question_label.setStyleSheet("font-weight: 600; font-size: 10.5px; color: #222222;")
                scroll_layout.addWidget(question_label)

                radio_layout = QHBoxLayout()
                radio_layout.setSpacing(15)

                if options_type == "Three Options":
                    options = ["Yes", "No", "N/A"]
                elif options_type == "Two Option":
                    options = ["Yes", "No"]
                else:
                    options = ["Yes", "No"]

                btn_group = QButtonGroup(tab)
                btn_group.setExclusive(True)

                for opt in options:
                    rb = QRadioButton(opt)
                    rb.setStyleSheet("font-size: 10px;")
                    btn_group.addButton(rb)
                    radio_layout.addWidget(rb)

                radio_layout.addStretch(1)
                scroll_layout.addLayout(radio_layout)

                # Store the button group with question ID for later retrieval
                self.question_button_groups[question_id] = btn_group

        # Add comment box
        comment_label = QLabel("Comments:")
        comment_label.setStyleSheet("font-weight: 600; font-size: 10.5px; color: #222222; margin-top: 10px;")
        scroll_layout.addWidget(comment_label)

        comment_box = QTextEdit()
        comment_box.setPlaceholderText("Enter comments for this category...")
        comment_box.setFixedHeight(80)
        comment_box.setStyleSheet("font-size: 10px;")
        scroll_layout.addWidget(comment_box)

        self.category_comment_boxes[category] = comment_box

        scroll_layout.addStretch(1)
        scroll_area.setWidget(scroll_content)

        tab_layout.addWidget(scroll_area)
        tab.setLayout(tab_layout)
        return tab

    def submit_form(self):
        if not self.conn:
            QMessageBox.warning(self, "Error", "No database connection available.")
            return

        case_id = None
        if hasattr(self, 'data') and self.data:
            case_id = self.data[0]
        else:
            QMessageBox.warning(self, "Error", "No case ID found in form data.")
            return

        # for question_id, btn_group in self.question_button_groups.items():
        #     if btn_group.checkedButton() is None:
        #         QMessageBox.warning(self, "Incomplete Form", "Please answer all questions before submitting.")
        #         return

        form_data = {'case_id': case_id}

        # Collect selected radio button values with question IDs
        for question_id, btn_group in self.question_button_groups.items():
            selected_button = btn_group.checkedButton()
            selected_text = selected_button.text() if selected_button else None
            form_data[f"q{question_id}"] = selected_text

        # Collect comments
        categories = self.fetch_categories()
        for i, category in enumerate(categories):
            if i < 3:  # Map to Comment_1, Comment_2, Comment_3
                comment_box = self.category_comment_boxes.get(category)
                if comment_box:
                    form_data[f"Comment_{i+1}"] = comment_box.toPlainText()

        # Prepare columns and values for SQL
        columns = list(form_data.keys())
        values = list(form_data.values())

        # Using double quotes for column names to handle potential special characters
        columns_str = ", ".join([f'"{col}"' for col in columns])
        placeholders = ", ".join(["%s"] * len(values))
        set_clause = ", ".join([f'"{col}" = EXCLUDED."{col}"' for col in columns if col != 'case_id'])

        sql = f'''
            INSERT INTO public.form_responses ({columns_str})
            VALUES ({placeholders})
            ON CONFLICT (case_id) DO UPDATE SET
            {set_clause};
        '''

        try:
            cursor = self.conn.cursor()
            cursor.execute(sql, values)
            self.conn.commit()
            cursor.close()
            QMessageBox.information(self, "Success", "Form submitted and saved to database successfully!")
            self.formSubmitted.emit()
            self.close()
        except Exception as e:
            self.conn.rollback()
            QMessageBox.critical(self, "Database Error", f"Failed to save form data:\n{e}")
            print(f"Database error during form submission: {e}")

class DynamicForm_resubmit(QWidget):
    formSubmitted = pyqtSignal()

    def __init__(self, case_id=None, conn=None, parent=None):
        super().__init__(parent)

        self.setWindowTitle("Dynamic Form")
        self.resize(700, 650)

        self.conn = conn
        self.case_id = case_id

        # Maps question ID -> QButtonGroup
        self.question_button_groups = {}
        # Maps category -> QTextEdit for comments
        self.category_comment_boxes = {}

        # Create group box for case details
        self.group_box = QGroupBox("Details")
        self.group_box.setStyleSheet("""
            QGroupBox {
                font-weight: bold;
                font-size: 11px;
                color: #2C3E50;
                border: 1px solid #BDC3C7;
                border-radius: 4px;
                margin-top: 5px;
                background-color: #FFFFFF;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                subcontrol-position: top left;
                padding: 0 3px;
            }
        """)
        self.group_box_layout = QGridLayout()
        self.group_box_layout.setSpacing(6)
        self.group_box_layout.setContentsMargins(8, 10, 8, 8)
        self.group_box.setLayout(self.group_box_layout)
        
        # Create tab widget for categories/questions
        self.tab_widget = QTabWidget()
        self.tab_widget.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        self.tab_widget.setStyleSheet("""
            QTabBar::tab {
                font-size: 11px;
                padding: 6px 12px;
                margin-right: 2px;
                border: 1px solid #BDC3C7;
                border-bottom: none;
                border-top-left-radius: 4px;
                border-top-right-radius: 4px;
                background: #EAEDED;
                color: #2C3E50;
            }
            QTabBar::tab:selected {
                background: #ffffff;
                font-weight: 600;
                color: #222222;
            }
            QTabWidget::pane {
                border: 1px solid #BDC3C7;
                top: -1px;
                background: #ffffff;
                border-radius: 4px;
            }
        """)

        # Buttons
        btn_submit = QPushButton("Submit")
        btn_cancel = QPushButton("Cancel")

        btn_submit.setFixedWidth(90)
        btn_cancel.setFixedWidth(90)

        btn_submit.setStyleSheet("""
            QPushButton {
                background-color: #3498DB;
                color: white;
                font-weight: 600;
                font-size: 11px;
                border-radius: 4px;
                padding: 6px 12px;
            }
            QPushButton:hover {
                background-color: #2980B9;
            }
        """)
        btn_cancel.setStyleSheet("""
            QPushButton {
                background-color: #E74C3C;
                color: white;
                font-weight: 600;
                font-size: 11px;
                border-radius: 4px;
                padding: 6px 12px;
            }
            QPushButton:hover {
                background-color: #C0392B;
            }
        """)

        btn_submit.clicked.connect(self.submit_form)
        btn_cancel.clicked.connect(self.close)

        button_layout = QHBoxLayout()
        button_layout.addStretch(1)
        button_layout.setSpacing(15)
        button_layout.addWidget(btn_submit)
        button_layout.addWidget(btn_cancel)

        # Main layout
        main_layout = QVBoxLayout()
        main_layout.setContentsMargins(15, 15, 15, 15)
        main_layout.setSpacing(15)
        main_layout.addWidget(self.group_box)
        main_layout.addWidget(self.tab_widget)
        main_layout.addLayout(button_layout)

        self.setLayout(main_layout)

        # Load case details and questions
        if self.case_id is not None:
            self.load_case_details()
            self.load_categories_and_questions()
            self.load_existing_responses(self.case_id)
        else:
            self.group_box_layout.addWidget(QLabel("No case ID provided."))

    def create_field_widget(self, label_text, value_text):
        """
        Creates a compact widget representing a single field:
        [Label (e.g., "Case ID")]
        [Value (e.g., "12345")] stacked vertically.
        This widget is intended to be placed in a grid cell.
        """
        container = QWidget()
        v = QVBoxLayout(container)
        v.setContentsMargins(4, 2, 4, 2)
        v.setSpacing(4)

        label = QLabel(label_text)
        label.setStyleSheet("font-weight: 600; font-size: 9px; color: #333333;")
        value = QLabel(value_text)
        value.setStyleSheet("font-size: 10px; border: 1px solid #bbbbbb; padding: 4px; border-radius: 3px; background-color: #ffffff;")

        v.addWidget(label)
        v.addWidget(value)

        return container

    def load_case_details(self):
        """
        Fetch case details from tbl_assmt_upload by case_id and display in group box.
        """
        if not self.conn:
            self.group_box_layout.addWidget(QLabel("No database connection available."))
            return

        try:
            cursor = self.conn.cursor()
            query = '''
                SELECT "Case ID", "Representative Name", "Employer", "Date of call",
                       "Reason for Call", "Level of Advocate", "Carrier"
                FROM public.tbl_assmt_upload
                WHERE "Case ID" = %s;
            '''
            cursor.execute(query, (self.case_id,))
            row = cursor.fetchone()
            cursor.close()

            if not row:
                self.group_box_layout.addWidget(QLabel(f"No case details found for ID {self.case_id}"))
                return

            column_names = [
                "ID",
                "Representative Name",
                "Employer",
                "Date of call",
                "Reason for Call",
                "Level of Advocate",
                "Carrier"
            ]

            # Clear any existing widgets
            while self.group_box_layout.count():
                child = self.group_box_layout.takeAt(0)
                if child.widget():
                    child.widget().deleteLater()
            
            # Add fields two per row
            row_idx = 0
            col_idx = 0

            for label_text, value_text in zip(column_names, row):
                field_widget = self.create_field_widget(label_text, str(value_text))
                self.group_box_layout.addWidget(field_widget, row_idx, col_idx)

                col_idx +=1
                if col_idx >= 2:
                    row_idx +=1
                    col_idx = 0


        except Exception as e:
            self.group_box_layout.addWidget(QLabel(f"Error loading case details: {e}"))
            print(f"Error loading case details: {e}")

    def create_field_row(self, label_text, value_text):
        h_layout = QHBoxLayout()
        h_layout.setSpacing(2)

        label = QLabel(label_text)
        label.setFixedWidth(120)
        label.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        label.setStyleSheet("font-weight: 400; font-size: 9px; color: #333333;")

        value = QLabel(value_text)
        value.setFrameShape(QFrame.Box)
        value.setFrameShadow(QFrame.Plain)
        value.setLineWidth(1)
        value.setMidLineWidth(0)
        value.setFixedHeight(22)
        value.setStyleSheet(
            "background-color: #ffffff; padding-left: 6px; font-size: 10px; border: 1px solid #bbbbbb; border-radius: 3px;"
        )
        value.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)

        h_layout.addWidget(label)
        h_layout.addWidget(value, stretch=1)

        return h_layout

    def load_categories_and_questions(self):
        """
        Fetch categories and create tabs with questions.
        """
        self.tab_widget.clear()
        self.question_button_groups.clear()
        self.category_comment_boxes.clear()

        categories = self.fetch_categories()
        if categories:
            for category in categories:
                tab = self.create_category_tab(category)
                self.tab_widget.addTab(tab, category)
        else:
            no_data_label = QLabel("No categories found.")
            no_data_label.setAlignment(Qt.AlignCenter)
            no_data_label.setStyleSheet("font-size: 10px; color: #666666;")
            self.tab_widget.addTab(no_data_label, "No Data")

    def fetch_categories(self):
        if not self.conn:
            return []

        try:
            cursor = self.conn.cursor()
            cursor.execute('SELECT DISTINCT "Category" FROM public.tbl_question ORDER BY "Category";')
            rows = cursor.fetchall()
            categories = [row[0] for row in rows if row[0] is not None]
            cursor.close()
            return categories
        except Exception as e:
            print(f"Error fetching categories: {e}")
            return []

    def fetch_questions_for_category(self, category):
        if not self.conn:
            return []

        try:
            cursor = self.conn.cursor()
            query = '''
                SELECT "ID", "Meets Expectations", "Options" 
                FROM public.tbl_question 
                WHERE "Category" = %s;
            '''
            cursor.execute(query, (category,))
            rows = cursor.fetchall()
            cursor.close()
            return rows
        except Exception as e:
            print(f"Error fetching questions for category '{category}': {e}")
            return []

    def create_category_tab(self, category):
        tab = QWidget()
        tab_layout = QVBoxLayout()
        tab_layout.setContentsMargins(10, 10, 10, 10)
        tab_layout.setSpacing(10)

        scroll_area = QScrollArea()
        scroll_area.setWidgetResizable(True)

        scroll_content = QWidget()
        scroll_layout = QVBoxLayout()
        scroll_layout.setSpacing(12)
        scroll_content.setLayout(scroll_layout)

        questions = self.fetch_questions_for_category(category)
        if not questions:
            no_q_label = QLabel("No questions found for this category.")
            no_q_label.setAlignment(Qt.AlignCenter)
            no_q_label.setStyleSheet("font-size: 10px; color: #666666;")
            scroll_layout.addWidget(no_q_label)
        else:
            for idx, (question_id, question_text, options_type) in enumerate(questions):
                question_label = QLabel(question_text)
                question_label.setWordWrap(True)
                question_label.setStyleSheet("font-weight: 600; font-size: 10.5px; color: #222222;")
                scroll_layout.addWidget(question_label)

                radio_layout = QHBoxLayout()
                radio_layout.setSpacing(15)

                if options_type == "Three Options":
                    options = ["Yes", "No", "N/A"]
                elif options_type == "Two Option":
                    options = ["Yes", "No"]
                else:
                    options = ["Yes", "No"]

                btn_group = QButtonGroup(tab)
                btn_group.setExclusive(True)

                for opt in options:
                    rb = QRadioButton(opt)
                    rb.setStyleSheet("font-size: 10px;")
                    btn_group.addButton(rb)
                    radio_layout.addWidget(rb)

                radio_layout.addStretch(1)
                scroll_layout.addLayout(radio_layout)

                self.question_button_groups[question_id] = btn_group

        comment_label = QLabel("Comments:")
        comment_label.setStyleSheet("font-weight: 600; font-size: 10.5px; color: #222222; margin-top: 10px;")
        scroll_layout.addWidget(comment_label)

        comment_box = QTextEdit()
        comment_box.setPlaceholderText("Enter comments for this category...")
        comment_box.setFixedHeight(80)
        comment_box.setStyleSheet("font-size: 10px;")
        scroll_layout.addWidget(comment_box)

        self.category_comment_boxes[category] = comment_box

        scroll_layout.addStretch(1)
        scroll_area.setWidget(scroll_content)

        tab_layout.addWidget(scroll_area)
        tab.setLayout(tab_layout)
        return tab

    def load_existing_responses(self, case_id):
        if not self.conn:
            print("No database connection available.")
            return

        try:
            cursor = self.conn.cursor()
            cursor.execute('SELECT * FROM public.form_responses WHERE case_id = %s;', (case_id,))
            row = cursor.fetchone()
            if not row:
                print(f"No existing data found for case_id {case_id}")
                cursor.close()
                return

            col_names = [desc[0] for desc in cursor.description]
            data_dict = dict(zip(col_names, row))
            cursor.close()

            # Pre-fill radio buttons
            for question_id, btn_group in self.question_button_groups.items():
                key = f"q{question_id}"
                if key in data_dict and data_dict[key] is not None:
                    value = data_dict[key]
                    for btn in btn_group.buttons():
                        if btn.text() == value:
                            btn.setChecked(True)
                            break

            # Pre-fill comments
            for i, (category, comment_box) in enumerate(self.category_comment_boxes.items()):
                comment_key = f"Comment_{i+1}"
                if comment_key in data_dict and data_dict[comment_key] is not None:
                    comment_box.setPlainText(data_dict[comment_key])

        except Exception as e:
            print(f"Error loading existing responses: {e}")

    def submit_form(self):
        if not self.conn:
            QMessageBox.warning(self, "Error", "No database connection available.")
            return

        if self.case_id is None:
            QMessageBox.warning(self, "Error", "No case ID provided.")
            return

        # Validate all questions answered
        for question_id, btn_group in self.question_button_groups.items():
            if btn_group.checkedButton() is None:
                QMessageBox.warning(self, "Incomplete Form", "Please answer all questions before submitting.")
                return

        form_data = {'case_id': self.case_id}

        # Collect answers
        for question_id, btn_group in self.question_button_groups.items():
            selected_button = btn_group.checkedButton()
            selected_text = selected_button.text() if selected_button else None
            form_data[f"q{question_id}"] = selected_text

        # Collect comments
        categories = list(self.category_comment_boxes.keys())
        for i, category in enumerate(categories):
            if i < 3:  # Map to Comment_1, Comment_2, Comment_3
                comment_box = self.category_comment_boxes.get(category)
                if comment_box:
                    form_data[f"Comment_{i+1}"] = comment_box.toPlainText()

        columns = list(form_data.keys())
        values = list(form_data.values())

        columns_str = ", ".join([f'"{col}"' for col in columns])
        placeholders = ", ".join(["%s"] * len(values))
        set_clause = ", ".join([f'"{col}" = EXCLUDED."{col}"' for col in columns if col != 'case_id'])

        sql = f'''
            INSERT INTO public.form_responses ({columns_str})
            VALUES ({placeholders})
            ON CONFLICT (case_id) DO UPDATE SET
            {set_clause};
        '''

        try:
            cursor = self.conn.cursor()
            cursor.execute(sql, values)
            self.conn.commit()
            cursor.close()
            QMessageBox.information(self, "Success", "Form submitted and saved successfully!")
            self.formSubmitted.emit()
            self.close()
        except Exception as e:
            self.conn.rollback()
            QMessageBox.critical(self, "Database Error", f"Failed to save form data:\n{e}")
            print(f"Database error during form submission: {e}")
