########################################################################################################################
# Created by: Mrigank Saxena
# Date: 2025-08-01

import socket, traceback
import psycopg
import logging
import win32com.client as win32
import pandas as pd
from PyQt5.QtWidgets import QMessageBox
import os
import json
import yaml

logger = logging.getLogger(__name__)
# Building connection with PgAdmin server

def build_connection(Host, Port, dbname, user, password):
    """
    Build a connection to the PostgreSQL database.

    :param Host: The hostname of the PostgreSQL server.
    :param Port: The port number of the PostgreSQL server.
    :return: A connection object to the PostgreSQL database.
    """
    try:
        # Checking connection
        ai = socket.getaddrinfo(Host, Port)
        print("getaddrinfo result:", ai)
        s = socket.create_connection((Host, Port), timeout=5)
        print("TCP connect succeeded to", Host, Port)
        s.close()

        # Connect to PostgreSQL
        params = {
                    "host": Host,  # or IP
                    "port": Port,
                    "dbname": dbname,
                    "user": user,
                    "password": password,
                    "connect_timeout": 5,
                }
        conn = psycopg.connect(**params)

        return conn

    except (Exception, psycopg.DatabaseError) as error:
        print("Error while connecting to PostgreSQL:", error)
        traceback.print_exc()
        return None

# Checking login
def login_check(username: str,password: str,conn) -> bool:

    """
    Check if the provided username and password are valid.

    :param username: The username to check.
    :param password: The password to check.
    :return: True if the credentials are valid, False otherwise.
    """
    if conn is None:
            return False
    
    cursor = None
    try:
        
        cursor = conn.cursor()
        query = """
                SELECT "User_Type" FROM user_id
                WHERE "User_Name" = %s AND "Password" = %s;
                """
        cursor.execute(query,(username, password))
        result = cursor.fetchone()
        
        if result:
            if result[0] == True:
                return "admin"
            else:
                return "user"
        else:
            return False

    except (Exception, psycopg.DatabaseError) as error:
        print("Error during login check:", error)
        traceback.print_exc()
        return False
    finally:
        #  Close the cursor and connection
        if cursor is not None:
            try:
                cursor.close()
            except Exception:
                logger.debug("Error closing cursor", exc_info=True)

# Forgot password
def forgot_password(admin_email_address: str, subject: str, body: str) -> str:
    """
    Retiving password by sending out email to admin
    """

    try:
        outlook = win32.Dispatch('outlook.application')

        # Create a new email item
        mail = outlook.CreateItem(0)

        # Set the recipient, subject and body of the email
        mail.to = admin_email_address  # Replace with admin email address
        mail.Subject = subject
        mail.Body = body

        # Display email before sending
        mail.Display(True)
        
        return "Email created successfully."
    
    except Exception as e:
        print("Error while sending email:", e)
        traceback.print_exc()
        return "Failed to send email."


# =============================================================================
#                        Data table to view on the GUI Page 1
# =============================================================================

# Get carrier list

def carrier_count(conn):
    """
    Function to get the count of unique carriers from the database.
    
    :return: Count of unique carriers.
    """
    if conn is None:
        return False
    
    cursor = None

    try:
        cursor = conn.cursor()
        query = """
                SELECT carrier FROM public.tbl_carrier;
                """
        cursor.execute(query)
        result = cursor.fetchall()

        result = pd.DataFrame(result, columns=['carrier'])

        # Converting it to a list
        result = result['carrier'].to_list()

        return result
    except (Exception, psycopg.DatabaseError) as error:
        print("Error during login check:", error)
        traceback.print_exc()
        return False

def place_assmt_count(conn):
    """
    Function to get the count of unique carriers from the database.
    
    :return: Count of unique carriers.
    """
    if conn is None:
        return False
    
    cursor = None

    try:
        cursor = conn.cursor()
        # query = """
        #         SELECT "Case ID", "Representative Name", "Employer", "Date of call", "Reason for Call","Level of Advocate","Carrier" FROM tbl_assmt_upload
        #         WHERE NOT EXISTS ( SELECT "case_id" FROM form_responses WHERE tbl_assmt_upload."Case ID" = form_responses."case_id");
        #         """
        query = """
                SELECT "Case ID", "Representative Name", "Employer", "Date of call", "Reason for Call","Level of Advocate","Carrier" FROM tbl_assmt_upload;
                """
        cursor.execute(query)
        result = cursor.fetchall()

        # Finding cases which are half filled
        query = """
                SELECT * FROM form_responses;
                """
        cursor.execute(query)
        form_value = cursor.fetchall()
        column_name = [desc[0] for desc in cursor.description]
        form_table = pd.DataFrame(form_value, columns= column_name)

        # Checking which are NA
        form_table = form_table.drop(["Comment_1","Comment_2","Comment_3"], axis= 1)
        form_table = form_table.dropna()
        form_ids = form_table["case_id"].astype(int).unique()
        # Excluding which are filled
        result = pd.DataFrame(result ,columns=['Case ID', 'Agent Name', 'Employer', 'Date of call', 'Reason for Call','Level of Advocate','Carrier'])

        result = result[~result["Case ID"].astype(int).isin(form_ids)]

        return result
    except (Exception, psycopg.DatabaseError) as error:
        print("Error during login check:", error)
        traceback.print_exc()
        return False

def upload_file(conn):
    """
    Function to get files data which are uploaded.
    
    :return: Will return files which are uploaded.
    """
    if conn is None:
        return False
    
    cursor = None

    try:
        cursor = conn.cursor()
        query = """
                SELECT "Carrier", "Date", "Place of Assessment", "ID" FROM public.tbl_upload_records;
                """
        cursor.execute(query)
        result = cursor.fetchall()
        
        result = pd.DataFrame(result, columns=['Carrier', 'Date', 'Place of Assessment', "ID"])

        # Converting it to a list
        # result = result['Carrier', 'Date', 'Place of Assessment'].to_list()

        return result
    except (Exception, psycopg.DatabaseError) as error:
        print("Error during login check:", error)
        traceback.print_exc()
        return False

# =============================================================================
#                        Creating new entries
# =============================================================================

def uploading_assmt_data(conn, carrier, date, file_path, placement) -> bool:
    """
        Function to feed from upload info and
        
        :return: Que. which are there in database.
    """
    try:
        
        if conn is None:
            return False
        
        cursor = None

        cursor = conn.cursor()
        
        query = """
                INSERT INTO tbl_upload_records ("Carrier", "Date", "File_Path", "Place of Assessment")
                VALUES (%s, %s, %s, %s)
                RETURNING "ID"
                ;
                    """
        # cursor.execute(query, (row['Carrier'], row['Date'], row['File_Path'], row['Place of Assessment']))
        cursor.execute(query, (carrier, date, file_path, placement))
        generated_id = cursor.fetchone()[0]

        # result = cursor.fetchone()
        # if result is None:
        #     conn.rollback()
        #     error_msg = "Database did not return an ID after insert. This might be due to a trigger or other constraint preventing the row from being added."
        #     print(f"Error during uploading data: {error_msg}")
        #     QMessageBox.critical(None, "Database Error", f"Failed to save program management data: {error_msg}")
        #     return False
        
        # generated_id = result[0]

        conn.commit()

        return generated_id

    except (Exception, psycopg.DatabaseError) as error:
        print("Error during uploading data:", error)
        traceback.print_exc()
        return False

def upload_data(conn , data_frame):
    """
        Function to feed from upload data from sheet and
        
        :return: Que. which are there in database.
    """

    try:

        if conn is None:
            return False
        
        cursor = None

        with conn.cursor() as cursor:
        
            query = """ SELECT \"Case ID\" FROM public.tbl_assmt_upload; """
            cursor.execute(query)
            rows = cursor.fetchall()

        # Checking if Case ID is unique or not
        case_ID_list_db = [item[0] for item in rows]

        case_ID_list_df = data_frame['Case ID'].tolist()

        # Checking if dataframe has unique values
        is_df_unique = len(case_ID_list_df) == len(set(case_ID_list_df))
        if not is_df_unique:
            print("Dataframe has duplicate Case IDs.")
            return QMessageBox.warning(None, "Upload Error", "The uploaded data contains duplicate Case IDs. Please ensure all Case IDs are unique before uploading.")

        # Checking for duplicates between DB and DF
        overlap = set(case_ID_list_db).intersection(set(case_ID_list_df))
        if len(overlap) > 0:
            print("Duplicate Case IDs found between database and uploaded data:", overlap)
            return QMessageBox.warning(None, "Upload Error", f"The following Case IDs already exist in the database: {', '.join(map(str, overlap))}. Please remove these entries from the uploaded data before uploading.")

        # If all is good, proceed to upload
        rename_column = ["Case ID", "Representative Name", "Employer", "Date of call", "Relationship to Subscriber", "Gender", 
                        "Age", "Length of Call", "Reason for Call", "First Time call", "Engaged with MHA?", "Number of calls to customer service in last 12 months", 
                        "Member referred or transferred to internal resource", "Member referred to external resource", "Level of Advocate", "Upload Record", "Carrier"]
        data_frame.columns = rename_column

        with conn.cursor() as cursor:
            query = """
                    INSERT INTO public.tbl_assmt_upload ("Case ID", "Representative Name", "Employer", "Date of call", "Relationship to Subscriber", "Gender", 
                    "Age", "Length of Call", "Reason for Call", "First Time call", "Engaged with MHA?", "Number of calls to customer service in last 12 months", 
                    "Member referred or transferred to internal resource", "Member referred to external resource", "Level of Advocate", "Upload Record", "Carrier")
                    VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s);
                    """
            for index, row in data_frame.iterrows():
                cursor.execute(query, tuple(row))
        
        conn.commit()
        return True
    
    except (Exception, psycopg.DatabaseError) as error:
        print("Error during uploading data:", error)
        traceback.print_exc()
        return False

def del_assmt_record(conn, record_id) -> bool:
    """
        Function to del the assessment record from upload records table
        
        :return: Will del. the record from the tbl_upload_records.
    """
    try:
        
        if conn is None:
            return False
        
        cursor = None

        cursor = conn.cursor()
        
        query = """
                DELETE FROM tbl_upload_records
                WHERE "ID" = %s;
                    """
        cursor.execute(query, (record_id,))
        
        conn.commit()

        return True

    except (Exception, psycopg.DatabaseError) as error:
        print("Error during deleting assessment record:", error)
        traceback.print_exc()
        return False

# =============================================================================
#                        Checking if the case is completed
# =============================================================================

def check_dynamic_form(data, conn):
    """
        Function to check if the que. is updated in form table
        
        :return: Que. which are there in database.
    """
    
    if conn is None:
        return False
    
    cursor = None

    try:
        if data:
            cursor = conn.cursor()
            query = """
                    SELECT case_id FROM form_responses
                    WHERE case_id = %s;
                    """
            cursor.execute(query, (data,))
            result = cursor.fetchone()

            if result and result[0] is not None:
                return True
            else:
                return False
            
        else:
            return False
    except (Exception, psycopg.DatabaseError) as error:
        print("Error during login check:", error)
        traceback.print_exc()
        return False

# =============================================================================
#                        Question bank management
# =============================================================================

def que_bank(conn):
    """
        Function to get question from question table
        
        :return: Que. which are there in database.
    """
    
    if conn is None:
        return False
    
    cursor = None

    try:
        cursor = conn.cursor()
        query = """
                SELECT carrier FROM tbl_question;
                """
        cursor.execute(query)
        result = cursor.fetchall()

        result = pd.DataFrame(result, columns= ['ID','Category','Meets Expectations','Options','Opportunities'])

        return result
    except (Exception, psycopg.DatabaseError) as error:
        print("Error during login check:", error)
        traceback.print_exc()
        return False

# =============================================================================
#                        Roll up window
# =============================================================================

def form_sub(conn):
    """
        Function to get form data
        
        :return: Return all the form
    """
    
    if conn is None:
        return False
    
    cursor = None

    try:
        cursor = conn.cursor()
        query = """
                SELECT * FROM tbl_upload_records
                INNER JOIN tbl_assmt_upload ON tbl_upload_records."ID" = tbl_assmt_upload."Upload Record"
                INNER JOIN form_responses ON tbl_assmt_upload."Case ID" = form_responses."case_id"
                """
        
        cursor.execute(query)
        result = cursor.fetchall()
        
        # result = pd.DataFrame(result)
        
        # Get column names from cursor
        columns = [desc[0] for desc in cursor.description]
        result = pd.DataFrame(result, columns=columns)
        result = result.drop(["Comment_1","Comment_2","Comment_3"], axis= 1)
        # Drop NA values from question 
        result = result.dropna()
        # Identify question columns
        q_cols = [col for col in result.columns if col.startswith('q')]

        if q_cols:
            # Count Yes, No and N/A
            result['Count of Yes'] = (result[q_cols] == 'Yes').sum(axis=1)
            result['Count of No'] = (result[q_cols] == 'No').sum(axis=1)
            result['Count of N/A'] = (result[q_cols] == 'N/A').sum(axis=1)
        
        result = result[['Carrier','Date','Case ID','Representative Name','Date of call','Reason for Call','Count of Yes','Count of No','Count of N/A']]
        

        return result
    except (Exception, psycopg.DatabaseError) as error:
        print("Error during login check:", error)
        traceback.print_exc()
        return False

# =============================================================================
#                    Program Management Window
# =============================================================================

def drop_down(conn):
    """
        Function get number of tables
        
        :return: Return list of tables
    """
    
    if conn is None:
        return False
    
    cursor = None

    try:
        cursor = conn.cursor()
        query = """
                SELECT table_name
                FROM information_schema.tables
                WHERE table_schema NOT IN ('information_schema', 'pg_catalog')
                AND table_type = 'BASE TABLE'
                ORDER BY table_name;
                """
        cursor.execute(query)
        result = cursor.fetchall()

        drop_down_value = list(result)

        return drop_down_value
    except (Exception, psycopg.DatabaseError) as error:
        print("Error during login check:", error)
        traceback.print_exc()
        return False

def uploading_prog_mgt_data(conn, upload_record_id ,file , carrier, date_of_asst, place_of_asst, time_period, case_count, mercer_team, carrier_team, text_email, carrier_app):
    """
        Function to feed from upload info and
        
        :return: It upload info of the carrier
    """
    try:
        
        if conn is None:
            return False
        
        cursor = None

        cursor = conn.cursor()
        
        query = """
                INSERT INTO tbl_prog_mgmt ("ID","File", "Carrier", "Date of Assmt", "Place of Assmt", "Time Period", 
                "Case Count", "Mercer Team", "Carrier Team", "Text or Email", "Carrier App")
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                RETURNING "ID"
                ;
                    """
        # cursor.execute(query, (row['Carrier'], row['Date'], row['File_Path'], row['Place of Assessment']))
        cursor.execute(query, (upload_record_id, file , carrier, date_of_asst, place_of_asst, time_period, case_count, mercer_team, carrier_team, text_email, carrier_app))
        # generated_id = cursor.fetchone()[0]

        # result = cursor.fetchone()
        # if result is None:
        #     conn.rollback()
        #     error_msg = "Database did not return an ID after insert. This might be due to a trigger or other constraint preventing the row from being added."
        #     print(f"Error during uploading data: {error_msg}")
        #     QMessageBox.critical(None, "Database Error", f"Failed to save program management data: {error_msg}")
        #     return False
        
        # generated_id = result[0]

        conn.commit()

        return True

    except (Exception, psycopg.DatabaseError) as error:
        print("Error during uploading data:", error)
        traceback.print_exc()
        return False

def file_name(conn, id):
    """
        Function to del the assessment record from upload records table
        
        :return: Will del. the record from the tbl_upload_records.
    """
    try:
        
        if conn is None:
            return False
        
        cursor = None

        cursor = conn.cursor()
        
        query = """
                SELECT "File_Path" FROM tbl_upload_records
                WHERE "ID" = %s;
                    """
        cursor.execute(query, (id,))
        result = cursor.fetchone()
        
        if result and result[0] is not None:
            return str(result[0])

        return ""

    except (Exception, psycopg.DatabaseError) as error:
        print("Error during deleting assessment record:", error)
        traceback.print_exc()
        return False

# =============================================================================
#                       Report Creation
# =============================================================================



# =============================================================================
#                        PPT Creation
# =============================================================================

class ppt_editor:
    
    def __init__(self, file_path):
        self.file_path = os.path.abspath(file_path)
        self.app = win32.Dispatch("PowerPoint.Application")
        self.app.Visible = True
        # Open presentation; 0 for with window, 1 for without
        self.presentation = self.app.Presentations.Open(self.file_path, WithWindow=1)

    def edit_slide_text(self, slide_index, old_text, new_text):
        """
        Edits text on a specific slide (1-indexed).
        """
        try:
            
            # Access a specific slide directly
            slide = self.presentation.Slides(slide_index)

            # Get the count of shapes on the slide
            shape_count = slide.Shapes.Count

            for i in range(1, shape_count + 1):
                shape = slide.Shapes.Item(i)
                # Check if shape has a text 
                if shape.HasTextFrame == -1 and shape.TextFrame.HasText == -1:
                    text_range = shape.TextFrame.TextRange
                    if old_text in text_range.Text:
                        # Replace old text with new text
                        text_range.Replace(old_text, new_text)
                        print(f"Updated slide{slide_index}")
        
        except Exception as e:
            print(f"Error editing slide {slide_index}: {e}")
        
    def find_and_replace_on_slide(self, slide_index, find_str, replace_str):
        """
        Finds and replaces text on a specific slide (1-indexed).
        Preserves formatting using the COM Replace method.
        """
        try:
            # Access the specific slide directly
            slide = self.presentation.Slides(slide_index)

            # Iterate through all shapes on that slide
            shape_count = slide.Shapes.Count

            for i in range(1, shape_count + 1):
                shape = slide.Shapes.Item(i)
                # Check if shape has a text
                if shape.HasTextFrame and shape.TextFrame.HasText:
                    text_range = shape.TextFrame.TextRange

                    # Use the COM replace method

                    text_range.Replace(
                        FindWhat= find_str,
                        ReplaceWhat = replace_str,
                        MatchCase= 0,
                        WholeWords=0
                    )
            print(f"Replacement completed on slide")
        except Exception as e:
            print(f"Error modifying slide {slide_index}: {e}")
    
    def find_tables(self, slide_index, find_header, text_value):
        """Finds a table with a header matching 'find_header' on a specific slide,
        and updates all cells in that column with values from 'text_value' list."""
        try:
            # Access the specific slide (1-based index)
            slide = self.presentation.Slides(slide_index)

            shape_count = slide.Shapes.Count
            # Loop through all shapes
            for i in range(1, shape_count + 1):
                shape = slide.Shapes.Item(i)

                # Check if shape is a table
                if shape.HasTable:
                    table = shape.Table
                    row_count = table.Rows.Count
                    col_count = table.Columns.Count

                    # Loop through columns to find header
                    for col in range(1, col_count + 1):
                        header_cell = table.Cell(1, col)
                        header_text = header_cell.Shape.TextFrame.TextRange.Text.strip()

                        # Check if header matches
                        if header_text == find_header:
                            # Determine how many values to fill
                            values_to_use = text_value
                            num_values = len(values_to_use)
                            
                            # Fill the column
                            for row in range(2, row_count + 1):
                                cell = table.Cell(row, col)
                                # Decide what value to set
                                if num_values == 1:
                                    # Fill all rows with the single value
                                    if row == 2:
                                        cell.Shape.TextFrame.TextRange.Text = values_to_use[0]
                                    else:
                                        cell.Shape.TextFrame.TextRange.Text = ""
                                elif row - 2 < num_values:
                                    # Fill with corresponding value from list
                                    cell.Shape.TextFrame.TextRange.Text = values_to_use[row - 2]
                                else:
                                    # Leave remaining cells blank
                                    cell.Shape.TextFrame.TextRange.Text = ""
                            print(f"Updated '{find_header}' column at slide {slide_index}")
                            break
        except Exception as e:
            print(f"Error in find_tables at slide {slide_index}: {e}")

    def copy_slide(self, slide_index, count):
        """
        Copies the slide at slide_index (1-based) 'count' times,
        inserting each copy immediately after the original slide.
        """
        try:
            slides = self.presentation.Slides
            original_slide = slides(slide_index)
            for _ in range(count):
                duplicated_slide_range = original_slide.Duplicate()
                # The duplicated slide is the first in the SlideRange
                duplicated_slide = duplicated_slide_range.Item(1)
                # Optionally, update original_slide to the last duplicated slide
                # so that next duplicate inserts after the last copy
                original_slide = duplicated_slide
            print(f"Duplicated slide {slide_index} {count} times.")
        except Exception as e:
            print(f"Error duplicating slide {slide_index} multiple times: {e}")

    def save_and_close(self,save_path):
        self.presentation.SaveAs(save_path)
        self.presentation.Close()
        self.app.Quit()

# # # Testing 
# if __name__ == "__main__":

#     editor = ppt_editor(r"C:\Users\mrigank-saxena\OneDrive - MMC\Desktop\Mrigank\Advocacy Tool  Data\2026 Advocacy Assessment Report Template.pptx")


#     # Edit Only slide 3
#     editor.edit_slide_text(slide_index= 1, old_text="Carrier Name", new_text="Aetna")
#     editor.edit_slide_text(slide_index= 1, old_text="Today Date", new_text="2/28/2026")
#     editor.find_and_replace_on_slide(slide_index= 4, find_str= "Carrier", replace_str= "Aetna")
#     editor.find_and_replace_on_slide(slide_index= 4, find_str= "Count", replace_str= 5)
#     editor.find_and_replace_on_slide(slide_index= 4, find_str= "Date of Assmt", replace_str= "1/1/2024")
#     editor.find_tables(slide_index=5, find_header="Mercer Team member", text_value= ["Testing1", "Testing2", "Testing3", "Testing4"])
#     editor.find_tables(slide_index=5, find_header="Carrier Team member", text_value= ["Testing1", "Testing2", "Testing3", "Testing4"])
#     # Saving the edit
#     editor.save_and_close()

data = 204568
ppt_template = r"C:\Users\mrigank-saxena\OneDrive - MMC\Desktop\Mrigank\Advocacy Tool  Data\2026 Advocacy Assessment Report Template - Copy (2).pptx"
path_to_save = r"C:\Users\mrigank-saxena\OneDrive - MMC\Desktop\Mrigank\Advocacy Tool  Data\PPT"
def build_connection(Host, Port, dbname, user, password):
    """
    Build a connection to the PostgreSQL database.

    :param Host: The hostname of the PostgreSQL server.
    :param Port: The port number of the PostgreSQL server.
    :return: A connection object to the PostgreSQL database.
    """
    try:
        # Checking connection
        ai = socket.getaddrinfo(Host, Port)
        print("getaddrinfo result:", ai)
        s = socket.create_connection((Host, Port), timeout=5)
        print("TCP connect succeeded to", Host, Port)
        s.close()

        # Connect to PostgreSQL
        params = {
                    "host": Host,  # or IP
                    "port": Port,
                    "dbname": dbname,
                    "user": user,
                    "password": password,
                    "connect_timeout": 5,
                }
        conn = psycopg.connect(**params)

        return conn

    except (Exception, psycopg.DatabaseError) as error:
        print("Error while connecting to PostgreSQL:", error)
        traceback.print_exc()
        return None

import psycopg
from psycopg import OperationalError
import traceback
import socket
conn = build_connection(
                Host= "db25.us.dev.db.mmc.com", 
                Port= 29100, 
                dbname= "MHA_Advocacy_Assessment_Database", 
                user= "svc-usapostgresmhadb", 
                password= "ckV.OJ\\kT2Nz3Eo")

def create_ppt(data , ppt_template, conn, path_to_save):
    """_summary_

    Args:
        data (_type_): _description_
        ppt_template (_type_): _description_
        conn (_type_): _description_
        path_to_save (_type_): _description_
    """
    try:
        
        with open('ppt_var.yaml', 'r') as file:
            data_ppt = yaml.safe_load(file)
        
        print(f"case ID {data}")

        # Queries for extracting data
        cursor = conn.cursor()
        # Data from uploaded case ID
        query = f"""
                SELECT * FROM form_responses
                WHERE case_id = {data};
                """
        cursor.execute(query)
        form_output = cursor.fetchall()
        # Get column names from cursor.description
        column_names_1 = [desc[0] for desc in cursor.description]

        # Form result
        form_result = pd.DataFrame(form_output, columns= column_names_1)
        print(form_result)
        # Case ID Name and case ID information
        query = f"""
                SELECT * FROM tbl_assmt_upload
                WHERE "Case ID" = {data};
                """
        cursor.execute(query)
        case_info = cursor.fetchall()
        # Get column names from cursor.description
        column_names_2 = [desc[0] for desc in cursor.description]

        # Case ID information
        case_id_info = pd.DataFrame(case_info, columns= column_names_2)
        print(case_id_info)

        id = case_id_info['Upload Record'].to_list()

        first_id = id[0]
        
        # Program Management data
        query = """
                SELECT * FROM tbl_prog_mgmt
                WHERE "ID" = %s;
                """
        cursor.execute(query,(first_id,))
        prog_mgmt = cursor.fetchall()
        # Get column names from cursor description
        column_names_3 = [desc[0] for desc in cursor.description]

        # Program information
        prog_mgmt_data = pd.DataFrame(prog_mgmt, columns= column_names_3)
        print(prog_mgmt_data)

        # Date of Assessment
        date_of_assmt = pd.to_datetime(prog_mgmt_data['Date of Assmt'], format = "%m/%d/%Y", errors="coerce")
        date_of_assmt = date_of_assmt.apply(
            lambda x: f"{x.strftime('%B')} {x.day}{'th' if 11 <= x.day <= 13 else {1:'st', 2:'nd', 3:'rd'}.get(x.day % 10, 'th')}, {x.year}" if pd.notnull(x) else ""
        )
        
        # Start Time and End Time
        Pattern = r"^\s*([^–—-]+?)\s*(?:-|–|—|\bto\b)\s*([^–—-]+?)\s*$"
        prog_mgmt_data[["start_dt", "end_dt"]] = prog_mgmt_data['Time Period'].astype("string").str.extract(Pattern)
        prog_mgmt_data["start_dt"] = prog_mgmt_data["start_dt"].str.strip()
        prog_mgmt_data["end_dt"]   = prog_mgmt_data["end_dt"].str.strip()

        # =============================================================================
        #                        Start PPT Creation
        # =============================================================================

        # Loading PPT and making changes
        editor = ppt_editor(ppt_template)

        # # Editing slides
        
        editor.edit_slide_text(slide_index= 1, old_text= data_ppt['carrier_name'], new_text= case_id_info["Carrier"].values[0]) # Slide 1 edits
        editor.edit_slide_text(slide_index= 1, old_text= data_ppt['today_date'], new_text= pd.Timestamp.today().strftime(f"%B {pd.Timestamp.today().day}{'th' if 11 <= pd.Timestamp.today().day <= 13 else {1:'st',2:'nd',3:'rd'}.get(pd.Timestamp.today().day % 10, 'th')} %Y")) # Slide 1 edits
        # Editing slide number 4
        editor.find_and_replace_on_slide(slide_index= 4, find_str= data_ppt["carrier_name"], replace_str= case_id_info["Carrier"].values[0]) 
        editor.find_and_replace_on_slide(slide_index= 4, find_str= data_ppt["count"], replace_str= prog_mgmt_data["Case Count"].values[0])
        editor.find_and_replace_on_slide(slide_index= 4, find_str= data_ppt["date_assmt"], replace_str= date_of_assmt.values[0])
        editor.find_and_replace_on_slide(slide_index= 4, find_str= data_ppt["start_date"], replace_str= prog_mgmt_data["start_dt"].values[0])
        editor.find_and_replace_on_slide(slide_index= 4, find_str= data_ppt["end_time"], replace_str= prog_mgmt_data["end_dt"].values[0])
        
        # Editing slide number 5
        # Creating a list
        mercer_team = prog_mgmt_data['Mercer Team'].iloc[0]
        mercer_team_list = [h.strip() for h in mercer_team.split(',')]
        print(mercer_team_list)
        editor.find_tables(slide_index=5, find_header= data_ppt["mercer_team"], text_value= mercer_team_list)

        client_team = prog_mgmt_data["Carrier Team"].iloc[0]
        client_team_list = [h.strip() for h in client_team.split(',')]
        editor.find_tables(slide_index=5, find_header=data_ppt["carrier_team"], text_value= client_team_list)

        # Slide number 12
        q_columns = [col for col in form_result.columns if col.startswith('q')]
        df_q = form_result[q_columns]

        value_counts = df_q.apply(pd.Series.value_counts).fillna(0)
        total_yes = value_counts.loc['Yes'].sum() if 'Yes' in value_counts.index else 0
        total_no = value_counts.loc['No'].sum() if 'No' in value_counts.index else 0
        total_na = value_counts.loc['N/A'].sum() if 'N/A' in value_counts.index else 0
        total_relevant = total_yes + total_no + total_na
        ratio = total_yes/total_relevant if total_relevant > 0 else 0
        percentage_yes = ratio * 100
        editor.find_and_replace_on_slide(slide_index= 12, find_str= data_ppt["total_score"], replace_str= f"Total Scoring of {total_yes}/{total_relevant} Points ({percentage_yes: .2f}%)")

        # Slide number 16
        case_count = prog_mgmt_data['Case Count']
        editor.copy_slide(slide_index= 18, count= case_count[0])

        # Editing all the slides


        # Saving the edits
        path_to_save = path_to_save.replace('/','\\')
        save_path = os.path.join(path_to_save,"2026 Advocacy Assessment  Report Template.pptx")
        print(save_path)
        editor.save_and_close(save_path)
    
    except (Exception, psycopg.DatabaseError) as error:
        print("Error during uploading data:", error)
        traceback.print_exc()
        return False


# =============================================================================
#                               Admin Window
# =============================================================================

def table_name_db(conn):
    """
        Function get number of tables
        
        :return: Return list of tables
    """
    
    if conn is None:
        return False
    
    cursor = None

    try:
        cursor = conn.cursor()
        query = """
                SELECT tablename FROM pg_catalog.pg_tables
                WHERE schemaname = 'public';
                """
        
        cursor.execute(query)
        result = cursor.fetchall()

        drop_down_value = pd.DataFrame(result, columns=['Table Name'])
        table_list = drop_down_value['Table Name'].to_list()
        
        return table_list
    except (Exception, psycopg.DatabaseError) as error:
        print("Error during login check:", error)
        traceback.print_exc()
        return False

def populate_table(conn, table_name):
    """
        Function to get table
        
        :return: Return Table value
    """
    if conn is None:
        return False
    
    cursor = None

    try:
        cursor = conn.cursor()
        query = f"""
                SELECT * FROM {table_name}
                """
        
        cursor.execute(query)
        result = cursor.fetchall()
        # Fetching headers
        header = [desc[0] for desc in cursor.description]

        table_df = pd.DataFrame(result, columns= header)

        return table_df
    except (Exception, psycopg.DatabaseError) as error:
        print("Error during login check:", error)
        traceback.print_exc()
        return False



