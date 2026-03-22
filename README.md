# Advocacy Assessment Tool

## Overview

The **Advocacy Assessment Tool** is a desktop application built with Python and PyQt5 designed to manage and streamline the advocacy assessment process. It allows users to upload assessment data, conduct dynamic surveys, manage program details, and generate PowerPoint reports based on the collected data. The application includes a role-based login system (User/Admin) and a backend powered by PostgreSQL.

## Features

*   **User Authentication:** Secure login system checking credentials against a PostgreSQL database.
*   **Case Management:**
    *   Upload assessment data from Excel files.
    *   View carrier lists and case details.
    *   Filter and search cases.
*   **Dynamic Assessment Forms:**
    *   Launch dynamic forms to capture qualitative data and survey responses.
    *   Supports re-submission and editing of existing responses.
*   **Program Management:**
    *   Input and save specific program management details (Time period, Team members, etc.).
*   **Reporting:**
    *   **Rollup View:** Aggregated view of form responses and assessment data.
    *   **PPT Generation:** Automated generation of PowerPoint reports using a template and populated with database data.
*   **Admin Panel:**
    *   Direct access to database tables for CRUD (Create, Read, Update, Delete) operations.

## Application Flow

```mermaid
graph TD
    Start([Start Application]) --> Login{Login Window}
    
    Login -- "Invalid Credentials" --> Login
    Login -- "Forgot Password" --> EmailAdmin[Send Email to Admin]
    Login -- "Valid Credentials" --> MainWindow[Main Window Dashboard]

    subgraph "Navigation"
        MainWindow --> Tab1[Case Notes]
        MainWindow --> Tab2[Program Mgmt]
        MainWindow --> Tab3[Rollup]
        MainWindow --> Tab4[Admin]
    end

    subgraph "Case Notes Workflow"
        Tab1 --> CreateAssmt[Create New Assessment]
        CreateAssmt --> UploadExcel[Browse & Upload Excel]
        UploadExcel --> DB[(PostgreSQL Database)]
        
        Tab1 --> SelectCase[Select Carrier/Case]
        SelectCase --> EditNotes[Edit/Take Notes]
        EditNotes --> DynamicForm[Dynamic Form UI]
        DynamicForm --> DB
    end

    subgraph "Program Management"
        Tab2 --> InputDetails[Input Program Details]
        InputDetails --> SubmitProg[Submit]
        SubmitProg --> DB
    end

    subgraph "Reporting"
        Tab3 --> ViewTable[View Form Responses]
        Tab3 --> GenPPT[Create PPT Report]
        GenPPT --> FetchDB[Fetch Data]
        FetchDB --> PPTEngine[PPT Automation Engine]
        PPTEngine --> OutputPPT[Generate .pptx File]
    end

    subgraph "Administration"
        Tab4 --> SelectTable[Select DB Table]
        SelectTable --> CRUD[Create / Update / Delete Rows]
        CRUD --> DB
    end
```

## Project Structure

*   **`main.py`**: The entry point of the application. Handles the main UI logic, navigation, and page interactions.
*   **`backend_eng.py`**: Contains the core logic for database connections, queries, Excel processing, and PowerPoint automation.
*   **`form.py`**: Defines the `DynamicForm` and `DynamicForm_resubmit` widgets for data entry.
*   **`create_prog.py`**: Logic for the "Create New Assessment" dialog window.
*   **`ui/`**: Contains `.ui` files (Qt Designer files) defining the layout of the application (`Advocacy.ui`, `login.ui`, `Create_Prog.ui`).
*   **`port_conn.json`**: Configuration file storing database connection parameters (Host, Port, DB Name, User).
*   **`ppt_var.yaml`**: Mapping configuration for find-and-replace operations in the PowerPoint template.

## Requirements

*   Python 3.x
*   PostgreSQL Database
*   Microsoft PowerPoint (for report generation)

### Python Dependencies

```bash
pip install PyQt5 pandas psycopg[binary] pywin32 PyYAML openpyxl
```

## Configuration

1.  **Database**: Ensure PostgreSQL is running and the schema matches the application's expected tables (`tbl_assmt_upload`, `form_responses`, `tbl_prog_mgmt`, etc.).
2.  **Connection**: Update `port_conn.json` with your database credentials.
3.  **PPT Template**: Place the PowerPoint template in the configured path (as referenced in `backend_eng.py` or selected via the UI).

## Usage

Run the application by executing the main script:

```bash
python main.py
```