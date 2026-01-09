# MAIA_VBA_project – Excel VBA Data Processing Tool

MAIA_VBA_project is a production-grade Excel automation tool written in VBA.  
It provides a guided user interface and a dynamic data-processing engine to transform and validate structured Excel datasets in a reliable and repeatable way.

The project was built to replace manual, error-prone spreadsheet workflows with a deterministic process that behaves more like a small application than a traditional macro.

---

## What this tool does

MAIA_VBA_project processes Excel data based on user-selected parameters:

- **Home city**
- **Host city**
- **Index type**

Instead of relying on fixed column positions, the macro dynamically detects and maps the required columns at runtime. This makes the tool robust against changing report layouts, reordered columns, and different data exports.

Based on the selected configuration, the project applies business rules and produces consistent, structured output in the worksheet.

---

## User Interface

The application uses a custom Excel form (`frmInputs`) that guides the user through the workflow.

The form allows the user to:
- Select home city  
- Select host city  
- Select index type  
- Start or cancel processing  

This prevents invalid input combinations and makes the tool usable by non-technical users.

---

## How the processing works

When the user runs macro, it performs the following steps:

1. Reads the selected parameters from the input form  
2. Scans the worksheet to locate required columns dynamically  
3. Maps the correct data fields for the chosen city and index  
4. Applies conditional business logic  
5. Writes the processed results back into the worksheet  

Because columns are detected dynamically, the tool continues to work even when:
- Columns are reordered  
- New columns are added  
- Data comes from different export formats  

---

## Architecture

The project is structured like a small application:

- **Module1.bas**  
  Contains the main workflow, data mapping, and processing logic  

- **frmInputs.frm / frmInputs.frx**  
  Define the graphical user interface used to collect user input  

- **MAIA project AHoron.xlsm**  
  The Excel workbook that hosts the VBA code and UI at runtime  

The exported `.bas` and `.frm` files are the source of truth for version control.

---

## How to run

1. Open `MAIA project AHoron.xlsm` in Microsoft Excel  
2. Enable macros when prompted  
3. Follow the instruction in Start sheet 
4. Click the button to run the macro
5. Select home city, host city, and index type  
6. Run the process  

No external dependencies are required.
