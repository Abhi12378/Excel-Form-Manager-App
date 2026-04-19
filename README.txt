EXCEL FORM MANAGER
===================

Excel Form Manager is a Windows desktop app that turns an Excel sheet into a simple data-entry form.
It is designed for people who want to fill, edit, search, and manage Excel records without working directly
inside the spreadsheet every time.


WHAT THE APP DOES
-----------------

The app reads the first row of your Excel sheet as headers and automatically builds a form from those columns.
You can then:

  - Add new records
  - Edit existing records
  - Delete records
  - Search records by record number or unique field values
  - Switch between sheets in the same workbook
  - Add new columns from inside the app
  - Remove newly added columns, or clear only one record's value for that column
  - Let the app save changes directly back to Excel

All data stays local on your computer. No internet or cloud account is needed.


MAIN FEATURES
-------------

  - Excel-to-form generation
    Your Excel headers become form fields automatically.

  - Smart field detection
    The app looks at column names and chooses a suitable input type, such as text, number, date,
    dropdown, multiline text, gender, email, or phone.

  - Intelligent header row detection
    The app automatically detects the header row, even if it's not in row 1. It scans the sheet
    and finds the row with the most consistent headers.

  - Auto-detection of identifier columns
    The app recognizes ID-like columns (ID, Code, Serial No, Reference, etc.) and uses them
    to display and search records efficiently.

  - Auto-detection of multiline fields
    Columns with keywords like "Description", "Notes", "Steps", "Address", "Remarks", etc.
    automatically become multiline text areas.

  - Add Column feature
    You can create a new column from inside the app by entering:
      - Column name
      - Excel data type (Text, Number, Date, Boolean)
      - Form input type

    The new column is written to the Excel sheet and appears in the form immediately.

  - Column removal controls
    Newly added columns show an X icon.
    From there you can:
      - Delete the whole column from the workbook
      - Clear only that column for the selected record

  - Search and open record
    You can search by record number or by exact unique column values such as ID, code, email, or other unique fields.
    Press Enter or click the Enter button to open the matching record.
    The app also supports auto-fetching: type an ID in the form and it automatically opens that record.

  - Auto-refresh (File watcher)
    If the Excel file changes outside the app (e.g., modified in Excel), the record list and form
    automatically refresh. Any unsaved edits in the form are protected.

  - Multiple sheets
    You can switch between sheets in the workbook from the sidebar.

  - Backup and restore
    The app automatically creates timestamped backups before every save, edit, or delete operation.
    Up to 40 backups are kept. You can restore the latest backup with one click.

  - Audit trail
    Every action (add record, edit record, delete record, add column, restore backup) is logged
    to a CSV file with timestamps for accountability and tracking changes.

  - Duplicate ID protection
    By default, the app prevents duplicate values in ID columns. An "Allow Duplicate ID" checkbox
    lets you override this when needed.

  - Row formatting preservation
    When adding new records, the app copies formatting, styles, and data validation rules from
    existing rows to maintain visual consistency in Excel.

  - Inventory auto-update (Optional)
    For inventory tracking, the app can automatically calculate remaining quantity based on
    sold/removed quantity and timestamp the update.

  - File locking detection
    If the Excel file is open in Excel, the app detects this and shows a clear error message
    instead of failing silently.

  - External change detection
    Before saving, the app checks if the file was modified externally. If so, it prevents
    data loss by refusing the save operation.

  - Diagnostics panel
    Use the Diagnostics button in the top bar to view runtime environment details,
    startup warnings, active limits, log file location, and watcher state.

  - Large-sheet stability guardrail
    To prevent memory-related crashes, the app loads up to a safe in-memory row cap.
    If the sheet exceeds the cap, the app warns you and logs the event.

  - Production logging
    Operational warnings are written to efm_app.log with file rotation.
    Use this for troubleshooting and release validation.


HOW TO USE THE APP
------------------

1. Open the app.
2. Click Import Excel.
3. Select your .xlsx file.
4. Choose the sheet you want to work with.
5. The app will build the form from the sheet headers.

To add a new record:

  - Click New Record
  - Fill in the form
  - Click Save

To edit a record:

  - Click a record in the list
  - Update the form values
  - Click Save

To delete a record:

  - Select the record
  - Click Delete
  - Confirm the prompt

To search for a record:

  - Type a record number or unique value into the search box
  - Press Enter or click the Enter button
  - The matching record opens in the form

To add a new column:

  - Click Add Column
  - Enter the column name
  - Choose the Excel data type
  - Choose the form input type
  - Click Save


HOW TO USE  (for non-IT users)
───────────────────────────────
  Step 1:  Double-click  ExcelFormManager.exe  to open the app.

  Step 2:  Click  📂 Import Excel  on the left sidebar.
           Pick your Excel file (.xlsx).

  Step 3:  Your form appears automatically with fields
           matching your Excel column headers.

  Step 4:  To ADD a new record:
             Click  ➕ New Record  (top right)
             Fill in the fields
             Click  💾 Save

  Step 5:  To EDIT an existing record:
             Click any record in the list on the left
             The form fills with its data
             Change what you need
             Click  💾 Save

  Step 6:  To DELETE a record:
             Select it from the list
             Click  🗑 Delete
             Confirm the popup

  Step 7:  To switch between sheets/tabs:
             Use the sheet dropdown in the left sidebar


SMART FIELD DETECTION
──────────────────────
  The app reads your column header names and automatically
  picks the right input type:

  Header contains "date", "dob"  →  Date field (DD/MM/YYYY)
  Header contains "gender"       →  Dropdown: Male/Female/Other
  Header contains "phone"        →  Phone number field
  Header contains "email"        →  Email field
  Header contains "status","type"→  Dropdown with existing values
  Header contains "address"      →  Large text area
  Everything else                →  Simple text field


AUTO-REFRESH FEATURE
──────────────────────
  If someone else (or you) edits the Excel file directly in
  Microsoft Excel, the app automatically detects the change
  within 3 seconds and refreshes the record list.
  You'll see "🔄 Auto-refreshed" in the sidebar.

  NOTE: If you have the Excel file open in Microsoft Excel,
  the app cannot save until you close it in Excel first.


SEARCH / FILTER
────────────────
  Use the search box at the top of the records list to
  quickly find any record. It searches all fields.


HOW IT IS BUILT
---------------

This project is built with:

  - Python
  - Tkinter for the desktop interface
  - OpenPyXL for reading and writing Excel files
  - PyInstaller for packaging the app into a Windows build

Dependencies are pinned in requirements.txt to reduce compatibility drift.

The main application logic is in main.py.


PACKAGE / BUILD INFORMATION
---------------------------

To build the app locally on Windows:

  1. Make sure Python is installed.
  2. Open this folder.
  3. Run BUILD_EXE.bat.
  4. Wait for the build to finish.
  5. Launch the app using Run_ExcelFormManager.bat.

The build is set up to produce a folder-based Windows app instead of a single packed EXE, which is usually
more reliable for Windows security prompts.


SAMPLE FILES
------------

The project includes sample Excel data you can use to test the app.
Open the workbook and import it into the app to see how the form is generated.


RELEASE ARTIFACTS
-----------------

  - RELEASE_CHECKLIST.txt
    Release gate checklist for validation and rollback handling.

  - SMOKE_TEST_PLAN.txt
    Quick test workflow to validate core app behavior after code changes.

  - preflight_check.py / PRE_RELEASE_CHECK.bat
    Automated pre-release gate that checks:
      - Python version compatibility
      - Installed dependency versions against requirements.txt
      - main.py parse validity
      - Writable app directory/log paths

    Run this before packaging:
      PRE_RELEASE_CHECK.bat


BEST PRACTICES
--------------

  - Keep headers in row 1.
  - Avoid blank rows inside your data block.
  - Use unique values for ID or code columns if you want fast direct search.
  - Save your Excel file as .xlsx.
  - Close the workbook in Microsoft Excel before saving from the app.


TROUBLESHOOTING
---------------

If the app does not save:

  - Close the Excel file in Microsoft Excel first.

If a record does not appear in search:

  - Check whether the search value matches the record number or a unique field.

If a column is missing:

  - Make sure the sheet has headers in row 1.

If Windows shows a safety warning:

  - That is a normal Windows trust check for unsigned apps.
  - Running the launcher from this project folder is the intended way to open it locally.


PROJECT SUMMARY
---------------

Excel Form Manager is a simple Excel data management tool for non-technical users.
It turns spreadsheet columns into easy form inputs, supports record search and editing, and lets you manage
sheet structure without leaving the app.


ADVANCED FEATURES
-----------------

BACKUP AND RESTORE
  The app automatically creates a timestamped backup before every major operation:
    - Before saving a new or edited record
    - Before adding a column
    - Before deleting a record
  
  Backups are stored in a folder named "efm_backups" next to your Excel file.
  The app keeps up to 40 recent backups for each operation type.
  
  To restore a backup:
    - Click  ↩ Restore Backup  (top right)
    - Confirm the dialog
    - The latest backup will replace your current workbook
  
  Backup files are timestamped so you can manually restore older versions if needed.

AUDIT TRAIL / ACTIVITY LOG
  Every action in the app is logged to a CSV file (Excel filename + ".efm_audit.csv").
  The audit log tracks:
    - Date and time of each action
    - Which Excel file and sheet was affected
    - What action was performed (save, edit, delete, add column, restore)
  
  This is useful for:
    - Tracking who made what changes
    - Auditing compliance in regulated environments
    - Understanding the history of your data

DUPLICATE ID PROTECTION
  By default, if your Excel has an ID column, the app prevents saving duplicate IDs.
  
  To override this behavior:
    - Check the  "Allow Duplicate ID"  checkbox (top right header area)
    - Now you can save records with duplicate IDs
    - When enabled, every save creates a new record instead of editing an existing one
  
  Uncheck the box to restore duplicate ID prevention.

AUTO-FETCH RECORDS BY ID
  If your Excel has an ID column (ID, Code, Reference, Serial No, etc.):
    - Type an ID value into the ID form field
    - The app automatically fetches and opens that record
    - No need to click search or use the list
  
  This is fast for users who work with specific record IDs.

INVENTORY TRACKING (Auto-update)
  If your spreadsheet tracks inventory with columns like:
    - "Quantity Sold" or "Items Out"
    - "Remaining" or "Available Stock"
    - "Updated At" or "Last Updated"
  
  The app can automatically:
    - Calculate remaining quantity based on sold quantity
    - Prevent the remaining quantity from going negative
    - Timestamp the update automatically
  
  This helps you track stock movement without manual calculations.

METADATA STORAGE
  The app stores metadata about your spreadsheet in two files:
  
  filename.xlsx.efm_meta.json
    - Tracks which columns you added from the app
    - Remembers custom form input types for columns
    - Persists this data across sessions
  
  filename.xlsx.efm_schema.json
    - Allows you to define custom rules per column
    - Advanced users can edit this file directly to set validation rules

KEYBOARD SHORTCUTS AND TIPS
  
  Search box:
    - Type a record number (e.g., "5") to jump to that record by position
    - Type an ID value to find by unique identifier
    - Press Enter or click the ↩ button to search
  
  Form fields:
    - Press Tab to move to the next field
    - For multiline fields, Ctrl+Enter to go to the next field
  
  Record list:
    - Click any record to open it in the form
    - Use arrow keys to navigate after selecting a record
  
  Dropdown fields:
    - Click to see available options
    - Or start typing to filter options

PERFORMANCE NOTES
  
  The app is optimized to handle:
    - Up to 3,000 records in the list view
    - Multiple sheets in the same workbook
    - Auto-refresh every 2.5 seconds without lag
  
  For very large Excel files (10,000+ rows):
    - Consider splitting into multiple sheets
    - Archive old records to a separate workbook
  
  Backups and audit logs will grow over time.
  Periodically clean up old backup files from the "efm_backups" folder if needed.
