Consumable Ledger - v3
======================
This is a Flask app that stores consumable ledger entries and groups them by Month & Year.
Features in v3:
 - Add / Edit / Delete entries
 - View records grouped by "Month Year"
 - Print single record as PDF
 - Export monthly records to PDF or Excel
 - Audit log tracking (create/edit/delete/export) with export options

How to run:
1. Create a virtualenv (recommended)
   python -m venv venv
   source venv/bin/activate   # On Windows: venv\Scripts\activate
2. Install dependencies
   pip install -r requirements.txt
3. Run the app
   python app.py
4. Open http://127.0.0.1:5000/ in your browser

Note: This version logs 'System Admin' as the acting user since no login is enabled.
