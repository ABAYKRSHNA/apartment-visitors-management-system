# Apartment Visitors Management System

A Flask application for recording apartment visitors, issuing entry passes, and
tracking check-ins and check-outs with a MySQL database.

## Setup

1. Install Python and MySQL, then install the Python packages:

   ```powershell
   python -m pip install Flask mysql-connector-python "qrcode[pil]"
   ```

2. Review `avms_db.sql` before running it. It drops and recreates the `avms_db`
   database, then creates the tables and sample data.

3. Configure the application in PowerShell. Use a dedicated MySQL account and
   set its password; do not commit real credentials:

   ```powershell
   $env:FLASK_SECRET_KEY = python -c "import secrets; print(secrets.token_hex(32))"
   $env:DB_HOST = "localhost"
   $env:DB_USER = "your_mysql_user"
   $env:DB_PASSWORD = "your_mysql_password"
   $env:DB_NAME = "avms_db"
   ```

4. Start the application with `python app.py`.

The source includes demo guard accounts for local testing. Replace the demo
authentication and credentials before deploying this application for real use.
