# Result portal

1. Install Python 3.10+ and LibreOffice.
2. `pip install -r requirements.txt`
3. Set the admin password:
   - Windows (Command Prompt): `set ADMIN_PASSWORD=choose-a-long-password`
   - Linux/Mac: `export ADMIN_PASSWORD=choose-a-long-password`
4. `python app.py`

- Admin: http://localhost:8000/admin/login (username `admin`)
- Student: http://localhost:8000/student/login

Upload the Excel file first, then the Word file.

Going online: put it behind a web server with HTTPS, set `HTTPS=1` and a fixed `SECRET_KEY`.
The login lockout counts by IP address, so behind a proxy configure the real client IP (Werkzeug ProxyFix).
The `data` folder holds student records: keep it private and back it up.
