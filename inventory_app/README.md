# Library Inventory Demo

Compact Flask academic demo for library fund inventory by storage zone.

## Stack

- Flask
- Flask-SQLAlchemy
- Flask-Login
- SQLite
- Jinja templates
- Bootstrap
- Vanilla JavaScript

## What It Demonstrates

- Login and registration
- Readable academic role labels
- Catalog browsing with copy-level availability
- Five fixed storage zones
- Copy rent/return demo flow
- Inventory session creation with a responsible employee
- RFID/manual scan workflow
- `found`, `missing`, `misplaced`, `unknown`, and `rented_out` results
- Duplicate scan prevention inside a session
- Session completion with automatic missing/rented-out results
- Inspection results and compact reports
- CSV export and printable HTML reports

## Demo Accounts

- Temporary first administrator login: `admin / admin`

After the first administrator login, the app requires a password change. That new password is stored in the database and becomes the password used for all future admin logins.

Public registration is available for:

- `librarian` users
- `inspector` users

## How To Run

1. Open a terminal in `inventory_app`.
2. Activate the virtual environment if needed.
3. Run:

```powershell
.\venv\Scripts\python.exe app.py
```

4. Open the local Flask URL shown in the terminal.

If you already have Python and dependencies available globally, `python app.py` also works.

## Demo Data Notes

On startup the app ensures:

- 5 storage zones
- 3 roles
- the seeded `admin` user
- seeded bibliographic records and copies
- easy-to-read RFID patterns like `RFID-Z1-B01-C01`
- at least one rented copy
- at least one overdue rented copy

The scan page also shows session-aware quick RFID buttons for:

- a matching RFID for the selected zone
- a misplaced RFID from another zone
- a rented copy
- an unknown RFID example

Manual examples you can type:

- `RFID-Z1-B01-C01`
- `RFID-Z2-B01-C01`
- `RFID-UNKNOWN-DEMO`

## To Reset Demo DB

Use this safe reset flow for a fresh academic demo:

1. Stop the Flask app.
2. Rename or delete `instance/inventory.db`.
3. Run `python app.py` or `.\venv\Scripts\python.exe app.py`.
4. The app recreates tables and seeds the demo data again.

## Demo Checklist

1. Login as `admin / admin`.
2. Set a permanent administrator password when prompted.
3. Open the catalog at `/books`.
4. Confirm books show availability counts.
5. Open a book detail page.
6. Rent a copy.
7. Return or retrieve a copy back to stock.
8. Open `/inventory-sessions`.
9. Create an inventory session for `Zone 1`.
10. Select a responsible employee.
11. Scan a correct Zone 1 RFID.
12. Scan an RFID from another zone.
13. Scan an unknown RFID.
14. Try scanning the same RFID again to confirm duplicate handling.
15. Complete the session.
16. Open the session detail page.
17. Confirm the grouped results show `found`, `missing`, `misplaced`, `unknown`, and `rented_out` when applicable.
18. Open `/inspection-results`.
19. Open `/reports`.
20. Export session results as CSV.
21. Open a printable report view.

## Known Limitations

- Demo system, not production-ready
- No real RFID hardware integration
- Manual RFID input is used for demonstration
- SQLite is used for local/demo storage
- PDF/XLSX export is simplified to CSV and printable HTML
- Rental/overdue logic is included mainly so borrowed copies are not treated as missing
- Most logic remains in `app.py` for a compact academic demo structure
