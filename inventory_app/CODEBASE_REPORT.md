# Codebase Report

Date: 2026-05-19

This report is based on the current source code in `inventory_app/`, the checked-in SQLite database at `inventory_app/instance/inventory.db`, the template set in `inventory_app/templates/`, and non-destructive Flask test-client checks performed on 2026-05-19.

## Executive Summary

The codebase is a compact Flask inventory demo centered on a single large application file, `app.py`. In its current state it provides:

- Role-based authentication for `admin`, `librarian`, and `inspector`
- A first-login admin password setup flow using temporary `admin / admin` credentials
- Catalog browsing with copy-level circulation state
- Inventory session creation, RFID scanning, discrepancy recording, and session completion logic
- Printable and downloadable reporting in HTML, XLSX, PDF, and CSV formats
- Admin tooling for users, zones, and activity logs

The application is demonstrably functional as a demo system today. The biggest technical concerns are still structural rather than feature-level: nearly all behavior lives in one file of about 4,528 lines, there is no first-party automated test suite, and the repository includes runtime artifacts such as a checked-in virtual environment, database, and log file.

## Project Footprint

- Main backend file: `inventory_app/app.py`
- Main template directory: `inventory_app/templates/`
- Python dependencies: `Flask`, `Flask-SQLAlchemy`, `Flask-Login`, `Werkzeug`, `openpyxl`, `reportlab`
- SQLAlchemy model count: 8
- Flask route count: 43
- HTML template count: 20

Notable checked-in runtime artifacts:

- `inventory_app/instance/inventory.db`
- `inventory_app/app.log`
- `inventory_app/venv/`

Those artifacts make the repository easy to run locally, but they also blur the line between source code and mutable runtime state.

## Architecture Snapshot

### Backend

- Framework: Flask
- Authentication/session handling: Flask-Login
- ORM/database layer: Flask-SQLAlchemy with SQLAlchemy
- Database: SQLite
- Export libraries:
  - `openpyxl` for XLSX generation
  - `reportlab` for PDF generation

### Frontend

- Server-rendered Jinja templates
- Bootstrap 5 loaded from CDN
- Small amounts of inline JavaScript, mainly for inventory scan workflow behavior

### Initialization Pattern

The app initializes lazily through `@app.before_request`:

- `ensure_schema()` creates tables and applies small column-level upgrades with `ALTER TABLE`
- `ensure_roles()` creates the three core roles
- `ensure_admin_user()` seeds the primary admin if none exists
- `sync_primary_admin_password_change_requirement()` aligns the admin password-change flag with the temporary seeded password state
- `seed_demo_data()` ensures default zones, catalog data, and demo circulation examples
- `normalize_existing_data()` cleans up persisted data assumptions

There is no migration framework such as Flask-Migrate. Schema evolution is handled manually in code.

## Data Model

The current SQLAlchemy models are:

- `Role`
  - Stores the role name such as `admin`, `librarian`, or `inspector`

- `User`
  - Stores username, email, password hash, active flag, and `password_change_required`
  - Links to `Role`

- `BibliographicRecord`
  - Stores book-level catalog metadata

- `StorageZone`
  - Stores inventory zones

- `Copy`
  - Stores physical copy data including RFID, zone, status, borrower, and return timing

- `InventorySession`
  - Stores inventory runs by zone or all-zones scope
  - Links to a responsible user

- `InspectionResult`
  - Stores scan outcomes and completion-generated results such as `missing`, `misplaced`, `unknown`, and `rented_out`

- `ActivityLog`
  - Stores audit trail data including actor snapshot, action, entity reference, IP, user agent, and timestamp

- `Report`
  - Stores lightweight report metadata only
  - It is not currently used as a backing store for the live XLSX/PDF exports

## Feature Inventory

### 1. Authentication and Access Control

Implemented now:

- Public login page
- Public registration page for `librarian` and `inspector`
- Role-aware route guards
- Inactive-account handling
- Password policy enforcement
- CSRF protection on unsafe requests

New admin setup behavior:

- If environment variables for admin credentials are not fully configured, the app seeds temporary `admin / admin`
- On the first successful admin login with that temporary password, the user is redirected to `/admin/password/change`
- The new password becomes the stored password hash in the database
- While `password_change_required` is true, the admin is blocked from the rest of the app and can access only:
  - `/admin/password/change`
  - `/logout`
  - static assets

Password policy behavior:

- Minimum length: 8
- Obvious passwords such as `admin` are rejected for normal password submissions
- Admin password reset flows clear the `password_change_required` flag

### 2. Catalog and Circulation

Implemented:

- Paginated catalog browsing
- Search by title, author, or ISBN
- Book detail page with copy breakdown
- Copy rent flow
- Copy return flow
- Copy retrieval back into stock

Copy state is stored directly on `Copy`, not in a separate loan table. This keeps the demo compact but mixes circulation state into the inventory entity.

### 3. Inventory Sessions and RFID Workflow

Implemented:

- Session listing
- Session creation
- Single-zone and all-zones scan scope
- Responsible employee assignment
- Duplicate active-session prevention
- Session detail summaries
- Scan page with sample RFID shortcuts
- JSON scan API
- Duplicate-scan prevention inside a session
- Session completion that synthesizes missing and rented-out results for expected but unscanned copies

Result statuses in active use:

- `found`
- `misplaced`
- `missing`
- `rented_out`
- `unknown`

### 4. Reporting and Exports

Implemented and verified:

- `GET /reports`
  - Operational dashboard page with recent sessions, discrepancy list, zone counts, and supporting circulation view

- `GET /export/session/<id>/xlsx`
  - Live XLSX export for a single session

- `GET /export/session/<id>/pdf`
  - Live PDF export for a single session

- `GET /export/all/xlsx`
  - Live XLSX export across inventory results

- `GET /export/all/pdf`
  - Live PDF export across inventory results

- `GET /reports/generate/summary`
  - Redirects to the all-results PDF export

- `GET /reports/generate/losses`
  - Printable HTML discrepancy report

- `GET /reports/generate/losses/pdf`
  - Alias of the printable discrepancy HTML view, not a separate binary PDF generator

- `GET /reports/rfid/<zone>`
  - Printable zone inventory HTML report

Partially implemented:

- `GET /reports/download/<id>`
  - Uses the `Report` table only as metadata
  - It does not retrieve stored files and instead redirects users back to the live export flow

### 5. Administration

Implemented:

- Admin overview dashboard
- User listing
- User creation
- User editing
- User activation and deactivation
- User password reset
- Guard rails against removing or deactivating the last active admin
- Zone listing
- Zone creation
- Zone editing
- Zone deletion for empty zones only
- Activity log listing with filters and pagination
- Activity log CSV export
- Activity log statistics page

This is materially more capable than a read-only admin screen. The main remaining limitation is that file-backed report storage is still not implemented.

### 6. Audit and Safety Mechanisms

Implemented:

- Database-backed audit logging through `ActivityLog`
- CSRF validation on `POST`, `PUT`, `PATCH`, and `DELETE`
- Validation logging and password-policy logging
- Security-sensitive action logging such as logins, logouts, admin actions, scans, exports, and CSRF failures

There is also a checked-in `app.log`, but the more important operational audit mechanism in the application logic is the database-backed `ActivityLog` model.

## Current Persisted Database Snapshot

The current checked-in database state on 2026-05-19 is:

- Roles: 3
- Users: 8
- Bibliographic records: 50
- Storage zones: 6
- Copies: 250
- Inventory sessions: 12
- Inspection results: 1,210
- Activity log rows: 127
- Report rows: 0

Current user mix:

- 1 `admin`
- 3 `librarian`
- 4 `inspector`

Current zone names:

- `Zone 1`
- `Zone 2`
- `Zone 3`
- `Zone 4`
- `Zone 5`
- `New zone`

Important note:

- The code seeds 5 default zones, but the persisted database now contains a sixth zone created through the admin UI
- The database is not in a fresh-start state; it reflects prior interactive usage

Current copy status mix:

- `available`: 248
- `rented`: 2

Current inspection result mix:

- `found`: 39
- `misplaced`: 2
- `missing`: 1,124
- `rented_out`: 37
- `unknown`: 8

Current session mix:

- `completed`: 12
- `active`: 0

Current session scope mix:

- `single_zone`: 9
- `all_zones`: 3

Primary admin state right now:

- Username: `admin`
- Active: `True`
- `password_change_required`: `True`

That means the seeded admin account is currently in the forced password-setup state.

## Seeding and Demo Behavior

What startup actively ensures:

- Schema exists
- Core roles exist
- Primary admin exists
- Password-change requirement is synced for the temporary seeded admin password
- Default zones exist
- Compact catalog exists
- Demo circulation examples exist
- Existing persisted data is normalized

What startup does not currently call:

- `ensure_large_test_dataset()`
- `ensure_zone_status_variety()`
- `ensure_seeded_demo_sessions()`

Those functions are present in `app.py` but are dormant in the current initialization path.

Practical implication:

- Inventory sessions and most inspection results in the checked-in database come from prior usage, not from automatic startup seeding

## Verified Runtime Behavior

Using Flask's local test client on 2026-05-19:

Public pages:

- `GET /` returned `200`
- `GET /login` returned `200`
- `GET /register` returned `200`

Verified with a non-admin inventory staff session:

- `GET /books` returned `200`
- `GET /inventory-sessions` returned `200`
- `GET /inspection-results` returned `200`
- `GET /reports` returned `200`
- `GET /api/check_rfid/RFID-Z1-B01-C01` returned `200` with JSON
- `GET /export/all/xlsx` returned `200` with XLSX content type and attachment headers
- `GET /export/all/pdf` returned `200` with PDF content type and attachment headers
- `GET /reports/generate/losses` returned `200` as printable HTML
- `GET /reports/rfid/Zone 1` returned `200` as printable HTML
- `GET /admin` returned `302` to `/books` for a non-admin user

Verified with the current primary admin session:

- `GET /books`, `/inventory-sessions`, `/reports`, `/admin`, `/admin/logs`, `/export/all/xlsx`, and `/export/all/pdf` all redirected to `/admin/password/change`
- `GET /admin/password/change` returned `200`

This confirms that the new forced admin password flow is active in the current database state.

## Strengths

- End-to-end demo workflow is coherent and usable
- Role-based access control is applied consistently
- Admin tooling is substantially implemented, not just stubbed
- Reporting/export capability is stronger than a simple placeholder implementation
- Activity logging and CSRF protection are present
- Inventory completion logic derives meaningful missing and rented-out outcomes instead of only storing raw scans

## Current Risks and Technical Debt

### High-impact structural issues

- Almost all application logic lives in a single `app.py` file of about 4.5k lines
- There is no first-party automated test suite in the repository outside dependencies
- The repo includes mutable runtime artifacts such as the SQLite DB, log file, and checked-in virtual environment

### Security and deployment caveats

- The app falls back to a demo `SECRET_KEY` when the environment variable is missing
- The app falls back to demo admin credentials when admin environment variables are missing
- `app.run(debug=True)` is still used in the executable path

### Product/maintenance gaps

- The `Report` model is not connected to actual downloadable report storage
- `generate_losses_pdf` is a printable HTML alias rather than a dedicated PDF pipeline
- Dormant seed/helper functions suggest unfinished or unintegrated paths
- Public registration role labels still show encoding artifacts in `register.html`

## Bottom Line

The current codebase is a working Flask demo for:

- role-based login and admin management
- catalog browsing and copy circulation
- RFID-based inventory sessions
- discrepancy tracking
- activity logging
- live XLSX/PDF/CSV-style exports

It is noticeably more complete than the previous report suggested, especially in admin tooling and export support. The main work remaining is not basic feature coverage, but codebase hardening: modularization, tests, deployment-safe configuration, and cleanup of dormant or partially wired features.
