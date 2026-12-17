# Lakbay Voyage: Role-Based Travel Booking and Management System

A complete, persistent, role-based Travel Booking and Management System built in **Microsoft PowerPoint Desktop (VBA + MSForms)** by extending the customer-facing Lakbay Voyage `.pptm` presentation while preserving all 52 original customer screens, artwork, and 28 ActiveX controls.

## Key Capabilities

- **Four Role-Based Access Levels (`modRoles.bas`)**:
  - **Guest / Customer**: Browse destinations, tour packages, flights, maritime vessels, and hotels; submit inquiries; book travel reservations; submit demonstration payment references (`GCash`, `Maya`, `Bank Transfer`, `Cash`); and track live inquiry/booking/payment status in `My Lakbay Voyage Account`.
  - **Front Desk Staff**: Review inquiry and reservation queues, add private internal staff notes (strictly stripped from customer views), verify booking details, review payment references, and record check-in / check-out status.
  - **Manager**: Approve or reject inquiries and bookings (with confirmation and mandatory rejection reasons), verify payments (`PAID`, `FAILED`, `REFUNDED`), monitor staff activity, and export TXT/CSV operational reports.
  - **Administrator**: Full system governance including user and role management (`CREATE`, `EDIT`, role assignment, activate/deactivate), audit log inspection, reference catalog maintenance, system settings, and manual backups.
- **Persistent Local JSON Data Store (`lakbay_data/`)**: UTF-8 JSON storage (`users.json`, `inquiries.json`, `reservations.json`, `payments.json`, `audit_logs.json`, `catalog.json`, `settings.json`) with atomic writes and rolling timestamped backups.
- **Kiosk Slide Show Lock & Session-Aware Navbar**: Prevents accidental mouse-wheel slide jumping on app slides (`ShowType = 3`, `AdvanceOnClick = False` across Slides 4 to 61, while Slides 1 to 3 support click-to-slide) and dynamically updates the top-right navigation pills across all 58 site slides between `Login` / `Sign Up` and role-specific portal buttons (`My Account`, `Front Desk`, `Manager`, `Admin`) + `Log Out`.
- **Non-Movable Aligned MSForms, Searchable Lists, & Date Picker**: 7 Lakbay-styled UserForms centered on screen with `SC_MOVE` and `SC_SIZE` disabled, flat gold borders, vertical-middle text alignment, searchable alphabetically sorted airport (34) / seaport (28) / hotel selectors, clickable `frmDatePicker` blocking past dates, login-required booking gates, and reliable modal opening across all form slides.

---

## Visual Proof (Captured Live from `Lakbay-Voyage.pptm` on PowerPoint Desktop)

### 1. Customer Experience & Browsing

| Homepage (Slide 5) | International Destinations (Slide 10) |
|---|---|
| ![Homepage](documentation/screenshots/01_homepage.png) | ![Destinations](documentation/screenshots/02_destinations_international.png) |

| Tour Packages (Slide 12) | Hotel Inquiry & Search (Slide 53) |
|---|---|
| ![Tour Packages](documentation/screenshots/03_tour_packages.png) | ![Hotel Search](documentation/screenshots/06_hotel_search.png) |

### 2. Unified Interactive Forms (Locked & Aligned MSForms)

| Tour Package Booking Modal (Date + Package Dropdown) | Guest Inquiry Modal (Category Dropdown) |
|---|---|
| ![Tour Package Booking Modal](documentation/screenshots/04_tour_booking_modal.png) | ![Guest Inquiry Modal](documentation/screenshots/05_guest_inquiry_modal.png) |

### 3. Online Payment, Guest Tracking & Staff Privacy

| Online Payment Portal (Slide 57) | Guest Account & Status Hub (Slide 58) |
|---|---|
| ![Payment Portal](documentation/screenshots/07_payment_portal.png) | ![Guest Account Hub](documentation/screenshots/08_guest_account_hub.png) |

| My Account Modal (Live Approved Status, Notes Hidden) | Staff Inquiry Console (Private Internal Notes Visible) |
|---|---|
| ![Guest My Account Modal](documentation/screenshots/09_guest_my_account_modal.png) | ![Staff Inquiry Console](documentation/screenshots/13_staff_inquiry_console.png) |

### 4. Role Dashboards & Administrative Consoles

| Front Desk Dashboard (Slide 59) | Manager Dashboard (Slide 60) |
|---|---|
| ![Front Desk Dashboard](documentation/screenshots/10_front_desk_dashboard.png) | ![Manager Dashboard](documentation/screenshots/11_manager_dashboard.png) |

| Administrator Dashboard (Slide 61) | Reservations & Payments Console |
|---|---|
| ![Admin Dashboard](documentation/screenshots/12_admin_dashboard.png) | ![Reservations Console](documentation/screenshots/14_reservation_console.png) |

| User & Role Administration |
|---|
| ![User & Role Admin](documentation/screenshots/15_user_role_admin.png) |

---

## Quick Start (Microsoft PowerPoint Desktop on Windows)

1. Clone this repository and keep the `lakbay_data` folder in the same directory as `Lakbay-Voyage.pptm`.
2. Open `Lakbay-Voyage.pptm` in **Microsoft PowerPoint Desktop on Windows**.
3. Click **Enable Content** on the security bar if prompted so VBA macros are active.
4. Press `F5` (or `Shift + F5` on Slide 5) to launch Kiosk Slide Show mode. Press `Esc` anytime to exit.

### Demonstration Accounts

| Role | Username | Password | Dashboard |
|---|---|---|---|
| Guest / Customer | `juan.dela` | `Guest@123` | Slide 58: `My Lakbay Voyage Account` |
| Front Desk Staff | `frontdesk` | `Staff@123` | Slide 59: `Front Desk Staff Dashboard` |
| Manager | `manager` | `Manager@123` | Slide 60: `Manager Dashboard` |
| Administrator | `admin` | `Admin@123` | Slide 61: `Administrator Dashboard` |

---

## Repository Structure

| Path | Contents |
|---|---|
| `Lakbay-Voyage.pptm` | Verified deliverable presentation (61 slides, 39 VBA components, 28 preserved ActiveX shapes). |
| `vba_separated/` | All 39 VBA components separated by VBE folder: `Class_Modules/` (2 `.cls`), `Forms/` (7 `.frm`/`.frx` + `code_only/` `.vba`), `Modules/` (24 `.bas`), and `Slides/` (6 `.vba`). |
| `exports/vba_src/` | Automated VBE bootstrap source tree: 2 `.cls` classes, 24 `.bas` modules, 7 `.vba` UserForm sources, 7 native `.frm`/`.frx` binaries (`forms_exported/`), and 6 slide handlers. |
| `exports/original_vba/` | Extracted stubs from the original untouched source presentation. |
| `lakbay_data/` | Sample UTF-8 JSON persistence files and exported TXT/CSV/QA test reports. |
| `documentation/` | Full architecture docs, User Guide, Administrator Guide, Testing Report, Change Log, Known Limitations, and `screenshots/`. |
| `source/` & `backups/` | Untouched original customer `.pptm` source and identical SHA-256 backup. |
| `reference/` | Reference feature specification (`required-features.png`) and UI reference (`userformDemo.pptm`). |

## Verification Summary

- **VBE Compilation**: Clean compile (`0` errors) across all 39 VBA components.
- **Desktop PowerPoint Acceptance Suite**: `43 PASSED | 0 FAILED` covering registration, login, guest inquiries, login-required booking gates, searchable airport/seaport/hotel selectors, calendar date validation, all 5 reservation categories, payment verification, strict status decoupling, role permission blocks, staff internal notes privacy, audit logging, TXT/CSV report generation, HWND move/resize locks, hidden ActiveX modal fallback (`UI-09`), and close/reopen persistence ([Testing Report](documentation/TESTING_REPORT.md)).
