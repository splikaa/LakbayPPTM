# Lakbay Voyage: Staff and Administrator Guide

## 1. Role Hierarchy and Permissions

Role checks are enforced in VBA inside `modRoles.RequirePermission(...)` before any staff query or state change executes. Unauthorized calls are blocked and logged as `ACCESS_DENIED` in `audit_logs.json`.

| Capability | Front Desk Staff | Manager | Administrator |
|---|---|---|---|
| View Inquiry Queue & Full Customer Details | Yes | Yes | Yes |
| Mark Inquiry `IN REVIEW` / `NEED INFORMATION` / Add Internal Notes | Yes | Yes | Yes |
| Approve, Reject (reason required), or Close Inquiries | No | Yes | Yes |
| View Reservation Queue & Guest Information | Yes | Yes | Yes |
| Mark Booking `UNDER REVIEW`, Add Internal Notes, Record Check-In / Check-Out | Yes | Yes | Yes |
| Confirm, Reject (reason required), or Cancel Bookings | No | Yes | Yes |
| Verify Demo Payment References (`PAID` / `FAILED`) | Yes | Yes | Yes |
| Mark Demo Payments `REFUNDED` | No | Yes | Yes |
| View Reports, Revenue Summary & Staff Activity | Shift summary | Yes | Yes |
| View Audit Logs | No | Yes (read-only) | Yes |
| User Account Management (Create, Edit, Assign Roles, Activate/Deactivate) | No | No | Yes |
| System Settings, Reference Catalog, and Manual Backups | No | No | Yes |

## 2. Front Desk Operations (Slide 59)

1. Sign in as Front Desk (`frontdesk` / `Staff@123`).
2. **Inquiry Queue & Notes**: Filter by status or category, search by customer name or reference, read the complete message, add timestamped **Internal Staff Notes** (never visible to customers), mark `IN REVIEW`, or click **Request Info** (`NEED INFORMATION`) to request clarification.
3. **Reservation Queue & Check-In**: Inspect Tour, General, Airline, Maritime, and Hotel bookings; verify traveler details; mark `UNDER REVIEW`; add internal notes; record **Check-In** and **Check-Out** timestamps.
4. **Payment Reference Review**: Switch to **Payment Verification** to review submitted demonstration transaction references and mark them `PAID` or `FAILED` with verification notes.

## 3. Manager Operations (Slide 60)

1. Sign in as Manager (`manager` / `Manager@123`).
2. **Inquiries & Approvals**: Perform all Front Desk inquiry actions plus **Approve**, **Reject** (requires a non-empty rejection reason and confirmation), and **Close Inquiry**.
3. **Reservations & Approvals**: Perform operational verification plus **Confirm Booking**, **Reject** (reason required), and **Cancel Booking**. Booking approval remains strictly separate from payment verification.
4. **Payment Overview**: Verify demo payments (`PAID`, `FAILED`) or mark `REFUNDED`.
5. **Reports & Staff Activity**: View live inquiry/reservation counts, demo paid revenue, pending amounts, and logged staff activity counts. Click **Export TXT & CSV Report** to save files into `lakbay_data/reports/`.
6. **Audit Trail**: Inspect timestamped system events (read-only).

## 4. Administrator Operations (Slide 61)

1. Sign in as Administrator (`admin` / `Admin@123`).
2. **User & Role Management**:
   - Click **+ New User** to create Guest, Front Desk, Manager, or Administrator accounts.
   - Select any existing user to update name, email, contact number, assigned role, active status, or reset password.
   - Built-in safeguards prevent deactivating your own signed-in account or removing/deactivating the last active Administrator.
3. **Settings & Reference Catalog**:
   - Update company contact details, office hours, and default service fee percentage (`settings.json`).
   - View partner Hotels, Flights, and Vessels and add new partner hotel reference entries (`catalog.json`).
4. **Backups and Recovery**:
   - Every write to a JSON data table automatically creates a rolling backup in `lakbay_data/backups/` (retaining the latest 12 snapshots per file).
   - Click **Backup Data Store** on Slide 61 to create a complete timestamped snapshot folder in `lakbay_data/backups/snapshot_YYYYMMDD_HHNNSS_manual_admin/`.

## 5. Desktop PowerPoint Setup Notes

- Macros must be enabled for the presentation (`Enable Content` when opening, or place the presentation folder in PowerPoint **Trust Center > Trusted Locations**).
- On Microsoft 365 installations where **Trust Center > ActiveX Settings** defaults to disabling slide-embedded ActiveX controls, all Lakbay Voyage workflows remain 100% functional via the built-in Lakbay VBA UserForms (`Open Login Form`, `Open Sign Up Form`, and automatic modal fallback on Slides 27, 35, and 38).
- To type directly inside the slide-embedded ActiveX textboxes on Slides 27, 28, 31, 34, 35, and 38, optionally select **Prompt me before enabling all controls with minimal restrictions** under **File > Options > Trust Center > Trust Center Settings > ActiveX Settings**.
