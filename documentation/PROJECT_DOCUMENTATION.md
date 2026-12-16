# Lakbay Voyage: Project Documentation

## 1. Overview

Lakbay Voyage is an extended Microsoft PowerPoint Desktop macro-enabled application (`.pptm`) built with Visual Basic for Applications (VBA). It preserves the original 52-slide customer-facing travel website identity while adding full persistent data storage, role-based authentication and code-level authorization, a complete Hotel booking workflow, a unified Online Payment Portal, Customer Self-Service tracking, and three internal staff/management dashboards (Front Desk Staff, Manager, and Administrator).

## 2. Deliverable File Map

| Path | Description |
|---|---|
| `Lakbay-Voyage.pptm` | Ready-to-run final verified PowerPoint Macro-Enabled Presentation (61 slides, 35 VBA components, 28 original ActiveX shapes preserved). |
| `lakbay_data/` | Local UTF-8 JSON persistent data store (`users.json`, `inquiries.json`, `reservations.json`, `payments.json`, `audit_logs.json`, `settings.json`, `catalog.json`), rolling `backups/`, and exported `reports/`. |
| `working/Lakbay-Voyage_final.pptm` | Final versioned working build (identical to root `Lakbay-Voyage.pptm`). |
| `backups/Lakbay-Voyage_original.pptm` | Read-only untouched backup byte-identical to `source/Lakbay-Voyage.pptm`. |
| `source/Lakbay-Voyage.pptm` | Original primary source presentation (untouched). |
| `reference/userformDemo.pptm` | Reference role-dashboard layout deck (untouched). |
| `exports/vba_src/` | Exported standard `.bas` modules (23), form `.vba` sources (6), native `.frm`/`.frx` binaries (`forms_exported/`), slide handlers (`slides/`), and `modVbeBootstrap.bas`. |
| `exports/original_vba/` | Extracted VBA stubs from the untouched original `vbaProject.bin`. |
| `documentation/` | Project Documentation, User Guide, Administrator Guide, Testing Report, Change Log, and Known Limitations. |

## 3. System Architecture

### 3.1 Slide Map (61 Slides, Tagged via `LV_PAGE`)

- **Slides 1 to 3**: Simulated Google Search entry sequence (`S1 -> S2 -> S3 -> S5`). Preserved untouched.
- **Slides 4 to 8**: Site Map (`S4`) and multi-section Homepage (`S5` to `S8`). All dead links repaired.
- **Slides 9 to 10**: Domestic and International Destinations.
- **Slides 11 to 26**: 12 Tour Packages catalog (4 listing slides + 12 detail slides). All card targets repaired and linked to `BookPkg_*` selection macros.
- **Slide 27**: Tour Package Booking Form (`Slide20`). Preserves original ActiveX fields, adds interactive Travel Date & Package picker shapes, and routes to Unified Review (`S56`).
- **Slides 28 to 34**: Registration (`S28` / `Slide43`), Account Registered (`S29`), Incomplete Registration (`S30`), Login (`S31` / `Slide46`), Login Successful (`S32`), Unable to Log In (`S33`), Reset Password (`S34` / `Slide49`). Supports both direct ActiveX inputs and Lakbay dialog fallback buttons (`Open Sign Up Form`, `Open Login Form`).
- **Slides 35 to 37**: Guest Inquiry (`S35` / `Slide51`) with 5 clickable category pills, dynamic Inquiry Submitted (`S36`), and Incomplete Inquiry (`S37`).
- **Slide 38**: General Booking Reservation (`Slide56`) with interactive Reservation Date, Guest Counter (`-` / `+` / `ScrollBar1`), and Additional Requests.
- **Slides 39 to 44**: Complete interactive Airline Flight Search, Results, Passenger Details, Review, Payment, Confirmation, and Printable Ticket Export.
- **Slides 45 to 50**: Complete interactive Maritime Vessel Search, Results, Passenger Details, Review, Ticket Payment, Confirmation, and Printable Ticket Export.
- **Slides 51 to 52**: About Us and Contact Us.
- **Slides 53 to 55**: New Hotel Inquiry & Search, Partner Hotel Results, and Hotel Reservation Details.
- **Slide 56**: Unified Booking Review (shared by Tour Packages, General Reservations, and Hotels).
- **Slide 57**: Unified Online Payment Portal (reachable from checkout or standalone `Pay Online` via Reservation Reference lookup).
- **Slide 58**: Guest Account & Status Hub (`My Inquiries`, `My Reservations`, `My Profile`).
- **Slide 59**: Front Desk Staff Dashboard (live KPI cards + operational queues).
- **Slide 60**: Manager Dashboard (live KPI cards + inquiry/booking approvals, revenue, reports, read-only audit).
- **Slide 61**: Administrator Dashboard (live KPI cards + user/role management, all queues, audit logs, system settings, catalog, manual backups).

### 3.2 Modular VBA Architecture (35 Components)

- **Core Infrastructure**: `modConstants`, `modUtilities`, `modValidation`, `modReferenceNumbers`, `modDataStorage`, `modAuditLogs`, `modMain`.
- **Security & Routing**: `modRoles`, `modAuthentication`, `modUsers`, `modNavigation`, `modDashboard`.
- **Domain Workflows**: `modGuestInquiry`, `modInquiryManagement`, `modTourPackages`, `modAirline`, `modMaritime`, `modHotels`, `modReservations`, `modReservationManagement`, `modPayments`, `modReports`.
- **QA Harness**: `modQATests`.
- **Lakbay-Styled UserForms (6)**: `frmTravelInput`, `frmMyAccount`, `frmInquiryManager`, `frmReservationManager`, `frmUserManager`, `frmAdminCenter`.
- **Slide Code-Behind Modules (6)**: `Slide20`, `Slide43`, `Slide46`, `Slide49`, `Slide51`, `Slide56`.

### 3.3 Data Persistence Schema (`lakbay_data/`)

All data files are stored as UTF-8 JSON without BOM using `ADODB.Stream` and atomic temp-file replacement, with rolling timestamped backups in `lakbay_data/backups/`:

- `users.json`: `userId`, `fullName`, `email`, `contactNumber`, `username`, `salt`, `passwordHash`, `role`, `isActive`, `isDemoAccount`, `createdAt`, `updatedAt`.
- `inquiries.json`: `inquiryRef`, `guestUserId`, `fullName`, `email`, `contactNumber`, `category`, `subject`, `message`, `status`, `submittedAt`, `updatedAt`, `assignedTo`, `decisionBy`, `decisionAt`, `decisionReason`, `internalNotes[]`.
- `reservations.json`: `reservationRef`, `guestUserId`, `customerName`, `email`, `contactNumber`, `category`, `serviceTitle`, `serviceDetails`, `travelDate`, `returnDate`, `guestCount`, `baseAmount`, `taxesFees`, `discountAmount`, `totalAmount`, `priceBreakdown`, `bookingStatus`, `paymentStatus`, `specialRequests`, `submittedAt`, `updatedAt`, `reviewedBy`, `decisionReason`, `checkInStatus`, `checkedInAt`, `checkedOutAt`, `internalNotes[]`.
- `payments.json`: `paymentRef`, `reservationRef`, `guestUserId`, `customerName`, `category`, `serviceTitle`, `amountDue`, `paymentMethod`, `accountName`, `transactionRef`, `paymentNotes`, `paymentStatus`, `submittedAt`, `verifiedBy`, `verifiedAt`, `verificationNotes`.
- `audit_logs.json`: `auditId`, `timestamp`, `actorUserId`, `actorUsername`, `actorRole`, `action`, `entityType`, `entityId`, `oldValue`, `newValue`, `details`.
- `settings.json` and `catalog.json`: Company configuration, tax rate, and partner hotels/flights/vessels reference lists.

### 3.4 Status Workflows (Strictly Decoupled)

- **Inquiry Status**: `NEW` -> `IN REVIEW` -> (`NEED INFORMATION` -> `IN REVIEW`) -> `APPROVED` / `REJECTED` / `CLOSED`.
- **Reservation Booking Status**: `DRAFT` -> `SUBMITTED` -> `UNDER REVIEW` -> `CONFIRMED` / `REJECTED` / `CANCELLED`.
- **Payment Status (Independent Demo State Machine)**: `UNPAID` -> `PENDING VERIFICATION` -> `PAID` / `FAILED` / `REFUNDED`.
