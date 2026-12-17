# Lakbay Voyage: Testing Report

## 1. Test Environment

- **Host OS**: Windows
- **Microsoft PowerPoint Desktop**: Version `16.0` (Microsoft 365 ProPlus Retail, 64-bit / x64)
- **Tested Deliverable**: `working/Lakbay-Voyage_working.pptm` (deployed to root `Lakbay-Voyage.pptm`)
- **Test Execution Date**: 2026-12-17 17:00:59 (Version 2.1.2 Hidden ActiveX Modal Fix & Cebu Pier 1 Release)
- **VBE Compilation Check**: `Debug > Compile VBAProject` executed cleanly across all 39 VBA components (`Enabled = False`, 0 compile errors).
- **Package Integrity Check**: 61 slides, `HasVBProject = True`, `VBComponents = 39` (23 `.bas`, 2 `.cls`, 7 UserForms, 6 slide handlers, plus `ThisPresentation`), `ActiveX shapes preserved = 28`, Kiosk lock verified (`ShowType = 3`, `<p:kiosk/>`, Slides 1 to 3 `AdvanceOnClick = True` with `lvIntroSlideClick`, Slides 4 to 61 `AdvanceOnClick = False`), all 7 UserForms move/resize locked and visually inspected.

## 2. Automated Live Desktop PowerPoint Acceptance Test Matrix

All 43 tests below executed directly inside Microsoft PowerPoint Desktop (`modQATests.RunFullAcceptanceTestSuiteSub`):

| ID | Test Case | Status | Observed Evidence |
|---|---|---|---|
| CUST-01 | Register Customer Account | PASS | Created `qa_guest_000511` (`LV-USR-0005`, role `GUEST`) |
| CUST-02 | Login as Guest | PASS | Authenticated session with role `GUEST` |
| CUST-03 | Submit Guest Inquiry (`Status = NEW`) | PASS | Generated `LV-INQ-2026-0001` |
| CUST-04 | Verify Inquiry Persisted on Disk | PASS | Reloaded `LV-INQ-2026-0001` from `inquiries.json` |
| CUST-05 | Submit Tour Package Reservation | PASS | Generated `LV-RES-2026-0001` (`Boracay Sunset Escape`) |
| CUST-06 | Submit Airline, Maritime & Hotel Reservations | PASS | Generated `LV-RES-2026-0002`, `LV-RES-2026-0003`, `LV-RES-2026-0004` |
| CUST-07 | Submit Demo Payment Reference | PASS | Generated `LV-PAY-2026-0001` (`GCash`, `PENDING VERIFICATION`) |
| CUST-08 | Booking Status Separate from Payment Status | PASS | `Booking = SUBMITTED`, `Payment = PENDING VERIFICATION` |
| SEC-01 | Guest Blocked from Inquiry Approval in VBA | PASS | Blocked by `modRoles` and logged `ACCESS_DENIED` |
| SEC-02 | Guest Blocked from User Management in VBA | PASS | Blocked by `modRoles` and logged `ACCESS_DENIED` |
| FD-01 | Login as Front Desk Staff | PASS | Authenticated `frontdesk` (`Role = FRONT_DESK`) |
| FD-02 | Customer Inquiry Appears in Front Desk Queue | PASS | Matched `LV-INQ-2026-0001` (`Matched = 1`) |
| FD-03 | Front Desk Adds Internal Staff Note | PASS | Appended note to `internalNotes[]` in `inquiries.json` |
| FD-04 | Front Desk Updates Inquiry to `IN REVIEW` | PASS | Updated status to `IN REVIEW` and persisted |
| FD-05 | Front Desk Blocked from Final Approval & User Mgmt | PASS | Enforced in `modRoles` |
| FD-06 | Front Desk Sees Booking, Marks `UNDER REVIEW` & Check-In | PASS | `Status = UNDER REVIEW`, `checkInStatus = CHECKED IN` |
| MGR-01 | Login as Manager | PASS | Authenticated `manager` (`Role = MANAGER`) |
| MGR-02 | Manager Approves Customer Inquiry | PASS | `LV-INQ-2026-0001` transitioned to `APPROVED` |
| MGR-03 | Manager Confirms Reservation | PASS | `LV-RES-2026-0001` transitioned to `CONFIRMED` |
| MGR-04 | Manager Verifies Payment as `PAID` | PASS | `LV-PAY-2026-0001` transitioned to `PAID` and synced to booking |
| MGR-05 | Manager Generates & Exports Operational Report | PASS | Exported `lakbay_summary_report_*.txt` and `lakbay_reservations_*.csv` |
| MGR-06 | Manager Blocked from User Administration | PASS | Blocked by `modRoles` (`Administrator permission is required.`) |
| ADM-01 | Login as Administrator | PASS | Authenticated `admin` (`Role = ADMIN`) |
| ADM-02 | Admin Creates New Front Desk Staff Account | PASS | Created `LV-USR-0006` (`FRONT_DESK`) |
| ADM-03 | Admin Assigns Role Change (`FRONT_DESK -> MANAGER`) | PASS | Updated `LV-USR-0006` to `MANAGER` |
| ADM-04 | Admin Views Audit Logs & All System Records | PASS | Loaded 28+ audit events, all inquiries, all 4 reservations |
| STAT-01 | Customer Logs Back In | PASS | Authenticated `qa_guest_000511` |
| STAT-02 | Customer Sees `APPROVED` Inquiry & Internal Notes Hidden | PASS | `ApprovedFound = True`, `InternalNotesStripped = True` |
| STAT-03 | Customer Sees `CONFIRMED` Booking & `PAID` Payment | PASS | Verified on `LV-RES-2026-0001` |
| VAL-01 | Reject Invalid Email & Missing Required Fields | PASS | Blocked inquiry creation cleanly |
| VAL-02 | Payment Guard Blocks Raw 16-Digit Card Number | PASS | Rejected `4111222233334444` with safety warning |
| VAL-03 | Reject Past Travel Date & Zero Guests | PASS | Blocked reservation creation cleanly |
| SEC-03 | Logged-Out User Blocked from Creating Reservation in VBA | PASS | Rejected `CreateReservationRecord` with login-required error and logged `BOOKING_BLOCKED` |
| SEC-04 | Logged-Out User Blocked from Payment & Booking UI Gate | PASS | Rejected `SubmitDemoPayment` and `RequireLoginForBooking` while logged out |
| UI-01 | All 7 Lakbay-Styled UserForms Load & Unload Cleanly | PASS | Loaded/unloaded all 7 forms (`frmTravelInput`, `frmDatePicker`, `frmMyAccount`, `frmInquiryManager`, `frmReservationManager`, `frmUserManager`, `frmAdminCenter`) without runtime error |
| UI-02 | Live Dashboard KPI Refresh Populates Admin Slide | PASS | Updated `kpiAdmUsers` shape text to `8 / 8` |
| UI-03 | All 28 Original ActiveX Shapes Preserved | PASS | Confirmed `ActiveXShapes = 28`; `VisibleActiveXActive = False` |
| UI-04 | Dynamic Session-Aware Navbar Sync (Admin, Guest, Logged-Out) | PASS | Verified `Admin = True`, `Guest = True` (`My Account` + `Log Out`), and `LoggedOut = True` (`Login` + `Sign Up`) on Home (`S5`) and Destinations (`S9`) |
| UI-05 | UserForm Move & Resize Lock Active on Live HWND | PASS | Verified `SC_MOVE` and `SC_SIZE` removed (`GetMenuState = -1`) across live UserForms (`11 / 11` rendered views captured and inspected) |
| UI-06 | Calendar Date Picker Blocks Past Dates & Allows Today/Future | PASS | Verified `PastBlocked = True` (`Date - 1` disabled) and `TodayAllowed = True` on `frmDatePicker` |
| UI-07 | Searchable Location Filter & Alphabetical Sorting | PASS | Verified `"manila"`, `"ozamiz"`, `"surigao"` airports, `"caticlan"`, `"davao"`, `"cebu"` (`"Cebu - Pier 1"`) seaports, `"boracay"` hotel destination sorting, and zero `"..."` truncation at `maxLen = 28` |
| UI-08 | Slides 1-3 Click-to-Slide Active & Slides 4-61 Kiosk-Locked | PASS | Verified `IntroSlides = True` (`AdvanceOnClick = True` + `lvIntroSlideClick` on `S1..S3`) and `AppKioskLocked = True` (`ShowType = 3`, `AdvanceOnClick = False` on `S4..S61`) |
| UI-09 | Hidden ActiveX Controls Return `Nothing` | PASS | Verified `GetActiveXControl` returns `Nothing` for hidden OLE controls across `S27`, `S28`, `S31`, `S35`, and `S38` so `frmTravelInput` opens reliably |

## 3. Close-and-Reopen Persistence & Slide Show Regression Tests

| Test | Status | Observed Evidence |
|---|---|---|
| Close PowerPoint completely and reopen in a new process | PASS | `Users = 8`, `Inquiries = 2`, `Reservations = 9`, `Payments = 3`, `AuditLogs = 86` reloaded from disk |
| Kiosk Mode & Intro Slide Click Flow | PASS | Verified `ShowType = 3` (`<p:kiosk/>`), `AdvanceMode = 1`, `S1..S3` click-to-slide enabled, and `AdvanceOnClick = 0` on `S4..S61` |
| Live Kiosk Slide Show Navigation (15 routes) | PASS | Verified `Nav_Home (S5)`, `Nav_SiteMap (S4)`, `Nav_Destinations (S9)`, `Nav_Packages (S11)`, `Nav_Flights (S39)`, `Nav_Vessels (S45)`, `Nav_Hotels (S53)`, `Nav_Reserve (S38)`, `Nav_About (S51)`, `Nav_Contact (S52)`, `Nav_Login (S31)`, `Nav_SignUp (S28)`, `Nav_ResetPwd (S34)`, `Nav_GuestInquiry (S35)`, `Nav_PayOnline (S57)` |
| Visual QA Inspection of New & Modified Slides | PASS | Rendered and visually inspected PNGs for `S27`, `S28`, `S31`, `S34`, `S35`, `S38`, `S39`, `S43`, `S51`, `S52`, and `S53` to `S61` |
| Original Source Integrity Check | PASS | `source/Lakbay-Voyage.pptm` and `backups/Lakbay-Voyage_original.pptm` share identical SHA-256 hash |
| Direct Typing Inside Slide ActiveX TextBoxes (with ActiveX enabled) | NOT TESTED | Host Microsoft 365 policy has `DisableAllActiveX = 1`; direct ActiveX typing requires user enabling ActiveX Settings in Trust Center. Dual-mode UserForm flow is fully tested and operational. |
| Interactive Manual Mouse Click Walkthrough of Modal UserForms | NOT TESTED | Automated harness verified all UserForm Load/Unload lifecycles and all underlying form logic procedures; manual interactive click-through in Slide Show is recommended by the user on presentation day. |
