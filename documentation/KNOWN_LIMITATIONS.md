# Lakbay Voyage: Known Limitations and Architectural Notes

## 1. Single-Computer Demonstration Storage (Not Multi-User Production)

- **Limitation**: Lakbay Voyage persists data in local UTF-8 JSON files inside `<PresentationFolder>\lakbay_data\`. This architecture is reliable for a single-computer classroom or capstone demonstration, but it does **not** support concurrent multi-computer editing, row-level locking, or real-time synchronization across separate staff workstations.
- **Recommended Production Path**: If multiple Front Desk, Manager, and Administrator staff need simultaneous live access from separate machines, migrate the data layer to a shared client-server backend (for example, a REST API backed by PostgreSQL, SQL Server, or Supabase) with a web frontend rather than standalone PowerPoint files.

## 2. Classroom-Demonstration Credential Handling

- **Limitation**: Passwords are stored using a salted iterative pure-VBA demonstration hash (`DEMO$...`) rather than plaintext, so no raw passwords appear in `users.json`. However, pure VBA does not provide a production-grade memory-hard cryptographic KDF (such as Argon2id or bcrypt), and local files on a shared PC can be inspected by anyone with local filesystem access.
- **Notice**: Demo credentials (`admin/Admin@123`, `manager/Manager@123`, `frontdesk/Staff@123`, `juan.dela/Guest@123`) are clearly marked as demonstration accounts.

## 3. Simulated Payment Processing Only

- **Limitation**: Payment workflows (`GCash`, `Maya`, `Bank Transfer`, `Cash`) simulate reference capture and staff verification only. No real payment gateway API is called, and no real funds are moved.
- **Safety Enforcement**: The application never collects credit/debit card numbers, CVVs, banking passwords, e-wallet PINs, or OTPs, and `modValidation.IsValidPaymentReference` actively blocks inputs resembling 13 to 19 digit card numbers.

## 4. Microsoft 365 ActiveX Security Setting (`DisableAllActiveX = 1`)

- **Observed Environment Behavior**: On the test machine (Microsoft 365 Office 16.0 x64), Office's default `ActiveX Settings` policy has `DisableAllActiveX = 1`, which prevents PowerPoint from instantiating slide-embedded ActiveX TextBoxes/CommandButtons on Slides 27, 28, 31, 34, 35, and 38.
- **Built-In Mitigation**: All 28 original ActiveX shapes remain preserved intact in `Lakbay-Voyage.pptm`. Whenever slide ActiveX controls are blocked by Office Trust Center, Lakbay Voyage automatically falls back to its native Lakbay-styled VBA UserForms (`frmTravelInput`, `Open Login Form`, `Open Sign Up Form`), which work with zero ActiveX restriction. If direct typing inside the slide-embedded ActiveX boxes is desired, enable **Prompt me before enabling all controls with minimal restrictions** in **PowerPoint > File > Options > Trust Center > Trust Center Settings > ActiveX Settings**.

## 5. Reference Deck (`reference/userformDemo.pptm`) Format Note

- During Phase 1 inspection, `reference/userformDemo.pptm` was identified as a macro-free `.pptx` file renamed with a `.pptm` extension (0 VBA modules, 0 ActiveX controls). It was used strictly as a functional workflow reference and left untouched.

## 6. Microsoft PowerPoint Desktop Requirement

- VBA macros and MSForms UserForms require **Microsoft PowerPoint Desktop on Windows**. PowerPoint for the Web, Google Slides, Apple Keynote, and LibreOffice Impress will not execute this VBA application.
