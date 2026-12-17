# Lakbay Voyage: Change Log

## Version 2.1.2 (2026-12-17)

### Fixed
- **Guest Inquiry & All Hidden ActiveX Form Slides (`S27`, `S28`, `S31`, `S34`, `S35`, `S38`)**: Updated `modUtilities.GetActiveXControl` to ignore hidden (`Visible <> msoTrue`) OLE controls. Previously, hosts with ActiveX enabled returned the hidden ActiveX TextBoxes instead of `Nothing`, causing clicks on Guest Inquiry fields or `Submit Inquiry` (`S35`) to read empty hidden controls and immediately jump to `Incomplete Inquiry` (`S37`) without opening `frmTravelInput`. Also updated `modGuestInquiry` to reset guest placeholders cleanly when logged out and keep the Slide 35 category pill synchronized with the modal selection.
- **Cebu Seaport Naming & Clean Maritime Route Labels (`S45` to `S48`)**: Renamed `"Cebu - Cebu Baseport (Pier 1 / Pier 4)"` to `"Cebu - Pier 1"` across `modUtilities.GetMaritimePortList`, `modMaritime.EnsureDefaultVesselContext`, and `modQATests.QA_ShowPreview_Vessel`. Upgraded `modUtilities.FormatShortPlaceLabel` to collapse city prefixes and parenthetical qualifiers cleanly for long non-IATA maritime port names (producing `"Cebu - Pier 1 -> Port of Tagbilaran"` on Slide 47 with zero ellipsis truncation across all 34 airports and 28 seaports).
- **Acceptance Suite (`modQATests`)**: Updated `UI-07` to assert `"Cebu - Pier 1"` and zero `"..."` truncation across every airport/seaport at `maxLen = 28`, and added `UI-09` confirming hidden ActiveX controls return `Nothing` across Slides `27`, `28`, `31`, `35`, and `38`, verifying `43 PASSED | 0 FAILED`.

## Version 2.1.1 (2026-12-17)

### Added & Fixed
- **Expanded Philippine & International Airports (34) and Philippine Seaports (28)**: Updated `modUtilities.GetAirlineAirportList` and `GetMaritimePortList` with full airport and seaport names (including `Bacolod`, `Butuan`, `Cagayan de Oro`, `Caticlan`, `Cebu`, `Clark`, `Coron`, `Cotabato`, `Davao`, `Dipolog`, `Dumaguete`, `El Nido`, `General Santos`, `Iloilo`, `Kalibo`, `Laoag`, `Legazpi / Daraga`, `Manila`, `Ozamiz`, `Pagadian`, `Puerto Princesa`, `Siargao`, `Surigao`, `Tacloban`, `Tagbilaran / Panglao`, `Zamboanga`, and international hubs), added `PAL Express`, `Sunlight Air`, `AirSWIFT`, `Cokaliong Shipping`, `Trans-Asia Shipping`, `Lite Ferries`, `Starlite Ferries`, and `Montenegro Lines`, widened `frmTravelInput` (`584pt`, `ListWidth = 370pt`), and wired dynamic Slide 46 vessel result updates in `modMaritime.bas`.
- **Login-Required Gate on All Booking, Reservation & Payment Flows**: Added `modRoles.RequireLoginForBooking` and enforced authentication across `modTourPackages`, `modAirline`, `modMaritime`, `modHotels`, `modNavigation.Nav_Reserve`, `modReservations` (including `CreateReservationRecord`), and `modPayments` (including `SubmitDemoPayment`), keeping public browsing and Guest Inquiry accessible without login.
- **Expanded Acceptance Suite (`modQATests`)**: Added `SEC-03` and `SEC-04` (logged-out booking and payment rejection) and updated `UI-07` for the new airport and seaport lists, verifying `42 PASSED | 0 FAILED`.

## Version 2.1.0 (2026-12-17)

### Fixed & Improved
- **Slides 1 to 3 Click-to-Slide Intro Flow**: Enabled `AdvanceOnClick = True` and smooth transitions on Slides 1 to 3 with full-slide transparent click targets (`lvIntroSlideClick` advancing Slides 1 to 2 sequentially and Slide 3 directly to Slide 5 Home, while keeping original Google search links on top). Slides 4 to 61 remain Kiosk-locked (`ShowType = 3`, `AdvanceOnClick = False`).
- **Searchable & Sorted Airline, Maritime, Hotel, and Package Selectors**: Upgraded Origin, Destination, Departure Port, Arrival Port, Hotel Destination, and Tour Package fields in `frmTravelInput` to live-filtered alphabetical ComboBoxes (`modUtilities.FilterAndSortChoices`), prioritizing prefix matches first. `modAirline` now updates Slide 40 airport IATA codes dynamically and prioritizes preferred airlines; `modHotels` sorts Slide 54 partner hotel cards by matching destination.
- **Clickable Calendar Date Picker (`frmDatePicker`)**: Replaced typed date inputs with non-typeable clickable date displays and `Pick` buttons across Flight Search, Vessel Search, Hotel Search, Tour Booking, General Reservation, and Passenger Details. Past dates before today are disabled and unclickable for all booking and search dates (with valid Date of Birth range `1920-01-01` to today on Passenger Details), and Return / Check-out dates enforce valid ordering against Departure / Check-in dates.
- **Vertical-Middle Text Alignment & Console Layout Polish**: Standardized all single-line TextBoxes and ComboBoxes across all 7 UserForms inside `24pt` gold-bordered containers with `clsInputBoxFocus` click-to-focus forwarding, added pixel-aligned ListBox column headers (`AddTableHeaderRow`), widened management consoles to eliminate column clipping, and removed repetitive labels, em dashes, and placeholder tips across slides and VBA forms.
- **Expanded Acceptance Suite (`modQATests`)**: Added `UI-06` (calendar past-date blocking), `UI-07` (searchable location sorting), and `UI-08` (Slides 1 to 3 click-to-slide vs Slides 4 to 61 Kiosk lock), verifying `40 PASSED | 0 FAILED`.

## Version 2.0.6 (2026-12-17)

### Fixed
- **Unified Date and Package Fields Inside Lakbay Booking Modals (Eliminated All Customer `InputBox` Popups)**:
  - **Tour Package Booking (`S27`)**: Merged `Preferred Travel Date (YYYY-MM-DD) *` and a 12-option `Select Tour Package *` dropdown directly into `frmTravelInput` (`ConfigureTourBookingMode`), removing the separate grey Windows `InputBox` prompts for Travel Date and Package Number. Clicking any field on Slide 27 now opens the single unified booking modal and syncs all updated values back to Slide 27 before Unified Review (`S56`).
  - **General Booking Reservation (`S38`)**: Merged `Reservation Date (YYYY-MM-DD) *`, a `Service / Consultation Type *` dropdown, and `Additional Requests (Optional)` into one unified Lakbay modal (`ConfigureGeneralReservationMode`), removing separate grey `InputBox` popups for Date and Requests.
  - **Reset Password (`S34`) & Reservation Lookup (`S57`)**: Replaced the remaining customer-facing `InputBox` prompts with compact single-column Lakbay dialogs (`ConfigureSingleInputMode`).

## Version 2.0.5 (2026-12-17)

### Fixed
- **Fixed Slide 12 `Next Page ►` Overlap (`International Tour Packages`)**: Resized `[TextBox 3]` (`Destinations`, previously `487.6pt` wide overlapping `Next Page ►` on top Z-order and redirecting clicks to Slide 10) down to single-line bounds (`X = 696..784`, completely clear of `Next Page ►` at `X = 792..914.4`) and brought `Next Page ►` to front so it cleanly opens Slide 14 (`Seoul`, `Bali`, `Santorini`).
- **Fixed Destination and Package Cross-Links (`S9`, `S10`, `S21` to `S26`)**:
  - Slide 10 (`International Destinations`): Wired `Explore Packages` on `Seoul`, `Bali`, and `Santorini` directly to Slide 14 (Page 2), kept `Thailand`, `Japan`, and `Singapore` on Slide 12 (Page 1), and fixed `Bali` / `Santorini` title links (`S25`, `S26`).
  - Slide 9 (`Domestic Destinations`): Fixed title links (`Boracay -> S15`, `El Nido -> S16`, `Bohol -> S17`, `Siargao -> S18`).
  - Slides 21 to 26 (`International Package Details`): Fixed `Back to Packages` (previously pointing to Domestic Slide 13) to return to the exact matching International page (`S22`/`S23`/`S24 -> S12`; `S21`/`S25`/`S26 -> S14`).
- **Fixed Typo on Slide 12**: Corrected `PHP 32,500 per personz` -> `PHP 32,500 per person` on the Singapore City Getaway card.

## Version 2.0.4 (2026-12-17)

### Fixed
- **Replaced Free-Text Choice Fields with Real Dropdown Selectors in `frmTravelInput`**: Added flat gold-bordered `ComboBox` (`fmStyleDropDownList`) controls across all modal input forms so users select valid options instead of typing them manually:
  - **Guest Inquiry**: `Inquiry Category *` (`General Inquiry`, `Tour Packages`, `Airline Flights`, `Maritime Vessels`, `Hotel Stays`).
  - **Airline Flight Search**: `Trip Type *` (`Round trip`, `One way`), `Cabin Class *` (`Economy`, `Business`), and `Preferred Airline`.
  - **Maritime Vessel Search**: `Accommodation *` (`Tourist Class`, `Business Class`, `Cabin Suite`), `Trip Type *`, and `Preferred Shipping Line`.
  - **Hotel Search & Guest Details**: `Preferred Room Type` and `Optional Add-ons`.
  - **Passenger Details**: `Gender (Optional)`.
  - **Demonstration Payment**: `Payment Method (Demo) *` (`GCash`, `Maya`, `Bank Transfer`, `Cash`).

## Version 2.0.3 (2026-12-17)

### Fixed
- **Locked All 6 UserForms Against Moving and Resizing**: Added 32/64-bit VBA7-safe `modUtilities.LockAndCenterUserForm` and wired it into `UserForm_Activate` across all 6 dialogs (`frmTravelInput`, `frmMyAccount`, `frmInquiryManager`, `frmReservationManager`, `frmUserManager`, `frmAdminCenter`). Strips `SC_MOVE`, `SC_SIZE`, `SC_MINIMIZE`, and `SC_MAXIMIZE` from each form's Windows System Menu and centers every modal over the active Slide Show or PowerPoint window.
- **Redesigned `frmTravelInput` with Dynamic Adaptive Grids**: Eliminated half-empty rows and dead vertical whitespace across all 10 modal modes. Login uses a compact single-column layout; 5-field forms (`Tour Package Traveler Info`, `Hotel Guest Details`) span `Special Requests (Optional)` across full width as a multi-line box; `Guest Inquiry` spans `Subject` and multi-line `Message` across full width; form heights auto-fit tightly to content with a grounded soft-sand footer bar (`#FBF1DD`).
- **Standardized Typography, Alignment, and Flat Controls Across All 6 UserForms**: Removed MSForms' default `SelectionMargin` left-indent and 3D recessed borders (`SpecialEffect = 0`, flat `#C9A24D` gold borders), set `21pt` single-line input heights (`Calibri 10pt`) for balanced vertical text placement, added the `#C9A24D` gold header accent bar, aligned all left/right outer margins flush (`16pt` on management consoles, `22pt` on input modals), and re-exported all 6 native `.frm`/`.frx` binaries.
- Added automated test `UI-05` in `modQATests.bas` to verify live `SC_MOVE` and `SC_SIZE` lock state on rendered UserForm HWNDs.

## Version 2.0.2 (2026-12-17)

### Fixed
- **Session-Aware Top-Right Navigation Bar Across All 58 Site Slides (`S4` to `S61`)**: Replaced the static `My Portal` button on inner browsing and booking pages (`S6` to `S27`, `S32`, `S35` to `S50`) with a unified 4-pill session-aware navbar (`navBtnLogin`, `navBtnSignUp`, `navBtnPortal`, `navBtnLogout`) matching Home (`S5`) down to exact coordinates and Lakbay colors.
  - **Logged Out (default saved state)**: Every site page (`Home`, `Destinations`, `Packages`, `Flights`, `Vessels`, `Hotels`, `Reserve`, `About`, `Contact`, `Guest Inquiry`, `Pay Online`, `Site Map`) displays `Login` + `Sign Up`.
  - **Logged In**: Signing in dynamically switches the top-right navbar across all 58 slides to the user's role portal pill (`My Account` for Guest, `Front Desk` for Front Desk Staff, `Manager` for Manager, `Admin` for Administrator) + `Log Out`. Logging out reverts all 58 slides back to `Login` + `Sign Up`.
- Added automated test `UI-04` in `modQATests.bas` to verify live navbar synchronization across Admin, Guest, and Logged-Out states.

## Version 2.0.1 (2026-12-17)

### Fixed
- **Locked Slide Show to Kiosk Mode**: Enabled `ShowType = 3` (`ppShowTypeKiosk`, `<p:kiosk/>`), `AdvanceMode = 1` (Manual), and `AdvanceOnClick = False` / `AdvanceOnTime = False` across all 61 slides. Mouse-wheel scrolling and clicks on empty slide areas no longer jump through slides or accidentally advance from Sign Up (`S28`) to Account Registered (`S29`) or from Login (`S31`) to Login Successful (`S32`) and Unable to Log In (`S33`). Also removes the bottom-left presenter overlay toolbar so footer links (`Home`, `Site Map`) are unobstructed. Press `Esc` to exit Slide Show.
- **Aligned Interactive Forms Across All Form Slides (`S27`, `S28`, `S31`, `S34`, `S35`, `S38`)**: Hid the 28 frozen slide-embedded ActiveX shapes visually (`Visible = False`, preserving all 28 ActiveX objects intact in the package) and replaced them with aligned Lakbay-styled white gold-bordered input fields (`Calibri 10pt`) and full-width bronze-gold pill buttons that open the native `frmTravelInput` modal on click.
- **Fixed Auth Slide Controls (`S7`, `S8`, `S28`, `S29`, `S31`)**: Fixed swapped prompt and link order on Sign Up (`S28`) and Login (`S31`), removed stray blue underlined hyperlink styling on `S28`, aligned `Return Home` and `Demo Accounts` symmetrically on `S31`, added `Nav_ResetPwd` for `Forgot Password?`, and wired remaining auth buttons on `S7`, `S8`, and `S29` to `Nav_SignUp`, `Nav_Login`, and `Nav_Logout`.
- **Wired About Us Service Pills (`S51`)**: Connected all 6 `Our services` pills (`Tour packages`, `Airline booking`, `Maritime booking`, `Hotel booking`, `Reservations`, `Guest inquiries`) to their live navigation macros.
- **Unified Typography**: Standardized 621 stray `Aptos` and `Arial` text runs across Slides 4 to 61 (including grouped shapes and tables) to `Calibri`, preserving `Georgia` display headings.
- **Synced Visual Prefill on Form Slides**: Updated `modGuestInquiry`, `modTourPackages`, and `modReservations` so signed-in user details prefill the visible Lakbay form fields on `S27`, `S35`, and `S38`.

## Version 2.0.0 (2026-12-16)

### Preserved
- Untouched originals preserved in `source/Lakbay-Voyage.pptm`, `reference/userformDemo.pptm`, and read-only backup `backups/Lakbay-Voyage_original.pptm`.
- All 52 original slides, visual branding (`#FFF9EE` ivory, `#2B2622` espresso, `#8F6A2A` / `#C9A24D` gold, Georgia and Calibri typography), destination/package artwork, and all 28 original ActiveX OLE shapes preserved intact.

### Added
- **9 Lakbay-Styled Slides (Slides 53 to 61)**:
  - Slide 53: Hotel Inquiry & Search (`HOTEL_SEARCH`)
  - Slide 54: Partner Hotel Results (`HOTEL_RESULTS`)
  - Slide 55: Hotel Reservation Details (`HOTEL_DETAILS`)
  - Slide 56: Unified Booking Review (`UNIFIED_REVIEW`)
  - Slide 57: Online Payment Portal (`PAY_PORTAL`)
  - Slide 58: Guest Account & Status Hub (`GUEST_HUB`)
  - Slide 59: Front Desk Staff Dashboard (`DASH_FRONTDESK`)
  - Slide 60: Manager Dashboard (`DASH_MANAGER`)
  - Slide 61: Administrator Dashboard (`DASH_ADMIN`)
- **23 Modular Standard VBA Modules (`Option Explicit`)**: `modConstants`, `modUtilities`, `modValidation`, `modReferenceNumbers`, `modDataStorage`, `modAuditLogs`, `modRoles`, `modAuthentication`, `modUsers`, `modNavigation`, `modDashboard`, `modMain`, `modGuestInquiry`, `modInquiryManagement`, `modReservations`, `modReservationManagement`, `modPayments`, `modTourPackages`, `modAirline`, `modMaritime`, `modHotels`, `modReports`, and `modQATests`.
- **6 Lakbay-Styled Native MSForms UserForms**: `frmTravelInput`, `frmMyAccount`, `frmInquiryManager`, `frmReservationManager`, `frmUserManager`, and `frmAdminCenter` (with exported `.frm` and `.frx` files).
- **Persistent Local UTF-8 JSON Data Store (`lakbay_data/`)**: Atomic writes, rolling timestamped backups, sample demo accounts, reference catalog, system settings, and TXT/CSV report exports.
- **Role-Based Access Control**: Code-level enforcement across Guest, Front Desk Staff, Manager, and Administrator with audit logging of privileged actions and denied attempts.
- **Dual-Mode ActiveX + UserForm Fallback**: Ensures Registration, Login, Guest Inquiry, Tour Booking, and General Reservation work seamlessly even when Microsoft 365 disables slide-embedded ActiveX controls (`DisableAllActiveX = 1`).

### Fixed
- Eliminated all 130+ `ppaction://noaction` dead links across Slides 4 to 52 (0 remaining).
- Standardized navbar and footer macro routing across all 58 site slides (`S4` to `S61`) and added a consistent `My Portal` button on slides previously lacking account access.
- Fixed typo `Fligts` -> `Flights` on Slide 45 navbar.
- Fixed Slide 12 middle card copy-paste description under Japan Cultural Adventure.
- Fixed miswired package card detail links on Slides 6, 12, 13, and 14, and wired all `Book This Package` buttons on Slides 6 and 11 to 26 to pre-select the exact package on Slide 27.
- Fixed broken navigation targets: `S27 Continue -> S14` (now routes to Unified Review), `S34 Send Reset Link -> S42` (now triggers password reset validation), `S43 Confirm Payment -> S45` (now records Airline payment and shows Confirmation `S44`), `S38 Continue -> noaction`, `S40 Select Flight -> noaction`, `S46 Select Vessel -> unlinked`, and all 16 unlinked secondary workflow buttons across `S39` to `S50`.
- Added missing interactive controls on Slide 27 (Preferred Travel Date & Select Package), Slide 35 (5 clickable Inquiry Category pills), and Slide 38 (Reservation Date, Guest Counter, and Additional Requests).
- Replaced inappropriate placeholder testimonial author name on Slide 8 (`Johnny Sins, Cebu` -> `Marco Reyes, Cebu`).
- Prevented premature MSForms `ComboBox_Change` triggers during `UserForm_Initialize` using an `mInitializing` guard across staff consoles.
