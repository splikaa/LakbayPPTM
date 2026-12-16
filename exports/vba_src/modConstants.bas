Attribute VB_Name = "modConstants"
Option Explicit

' =============================================================================
' Module: modConstants
' Purpose: Centralized constants for Lakbay Voyage Travel Booking and
'          Management System (roles, statuses, slide tags, paths, palette).
' =============================================================================

Public Const APP_NAME As String = "Lakbay Voyage"
Public Const APP_SUBTITLE As String = "Travel and Tours Management System"
Public Const APP_VERSION As String = "2.0.0"

' Local persistence folder and filenames (relative to presentation folder)
Public Const DATA_FOLDER_NAME As String = "lakbay_data"
Public Const BACKUP_FOLDER_NAME As String = "backups"
Public Const REPORTS_FOLDER_NAME As String = "reports"

Public Const FILE_USERS As String = "users.json"
Public Const FILE_INQUIRIES As String = "inquiries.json"
Public Const FILE_RESERVATIONS As String = "reservations.json"
Public Const FILE_PAYMENTS As String = "payments.json"
Public Const FILE_AUDIT_LOGS As String = "audit_logs.json"
Public Const FILE_SETTINGS As String = "settings.json"
Public Const FILE_CATALOG As String = "catalog.json"

' User Role Constants
Public Const ROLE_GUEST As String = "GUEST"
Public Const ROLE_FRONT_DESK As String = "FRONT_DESK"
Public Const ROLE_MANAGER As String = "MANAGER"
Public Const ROLE_ADMIN As String = "ADMIN"

' Permission Constants
Public Const PERM_BROWSE As String = "BROWSE"
Public Const PERM_SUBMIT_INQUIRY As String = "SUBMIT_INQUIRY"
Public Const PERM_OWN_RECORDS As String = "OWN_RECORDS"
Public Const PERM_VIEW_INQ_QUEUE As String = "VIEW_INQ_QUEUE"
Public Const PERM_REVIEW_INQ As String = "REVIEW_INQ"
Public Const PERM_DECIDE_INQ As String = "DECIDE_INQ"
Public Const PERM_VIEW_RES_QUEUE As String = "VIEW_RES_QUEUE"
Public Const PERM_OPERATE_RES As String = "OPERATE_RES"
Public Const PERM_DECIDE_RES As String = "DECIDE_RES"
Public Const PERM_VERIFY_PAYMENT As String = "VERIFY_PAYMENT"
Public Const PERM_REFUND_PAYMENT As String = "REFUND_PAYMENT"
Public Const PERM_VIEW_REPORTS As String = "VIEW_REPORTS"
Public Const PERM_VIEW_AUDIT As String = "VIEW_AUDIT"
Public Const PERM_MANAGE_USERS As String = "MANAGE_USERS"
Public Const PERM_MANAGE_SETTINGS As String = "MANAGE_SETTINGS"
Public Const PERM_MANAGE_CATALOG As String = "MANAGE_CATALOG"

' Inquiry Status Constants
Public Const INQ_NEW As String = "NEW"
Public Const INQ_IN_REVIEW As String = "IN REVIEW"
Public Const INQ_NEED_INFO As String = "NEED INFORMATION"
Public Const INQ_APPROVED As String = "APPROVED"
Public Const INQ_REJECTED As String = "REJECTED"
Public Const INQ_CLOSED As String = "CLOSED"

' Booking Status Constants (strictly separate from Payment Status)
Public Const RES_DRAFT As String = "DRAFT"
Public Const RES_SUBMITTED As String = "SUBMITTED"
Public Const RES_UNDER_REVIEW As String = "UNDER REVIEW"
Public Const RES_CONFIRMED As String = "CONFIRMED"
Public Const RES_REJECTED As String = "REJECTED"
Public Const RES_CANCELLED As String = "CANCELLED"

' Payment Status Constants (demonstration simulation only)
Public Const PAY_UNPAID As String = "UNPAID"
Public Const PAY_PENDING As String = "PENDING VERIFICATION"
Public Const PAY_PAID As String = "PAID"
Public Const PAY_FAILED As String = "FAILED"
Public Const PAY_REFUNDED As String = "REFUNDED"

' Supported Demonstration Payment Methods
Public Const PAY_METHOD_GCASH As String = "GCash"
Public Const PAY_METHOD_MAYA As String = "Maya"
Public Const PAY_METHOD_BANK As String = "Bank Transfer"
Public Const PAY_METHOD_CASH As String = "Cash"

' Reservation Categories
Public Const CAT_TOUR As String = "Tour Packages"
Public Const CAT_GENERAL As String = "General Guest Reservations"
Public Const CAT_AIRLINE As String = "Airline Bookings"
Public Const CAT_MARITIME As String = "Maritime Vessel Bookings"
Public Const CAT_HOTEL As String = "Hotel Reservations"

' Inquiry Categories
Public Const INQ_CAT_GENERAL As String = "General Inquiry"
Public Const INQ_CAT_TOUR As String = "Tour Packages"
Public Const INQ_CAT_AIRLINE As String = "Airline Flights"
Public Const INQ_CAT_MARITIME As String = "Maritime Vessels"
Public Const INQ_CAT_HOTEL As String = "Hotel Reservations"

' Slide Tag Key and Stable Page Identifiers (avoiding scattered magic slide numbers)
Public Const SLIDE_TAG_KEY As String = "LV_PAGE"

Public Const TAG_SITEMAP As String = "SITEMAP"
Public Const TAG_HOME As String = "HOME"
Public Const TAG_HOME_2 As String = "HOME_2"
Public Const TAG_HOME_3 As String = "HOME_3"
Public Const TAG_HOME_4 As String = "HOME_4"
Public Const TAG_DEST_DOM As String = "DEST_DOM"
Public Const TAG_DEST_INTL As String = "DEST_INTL"
Public Const TAG_PKG_LIST_1 As String = "PKG_LIST_1"
Public Const TAG_PKG_LIST_2 As String = "PKG_LIST_2"
Public Const TAG_PKG_LIST_3 As String = "PKG_LIST_3"
Public Const TAG_PKG_LIST_4 As String = "PKG_LIST_4"
Public Const TAG_PKG_BOOKING As String = "PKG_BOOKING"
Public Const TAG_SIGNUP As String = "SIGNUP"
Public Const TAG_SIGNUP_OK As String = "SIGNUP_OK"
Public Const TAG_SIGNUP_ERR As String = "SIGNUP_ERR"
Public Const TAG_LOGIN As String = "LOGIN"
Public Const TAG_LOGIN_OK As String = "LOGIN_OK"
Public Const TAG_LOGIN_ERR As String = "LOGIN_ERR"
Public Const TAG_RESET_PWD As String = "RESET_PWD"
Public Const TAG_INQUIRY_FORM As String = "INQUIRY_FORM"
Public Const TAG_INQUIRY_OK As String = "INQUIRY_OK"
Public Const TAG_INQUIRY_ERR As String = "INQUIRY_ERR"
Public Const TAG_GENERAL_RES As String = "GENERAL_RES"

Public Const TAG_FLIGHT_SEARCH As String = "FLIGHT_SEARCH"
Public Const TAG_FLIGHT_RESULTS As String = "FLIGHT_RESULTS"
Public Const TAG_FLIGHT_DETAILS As String = "FLIGHT_DETAILS"
Public Const TAG_FLIGHT_REVIEW As String = "FLIGHT_REVIEW"
Public Const TAG_FLIGHT_PAY As String = "FLIGHT_PAY"
Public Const TAG_FLIGHT_DONE As String = "FLIGHT_DONE"

Public Const TAG_VESSEL_SEARCH As String = "VESSEL_SEARCH"
Public Const TAG_VESSEL_RESULTS As String = "VESSEL_RESULTS"
Public Const TAG_VESSEL_DETAILS As String = "VESSEL_DETAILS"
Public Const TAG_VESSEL_REVIEW As String = "VESSEL_REVIEW"
Public Const TAG_VESSEL_PAY As String = "VESSEL_PAY"
Public Const TAG_VESSEL_DONE As String = "VESSEL_DONE"

Public Const TAG_ABOUT As String = "ABOUT"
Public Const TAG_CONTACT As String = "CONTACT"

' New Slides Added for Hotels, Payment Portal, and Role Dashboards
Public Const TAG_HOTEL_SEARCH As String = "HOTEL_SEARCH"
Public Const TAG_HOTEL_RESULTS As String = "HOTEL_RESULTS"
Public Const TAG_HOTEL_DETAILS As String = "HOTEL_DETAILS"
Public Const TAG_UNIFIED_REVIEW As String = "UNIFIED_REVIEW"
Public Const TAG_PAY_PORTAL As String = "PAY_PORTAL"
Public Const TAG_GUEST_HUB As String = "GUEST_HUB"
Public Const TAG_DASH_FRONTDESK As String = "DASH_FRONTDESK"
Public Const TAG_DASH_MANAGER As String = "DASH_MANAGER"
Public Const TAG_DASH_ADMIN As String = "DASH_ADMIN"

' Duplicate submission cooldown window (seconds)
Public Const DUPLICATE_COOLDOWN_SECONDS As Long = 5

' Lakbay Voyage Brand Palette (VBA RGB helpers)
Public Function LVColorIvory() As Long
    LVColorIvory = RGB(255, 249, 238) ' #FFF9EE
End Function

Public Function LVColorCream() As Long
    LVColorCream = RGB(255, 250, 241) ' #FFFAF1
End Function

Public Function LVColorWhite() As Long
    LVColorWhite = RGB(255, 255, 255) ' #FFFFFF
End Function

Public Function LVColorSand() As Long
    LVColorSand = RGB(233, 217, 188) ' #E9D9BC
End Function

Public Function LVColorSoftSand() As Long
    LVColorSoftSand = RGB(251, 241, 221) ' #FBF1DD
End Function

Public Function LVColorInk() As Long
    LVColorInk = RGB(43, 38, 34) ' #2B2622
End Function

Public Function LVColorDarkEspresso() As Long
    LVColorDarkEspresso = RGB(54, 43, 34) ' #362B22
End Function

Public Function LVColorGold() As Long
    LVColorGold = RGB(143, 106, 42) ' #8F6A2A
End Function

Public Function LVColorGoldBorder() As Long
    LVColorGoldBorder = RGB(201, 162, 77) ' #C9A24D
End Function

Public Function LVColorBronze() As Long
    LVColorBronze = RGB(107, 78, 46) ' #6B4E2E
End Function

Public Function LVColorMuted() As Long
    LVColorMuted = RGB(112, 96, 78) ' #70604E
End Function

Public Function LVColorSage() As Long
    LVColorSage = RGB(91, 122, 83) ' #5B7A53
End Function

Public Function LVColorDanger() As Long
    LVColorDanger = RGB(158, 59, 51) ' #9E3B33
End Function

Public Function LVColorAmber() As Long
    LVColorAmber = RGB(184, 115, 20) ' #B87314
End Function
