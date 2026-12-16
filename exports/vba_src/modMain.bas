Attribute VB_Name = "modMain"
Option Explicit

' =============================================================================
' Module: modMain
' Purpose: Application bootstrap, initialization, presentation entrypoints, and
'          safe administrative data maintenance helpers.
' =============================================================================

Public Sub InitializeApp()
    On Error GoTo ErrHandler
    modDataStorage.EnsureDataStoreInitialized
    modNavigation.ClearNavigationCache
    modTourPackages.EnsurePackageCatalogLoaded
    modAirline.EnsureDefaultFlightContext
    modMaritime.EnsureDefaultVesselContext
    modHotels.EnsureDefaultHotelContext
    modNavigation.SyncAuthNavbarAllSlides
    Exit Sub
ErrHandler:
    modUtilities.ShowErrorAlert "modMain.InitializeApp", Err.Number, Err.Description
End Sub

Public Sub LaunchLakbayVoyage()
    InitializeApp
    modNavigation.GoToPage TAG_HOME
End Sub

Public Sub ShowDemoCredentialsHelp()
    MsgBox "Lakbay Voyage Demonstration Accounts:" & vbCrLf & vbCrLf & _
           "Administrator : admin / Admin@123" & vbCrLf & _
           "Manager       : manager / Manager@123" & vbCrLf & _
           "Front Desk    : frontdesk / Staff@123" & vbCrLf & _
           "Sample Guest  : juan.dela / Guest@123" & vbCrLf & vbCrLf & _
           "Data Folder   : " & modUtilities.GetDataFolderPath() & vbCrLf & _
           "Note: Local JSON storage is a single-computer demonstration store.", _
           vbInformation, APP_NAME & " - Demo Info"
End Sub
