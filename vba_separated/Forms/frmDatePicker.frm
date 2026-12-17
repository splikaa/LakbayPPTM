VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmDatePicker 
   Caption         =   "Lakbay Voyage - Select Date"
   ClientHeight    =   6255
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6285
   OleObjectBlob   =   "frmDatePicker.frx":0000
End
Attribute VB_Name = "frmDatePicker"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' UserForm: frmDatePicker
' Purpose: Calendar date selector with month/year navigation and disabled
'          past dates.
' =============================================================================

Public WasSelected As Boolean
Public WasCleared As Boolean
Public SelectedDate As Date
Public SelectedIso As String

Private mMinDate As Date
Private mMaxDate As Date
Private mViewYear As Long
Private mViewMonth As Long
Private mHasSelected As Boolean
Private mAllowClear As Boolean
Private mInitializing As Boolean
Private mDayBtns As Collection
Private mCellDates(1 To 42) As Date
Private mCellValid(1 To 42) As Boolean

Private Sub UserForm_Initialize()
    Dim i As Long
    Dim btn As MSForms.CommandButton
    Dim handler As clsCalDayBtn

    mInitializing = True
    Me.BackColor = modConstants.LVColorIvory()
    lblHeaderBg.BackColor = modConstants.LVColorDarkEspresso()
    lblHeaderAccent.BackColor = modConstants.LVColorGoldBorder()
    lblTitle.ForeColor = modConstants.LVColorWhite()
    lblSubtitle.ForeColor = modConstants.LVColorSand()
    lblFooterDivider.BackColor = modConstants.LVColorSand()
    lblFooterBg.BackColor = modConstants.LVColorSoftSand()

    cmdPrevMonth.BackColor = modConstants.LVColorSoftSand()
    cmdPrevMonth.ForeColor = modConstants.LVColorInk()
    cmdNextMonth.BackColor = modConstants.LVColorSoftSand()
    cmdNextMonth.ForeColor = modConstants.LVColorInk()
    cmdToday.BackColor = modConstants.LVColorGold()
    cmdToday.ForeColor = modConstants.LVColorWhite()
    cmdClear.BackColor = modConstants.LVColorWhite()
    cmdClear.ForeColor = modConstants.LVColorInk()
    cmdCancel.BackColor = modConstants.LVColorWhite()
    cmdCancel.ForeColor = modConstants.LVColorInk()

    Set mDayBtns = New Collection
    For i = 1 To 42
        Set btn = Me.Controls("cmdDay" & CStr(i))
        Set handler = New clsCalDayBtn
        Set handler.DayBtn = btn
        Set handler.ParentPicker = Me
        mDayBtns.Add handler
    Next i
    mInitializing = False
End Sub

Private Sub UserForm_Activate()
    modUtilities.LockAndCenterUserForm Me
End Sub

Public Sub ConfigureDatePicker(ByVal titleText As String, ByVal initialIso As String, _
                               Optional ByVal minDt As Date = 0, Optional ByVal maxDt As Date = 0, _
                               Optional ByVal allowClear As Boolean = False)
    Dim dtInit As Date
    Dim viewDt As Date
    Dim y As Long, m As Long

    WasSelected = False
    WasCleared = False
    SelectedIso = ""
    SelectedDate = 0
    mAllowClear = allowClear

    If minDt = 0 Then mMinDate = Date Else mMinDate = DateValue(minDt)
    If maxDt = 0 Then mMaxDate = DateAdd("yyyy", 3, Date) Else mMaxDate = DateValue(maxDt)
    If mMaxDate < mMinDate Then mMaxDate = mMinDate

    mHasSelected = False
    If Len(Trim$(initialIso)) > 0 And IsDate(Trim$(initialIso)) Then
        dtInit = DateValue(CDate(Trim$(initialIso)))
        If dtInit < mMinDate Then dtInit = mMinDate
        If dtInit > mMaxDate Then dtInit = mMaxDate
        SelectedDate = dtInit
        SelectedIso = Format$(dtInit, "yyyy-mm-dd")
        mHasSelected = True
        viewDt = dtInit
    ElseIf Date >= mMinDate And Date <= mMaxDate Then
        viewDt = Date
    Else
        viewDt = mMinDate
    End If

    mViewYear = Year(viewDt)
    mViewMonth = Month(viewDt)

    mInitializing = True
    cboMonth.Clear
    For m = 1 To 12
        cboMonth.AddItem Format$(DateSerial(2026, m, 1), "mmmm")
    Next m

    cboYear.Clear
    For y = Year(mMinDate) To Year(mMaxDate)
        cboYear.AddItem CStr(y)
    Next y
    mInitializing = False

    lblTitle.Caption = IIf(Len(Trim$(titleText)) > 0, titleText, "Select Date")
    cmdClear.Visible = mAllowClear
    RenderCalendar
End Sub

Private Sub RenderCalendar()
    Dim firstOfMonth As Date
    Dim daysInMonth As Long
    Dim startOffset As Long
    Dim idx As Long
    Dim dayNum As Long
    Dim cellDt As Date
    Dim isBlocked As Boolean
    Dim btn As MSForms.CommandButton
    Dim handler As clsCalDayBtn
    Dim prevLast As Date
    Dim nextFirst As Date
    Dim yIdx As Long

    mInitializing = True
    If mViewMonth >= 1 And mViewMonth <= 12 Then
        cboMonth.ListIndex = mViewMonth - 1
    End If
    For yIdx = 0 To cboYear.ListCount - 1
        If CLng(val(cboYear.List(yIdx))) = mViewYear Then
            cboYear.ListIndex = yIdx
            Exit For
        End If
    Next yIdx
    mInitializing = False

    firstOfMonth = DateSerial(mViewYear, mViewMonth, 1)
    daysInMonth = Day(DateSerial(mViewYear, mViewMonth + 1, 0))
    startOffset = Weekday(firstOfMonth, vbSunday) - 1

    lblSubtitle.Caption = Format$(firstOfMonth, "mmmm yyyy")

    For idx = 1 To 42
        Set btn = Me.Controls("cmdDay" & CStr(idx))
        Set handler = mDayBtns(idx)
        dayNum = idx - startOffset

        If dayNum < 1 Or dayNum > daysInMonth Then
            btn.Visible = False
            btn.Enabled = False
            mCellValid(idx) = False
            mCellDates(idx) = 0
            handler.CellDate = 0
        Else
            cellDt = DateSerial(mViewYear, mViewMonth, dayNum)
            mCellDates(idx) = cellDt
            handler.CellDate = cellDt
            btn.Visible = True
            btn.Caption = CStr(dayNum)

            isBlocked = (cellDt < mMinDate Or cellDt > mMaxDate)
            If isBlocked Then
                mCellValid(idx) = False
                btn.Enabled = False
                btn.BackColor = RGB(242, 236, 224)
                btn.ForeColor = RGB(182, 173, 160)
                btn.Font.Bold = False
            Else
                mCellValid(idx) = True
                btn.Enabled = True
                If mHasSelected And cellDt = SelectedDate Then
                    btn.BackColor = modConstants.LVColorGold()
                    btn.ForeColor = modConstants.LVColorWhite()
                    btn.Font.Bold = True
                ElseIf cellDt = Date Then
                    btn.BackColor = modConstants.LVColorSoftSand()
                    btn.ForeColor = modConstants.LVColorInk()
                    btn.Font.Bold = True
                Else
                    btn.BackColor = modConstants.LVColorWhite()
                    btn.ForeColor = modConstants.LVColorInk()
                    btn.Font.Bold = False
                End If
            End If
        End If
    Next idx

    prevLast = DateSerial(mViewYear, mViewMonth, 0)
    nextFirst = DateSerial(mViewYear, mViewMonth + 1, 1)
    cmdPrevMonth.Enabled = (prevLast >= mMinDate)
    cmdNextMonth.Enabled = (nextFirst <= mMaxDate)
    cmdToday.Enabled = (Date >= mMinDate And Date <= mMaxDate)
End Sub

Public Sub SelectCalendarDate(ByVal dt As Date)
    If dt < mMinDate Or dt > mMaxDate Then Exit Sub
    SelectedDate = DateValue(dt)
    SelectedIso = Format$(SelectedDate, "yyyy-mm-dd")
    WasSelected = True
    WasCleared = False
    Me.Hide
End Sub

Public Function IsDateClickableInCurrentView(ByVal targetDt As Date) As Boolean
    Dim idx As Long
    Dim btn As MSForms.CommandButton
    Dim dNorm As Date

    dNorm = DateValue(targetDt)
    For idx = 1 To 42
        If mCellValid(idx) And mCellDates(idx) = dNorm Then
            Set btn = Me.Controls("cmdDay" & CStr(idx))
            If btn.Visible And btn.Enabled Then
                IsDateClickableInCurrentView = True
                Exit Function
            End If
        End If
    Next idx
End Function

Private Sub ClampDisplayedMonthToRange()
    Dim firstOfMonth As Date
    Dim lastOfMonth As Date
    firstOfMonth = DateSerial(mViewYear, mViewMonth, 1)
    lastOfMonth = DateSerial(mViewYear, mViewMonth + 1, 0)
    If lastOfMonth < mMinDate Then
        mViewYear = Year(mMinDate)
        mViewMonth = Month(mMinDate)
    ElseIf firstOfMonth > mMaxDate Then
        mViewYear = Year(mMaxDate)
        mViewMonth = Month(mMaxDate)
    End If
End Sub

Private Sub cmdPrevMonth_Click()
    Dim dtPrev As Date
    dtPrev = DateSerial(mViewYear, mViewMonth, 0)
    If dtPrev < mMinDate Then Exit Sub
    mViewYear = Year(dtPrev)
    mViewMonth = Month(dtPrev)
    RenderCalendar
End Sub

Private Sub cmdNextMonth_Click()
    Dim dtNext As Date
    dtNext = DateSerial(mViewYear, mViewMonth + 1, 1)
    If dtNext > mMaxDate Then Exit Sub
    mViewYear = Year(dtNext)
    mViewMonth = Month(dtNext)
    RenderCalendar
End Sub

Private Sub cboMonth_Change()
    If mInitializing Then Exit Sub
    If cboMonth.ListIndex >= 0 Then
        mViewMonth = cboMonth.ListIndex + 1
        ClampDisplayedMonthToRange
        RenderCalendar
    End If
End Sub

Private Sub cboYear_Change()
    If mInitializing Then Exit Sub
    If cboYear.ListIndex >= 0 Then
        mViewYear = CLng(val(cboYear.Text))
        ClampDisplayedMonthToRange
        RenderCalendar
    End If
End Sub

Private Sub cmdToday_Click()
    If Date >= mMinDate And Date <= mMaxDate Then
        SelectCalendarDate Date
    End If
End Sub

Private Sub cmdClear_Click()
    SelectedDate = 0
    SelectedIso = ""
    WasSelected = True
    WasCleared = True
    Me.Hide
End Sub

Private Sub cmdCancel_Click()
    WasSelected = False
    WasCleared = False
    Me.Hide
End Sub


