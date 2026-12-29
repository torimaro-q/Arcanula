VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ExcelWindowHost"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
#If Win64 Then
    Private Declare PtrSafe Function GetWindowLongPtr Lib "user32" Alias "GetWindowLongPtrA" (ByVal hwnd As LongPtr, ByVal nIndex As Long) As LongPtr
    Private Declare PtrSafe Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongPtrA" (ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
#Else
    Private Declare PtrSafe Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
    Private Declare PtrSafe Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
#End If
Private Declare PtrSafe Function SetParent Lib "user32" (ByVal hWndChild As LongPtr, ByVal hWndNewParent As LongPtr) As LongPtr
Private Declare PtrSafe Function WindowFromAccessibleObject Lib "oleacc.dll" (ByVal IAccessible As Object, ByRef hwnd As LongPtr) As LongPtr
Private Type RECT: Left As Long: Top As Long: Right As Long: Bottom As Long: End Type
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hwnd As LongPtr, lpRect As RECT) As Long

Private Const GWL_STYLE As Long = -16
Private WithEvents trackedSheet As Worksheet
Attribute trackedSheet.VB_VarHelpID = -1
Private sheetBounds As RectD
Private sheetField As Excel.Range, trackedCell As Excel.Range
Private trackedSources As Collection
Private autoSize As Boolean, targetX As Long, targetY As Long
Private fieldBounds As RectD, ownerBounds As RECT
Private ownerHandle As LongPtr, sheetHandle As LongPtr
Private sheetZoom As Long, paneIndex As Long
Private tracking As Boolean, freezeImage As Boolean, snapshotReady As Boolean
Private invalidReason As String, viewIssue As String
Private centerX As Double, centerY As Double
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function GetClassName Lib "user32" Alias "GetClassNameA" (ByVal windowHandle As LongPtr, ByVal buffer As String, ByVal capacity As Long) As Long
Private Declare PtrSafe Function GetAncestor Lib "user32" (ByVal windowHandle As LongPtr, ByVal flags As Long) As LongPtr
Private Const GA_PARENT As Long = 1
Private Const GA_ROOT As Long = 2
Private Const WS_CHILD As Long = &H40000000
Private Const WS_POPUP As Long = &H80000000

Public Property Get SheetArea() As RectD
    SheetArea = sheetBounds
End Property

Friend Property Get FieldArea() As RectD
    FieldArea = fieldBounds
End Property

Friend Property Get ResultArea() As RectD
    Dim bounds As RectD
    With Application.ActiveWindow.ActivePane
        bounds.Left = .PointsToScreenPixelsX(trackedCell.Left)
        bounds.Right = .PointsToScreenPixelsX(trackedCell.Left + trackedCell.Width)
        bounds.Top = .PointsToScreenPixelsY(trackedCell.Top)
        bounds.Bottom = .PointsToScreenPixelsY(trackedCell.Top + trackedCell.Height)
    End With
    ResultArea = bounds
End Property

Public Property Get SheetOwner() As LongPtr
    SheetOwner = ownerHandle
End Property
Public Property Get OriginX() As Double
    OriginX = centerX
End Property
Public Property Get OriginY() As Double
    OriginY = centerY
End Property

' Attach the hidden GL host without maximizing it or changing the sheet view.
Public Sub AttachHiddenForm(ByVal host As MSForms.UserForm)
    Dim child As LongPtr, parent As LongPtr, style As LongPtr
    parent = Application.hwnd
    If parent = 0 Then GoTo failed
    If WindowFromAccessibleObject(host, child) < 0 Then GoTo failed
    If child = 0 Or child = parent Then GoTo failed
    #If Win64 Then
        style = GetWindowLongPtr(child, GWL_STYLE)
        SetWindowLongPtr child, GWL_STYLE, (style And Not WS_POPUP) Or WS_CHILD
    #Else
        style = GetWindowLong(child, GWL_STYLE)
        SetWindowLong child, GWL_STYLE, (style And Not WS_POPUP) Or WS_CHILD
    #End If
    SetParent child, parent
    If GetAncestor(child, GA_PARENT) = parent Then Exit Sub
failed:
    Err.Raise 5, "ExcelWindowHost.AttachHiddenForm", "Could not attach the render host to Excel."
End Sub

Public Function GetVisibleField(ByVal sheetPane As Excel.Pane) As Excel.Range
    ' VisibleRange includes a potentially clipped final row and column.
    With sheetPane.VisibleRange
        If .Rows.Count < 2 Or .Columns.Count < 2 Then Exit Function
        Set GetVisibleField = .Resize(.Rows.Count - 1, .Columns.Count - 1)
    End With
End Function

' A separate ExcelWindowHost instance tracks an effect without reparenting or scrolling Excel.
Public Sub TrackSheet(ByVal triggerCell As Excel.Range, ByVal field As Excel.Range, ByVal capture As Boolean, _
                      Optional ByVal addresses As Collection = Nothing)
    Const HalfExtent As Long = 360
    Dim sheetWindow As Excel.Window, sheetPane As Excel.Pane
    Dim visible As Excel.Range, overlap As Excel.Range
    If Not TypeOf ActiveSheet Is Excel.Worksheet Then GoTo invalidField
    If triggerCell Is Nothing Then GoTo invalidField
    Set trackedSheet = ActiveSheet
    If Not triggerCell.Worksheet Is trackedSheet Then GoTo invalidField
    If triggerCell.CountLarge <> 1 Or triggerCell.Width <= 0 Or triggerCell.Height <= 0 Then GoTo invalidField

    Set sheetWindow = Application.ActiveWindow
    Set sheetPane = sheetWindow.ActivePane
    sheetHandle = sheetWindow.hwnd
    ownerHandle = GetAncestor(sheetHandle, GA_ROOT)
    If ownerHandle = 0 Then Err.Raise 5, "ExcelWindowHost.TrackSheet", "Could not locate the workbook window."
    viewIssue = GetForegroundIssue()
    If Len(viewIssue) > 0 Then Err.Raise 5, "ExcelWindowHost.TrackSheet", "After hiding the form: " & viewIssue
    If GetWindowRect(ownerHandle, ownerBounds) = 0 Then _
        Err.Raise 5, "ExcelWindowHost.TrackSheet", "Cannot read the Excel window bounds."
    paneIndex = sheetPane.Index
    sheetZoom = sheetWindow.Zoom
    Set visible = sheetPane.VisibleRange
    autoSize = (field Is Nothing)
    If autoSize Then
        Set field = GetVisibleField(sheetPane)
        If field Is Nothing Then GoTo invalidField
    End If
    If Not field.Worksheet Is trackedSheet Then GoTo invalidField
    If field.Areas.Count <> 1 Then GoTo invalidField
    Set overlap = Application.Intersect(field, visible)
    If overlap Is Nothing Then GoTo invalidField
    If overlap.CountLarge <> field.CountLarge Then GoTo invalidField
    If Application.Intersect(triggerCell, field) Is Nothing Then GoTo invalidField
    Set sheetField = field
    fieldBounds = GetScreenBounds(sheetPane)
    Set trackedCell = triggerCell
    Set trackedSources = addresses
    GetCellCenter sheetPane, triggerCell, targetX, targetY
    If Not IsFieldPixel(sheetWindow, targetX, targetY, triggerCell) Then GoTo invalidField

    sheetBounds = fieldBounds
    If autoSize Then
        With sheetBounds
            If .Left < targetX - HalfExtent Then .Left = targetX - HalfExtent
            If .Right > targetX + HalfExtent Then .Right = targetX + HalfExtent
            If .Top < targetY - HalfExtent Then .Top = targetY - HalfExtent
            If .Bottom > targetY + HalfExtent Then .Bottom = targetY + HalfExtent
        End With
    End If
    If Not UpdateOrigin(sheetWindow) Then GoTo invalidField
    freezeImage = capture
    snapshotReady = False
    invalidReason = vbNullString
    viewIssue = vbNullString
    tracking = True
    Exit Sub
invalidField:
    Err.Raise 5, "ExcelWindowHost.TrackSheet", "Use one visible cell inside a fully visible rectangle in the active pane."
End Sub

Private Sub GetCellCenter(ByVal pane As Excel.Pane, ByVal cell As Excel.Range, ByRef x As Long, ByRef y As Long)
    x = pane.PointsToScreenPixelsX(cell.Left + cell.Width / 2)
    y = pane.PointsToScreenPixelsY(cell.Top + cell.Height / 2)
End Sub

Private Function UpdateOrigin(ByVal sheetWindow As Excel.Window) As Boolean
    With sheetBounds
        If .Right - .Left < 4 Or .Bottom - .Top < 4 Then Exit Function
        If targetX < .Left Or targetX >= .Right Or targetY < .Top Or targetY >= .Bottom Then Exit Function
        If Not IsFieldPixel(sheetWindow, .Left + 1, .Top + 1, sheetField) Then Exit Function
        If Not IsFieldPixel(sheetWindow, .Right - 2, .Bottom - 2, sheetField) Then Exit Function
        centerX = (targetX - .Left) / (.Right - .Left)
        centerY = (targetY - .Top) / (.Bottom - .Top)
    End With
    UpdateOrigin = True
End Function

' Only shaders requesting source positions need the larger, reference-aware field.
' Return screen coordinates until the final overlay rectangle is known.
Public Function FitReferencePoints(ByVal capacity As Long, ByVal margin As Long) As Collection
    Dim references As New FormulaReferences, cells As Collection, points As New Collection
    Dim sheetWindow As Excel.Window, pane As Excel.Pane, cell As Excel.Range
    Dim bounds As RectD, x As Long, y As Long
    Set sheetWindow = Application.ActiveWindow
    Set pane = sheetWindow.ActivePane
    Set cells = references.GetVisibleSources(trackedCell, sheetField, capacity, trackedSources)
    With bounds
        .Left = targetX: .Right = targetX
        .Top = targetY: .Bottom = targetY
        For Each cell In cells
            GetCellCenter pane, cell, x, y
            If IsFieldPixel(sheetWindow, x, y, cell) Then
                points.Add Array(x, y)
                If x < .Left Then .Left = x
                If x > .Right Then .Right = x
                If y < .Top Then .Top = y
                If y > .Bottom Then .Bottom = y
            End If
        Next cell
        If autoSize Then
            sheetBounds = fieldBounds
            If .Left - margin > fieldBounds.Left Then sheetBounds.Left = .Left - margin
            If .Right + margin < fieldBounds.Right Then sheetBounds.Right = .Right + margin
            If .Top - margin > fieldBounds.Top Then sheetBounds.Top = .Top - margin
            If .Bottom + margin < fieldBounds.Bottom Then sheetBounds.Bottom = .Bottom + margin
            If Not UpdateOrigin(sheetWindow) Then _
                Err.Raise 5, "ExcelWindowHost.FitReferencePoints", "The reference area is not fully visible."
        End If
    End With
    Set FitReferencePoints = points
End Function

Private Function IsFieldPixel(ByVal sheetWindow As Excel.Window, ByVal x As Long, ByVal y As Long, ByVal expected As Excel.Range) As Boolean
    Dim hit As Object
    Set hit = sheetWindow.RangeFromPoint(x, y)
    If Not TypeOf hit Is Excel.Range Then Exit Function
    IsFieldPixel = Not (Application.Intersect(hit, expected) Is Nothing)
End Function

Private Function GetScreenBounds(ByVal sheetPane As Excel.Pane) As RectD
    Dim bounds As RectD
    With sheetPane
        bounds.Left = .PointsToScreenPixelsX(sheetField.Left)
        bounds.Top = .PointsToScreenPixelsY(sheetField.Top)
        bounds.Right = .PointsToScreenPixelsX(sheetField.Left + sheetField.Width)
        bounds.Bottom = .PointsToScreenPixelsY(sheetField.Top + sheetField.Height)
    End With
    GetScreenBounds = bounds
End Function

Public Property Get SheetViewIssue() As String
    SheetViewIssue = viewIssue
End Property

Public Sub MarkCaptured()
    snapshotReady = freezeImage
End Sub

Private Function GetForegroundIssue() As String
    Dim foreground As LongPtr, className As String, length As Long
    foreground = GetForegroundWindow()
    If foreground = ownerHandle Then Exit Function
    className = String$(256, vbNullChar)
    If foreground <> 0 Then length = GetClassName(foreground, className, Len(className))
    GetForegroundIssue = "Foreground HWND expected " & ownerHandle & ", found " & foreground
    If length > 0 Then GetForegroundIssue = GetForegroundIssue & " (" & Left$(className, length) & ")"
End Function

Private Function FormatBounds(ByRef bounds As RectD) As String
    With bounds
        FormatBounds = "(" & .Left & ", " & .Top & ", " & .Right & ", " & .Bottom & ")"
    End With
End Function

Public Function IsSheetCurrent() As Boolean
    Dim currentWindow As Excel.Window, currentPane As Excel.Pane, currentSheet As Object
    Dim activeHandle As LongPtr, currentBounds As RECT
    Dim zoom As Long, currentIndex As Long, bounds As RectD, operation As String
    On Error GoTo unavailable
    viewIssue = invalidReason
    If Len(viewIssue) > 0 Then Exit Function
    If Not tracking Then
        viewIssue = "Sheet tracking is inactive."
        Exit Function
    End If

    operation = "Foreground window"
    viewIssue = GetForegroundIssue()
    If Len(viewIssue) > 0 Then Exit Function

    ' Compare stable values across separate Excel object lookups.
    operation = "ActiveWindow"
    Set currentWindow = Application.ActiveWindow
    If currentWindow Is Nothing Then
        viewIssue = "Excel has no active workbook window."
        Exit Function
    End If
    activeHandle = currentWindow.hwnd
    If activeHandle <> sheetHandle Then
        viewIssue = "Workbook HWND changed from " & sheetHandle & " to " & activeHandle & "."
        Exit Function
    End If
    operation = "ActiveSheet"
    Set currentSheet = currentWindow.ActiveSheet
    If Not TypeOf currentSheet Is Excel.Worksheet Then
        viewIssue = "The active sheet is no longer a worksheet."
        Exit Function
    End If
    If currentSheet.Name <> trackedSheet.Name Or currentSheet.Parent.Name <> trackedSheet.Parent.Name Then
        viewIssue = "The active workbook or worksheet changed."
        Exit Function
    End If
    operation = "Zoom"
    zoom = currentWindow.Zoom
    If zoom <> sheetZoom Then
        viewIssue = "Zoom changed from " & sheetZoom & "% to " & zoom & "%."
        Exit Function
    End If
    operation = "ActivePane.Index"
    Set currentPane = currentWindow.ActivePane
    currentIndex = currentPane.Index
    If currentIndex <> paneIndex Then
        viewIssue = "Active pane changed from " & paneIndex & " to " & currentIndex & "."
        Exit Function
    End If

    ' A resize notification alone does not imply that the screen area moved.
    If GetWindowRect(ownerHandle, currentBounds) = 0 Then
        viewIssue = "Cannot read the Excel window bounds (Win32 error " & Err.LastDllError & ")."
        Exit Function
    End If
    With ownerBounds
        If .Left <> currentBounds.Left Or .Top <> currentBounds.Top Or _
           .Right <> currentBounds.Right Or .Bottom <> currentBounds.Bottom Then
            viewIssue = "The Excel window moved or resized."
            Exit Function
        End If
    End With
    operation = "GetScreenBounds"
    bounds = GetScreenBounds(currentPane)
    With fieldBounds
        If .Left <> bounds.Left Or .Top <> bounds.Top Or .Right <> bounds.Right Or .Bottom <> bounds.Bottom Then
            viewIssue = "Sheet bounds changed from " & FormatBounds(fieldBounds) & " to " & FormatBounds(bounds) & "."
            Exit Function
        End If
    End With
    IsSheetCurrent = True
    Exit Function
unavailable:
    viewIssue = "Cannot check " & operation & " (" & Err.Number & ", " & Err.Source & "). " & Err.Description
End Function

Public Sub StopTracking()
    Set trackedSheet = Nothing
    Set sheetField = Nothing
    Set trackedCell = Nothing
    Set trackedSources = Nothing
    snapshotReady = False
    tracking = False
End Sub

Private Sub trackedSheet_Change(ByVal Target As Range)
    If snapshotReady Then invalidReason = "Worksheet contents changed after capture."
End Sub

Private Sub trackedSheet_SelectionChange(ByVal Target As Range)
    If snapshotReady Then invalidReason = "Selection changed after capture."
End Sub

Private Sub trackedSheet_Deactivate()
    If snapshotReady Then invalidReason = "The tracked worksheet was deactivated after capture."
End Sub
