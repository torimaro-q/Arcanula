VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SheetBitmap"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Type BitmapHeader
    size As Long
    width As Long
    height As Long
    planes As Integer
    bitsPerPixel As Integer
    compression As Long
    imageSize As Long
    xPixelsPerMeter As Long
    yPixelsPerMeter As Long
    usedColors As Long
    importantColors As Long
End Type
Private Type Point
    x As Long
    y As Long
End Type
Private Type Blend
    operation As Byte
    flags As Byte
    constantAlpha As Byte
    alphaFormat As Byte
End Type
Private Declare PtrSafe Function CreateCompatibleDC Lib "gdi32" (ByVal sourceDC As LongPtr) As LongPtr
Private Declare PtrSafe Function DeleteDC Lib "gdi32" (ByVal dc As LongPtr) As Long
Private Declare PtrSafe Function CreateDIBSection Lib "gdi32" (ByVal dc As LongPtr, ByRef header As BitmapHeader, _
    ByVal usage As Long, ByRef bits As LongPtr, ByVal section As LongPtr, ByVal offset As Long) As LongPtr
Private Declare PtrSafe Function SelectObject Lib "gdi32" (ByVal dc As LongPtr, ByVal obj As LongPtr) As LongPtr
Private Declare PtrSafe Function DeleteObject Lib "gdi32" (ByVal obj As LongPtr) As Long
Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hwnd As LongPtr, ByVal dc As LongPtr) As Long
Private Declare PtrSafe Function BitBlt Lib "gdi32" (ByVal destDC As LongPtr, ByVal x As Long, ByVal y As Long, _
    ByVal width As Long, ByVal height As Long, ByVal sourceDC As LongPtr, ByVal sourceX As Long, ByVal sourceY As Long, _
    ByVal operation As Long) As Long
Private Declare PtrSafe Function GdiFlush Lib "gdi32" () As Long
Private Declare PtrSafe Function UpdateLayeredWindow Lib "user32" (ByVal hwnd As LongPtr, ByVal destDC As LongPtr, _
    ByRef location As Point, ByRef dimensions As Point, ByVal sourceDC As LongPtr, ByRef source As Point, _
    ByVal key As Long, ByRef blending As Blend, ByVal flags As Long) As Long
Private Const SRCCOPY As Long = &HCC0020
Private Const ULW_ALPHA As Long = 2
Private Const AC_SRC_ALPHA As Byte = 1

Private memoryDC As LongPtr, bitmap As LongPtr, previous As LongPtr, address As LongPtr
Private location As Point, dimensions As Point

Public Sub Initialize(ByVal x As Long, ByVal y As Long, ByVal width As Long, ByVal height As Long)
    Dim header As BitmapHeader
    location.x = x
    location.y = y
    dimensions.x = width
    dimensions.y = height
    ' Positive height keeps both GDI and OpenGL rows in bottom-up order.
    header.size = LenB(header)
    header.width = width
    header.height = height
    header.planes = 1
    header.bitsPerPixel = 32
    memoryDC = CreateCompatibleDC(0)
    If memoryDC = 0 Then GoTo failed
    bitmap = CreateDIBSection(memoryDC, header, 0, address, 0, 0)
    If bitmap = 0 Or address = 0 Then GoTo failed
    previous = SelectObject(memoryDC, bitmap)
    If previous = 0 Then GoTo failed
    Exit Sub
failed:
    Err.Raise 5, "SheetBitmap.Initialize", "Could not allocate a 32-bit sheet bitmap (Win32 error " & Err.LastDllError & ")."
End Sub

Friend Property Get DeviceContext() As LongPtr
    DeviceContext = memoryDC
End Property

Public Property Get Pixels() As LongPtr
    Pixels = address
End Property

' Called once, after the preview is hidden and before the effect becomes visible.
Public Sub Capture()
    Dim screenDC As LongPtr, result As Long, lastError As Long
    screenDC = GetDC(0)
    If screenDC = 0 Then Err.Raise 5, "SheetBitmap.Capture", "Could not get the display DC."
    result = BitBlt(memoryDC, 0, 0, dimensions.x, dimensions.y, screenDC, location.x, location.y, SRCCOPY)
    If result <> 0 Then result = GdiFlush()
    lastError = Err.LastDllError
    ReleaseDC 0, screenDC
    If result = 0 Then Err.Raise 5, "SheetBitmap.Capture", "Sheet capture failed (Win32 error " & lastError & ")."
End Sub

Public Sub PresentAlpha(ByVal hwnd As LongPtr)
    Dim source As Point, blending As Blend
    blending.constantAlpha = 255
    blending.alphaFormat = AC_SRC_ALPHA
    If UpdateLayeredWindow(hwnd, 0, location, dimensions, memoryDC, source, 0, blending, ULW_ALPHA) = 0 Then _
        Err.Raise 5, "SheetBitmap.PresentAlpha", "Could not update the overlay (Win32 error " & Err.LastDllError & ")."
End Sub

Private Sub Class_Terminate()
    If previous <> 0 Then SelectObject memoryDC, previous
    If bitmap <> 0 Then DeleteObject bitmap
    If memoryDC <> 0 Then DeleteDC memoryDC
End Sub
