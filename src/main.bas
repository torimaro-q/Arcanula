Attribute VB_Name = "main"
Option Explicit

Public Sub OpenArcanula()
    On Error GoTo failed
    ArcanulaApplication.OpenStore
    Exit Sub
failed:
    MsgBox Err.Description, vbExclamation, "Arcanula"
End Sub

Public Sub StopArcanula()
    ArcanulaApplication.StopEffects
End Sub

Public Sub OpenDebugForm()
    ArcanulaApplication.OpenDebugForm
End Sub
