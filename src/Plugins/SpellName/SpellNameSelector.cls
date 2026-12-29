VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SpellNameSelector"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Both forms edit the same workbook-level setting.
Private picker As DynamicControl

Public Sub Initialize(ByVal host As Object, ByVal x As Single, ByVal y As Single)
    Dim title As MSForms.Label, target As Object
    Set title = host.Controls.Add("Forms.Label.1")
    With title
        .Caption = "Spell names"
        .Left = x
        .Top = y + 3
        .Width = 76
        .Height = 18
        .Font.Name = "Segoe UI"
        .Font.Size = 10
        .ForeColor = vbWhite
        .BackStyle = fmBackStyleTransparent
    End With
    Set target = ArcanulaApplication
    Set picker = New DynamicControl
    With picker.InitializeComboBox(host, "SpellNameMode", target).Control
        .Left = x + 78
        .Top = y
        .Width = 96
        .Height = 21
        .Font.Name = "Segoe UI"
        .Font.Size = 10
        .Style = fmStyleDropDownList
        .AddItem "Off"
        .AddItem "Composite"
        .AddItem "All"
    End With
    Refresh
End Sub

Public Sub Refresh()
    If picker.Control.Value <> ArcanulaApplication.SpellNameMode Or picker.Control.ListIndex < 0 Then _
        picker.Control.Value = ArcanulaApplication.SpellNameMode
End Sub
