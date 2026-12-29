VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} StoreForm
   Caption         =   "Arcanula Store"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "StoreForm.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "StoreForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents shaders As ShaderManager
Attribute shaders.VB_VarHelpID = -1
Private nameSelector As SpellNameSelector
Private sourceChoice As LibrarySource
Private sourcePicker As DynamicControl, locationBox As DynamicControl, browseButton As DynamicControl
Private showingSource As Boolean
Private catalog As DynamicControl, updateButton As DynamicControl, startButton As DynamicControl
Private status As MSForms.Label, heading As MSForms.Label
Private updating As Boolean, startRequested As Boolean, opened As Boolean

' Return the requested action after the modal form has released its subscriptions.
Friend Function ShowStore() As Boolean
    startRequested = False
    Me.Show vbModal
    ShowStore = startRequested
    Unload Me
End Function

Private Sub UserForm_Initialize()
    Me.Caption = "Arcanula  |  Store"
    Me.Width = 478
    Me.Height = 456
    Me.BackColor = RGB(37, 42, 50)
    Me.ForeColor = vbWhite
    Me.Font.Name = "Segoe UI"
    Set shaders = ArcanulaApplication.Shaders

    Set nameSelector = New SpellNameSelector
    nameSelector.Initialize Me, 274, 14
    Set heading = AddLabel("Worksheet effects", 18, 14, 250, 27, 16)
    heading.Font.Bold = True
    AddLabel "FUNCTION", 22, 54, 145, 16, 9
    AddLabel "SHADER", 185, 54, 260, 16, 9

    Set catalog = New DynamicControl
    With catalog.InitializeListBox(Me, vbNullString).Control
        .Left = 18
        .Top = 72
        .Width = 430
        .Height = 158
        .ColumnCount = 2
        .ColumnWidths = "162 pt;250 pt"
        .Font.Size = 11
        .BackColor = RGB(49, 56, 66)
        .ForeColor = vbWhite
        .BorderStyle = fmBorderStyleNone
        .SpecialEffect = fmSpecialEffectFlat
    End With
    AddLabel "Library source", 18, 240, 100, 18, 10
    Set sourcePicker = New DynamicControl
    With sourcePicker.InitializeComboBox(Me, "SelectedSource", Me).Control
        .Left = 122
        .Top = 237
        .Width = 211
        .Height = 21
        .Style = fmStyleDropDownList
        .Font.Size = 10
    End With
    Set browseButton = AddActionButton("BrowseLibrary", "Browse...", 344)
    With browseButton.Control
        .Top = 237
        .Width = 104
        .Height = 21
        .Font.Size = 10
    End With
    Set locationBox = New DynamicControl
    With locationBox.InitializeTextBox(Me).Control
        .Left = 18
        .Top = 264
        .Width = 430
        .Height = 22
        .Font.Size = 10
        .BackColor = RGB(49, 56, 66)
        .ForeColor = vbWhite
        .Locked = True
        .SpecialEffect = fmSpecialEffectFlat
    End With
    Set status = AddLabel("", 18, 296, 430, 62, 10)
    status.WordWrap = True
    status.ForeColor = RGB(171, 220, 242)
    Set updateButton = AddActionButton("UpdateLibrary", "Update library", 18)
    Set startButton = AddActionButton("StartEffects", "Start rendering", 240)
    startButton.Control.Enabled = False
End Sub

Private Function AddLabel(ByVal title As String, ByVal x As Single, ByVal y As Single, _
                         ByVal w As Single, ByVal h As Single, ByVal size As Single) As MSForms.Label
    Dim textLabel As MSForms.Label
    Set textLabel = Me.Controls.Add("Forms.Label.1")
    With textLabel
        .Caption = title
        .Left = x
        .Top = y
        .Width = w
        .Height = h
        .Font.Size = size
        .BackStyle = fmBackStyleTransparent
        .ForeColor = vbWhite
    End With
    Set AddLabel = textLabel
End Function

Private Function AddActionButton(ByVal action As String, ByVal title As String, ByVal x As Single) As DynamicControl
    Dim button As New DynamicControl
    With button.InitializeButton(Me, action, Me).Control
        .Caption = title
        .Left = x
        .Top = 367
        .Width = 208
        .Height = 31
        .Font.Size = 12
        .Font.Bold = True
        .TextAlign = fmTextAlignCenter
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(106, 192, 224)
        .ForeColor = vbWhite
        .BackColor = Me.BackColor
    End With
    Set AddActionButton = button
End Function

Private Sub LoadSourcePicker()
    Set sourceChoice = shaders.ReadLibrarySource()
    showingSource = True
    With sourcePicker.Control
        .Clear
        If sourceChoice.IsCustom Then
            .AddItem "Custom (Power Query)"
        Else
            .AddItem sourceChoice.PublishedLabel
            .AddItem "Local folder"
        End If
    End With
    ShowSource
End Sub

Private Sub ShowSource()
    showingSource = True
    sourcePicker.Control.ListIndex = IIf(sourceChoice.IsLocal, 1, 0)
    locationBox.Control.Value = sourceChoice.Location
    locationBox.Control.ControlTipText = Left$(sourceChoice.Location, 255)
    SetSourceEnabled True
    showingSource = False
End Sub

Private Sub SetSourceEnabled(ByVal enabled As Boolean)
    sourcePicker.Control.Enabled = enabled And Not sourceChoice.IsCustom
    browseButton.Control.Enabled = enabled And Not sourceChoice.IsCustom
End Sub

Public Property Let SelectedSource(ByVal value As String)
    If showingSource Or updating Then Exit Property
    If sourceChoice Is Nothing Then Exit Property
    sourceChoice.SelectLocal (value = "Local folder")
    SourceChanged
End Property

Private Sub SourceChanged()
    ShowSource
    startButton.Control.Enabled = Not sourceChoice.HasChanged And catalog.Control.ListCount > 0
    If sourceChoice.HasChanged Then
        status.Caption = "Select Update library to load this source. Close the store to discard the selection."
    ElseIf startButton.Control.Enabled Then
        status.Caption = "Ready to start with the installed effects."
    Else
        status.Caption = "Select Update library to load the effects."
    End If
End Sub

Public Sub BrowseLibrary()
    If updating Or sourceChoice Is Nothing Then Exit Sub
    If sourceChoice.IsCustom Then Exit Sub
    On Error GoTo failed
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Choose an Arcanula clone or its ShaderLibrary folder"
        .AllowMultiSelect = False
        If .Show <> -1 Then Exit Sub
        sourceChoice.SelectFolder CStr(.SelectedItems(1))
    End With
    SourceChanged
    Exit Sub
failed:
    status.Caption = Err.Description
End Sub

Private Sub UserForm_Activate()
    ' Dialogs and Power Query can activate the same store again.
    If opened Then Exit Sub
    opened = True
    On Error GoTo unavailable
    LoadSourcePicker
    If shaders.NeedsLibrarySetup Then
        status.Caption = "Select Update library to install the available effects."
        Me.Repaint
        If MsgBox("Set up Power Query and load the shader library from the following location?" & _
                  vbCrLf & vbCrLf & sourceChoice.Location, _
                  vbOKCancel Or vbQuestion Or vbDefaultButton2, "Arcanula") = vbOK Then UpdateLibrary
        Exit Sub
    End If
    DisplayMappings shaders.CurrentLibrary.ReadMappings()
    status.Caption = "Rendering is stopped. Update the library or start with the installed effects."
    Exit Sub
unavailable:
    status.Caption = "Cannot read installed effects. " & Err.Description
End Sub

Private Sub DisplayMappings(ByVal mappings As Object)
    Dim functionName As Variant
    With catalog.Control
        .Clear
        For Each functionName In mappings.Keys
            .AddItem CStr(functionName)
            .List(.ListCount - 1, 1) = mappings(functionName)
        Next functionName
    End With
    heading.Caption = "Worksheet effects  (" & mappings.Count & ")"
    startButton.Control.Enabled = True
End Sub

Private Sub shaders_UpdatingTable(ByVal tableName As String)
    status.Caption = "Updating " & tableName & "..."
    Me.Repaint
End Sub

Public Sub UpdateLibrary()
    Dim mappings As Object
    If updating Then Exit Sub
    On Error GoTo failed
    startButton.Control.Enabled = False
    If ArcanulaApplication.EffectsActive Then Err.Raise 5, , "Stop rendering before updating."
    If sourceChoice Is Nothing Then LoadSourcePicker
    updating = True
    SetSourceEnabled False
    updateButton.Control.Enabled = False
    status.Caption = "Connecting to the library..."
    Me.Repaint
    Set mappings = shaders.UpdateLibrary(sourceChoice)
    DisplayMappings mappings
    status.Caption = "Library updated. Start rendering to use the new effects."
finish:
    updating = False
    If Not sourceChoice Is Nothing Then SetSourceEnabled True
    updateButton.Control.Enabled = True
    Exit Sub
failed:
    startButton.Control.Enabled = False
    status.Caption = "Update failed. " & Err.Description
    Debug.Print status.Caption
    catalog.Control.Clear
    heading.Caption = "Worksheet effects"
    Resume finish
End Sub

Public Sub StartEffects()
    If updating Or Not startButton.Control.Enabled Then Exit Sub
    If sourceChoice.HasChanged Then Exit Sub
    startRequested = True
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If updating Then
        Cancel = True
    ElseIf CloseMode = vbFormControlMenu Then
        Cancel = True
        Me.Hide
    Else
        Set sourcePicker = Nothing
        Set locationBox = Nothing
        Set browseButton = Nothing
        Set sourceChoice = Nothing
        Set nameSelector = Nothing
        Set catalog = Nothing
        Set startButton = Nothing
        Set updateButton = Nothing
        Set shaders = Nothing
    End If
End Sub
