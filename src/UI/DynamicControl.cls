VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DynamicControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal ms As Long)
Private WithEvents labelControl As MSForms.Label
Attribute labelControl.VB_VarHelpID = -1
Private WithEvents comboBoxControl As MSForms.ComboBox
Attribute comboBoxControl.VB_VarHelpID = -1
Private WithEvents listBoxControl As MSForms.ListBox
Attribute listBoxControl.VB_VarHelpID = -1
Private wrappedControl As Object
Private targetObject As Object, parentForm As Object
Private targetMember As String

Public Event SelectionChanged()

Public Property Get Control() As Object
    Set Control = wrappedControl
End Property

Private Sub InitializeControl(ByVal controlName As String, ByVal parent As Object, _
                              ByVal methodName As String, ByVal methodParent As Object)
    Set wrappedControl = parent.Controls.Add(controlName)
    targetMember = methodName
    Set targetObject = methodParent
End Sub

Public Function InitializeButton(ByVal parent As Object, ByVal methodName As String, ByVal methodParent As Object) As DynamicControl
    Set parentForm = parent
    InitializeControl "Forms.Label.1", parent, methodName, methodParent
    Set labelControl = wrappedControl
    Set InitializeButton = Me
End Function

Public Function InitializeComboBox(ByVal parent As Object, ByVal methodName As String, ByVal methodParent As Object) As DynamicControl
    InitializeControl "Forms.ComboBox.1", parent, methodName, methodParent
    Set comboBoxControl = wrappedControl
    Set InitializeComboBox = Me
End Function

Public Function InitializeListBox(ByVal parent As Object, ByVal methodName As String, _
                                  Optional ByVal methodParent As Object = Nothing) As DynamicControl
    InitializeControl "Forms.ListBox.1", parent, methodName, methodParent
    Set listBoxControl = wrappedControl
    Set InitializeListBox = Me
End Function

Public Function InitializeTextBox(ByVal parent As Object) As DynamicControl
    Set wrappedControl = parent.Controls.Add("Forms.TextBox.1")
    Set InitializeTextBox = Me
End Function

Private Sub comboBoxControl_Change()
    SetTargetValue
End Sub

Private Sub listBoxControl_Change()
    RaiseEvent SelectionChanged
    If Len(targetMember) > 0 Then SetTargetValue
End Sub

Private Sub SetTargetValue()
    On Error GoTo callFailed
    CallByName targetObject, targetMember, VbLet, wrappedControl.Value
    Exit Sub
callFailed:
    Debug.Print "DynamicControl: " & targetMember & " (" & Err.Number & ") " & Err.Description
End Sub

Private Sub labelControl_Click()
    ' Finish repainting before calling actions that draw into the form.
    On Error Resume Next
    With labelControl
        .BackColor = RGB(127, 200, 200)
        parentForm.Repaint
        Sleep 100
        .BackColor = parentForm.BackColor
        Sleep 100
        parentForm.Repaint
    End With
    On Error GoTo callFailed
    CallByName targetObject, targetMember, VbMethod
    Exit Sub
callFailed:
    Debug.Print "DynamicControl: " & targetMember & " (" & Err.Number & ") " & Err.Description
End Sub
