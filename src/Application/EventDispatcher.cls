VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "EventDispatcher"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Event SpellTriggered(ByVal batch As FunctionBatch)

Public Sub Publish(ByVal batch As FunctionBatch)
    If batch.Count = 0 Then Exit Sub
    batch.Seal
    RaiseEvent SpellTriggered(batch)
End Sub
