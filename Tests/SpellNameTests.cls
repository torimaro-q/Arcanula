VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SpellNameTests"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' RunNaming uses only formula text. Run also exercises the plugin in a scratch workbook.
Private analyzer As New FormulaAnalyzer
Private generator As New SpellNameGenerator

Private Sub Expect(ByVal formula As String, ByVal expected As String)
    Dim actual As String
    actual = generator.Generate(analyzer.FunctionNames(formula))
    If actual <> expected Then Err.Raise 5, "SpellNameTests", formula & " expected " & expected & ", got " & actual
    Debug.Print "PASS " & formula & " -> " & actual
End Sub

Public Sub RunNaming()
    Expect "=SUM(A1:A3)", "SUM"
    Expect "=if(A1>0,sum(B1:B3),average(C1:C3))", "ISUAGE"
    Expect "=IF(A1,MAX(B1),AVERAGE(C1))", "IMAGE"
    Expect "=ABS(ROUND(A1,0))", "ABOUND"
    Expect "=ABS(SQRT(A1))", "ABERT"
    Expect "=SUM(SUM(SUM(A1:A3)))", "SUUUM"
    Expect "=SUM(SUM(SUM(SUM(SUM(A1)))))", "SUUUUUM"
    Expect "=IF(A1,SUM(SUM(B1)),AVERAGE(C1))", "ISUUAGE"
    Expect "=IF(ABS(A1)>0,ROUND(A1,0),AVERAGE(C1))", "IABROUAGE"
    Expect "=ABS(ROUND(ROUND(A1,1),0))", "ABOUUND"
    Expect "=X(X(1))", "EX"
    Expect "=SUM('SQRT()'!A1,Table1[ROUND()],""IF(""""SUM()"""")"")", "SUM"
    Expect "=SUM(1)+MYSTERY(2)", "SUERY"
    Expect "=IF(A1,SUM(1),""AVERAGE()"")", "IM"
    Expect "=1+(2*3)", ""
    Expect "=SUM((A1)", ""
End Sub

Private Sub CheckBatch(ByVal dispatcher As EventDispatcher, ByVal renderer As SheetRenderer, _
                       ByVal batch As FunctionBatch, ByVal expected As String)
    Dim actual As String
    renderer.BeginBatch batch
    dispatcher.Publish batch
    actual = renderer.Summary
    renderer.EndBatch
    If actual <> expected Then Err.Raise 5, "SpellNameTests", "Expected [" & expected & "], got [" & actual & "]"
    Debug.Print "PASS spell requests [" & actual & "]"
End Sub

Private Sub InitializeRenderer(ByVal renderer As SheetRenderer)
    Dim settings As New RenderOptions
    Dim rows(0 To 1, 0 To 5) As Variant
    rows(0, 0) = "maxEffects": rows(1, 0) = 3
    rows(0, 1) = "frameCount": rows(1, 1) = 50
    rows(0, 2) = "fps": rows(1, 2) = 60
    rows(0, 3) = "sourceMargin": rows(1, 3) = 48
    rows(0, 4) = "spellFadeInEnd": rows(1, 4) = 0.13
    rows(0, 5) = "spellFadeOutStart": rows(1, 5) = 0.55
    settings.Initialize rows
    renderer.Initialize settings
End Sub

Public Sub Run()
    Dim scratch As Excel.Workbook, message As String, functions As Object
    Dim dispatcher As New EventDispatcher, renderer As New SheetRenderer, names As New SpellNamePlugin
    Dim plugins As New PluginManager, batch As FunctionBatch
    On Error GoTo failed
    RunNaming
    Set scratch = Application.Workbooks.Add(xlWBATWorksheet)
    InitializeRenderer renderer
    names.Initialize dispatcher, renderer, generator
    plugins.Register names
    plugins.SetEnabled "spellName", True
    Set functions = CreateObject("Scripting.Dictionary")
    functions.Add "IF", True
    functions.Add "SUM", True
    functions.Add "AVERAGE", True
    With scratch.Worksheets(1)
        .Range("A1").Value2 = 1
        .Range("B2").Formula = "=IF(A1>0,SUM(1),AVERAGE(2))"
        .Range("C2").Formula = "=SUM(3)"
        .Range("D2").Formula = "=SUM(4)"
        Set batch = analyzer.Analyze(.Range("B2"), functions)
        batch.Append analyzer.Analyze(.Range("C2"), functions)
        batch.Append analyzer.Analyze(.Range("D2"), functions)
        CheckBatch dispatcher, renderer, batch, "B2 [ISUAGE]"
        names.ShowSingles = True
        CheckBatch dispatcher, renderer, batch, "B2 [ISUAGE], C2 [SUM]"
        .Range("A1").Value2 = -1
        Set batch = analyzer.Analyze(.Range("B2"), functions)
        If batch.FunctionName(2) <> "AVERAGE" Then Err.Raise 5, "SpellNameTests", "Expected the false branch."
        CheckBatch dispatcher, renderer, batch, "B2 [ISUAGE]"
        plugins.SetEnabled "spellName", False
        CheckBatch dispatcher, renderer, batch, ""
        plugins.SetEnabled "spellName", True
        .Range("B2").Formula = "=SUM(SUM(SUM(1)))"
        Set batch = analyzer.Analyze(.Range("B2"), functions)
        CheckBatch dispatcher, renderer, batch, "B2 [SUUUM]"
    End With
    plugins.Terminate
    CheckBatch dispatcher, renderer, batch, ""
    scratch.Close SaveChanges:=False
    Exit Sub
failed:
    message = Err.Description
    On Error Resume Next
    plugins.Terminate
    If Not scratch Is Nothing Then scratch.Close SaveChanges:=False
    On Error GoTo 0
    Err.Raise 5, "SpellNameTests", message
End Sub
