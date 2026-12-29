VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FormulaAnalyzer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Token indexes let IF skip an entire argument, including any nested calls.
Private tokens() As String, positions() As Long, closing() As Long
Private expression As String, tokenCount As Long, path As String
Private result As Excel.Range, mappings As Object, effects As FunctionBatch

Public Property Get BranchPath() As String
    BranchPath = path
End Property

Public Function Analyze(ByVal cell As Excel.Range, ByVal functions As Object) As FunctionBatch
    Dim opening As Long, leading As String
    Set effects = New FunctionBatch
    Set Analyze = effects
    path = vbNullString
    expression = cell.Formula
    opening = InStr(1, expression, "(", vbBinaryCompare)
    If opening < 2 Or Left$(expression, 1) <> "=" Then Exit Function
    leading = Trim$(Mid$(expression, 2, opening - 2))
    If Left$(leading, 1) = "+" Then leading = LTrim$(Mid$(leading, 2))
    If Left$(leading, 1) = "@" Then leading = LTrim$(Mid$(leading, 2))
    leading = UCase$(leading)
    If Not functions.Exists(leading) Then Exit Function

    ' Retain Excel's full DirectPrecedents support for a single ordinary call.
    If leading <> "IF" And InStr(opening + 1, expression, "(", vbBinaryCompare) = 0 Then
        effects.Add leading, cell
        Exit Function
    End If
    If Not Tokenize() Then Exit Function
    Set result = cell
    Set mappings = functions
    Walk 1, tokenCount, Nothing
End Function

' Read every call in lexical order without evaluating IF or consulting the effect map.
Public Function FunctionNames(ByVal formulaText As String) As Collection
    Dim names As New Collection, i As Long, first As String
    Set FunctionNames = names
    If Left$(formulaText, 1) <> "=" Then Exit Function
    expression = formulaText
    If Not Tokenize() Then Exit Function
    For i = 1 To tokenCount - 1
        If tokens(i + 1) = "(" Then
            first = Left$(tokens(i), 1)
            If IsWordChar(first) And Not (first Like "[0-9.$]") Then names.Add tokens(i)
        End If
    Next i
End Function

' Strings, quoted sheet names, table fields and array literals are opaque.
Private Function Tokenize() As Boolean
    Dim stack() As Long, depth As Long, i As Long, start As Long, n As Long
    Dim ch As String, delimiter As String, nesting As Long
    n = Len(expression)
    ReDim tokens(0 To n + 1)
    ReDim positions(0 To n + 1)
    ReDim closing(0 To n + 1)
    ReDim stack(1 To n)
    tokenCount = 0
    i = 2
    Do While i <= n
        ch = Mid$(expression, i, 1)
        start = i
        i = i + 1
        Select Case ch
            Case " ", vbTab, vbCr, vbLf
                start = 0
            Case """", "'"
                i = AfterQuote(i, ch)
            Case "[", "{"
                If ch = "[" Then delimiter = "]" Else delimiter = "}"
                nesting = 1
                Do While i <= n And nesting > 0
                    ch = Mid$(expression, i, 1)
                    i = i + 1
                    If ch = delimiter Then nesting = nesting - 1
                    If ch = "[" And delimiter = "]" Then nesting = nesting + 1
                    If ch = """" And delimiter = "}" Then i = AfterQuote(i, ch)
                Loop
                If nesting > 0 Then Exit Function
            Case "("
                depth = depth + 1
                stack(depth) = tokenCount + 1
            Case ")"
                If depth = 0 Then Exit Function
                closing(stack(depth)) = tokenCount + 1
                depth = depth - 1
            Case Else
                If IsWordChar(ch) Then
                    Do While i <= n
                        If Not IsWordChar(Mid$(expression, i, 1)) Then Exit Do
                        i = i + 1
                    Loop
                End If
        End Select
        If start > 0 Then
            tokenCount = tokenCount + 1
            tokens(tokenCount) = UCase$(Mid$(expression, start, i - start))
            positions(tokenCount) = start
        End If
    Loop
    Tokenize = (depth = 0)
End Function

Private Function AfterQuote(ByVal i As Long, ByVal delimiter As String) As Long
    Do While i <= Len(expression)
        i = InStr(i, expression, delimiter, vbBinaryCompare)
        If i = 0 Then Exit Do
        i = i + 1
        If Mid$(expression, i, 1) <> delimiter Then
            AfterQuote = i
            Exit Function
        End If
        i = i + 1
    Loop
    AfterQuote = Len(expression) + 1
End Function

Private Function IsWordChar(ByVal ch As String) As Boolean
    IsWordChar = (ch Like "[A-Za-z0-9_.$\]" Or AscW(ch) < 0 Or AscW(ch) > 127)
End Function

' Each reference belongs to the nearest mapped call. Unmapped helpers share its inputs.
Private Sub Walk(ByVal first As Long, ByVal last As Long, ByVal inputs As Collection)
    Dim i As Long, token As String, scope As Collection, lastToken As Long
    i = first
    Do While i <= last
        token = tokens(i)
        If tokens(i + 1) = "(" And IsWordChar(Left$(token, 1)) Then
            lastToken = closing(i + 1)
            If mappings.Exists(token) Then
                Set scope = New Collection
                effects.Add token, result, scope
            Else
                Set scope = inputs
            End If
            If token = "IF" Then
                WalkIf i + 2, lastToken - 1, scope
            Else
                Walk i + 2, lastToken - 1, scope
            End If
            i = lastToken
        ElseIf Not inputs Is Nothing Then
            If tokens(i + 1) <> "!" And IsLocalReference(i) Then
                If i + 2 <= last And tokens(i + 1) = ":" Then
                    If IsRangePair(token, tokens(i + 2)) Then
                        inputs.Add token & ":" & tokens(i + 2)
                        i = i + 2
                    End If
                ElseIf IsCellAddress(token) Then
                    inputs.Add token
                End If
            ElseIf tokens(i - 1) = "!" And tokens(i + 1) = ":" Then
                i = i + 2
            End If
        End If
        i = i + 1
    Loop
End Sub

Private Function IsLocalReference(ByVal i As Long) As Boolean
    Dim qualifier As String
    If tokens(i - 1) <> "!" Then
        IsLocalReference = True
    ElseIf i > 2 Then
        qualifier = tokens(i - 2)
        If Left$(qualifier, 1) = "'" Then qualifier = Replace(Mid$(qualifier, 2, Len(qualifier) - 2), "''", "'")
        IsLocalReference = (qualifier = UCase$(result.Worksheet.Name))
    End If
End Function

Private Function IsCellAddress(ByVal token As String) As Boolean
    Dim i As Long, column As Long, rowText As String
    token = Replace(token, "$", "")
    i = 1
    Do While Mid$(token, i, 1) Like "[A-Z]"
        If i > 3 Then Exit Function
        column = column * 26 + Asc(Mid$(token, i, 1)) - 64
        i = i + 1
    Loop
    If column = 0 Or column > 16384 Then Exit Function
    rowText = Mid$(token, i)
    If Len(rowText) = 0 Or Len(rowText) > 7 Or rowText Like "*[!0-9]*" Then Exit Function
    IsCellAddress = (CLng(rowText) >= 1 And CLng(rowText) <= 1048576)
End Function

Private Function IsRangePair(ByVal a As String, ByVal b As String) As Boolean
    a = Replace(a, "$", "")
    b = Replace(b, "$", "")
    If Not (a & b Like "*[!A-Z]*") Then
        ' Whole columns such as B:D.
        IsRangePair = IsCellAddress(a & "1") And IsCellAddress(b & "1")
    ElseIf Not (a & b Like "*[!0-9]*") Then
        ' Whole rows such as 2:5.
        IsRangePair = IsCellAddress("A" & a) And IsCellAddress("A" & b)
    Else
        IsRangePair = IsCellAddress(a) And IsCellAddress(b)
    End If
End Function

Private Sub WalkIf(ByVal first As Long, ByVal last As Long, ByVal inputs As Collection)
    Dim i As Long, comma As Long, secondComma As Long, choice As String
    i = first
    secondComma = last + 1
    Do While i <= last
        If tokens(i) = "(" Then
            i = closing(i)
        ElseIf tokens(i) = "," Then
            If comma = 0 Then
                comma = i
            Else
                secondComma = i
                Exit Do
            End If
        End If
        i = i + 1
    Loop
    If comma = 0 Then Exit Sub
    choice = ChooseBranch(first, comma)
    path = path & choice
    Walk first, comma - 1, inputs
    Select Case choice
        Case "T"
            Walk comma + 1, secondComma - 1, inputs
        Case "F"
            Walk secondComma + 1, last, inputs
    End Select
End Sub

' Ask Excel to coerce the logical test using IF semantics. Never evaluate either result.
' Unknown, volatile or context-dependent conditions must not light the wrong branch.
Private Function ChooseBranch(ByVal first As Long, ByVal comma As Long) As String
    Dim i As Long, token As String, test As String, answer As Variant
    ChooseBranch = "?"
    If first >= comma Then Exit Function
    For i = first To comma - 1
        token = tokens(i)
        Select Case token
            Case "(", ")", ",", "+", "-", "*", "/", "^", "%", "&", "=", "<", ">", ":", "TRUE", "FALSE"
            Case "AND", "OR", "NOT", "IF", "SUM", "AVERAGE", "MIN", "MAX", "ABS", "MOD", "ROUND", "SQRT", _
                 "COUNT", "COUNTA", "COUNTIF", "ISBLANK", "ISNUMBER", "ISTEXT", "LEN", "EXACT"
                If tokens(i + 1) <> "(" Then Exit Function
            Case Else
                If Left$(token, 1) <> """" And Not IsNumeric(token) And Not IsCellAddress(token) Then Exit Function
        End Select
    Next i
    test = "=IF(" & Trim$(Mid$(expression, positions(first), positions(comma) - positions(first))) & ",1,0)"
    If Len(test) > 255 Then Exit Function
    On Error GoTo unavailable
    answer = result.Worksheet.Evaluate(test)
    If IsError(answer) Or IsArray(answer) Or IsEmpty(answer) Or IsNull(answer) Then Exit Function
    If answer = 1 Then ChooseBranch = "T"
    If answer = 0 Then ChooseBranch = "F"
unavailable:
End Function
