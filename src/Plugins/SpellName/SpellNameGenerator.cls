VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SpellNameGenerator"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' The sequence includes unmapped calls and both arms of every IF.
Public Function Generate(ByVal names As Collection) As String
    Dim i As Long, j As Long, word As String, piece As String, previous As String
    Dim joined As String, tail As Boolean, n As Long, merge As Boolean
    i = 1
    Do While i <= names.Count
        word = UCase$(CStr(names(i)))
        If Len(word) = 0 Then Err.Raise 5, "SpellNameGenerator", "Empty function name."
        j = i + 1
        Do While j <= names.Count
            If UCase$(CStr(names(j))) <> word Then Exit Do
            j = j + 1
        Loop
        tail = (j > names.Count)
        If i = 1 And tail Then
            piece = word
        Else
            n = (Len(word) + 1) \ 2
            If tail And Len(word) > 1 Then n = Len(word) \ 2
            If n > 3 Then n = 3
            If tail Then piece = Right$(word, n) Else piece = Left$(word, n)
        End If

        ' Resolve the boundary on the original pieces, then keep all repeat vowels.
        merge = False
        If i > 1 Then
            If IsVowel(Left$(piece, 1)) Then
                merge = (Right$(previous, 1) = Left$(piece, 1))
            ElseIf Not IsVowel(Right$(previous, 1)) Then
                If HasConsonantPair(Right$(joined, 2)) Or HasConsonantPair(Left$(piece, 2)) Then
                    joined = joined & Bridge(word, Len(piece), tail)
                End If
            End If
        End If
        previous = piece
        If j > i + 1 Then piece = Stretch(piece, word, j - i - 1)
        If merge Then piece = Mid$(piece, 2)
        joined = joined & piece
        i = j
    Loop
    Generate = joined
End Function

Private Function IsVowel(ByVal ch As String) As Boolean
    IsVowel = (ch Like "[AEIOU]")
End Function

Private Function HasConsonantPair(ByVal pair As String) As Boolean
    HasConsonantPair = (pair Like "[!AEIOU][!AEIOU]")
End Function

' Walk away from the cut, keeping the nearest contiguous vowel group in reading order.
Private Function Bridge(ByVal word As String, ByVal kept As Long, ByVal tail As Boolean) As String
    Dim i As Long, direction As Long, ch As String, vowels As String
    If tail Then
        i = Len(word) - kept
        direction = -1
    Else
        i = kept + 1
        direction = 1
    End If
    Do While i >= 1 And i <= Len(word)
        ch = Mid$(word, i, 1)
        If IsVowel(ch) Then
            If tail Then vowels = ch & vowels Else vowels = vowels & ch
        ElseIf Len(vowels) > 0 Then
            Exit Do
        End If
        i = i + direction
    Loop
    If Len(vowels) = 0 Then vowels = "E"
    Bridge = vowels
End Function

Private Function Stretch(ByVal piece As String, ByVal word As String, ByVal extra As Long) As String
    Dim i As Long, ch As String
    For i = Len(piece) To 1 Step -1
        ch = Mid$(piece, i, 1)
        If IsVowel(ch) Then
            Stretch = Left$(piece, i) & String$(extra, ch) & Mid$(piece, i + 1)
            Exit Function
        End If
    Next i
    For i = Len(word) To 1 Step -1
        ch = Mid$(word, i, 1)
        If IsVowel(ch) Then Exit For
    Next i
    If i = 0 Then ch = "E"
    Stretch = String$(extra, ch) & piece
End Function
