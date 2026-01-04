'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = False
'Attribute VB_Exposed = False
'VERSION 1.0 CLASS
'BEGIN
'  MultiUse = -1  'True
'End
'Attribute VB_Name = "RegexNode"
'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = False
'Attribute VB_Exposed = False

' RegexNode Class - Individual pattern element
'
' MIT License
' Copyright (c) 2026 Andrew Blount, Realhound.com
' https://github.com/andrewblount
' Date: January 4, 2026
'
' Permission is hereby granted, free of charge, to any person obtaining a copy
' of this software and associated documentation files (the "Software"), to deal
' in the Software without restriction, including without limitation the rights
' to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
' copies of the Software, and to permit persons to whom the Software is
' furnished to do so, subject to the following conditions:
'
' The above copyright notice and this permission notice shall be included in all
' copies or substantial portions of the Software.
'
' THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
' IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
' FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
' AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
' LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
' OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
' SOFTWARE.

Option Compare Database
Option Explicit

' Node properties
Public NodeType As NodeType
Public Value As String
Public QuantifierMin As Long
Public QuantifierMax As Long
Public IsGreedy As Boolean
Public AnchorType As AnchorType
Public ChildNodes As Collection

' Initialize
Private Sub Class_Initialize()
    Set ChildNodes = New Collection
    QuantifierMin = 1
    QuantifierMax = 1
    IsGreedy = True  ' Default to greedy
End Sub

' Check if character matches this node
Public Function matches(char As String, Position As Long, text As String, IgnoreCase As Boolean) As Boolean
    Select Case NodeType
        Case ntLiteral
            If IgnoreCase Then
                matches = (UCase(char) = UCase(Value))
            Else
                matches = (char = Value)
            End If
            
        Case ntCharClass
            matches = MatchesCharClass(char, IgnoreCase)
            
        Case ntDot
            matches = (char <> vbCr And char <> vbLf)
            
        Case ntAnchor
            matches = MatchesAnchor(Position, text)
            
        Case ntGroupStart, ntGroupEnd
            matches = True ' Groups don't consume characters
            
        Case Else
            matches = False
    End Select
End Function

' Private helper methods
Private Function MatchesCharClass(char As String, IgnoreCase As Boolean) As Boolean
    Dim i As Long
    Dim isNegated As Boolean
    Dim classChars As String
    Dim found As Boolean
    
    classChars = Value
    isNegated = (Left(classChars, 1) = "^")
    If isNegated Then classChars = Mid(classChars, 2)
    
    found = False
    
    ' Handle predefined character classes first
    If classChars = "0-9" Then ' \d
        ' Debug.Print "Matching \d against '" & char & "'"
        found = (char >= "0" And char <= "9")
        ' Debug.Print "Result: " & found
    ElseIf classChars = "^0-9" Then ' \D
        found = Not (char >= "0" And char <= "9")
    ElseIf classChars = "A-Za-z0-9_" Then ' \w
        ' Debug.Print "Matching \w against '" & char & "'"
        found = ((char >= "A" And char <= "Z") Or (char >= "a" And char <= "z") Or (char >= "0" And char <= "9") Or char = "_")
        ' Debug.Print "Result: " & found
    ElseIf classChars = "^A-Za-z0-9_" Then ' \W
        found = Not ((char >= "A" And char <= "Z") Or (char >= "a" And char <= "z") Or (char >= "0" And char <= "9") Or char = "_")
    ElseIf classChars = " " & vbTab & vbCr & vbLf Then ' \s - exact match
        ' Debug.Print "Matching \s against '" & char & "'"
        found = (char = " " Or char = vbTab Or char = vbCr Or char = vbLf)
        ' Debug.Print "Result: " & found
    ElseIf Left(classChars, 1) = "^" And Mid(classChars, 2) = " " & vbTab & vbCr & vbLf Then ' \S
        found = Not (char = " " Or char = vbTab Or char = vbCr Or char = vbLf)
    Else
        ' Handle custom character classes and ranges
        found = MatchesCustomCharClass(classChars, char, IgnoreCase)
    End If
    
    ' Apply negation if needed
    If isNegated Then
        found = Not found
    End If
    
    MatchesCharClass = found
End Function

Private Function MatchesCustomCharClass(classChars As String, char As String, IgnoreCase As Boolean) As Boolean
    Dim i As Long
    Dim found As Boolean
    
    found = False
    i = 1
    Do While i <= Len(classChars)
        Dim currentChar As String
        currentChar = Mid(classChars, i, 1)
        
        ' Check for range pattern (e.g., a-z)
        If Mid(classChars, i + 1, 1) = "-" And i + 2 <= Len(classChars) Then
            Dim startChar As String, endChar As String
            startChar = currentChar
            endChar = Mid(classChars, i + 2, 1)
            
            ' Handle null character in ranges
            If (startChar = vbNullChar And char = vbNullChar) Or (endChar = vbNullChar And char = vbNullChar) Then
                found = True
                Exit Do
            ElseIf startChar <> vbNullChar And endChar <> vbNullChar And char <> vbNullChar Then
                If IgnoreCase Then
                    If UCase(char) >= UCase(startChar) And UCase(char) <= UCase(endChar) Then
                        found = True
                        Exit Do
                    End If
                Else
                    If char >= startChar And char <= endChar Then
                        found = True
                        Exit Do
                    End If
                End If
            End If
            
            i = i + 3
        Else
            ' Direct character comparison
            If char = currentChar Then
                found = True
            ElseIf IgnoreCase And currentChar <> vbNullChar And char <> vbNullChar Then
                If UCase(char) = UCase(currentChar) Then
                    found = True
                End If
            End If
            If found Then Exit Do
            i = i + 1
        End If
    Loop
    
    ' Handle special case for single character classes like [#]
    If Not found And Len(classChars) = 1 Then
        If IgnoreCase Then
            found = (UCase(char) = UCase(classChars))
        Else
            found = (char = classChars)
        End If
    End If
    
    MatchesCustomCharClass = found
End Function

Private Function MatchesAnchor(Position As Long, text As String) As Boolean
    Select Case AnchorType
        Case atStart
            MatchesAnchor = (Position = 1)
        Case atEnd
            MatchesAnchor = (Position > Len(text))
        Case atWordBoundary
            MatchesAnchor = IsWordBoundary(Position, text)
        Case Else
            MatchesAnchor = False
    End Select
End Function

Private Function IsWordBoundary(Position As Long, text As String) As Boolean
    Dim prevIsWord As Boolean, currIsWord As Boolean
    
    If Position = 1 Then
        prevIsWord = False
    Else
        Dim prevChar As String
        prevChar = Mid(text, Position - 1, 1)
        prevIsWord = (prevChar Like "[A-Za-z0-9_]")
    End If
    
    If Position > Len(text) Then
        currIsWord = False
    Else
        Dim currChar As String
        currChar = Mid(text, Position, 1)
        currIsWord = (currChar Like "[A-Za-z0-9_]")
    End If
    
    IsWordBoundary = (prevIsWord Xor currIsWord)
End Function