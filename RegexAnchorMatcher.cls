'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = False
'Attribute VB_Exposed = False
'VERSION 1.0 CLASS
'BEGIN
''  MultiUse = -1  'True
'END
'Attribute VB_Name = "RegexAnchorMatcher"
'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = False
'Attribute VB_Exposed = False

' RegexAnchorMatcher Class - Handles anchor matching (^, $, \b)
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

' Properties
Private m_Pattern As RegexPattern
Private m_IgnoreCase As Boolean
Private m_Multiline As Boolean

Public Property Set pattern(Value As RegexPattern)
    Set m_Pattern = Value
End Property

Public Property Let IgnoreCase(Value As Boolean)
    m_IgnoreCase = Value
End Property

Public Property Let Multiline(Value As Boolean)
    m_Multiline = Value
End Property

' Match anchor
Public Function MatchAnchor(node As RegexNode, text As String, currentPos As Long) As Boolean
    On Error GoTo ErrorHandler
    
    'Debug.Print "MatchAnchor: type=" & node.AnchorType & " at pos " & currentPos & " value='" & node.Value & "'"
    
    ' Safety check for anchor type
    If node.AnchorType = 0 Then
        'Debug.Print "*** ERROR: Anchor node has no anchor type set! ***"
        MatchAnchor = False
        Exit Function
    End If
    
    'Debug.Print "About to check anchor type in Select Case"
    Select Case node.AnchorType
        Case atStart
            'Debug.Print "Processing atStart anchor"
            If m_Multiline Then
                'Debug.Print "Multiline mode: checking position and line breaks"
                If currentPos = 1 Then
                    MatchAnchor = True
                ElseIf currentPos > 1 And currentPos <= Len(text) + 1 Then
                    Dim prevChar As String
                    prevChar = Mid(text, currentPos - 1, 1)
                    MatchAnchor = (prevChar = vbCr Or prevChar = vbLf)
                Else
                    MatchAnchor = False
                End If
            Else
                'Debug.Print "Single line mode: checking if position = 1"
                MatchAnchor = (currentPos = 1)
            End If
            
        Case atEnd
            'Debug.Print "Processing atEnd anchor"
            If m_Multiline Then
                If currentPos > Len(text) Then
                    MatchAnchor = True
                ElseIf currentPos >= 1 And currentPos <= Len(text) Then
                    Dim currChar As String
                    currChar = Mid(text, currentPos, 1)
                    MatchAnchor = (currChar = vbCr Or currChar = vbLf)
                Else
                    MatchAnchor = False
                End If
            Else
                MatchAnchor = (currentPos > Len(text) Or currentPos = Len(text) + 1)
            End If
            
        Case atWordBoundary
            'Debug.Print "Processing atWordBoundary anchor"
            MatchAnchor = IsWordBoundary(currentPos, text)
            
        Case Else
            'Debug.Print "Unknown anchor type: " & node.AnchorType
            MatchAnchor = False
    End Select
    
    'Debug.Print "Anchor match result: " & MatchAnchor
    Exit Function
    
ErrorHandler:
    'Debug.Print "*** ERROR in MatchAnchor: " & err.Description & " at line " & Erl
    'Debug.Print "*** AnchorType=" & node.AnchorType & " currentPos=" & currentPos & " textLen=" & Len(text)
    'Debug.Print "*** Multiline=" & m_Multiline
    MatchAnchor = False
End Function

' Check if position is at word boundary
Private Function IsWordBoundary(Position As Long, text As String) As Boolean
    Dim prevIsWord As Boolean, currIsWord As Boolean
    
    ' Check previous character
    If Position = 1 Then
        prevIsWord = False
    Else
        Dim prevChar As String
        prevChar = Mid(text, Position - 1, 1)
        prevIsWord = IsWordChar(prevChar)
    End If
    
    ' Check current character
    If Position > Len(text) Then
        currIsWord = False
    Else
        Dim currChar As String
        currChar = Mid(text, Position, 1)
        currIsWord = IsWordChar(currChar)
    End If
    
    ' Word boundary exists when one is word char and other is not
    IsWordBoundary = (prevIsWord Xor currIsWord)
End Function

' Check if character is word character
Private Function IsWordChar(char As String) As Boolean

    IsWordChar = ((char >= "A" And char <= "Z") Or (char >= "a" And char <= "z") Or (char >= "0" And char <= "9") Or char = "_")

End Function