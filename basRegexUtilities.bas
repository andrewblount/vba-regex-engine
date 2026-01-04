Option Compare Database
Option Explicit

' VBA Regex Engine - Utility Functions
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

' Utility function to detect and show null characters in a string
Public Function analyzeString(strText As String) As String

    Dim strResult As String
    Dim i As Long
        
    strResult = "String analysis for: '" & strText & "'" & vbCrLf
    strResult = strResult & "Length: " & Len(strText) & vbCrLf
    strResult = strResult & "Characters: "
        
    For i = 1 To Len(strText)
        Dim intCharCode As Integer
        intCharCode = Asc(Mid(strText, i, 1))
        
        If intCharCode = 0 Then
            strResult = strResult & "[NULL] "
        ElseIf intCharCode = 32 Then
            strResult = strResult & "[SPACE] "
        ElseIf intCharCode = 9 Then
            strResult = strResult & "[TAB] "
        ElseIf intCharCode = 13 Then
            strResult = strResult & "[CR] "
        ElseIf intCharCode = 10 Then
            strResult = strResult & "[LF] "
        ElseIf intCharCode < 32 Or intCharCode > 126 Then
            strResult = strResult & "[" & intCharCode & "] "
        Else
            strResult = strResult & Mid(strText, i, 1) & " "
        End If
    Next i
        
    analyzeString = strResult
End Function

' Check if pattern contains regex special characters
Private Function containsRegexChars(strPattern As String) As Boolean
    
    Dim strSpecialChars As String
    Dim i As Long
        
    strSpecialChars = "\.^$*+?{}[]|()"
        
    For i = 1 To Len(strSpecialChars)
        If InStr(strPattern, Mid(strSpecialChars, i, 1)) > 0 Then
            containsRegexChars = True
            Exit Function
        End If
    Next i
        
    containsRegexChars = False
End Function

' Function to create a test string with null characters
Public Function createTestStringWithNulls() As String

    createTestStringWithNulls = vbNullChar & vbNullChar & "C:\realhnd\" & vbNullChar & " " & vbNullChar

End Function

' Escape special regex characters in a string
Public Function escapeRegex(strText As String) As String

    Dim strResult As String
    Dim i As Long
    Dim strChar As String
    Dim strSpecialChars As String
        
    strSpecialChars = "\.^$*+?{}[]|()"
    strResult = ""
        
    For i = 1 To Len(strText)
        strChar = Mid(strText, i, 1)
        
        If InStr(strSpecialChars, strChar) > 0 Then
            strResult = strResult & "\" & strChar
        Else
            strResult = strResult & strChar
        End If
    Next i
        
    escapeRegex = strResult
    
End Function

' Extract all matches from text
Public Function extractAllMatches(strText As String, strPattern As String, Optional bolIgnoreCase As Boolean = False) As Collection

    Dim objRegex As New RegexMatcher
        
    objRegex.pattern = strPattern
    objRegex.RegexGlobal = True
    objRegex.IgnoreCase = bolIgnoreCase
    objRegex.Multiline = True
        
    Set extractAllMatches = objRegex.Execute(strText)
    
End Function

' Test if string is a valid regex pattern
Public Function isValidPattern(strPattern As String) As Boolean

    Dim objCompiler As New RegexCompiler
    Dim objTestPattern As RegexPattern
        
    On Error GoTo errTrap
        
    Set objTestPattern = objCompiler.Compile(strPattern)
    isValidPattern = Not (objTestPattern Is Nothing)
    Exit Function
        
errTrap:
    isValidPattern = False
    
End Function

' Convert VBScript-style pattern to internal format
Public Function normalizePattern(strPattern As String) As String

    Dim strResult As String
    strResult = strPattern
        
    ' Convert common VBScript patterns to our format
    strResult = Replace(strResult, "\r", vbCr)
    strResult = Replace(strResult, "\n", vbLf)
    strResult = Replace(strResult, "\t", vbTab)
        
    normalizePattern = strResult
    
End Function

' Simple pattern matching for basic cases
Public Function SimpleMatch(strText As String, strPattern As String, Optional bolIgnoreCase As Boolean = False) As Boolean

    ' Handle simple literal patterns without regex complexity
    If Not containsRegexChars(strPattern) Then
        If bolIgnoreCase Then
            SimpleMatch = (InStr(1, UCase(strText), UCase(strPattern)) > 0)
        Else
            SimpleMatch = (InStr(1, strText, strPattern) > 0)
        End If
        Exit Function
    End If
        
    ' Use full regex engine for complex patterns
    Dim objRegex As New RegexMatcher
    Dim colMatches As Collection
        
    objRegex.pattern = strPattern
    objRegex.IgnoreCase = bolIgnoreCase
        
    Set colMatches = objRegex.Execute(strText)
    SimpleMatch = (colMatches.Count > 0)
    
End Function