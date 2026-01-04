'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = False
'Attribute VB_Exposed = False
'VERSION 1.0 CLASS
'BEGIN
''  MultiUse = -1  'True
'END
'Attribute VB_Name = "RegexMatcher"
'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = False
'Attribute VB_Exposed = False

' RegexMatcher Class - Core regex engine implementation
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

' =========================================================================
' CLASS: RegexMatcher
' =========================================================================
' Purpose:
'   The main regex engine class that provides pattern matching and
'   replacement functionality. This is the primary interface between
'   user code and the internal regex engine.
'   
' Usage:
'   Dim regex As New RegexMatcher
'   regex.Pattern = "(\w+)@(\w+)\.com"
'   regex.IgnoreCase = True
'   regex.RegexGlobal = True
'   Set matches = regex.Execute(text)
'   result = regex.Replace(text, "$1 at $2")
'   
' Properties:
'   pattern - The regex pattern string (setting this triggers compilation)
'   IgnoreCase - True for case-insensitive matching
'   Multiline - True to allow ^ and $ to match line boundaries
'   RegexGlobal - True to find all matches, False for first match only
'   
' Methods:
'   Execute(text) - Find all matches in text, returns Collection of RegexMatch
'   Replace(text, replacement) - Replace matches with replacement string
'   
' Architecture:
'   1. Pattern is compiled into nodes by RegexCompiler
'   2. Execute() uses RegexExecutor to find matches
'   3. Replace() uses Execute() then ProcessReplacement() for each match
'   4. ProcessReplacement() handles backreferences ($1, $2) and case conversion
' =========================================================================

' Public configuration properties
Public RegexGlobal As Boolean    ' True = find all matches, False = first match only
Public IgnoreCase As Boolean     ' True = case-insensitive matching
Public Multiline As Boolean      ' True = ^ and $ match line boundaries

' Private state
Private m_Pattern As String           ' The original pattern string
Private m_CompiledPattern As RegexPattern  ' The compiled node structure

' =========================================================================
' Property: pattern (Get/Let)
' Purpose:  Gets or sets the regex pattern string
' =========================================================================
' Description:
'   When you set the pattern, it automatically triggers compilation of
'   the pattern string into an internal node structure. This compilation
'   happens once, then the compiled pattern can be used multiple times.
'   
' Example:
'   regex.pattern = "(\w+)@(\w+)\.(\w+)"  ' Triggers compilation
'   Set matches = regex.Execute(text)      ' Uses compiled pattern
' =========================================================================
Public Property Get pattern() As String
    pattern = m_Pattern
End Property

Public Property Let pattern(Value As String)
    m_Pattern = Value
    ' Compile the pattern string into nodes
    Set m_CompiledPattern = CompilePattern(Value)
End Property

' Debug property to access compiled pattern structure
Public Property Get CompiledPattern() As RegexPattern
    Set CompiledPattern = m_CompiledPattern
End Property

' =========================================================================
' Method: Execute
' Purpose:  Finds all matches of the pattern in the given text
' =========================================================================
' Description:
'   Executes the compiled regex pattern against the input text and returns
'   a collection of RegexMatch objects representing all matches found.
'   
'   Behavior depends on RegexGlobal property:
'   - RegexGlobal = False: Returns only the first match
'   - RegexGlobal = True: Returns all matches
'   
' Parameters:
'   text - The string to search in
'   
' Returns:
'   Collection - Collection of RegexMatch objects (may be empty if no matches)
'   
' Each RegexMatch contains:
'   - Value: The matched text
'   - Index: Position in text where match starts (1-based)
'   - Length: Length of the match
'   - SubMatches: Collection of captured groups ($1, $2, etc.)
'   
' Example:
'   Dim regex As New RegexMatcher
'   regex.pattern = "(\w+)@(\w+)\.com"
'   regex.RegexGlobal = True
'   Set matches = regex.Execute("Email: john@test.com or jane@example.com")
'   
'   For Each match In matches
'       Debug.Print match.Value           ' "john@test.com", "jane@example.com"
'       Debug.Print match.SubMatches(1)   ' "john", "jane"
'       Debug.Print match.SubMatches(2)   ' "test", "example"
'   Next
' =========================================================================
Public Function Execute(text As String) As Collection
    Dim matches As New Collection
    Dim startPos As Long
    Dim currentPos As Long
    
    On Error GoTo errTrap
    
    ' Validate that pattern has been compiled
    If m_CompiledPattern Is Nothing Then
        Set Execute = matches  ' Return empty collection
        Exit Function
    End If
    
    ' Initialize search position
    startPos = 1
    currentPos = 1
    
    ' =====================================================================
    ' MAIN MATCHING LOOP
    ' Try to find matches starting at each position in the text
    ' =====================================================================
    Do
        ' Try to find a match starting at current position
        Dim match As RegexMatch
        Set match = FindMatch(text, currentPos)
        
        If match Is Nothing Then
            ' No match found at this position
            Exit Do
        End If
        
        ' Match found - add to collection
        matches.Add match
        
        ' Check if we should continue searching (depends on RegexGlobal)
        If Not RegexGlobal Then
            ' Global = False: Stop after first match
            Exit Do
        End If
        
        ' Global = True: Continue searching after this match
        currentPos = match.Index + match.Length
        
        ' Handle zero-length matches to prevent infinite loops
        ' (e.g., pattern like "^" or "\b" that don't consume characters)
        If match.Length = 0 Then
            currentPos = currentPos + 1
        End If
        
        ' Check if we've reached the end of text
        If currentPos > Len(text) Then
            Exit Do
        End If
        
    Loop
    
    ' Return collection of matches
    Set Execute = matches
    Exit Function
    
errTrap:
    ' On error, return whatever matches we found so far
    Set Execute = matches
End Function

' Replace method
Public Function Replace(text As String, replacement As String) As String
    Dim matches As Collection
    Dim result As String
    Dim lastPos As Long
    Dim i As Long
    
    'Debug.Print "Replace: '" & text & "' -> '" & replacement & "'"
    
    On Error GoTo errTrap
    
    Set matches = Execute(text)
    
    'Debug.Print "Found " & matches.Count
    
    If matches.Count = 0 Then
        'Debug.Print "No matches"
        Replace = text
        Exit Function
    End If
    
    result = ""
    lastPos = 1
    
    For i = 1 To matches.Count
        Dim match As RegexMatch
        Set match = matches(i)
        
        'Debug.Print "Match " & i & ": '" & match.Value & "' subs=" & match.SubMatches.Count
        
        ' Add text before match
        If match.Index > lastPos Then
            result = result & Mid(text, lastPos, match.Index - lastPos)
        End If
        
        ' Add replacement with backreferences
        result = result & ProcessReplacement(replacement, match)
        
        lastPos = match.Index + match.Length
    Next i
    
    ' Add remaining text
    If lastPos <= Len(text) Then
        result = result & Mid(text, lastPos)
    End If
    
    'Debug.Print "Final: '" & result & "'"
    Replace = result
    Exit Function
    
errTrap:
    Replace = text
End Function

' =========================================================================
' PRIVATE HELPER METHODS
' =========================================================================

' -------------------------------------------------------------------------
' Function: CompilePattern
' Purpose:  Compiles a pattern string into node structure
' -------------------------------------------------------------------------
Private Function CompilePattern(pattern As String) As RegexPattern
    Dim compiler As New RegexCompiler
    Set CompilePattern = compiler.Compile(pattern)
End Function

' -------------------------------------------------------------------------
' Function: FindMatch
' Purpose:  Delegates to RegexExecutor to find a match at given position
' -------------------------------------------------------------------------
Private Function FindMatch(text As String, startPos As Long) As RegexMatch
    Dim engine As New RegexExecutor
    Set engine.pattern = m_CompiledPattern
    engine.IgnoreCase = Me.IgnoreCase
    engine.Multiline = Me.Multiline
    
    Set FindMatch = engine.FindMatch(text, startPos)
End Function

' =========================================================================
' Function: ProcessReplacement
' Purpose:  Processes replacement string with backreferences and case conversion
' =========================================================================
' Description:
'   Takes a replacement string and a match object, then replaces:
'   1. Backreferences ($0, $1, $2, etc.) with captured group values
'   2. Case conversion directives (\U, \L, \u, \l, \E)
'   
' Parameters:
'   replacement - The replacement pattern (e.g., "$2, $1" or "\U$1\E")
'   match - RegexMatch object containing matched text and captured groups
'   
' Returns:
'   String - The processed replacement text
'   
' Backreferences:
'   $0 - The entire matched text
'   $1 - First capture group (...)
'   $2 - Second capture group
'   etc.
'   
' Case Conversion:
'   \u - Uppercase the next single character
'   \l - Lowercase the next single character
'   \U - Uppercase all following characters until \E
'   \L - Lowercase all following characters until \E
'   \E - End case conversion mode
'   
' Examples:
'   Pattern: "(\w+) (\w+)"  Match: "John Doe"
'   "$2, $1" -> "Doe, John"
'   "\U$1\E \l$2" -> "JOHN dOE"
'   
' Algorithm:
'   1. Replace all $n references with captured group values
'   2. Process case conversion directives
'   3. Return final result
' =========================================================================
Private Function ProcessReplacement(replacement As String, match As RegexMatch) As String
    Dim result As String
    Dim i As Long
    Dim char As String
    
    result = replacement
    
    ' =====================================================================
    ' STEP 1: Process Backreferences ($0, $1, $2, etc.)
    ' =====================================================================
    ' Replace $n patterns with the corresponding captured group values
    ' $0 = entire match, $1 = first group, $2 = second group, etc.
    ' =====================================================================
    Dim pos As Long
    pos = InStr(result, "$")
    
    Do While pos > 0
        If pos < Len(result) Then
            Dim nextChar As String
            nextChar = Mid(result, pos + 1, 1)
            
            If IsNumeric(nextChar) Then
                ' Found $n where n is a digit
                Dim groupNum As Integer
                groupNum = CInt(nextChar)
                
                Dim groupValue As String
                If groupNum = 0 Then
                    ' $0 = entire matched text
                    groupValue = match.Value
                ElseIf groupNum <= match.SubMatches.Count Then
                    ' $1, $2, etc. = captured groups
                    groupValue = match.SubMatches(groupNum)
                Else
                    ' Invalid group number (no such group captured)
                    groupValue = ""
                End If
                
                ' Replace $n with the group value
                result = Left(result, pos - 1) & groupValue & Mid(result, pos + 2)
                
                ' Adjust position for next search
                ' We consumed 2 chars ($n) but may have added different length
                pos = pos + Len(groupValue) - 1
                If pos > Len(result) Then Exit Do
            Else
                ' Not a numeric character after $ - skip it
                pos = pos + 1
            End If
        Else
            ' $ is at the end of the string - nothing to replace
            Exit Do
        End If
        
        ' Find next $ for potential replacement
        pos = InStr(pos + 1, result, "$")
    Loop
    
    ' =====================================================================
    ' STEP 2: Process Case Conversion Directives
    ' =====================================================================
    ' Handle Perl-style case conversion: \U, \L, \u, \l, \E
    ' =====================================================================
    result = ProcessCaseConversion(result)
    
    ProcessReplacement = result
End Function

' =========================================================================
' Function: ProcessCaseConversion
' Purpose:  Handles Perl-style case conversion directives in replacement strings
' =========================================================================
' Description:
'   This is a key feature that sets this regex engine apart from the
'   Windows VBScript.RegExp engine. It provides Perl-compatible case
'   conversion in replacement strings.
'   
' Directives:
'   \u - Uppercase the next single character only
'   \l - Lowercase the next single character only
'   \U - Start uppercase mode (all characters uppercase until \E)
'   \L - Start lowercase mode (all characters lowercase until \E)
'   \E - End case conversion mode (return to normal)
'   
' Parameters:
'   text - The replacement string to process
'   
' Returns:
'   String - The text with case conversions applied
'   
' Examples:
'   "\uhello"        -> "Hello"      (uppercase next char)
'   "\Uhello\E"      -> "HELLO"      (uppercase until \E)
'   "\Uhello world"  -> "HELLO WORLD" (uppercase to end, no \E)
'   "\u$1 \u$2"      -> "John Doe"    (uppercase first char of each word)
'   "\U$1\E-\L$2\E"  -> "JOHN-doe"    (mixed case conversion)
'   
' Priority Rules:
'   1. Single-char modifiers (\u, \l) take precedence over mode modifiers
'   2. Mode modifiers (\U, \L) continue until \E or end of string
'   3. \E ends current mode and returns to normal
'   
' Implementation:
'   Uses a state machine with two state variables:
'   - caseMode: "" (normal), "U" (uppercase mode), "L" (lowercase mode)
'   - nextCharCase: "" (normal), "u" (uppercase next), "l" (lowercase next)
'   
' Algorithm:
'   1. Loop through each character in text
'   2. Check for escape sequences (\u, \l, \U, \L, \E)
'   3. Update state variables based on directives
'   4. Apply case conversion to regular characters based on state
'   5. Reset single-char state after applying it
' =========================================================================
Private Function ProcessCaseConversion(text As String) As String
    Dim result As String
    Dim i As Long
    Dim caseMode As String       ' "" = normal, "U" = uppercase mode, "L" = lowercase mode
    Dim nextCharCase As String   ' "" = normal, "u" = uppercase next, "l" = lowercase next
    
    result = ""
    caseMode = ""
    nextCharCase = ""
    i = 1
    
    ' =====================================================================
    ' MAIN LOOP - Process each character
    ' =====================================================================
    Do While i <= Len(text)
        Dim char As String
        char = Mid(text, i, 1)
        
        ' =================================================================
        ' Check for escape sequences (\u, \l, \U, \L, \E)
        ' =================================================================
        If char = "\" And i < Len(text) Then
            Dim escapeChar As String
            escapeChar = Mid(text, i + 1, 1)
            
            ' Use StrComp with vbBinaryCompare for case-sensitive comparison
            ' (VBA's Select Case is case-insensitive by default, which won't work here)
            
            If StrComp(escapeChar, "U", vbBinaryCompare) = 0 Then
                ' \U - Start uppercase mode
                caseMode = "U"
                i = i + 2  ' Skip both \ and U
                
            ElseIf StrComp(escapeChar, "L", vbBinaryCompare) = 0 Then
                ' \L - Start lowercase mode
                caseMode = "L"
                i = i + 2  ' Skip both \ and L
                
            ElseIf StrComp(escapeChar, "u", vbBinaryCompare) = 0 Then
                ' \u - Uppercase next character only
                nextCharCase = "u"
                i = i + 2  ' Skip both \ and u
                
            ElseIf StrComp(escapeChar, "l", vbBinaryCompare) = 0 Then
                ' \l - Lowercase next character only
                nextCharCase = "l"
                i = i + 2  ' Skip both \ and l
                
            ElseIf StrComp(escapeChar, "E", vbBinaryCompare) = 0 Then
                ' \E - End case conversion mode
                caseMode = ""
                i = i + 2  ' Skip both \ and E
                
            Else
                ' Not a case conversion directive - keep the backslash and char
                result = result & char
                i = i + 1
            End If
        Else
            ' =================================================================
            ' Regular character - apply case conversion if needed
            ' =================================================================
            Dim outputChar As String
            outputChar = char
            
            ' Priority 1: Single-character conversion (takes precedence)
            If nextCharCase = "u" Then
                outputChar = UCase(outputChar)
                nextCharCase = ""  ' Reset after applying (only affects one char)
                
            ElseIf nextCharCase = "l" Then
                outputChar = LCase(outputChar)
                nextCharCase = ""  ' Reset after applying (only affects one char)
                
            ' Priority 2: Mode conversion (applies if no single-char conversion)
            ElseIf caseMode = "U" Then
                outputChar = UCase(outputChar)
                
            ElseIf caseMode = "L" Then
                outputChar = LCase(outputChar)
            End If
            
            result = result & outputChar
            i = i + 1
        End If
    Loop
    
    ProcessCaseConversion = result
End Function