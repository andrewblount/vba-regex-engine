'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = False
'Attribute VB_Exposed = False
'VERSION 1.0 CLASS
'BEGIN
''  MultiUse = -1  'True
'END
'Attribute VB_Name = "RegexCompiler"
'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = False
'Attribute VB_Exposed = False

' RegexCompiler Class - Compiles regex patterns into executable form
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
' CLASS: RegexCompiler
' =========================================================================
' Purpose:
'   Compiles a regex pattern string into an internal node-based structure
'   that can be efficiently executed by the regex engine.
'   
' Overview:
'   The compiler parses the pattern character by character and creates
'   a collection of RegexNode objects representing the pattern structure.
'   This compilation step happens once, then the compiled pattern can be
'   executed multiple times efficiently.
'   
' Compilation Process:
'   1. Parse pattern string character by character
'   2. Identify regex metacharacters (., *, +, ?, ^, $, etc.)
'   3. Handle escape sequences (\d, \w, \s, \., \\, etc.)
'   4. Process quantifiers (*, +, ?, {n}, {n,m})
'   5. Track capture groups with () and nesting
'   6. Handle alternation with |
'   7. Build node tree representing the pattern
'   
' Node Types Created:
'   - ntLiteral: Regular characters
'   - ntCharClass: Character classes like \d, \w, [abc]
'   - ntQuantifier: Repetition patterns (*, +, ?, {n})
'   - ntGroupStart/ntGroupEnd: Capture groups ()
'   - ntAlternation: OR logic |
'   - ntAnchor: Position matchers (^, $, \b)
'   - ntDot: Wildcard .
' =========================================================================

' =========================================================================
' Function: Compile
' Purpose:  Main compilation entry point - converts pattern string to nodes
' =========================================================================
' Description:
'   Parses the regex pattern string and creates a RegexPattern object
'   containing a collection of nodes that represent the pattern structure.
'   
' Parameters:
'   pattern - The regex pattern string to compile (e.g., "(\w+)@(\w+)\.com")
'   
' Returns:
'   RegexPattern - Compiled pattern object containing node collection
'   
' Algorithm:
'   1. Initialize pattern result and tracking variables
'   2. Loop through each character in pattern
'   3. For each character, determine its type (literal, metachar, etc.)
'   4. Create appropriate nodes based on character type
'   5. Handle quantifiers by modifying previous node
'   6. Track group nesting with a stack
'   7. Return compiled RegexPattern object
'   
' Examples of compilation:
'   "abc"       -> 3 literal nodes
'   "\d+"       -> 1 char class node with quantifier (1 to unlimited)
'   "(ab|cd)"   -> group start, literals, alternation, literals, group end
'   "^test$"    -> start anchor, 4 literals, end anchor
' =========================================================================
Public Function Compile(pattern As String) As RegexPattern
    Dim result As New RegexPattern
    Dim i As Long                         ' Current position in pattern string
    Dim char As String                    ' Current character being processed
    Dim groupCounter As Long              ' Counter for assigning group IDs
    Dim groupStack As New Collection      ' Stack to track nested groups
    Dim nextChar As String                ' Lookahead character for quantifiers
    
    On Error GoTo errTrap
    
    ' Initialize parsing variables
    groupCounter = 0
    i = 1
    
    ' =====================================================================
    ' MAIN PARSING LOOP
    ' Process each character in the pattern string
    ' =====================================================================
    Do While i <= Len(pattern)
        char = Mid(pattern, i, 1)
        
        Select Case char
            ' =================================================================
            ' ANCHORS - Position matchers that don't consume characters
            ' =================================================================
            Case "^"
                ' Start of string/line anchor
                result.AddNode ntAnchor, "^", , , atStart
                
            Case "$"
                ' End of string/line anchor
                result.AddNode ntAnchor, "$", , , atEnd
                
            ' =================================================================
            ' DOT (.) - Matches any character except newline
            ' =================================================================
            ' Special handling: Check if followed by quantifier (*, +, ?)
            ' This allows us to optimize patterns like .*, .+, .?
            ' =================================================================
            Case "."
                ' Peek at next character to check for quantifiers
                If i < Len(pattern) Then
                    nextChar = Mid(pattern, i + 1, 1)
                    
                    If nextChar = "*" Then
                        ' .* or .*? (zero or more of any character)
                        If i + 1 < Len(pattern) And Mid(pattern, i + 2, 1) = "?" Then
                            ' Non-greedy .*? - match as few characters as possible
                            result.AddNode ntDot, ".", 0, -1, , False
                            i = i + 2 ' Skip both * and ?
                        Else
                            ' Greedy .* - match as many characters as possible
                            result.AddNode ntDot, ".", 0, -1, , True
                            i = i + 1 ' Skip the *
                        End If
                        
                    ElseIf nextChar = "+" Then
                        ' .+ or .+? (one or more of any character)
                        If i + 1 < Len(pattern) And Mid(pattern, i + 2, 1) = "?" Then
                            ' Non-greedy .+? - match as few characters as possible
                            result.AddNode ntDot, ".", 1, -1, , False
                            i = i + 2 ' Skip both + and ?
                        Else
                            ' Greedy .+ - match as many characters as possible
                            result.AddNode ntDot, ".", 1, -1, , True
                            i = i + 1 ' Skip the +
                        End If
                        
                    ElseIf nextChar = "?" Then
                        ' .? (zero or one of any character)
                        result.AddNode ntDot, ".", 0, 1
                        i = i + 1 ' Skip the ?
                    Else
                        ' Just a plain dot - matches exactly one character
                        result.AddNode ntDot, "."
                    End If
                Else
                    ' Dot at end of pattern - matches exactly one character
                    result.AddNode ntDot, "."
                End If
                
            ' =================================================================
            ' CHARACTER CLASSES - [...] patterns
            ' =================================================================
            ' Matches any single character in the set
            ' Examples: [abc], [a-z], [0-9], [^abc] (negated)
            ' =================================================================
            Case "["
                ' Find the closing bracket
                Dim classEnd As Long
                classEnd = FindClassEnd(pattern, i)
                
                If classEnd > i Then
                    ' Valid character class found
                    Dim classPattern As String
                    ' Extract the contents between [ and ]
                    classPattern = Mid(pattern, i + 1, classEnd - i - 1)
                    
                    ' Create character class node
                    ' The node will handle ranges (a-z), negation (^), etc.
                    result.AddNode ntCharClass, classPattern
                    i = classEnd  ' Move past the closing ]
                Else
                    ' No closing bracket found - treat [ as literal character
                    result.AddNode ntLiteral, char
                End If
                
            ' =================================================================
            ' CAPTURE GROUPS - (...) patterns
            ' =================================================================
            ' Groups allow:
            ' 1. Capturing matched text for backreferences ($1, $2, etc.)
            ' 2. Grouping for quantifiers: (ab)+ matches "ab", "abab", etc.
            ' 3. Alternation scope: (cat|dog) matches "cat" or "dog"
            ' =================================================================
            Case "("
                ' Start of a new capture group
                groupCounter = groupCounter + 1      ' Assign unique group ID
                groupStack.Add groupCounter          ' Push onto stack for nesting
                result.AddNode ntGroupStart, CStr(groupCounter)
                
            Case ")"
                ' End of a capture group
                If groupStack.Count > 0 Then
                    ' Valid closing parenthesis - matches an opening (
                    Dim currentGroup As Long
                    currentGroup = groupStack(groupStack.Count)
                    groupStack.Remove groupStack.Count    ' Pop from stack
                    result.AddNode ntGroupEnd, CStr(currentGroup)
                Else
                    ' Unmatched closing parenthesis - treat as literal )
                    result.AddNode ntLiteral, char
                End If
                
            ' =================================================================
            ' QUANTIFIERS - Modify the previous node to match multiple times
            ' =================================================================
            ' * = zero or more (greedy) or *? (non-greedy/lazy)
            ' + = one or more (greedy) or +? (non-greedy/lazy)
            ' ? = zero or one
            ' {n} = exactly n times
            ' {n,m} = between n and m times
            '
            ' Greedy vs Non-Greedy:
            '   Greedy (*,+) - Match as much as possible
            '   Non-greedy (*?,+?) - Match as little as possible
            ' =================================================================
            Case "*"
                ' Apply zero-or-more quantifier to previous node
                If result.nodes.Count > 0 Then
                    Dim lastNode As RegexNode
                    Set lastNode = result.nodes(result.nodes.Count)
                    
                    ' Check for non-greedy variant (*?)
                    If i < Len(pattern) And Mid(pattern, i + 1, 1) = "?" Then
                        ' Non-greedy: match as few characters as possible
                        lastNode.QuantifierMin = 0
                        lastNode.QuantifierMax = -1  ' -1 = unlimited
                        lastNode.IsGreedy = False
                        i = i + 1  ' Skip the ?
                    Else
                        ' Greedy: match as many characters as possible
                        lastNode.QuantifierMin = 0
                        lastNode.QuantifierMax = -1  ' -1 = unlimited
                        lastNode.IsGreedy = True
                    End If
                Else
                    ' No previous node - treat * as literal character
                    result.AddNode ntLiteral, char
                End If
                
            Case "+"
                ' Apply one-or-more quantifier to previous node
                If result.nodes.Count > 0 Then
                    Set lastNode = result.nodes(result.nodes.Count)
                    
                    ' Check for non-greedy variant (+?)
                    If i < Len(pattern) And Mid(pattern, i + 1, 1) = "?" Then
                        ' Non-greedy: match as few characters as possible
                        lastNode.QuantifierMin = 1
                        lastNode.QuantifierMax = -1  ' -1 = unlimited
                        lastNode.IsGreedy = False
                        i = i + 1  ' Skip the ?
                    Else
                        ' Greedy: match as many characters as possible
                        lastNode.QuantifierMin = 1
                        lastNode.QuantifierMax = -1  ' -1 = unlimited
                        lastNode.IsGreedy = True
                    End If
                Else
                    ' No previous node - treat + as literal character
                    result.AddNode ntLiteral, char
                End If
                
            Case "?"
                ' Apply zero-or-one quantifier to previous node (makes it optional)
                If result.nodes.Count > 0 Then
                    Set lastNode = result.nodes(result.nodes.Count)
                    lastNode.QuantifierMin = 0
                    lastNode.QuantifierMax = 1
                Else
                    ' No previous node - treat ? as literal character
                    result.AddNode ntLiteral, char
                End If
                
            Case "{"
                ' Handle {n} quantifiers - simplified implementation
                Dim quantEnd As Long
                quantEnd = InStr(i + 1, pattern, "}")
                If quantEnd > i And result.nodes.Count > 0 Then
                    Dim quantStr As String
                    quantStr = Mid(pattern, i + 1, quantEnd - i - 1)
                    
                    'Debug.Print "Parsing quantifier: {" & quantStr & "}"
                    
                    ' Handle {n,m} format
                    If InStr(quantStr, ",") > 0 Then
                        Dim parts() As String
                        parts = Split(quantStr, ",")
                        'Debug.Print "Split parts: " & UBound(parts) + 1 & " parts"
                        'If UBound(parts) >= 0 Then Debug.Print "Part 0: '" & parts(0) & "'"
                        'If UBound(parts) >= 1 Then Debug.Print "Part 1: '" & parts(1) & "'"
                        
                        If UBound(parts) = 1 Then
                            Dim minVal As String, maxVal As String
                            minVal = Trim(parts(0))
                            maxVal = Trim(parts(1))
                            
                            'Debug.Print "MinVal: '" & minVal & "' MaxVal: '" & maxVal & "'"
                            'Debug.Print "MinVal IsNumeric: " & IsNumeric(minVal) & " MaxVal IsNumeric: " & IsNumeric(maxVal)
                            
                            If IsNumeric(minVal) And IsNumeric(maxVal) Then
                                Set lastNode = result.nodes(result.nodes.Count)
                                Dim minNum As Long, maxNum As Long
                                minNum = CLng(minVal)
                                maxNum = CLng(maxVal)
                                lastNode.QuantifierMin = minNum
                                lastNode.QuantifierMax = maxNum
                                
                                ' Check for non-greedy {n,m}?
                                If quantEnd < Len(pattern) And Mid(pattern, quantEnd + 1, 1) = "?" Then
                                    lastNode.IsGreedy = False
                                    i = quantEnd + 1 ' Skip the ?
                                    'Debug.Print "Added non-greedy {" & minNum & "," & maxNum & "}? quantifier"
                                Else
                                    lastNode.IsGreedy = True
                                    i = quantEnd
                                    'Debug.Print "Added greedy {" & minNum & "," & maxNum & "} quantifier"
                                End If
                            Else
                                result.AddNode ntLiteral, char
                                'Debug.Print "Added literal: '" & char & "' (invalid {n,m} format)"
                            End If
                        Else
                            result.AddNode ntLiteral, char
                            'Debug.Print "Added literal: '" & char & "' (invalid comma count)"
                        End If
                    ElseIf IsNumeric(quantStr) Then
                        ' Handle {n} format
                        Set lastNode = result.nodes(result.nodes.Count)
                        Dim singleNum As Long
                        singleNum = CLng(quantStr)
                        lastNode.QuantifierMin = singleNum
                        lastNode.QuantifierMax = singleNum
                        
                        ' Check for non-greedy {n}? (though this is unusual)
                        If quantEnd < Len(pattern) And Mid(pattern, quantEnd + 1, 1) = "?" Then
                            lastNode.IsGreedy = False
                            i = quantEnd + 1 ' Skip the ?
                            'Debug.Print "Added {" & singleNum & "}? quantifier"
                        Else
                            lastNode.IsGreedy = True
                            i = quantEnd
                            'Debug.Print "Added {" & singleNum & "} quantifier"
                        End If
                    Else
                        result.AddNode ntLiteral, char
                        'Debug.Print "Added literal: '" & char & "' (non-numeric quantifier)"
                    End If
                Else
                    result.AddNode ntLiteral, char
                    'Debug.Print "Added literal: '" & char & "' (no closing brace)"
                End If
                
            Case "\"
                If i < Len(pattern) Then
                    i = i + 1
                    nextChar = Mid(pattern, i, 1)
                    
                    Select Case nextChar
                        Case "d"
                            result.AddNode ntCharClass, "0-9"
                        Case "D"
                            result.AddNode ntCharClass, "^0-9"
                        Case "w"
                            result.AddNode ntCharClass, "A-Za-z0-9_"
                        Case "W"
                            result.AddNode ntCharClass, "^A-Za-z0-9_"
                        Case "s"
                            result.AddNode ntCharClass, " " & vbTab & vbCr & vbLf
                        Case "S"
                            result.AddNode ntCharClass, "^ " & vbTab & vbCr & vbLf
                        Case "b"
                            result.AddNode ntAnchor, "", , , atWordBoundary
                            'Debug.Print "Added word boundary node at position " & i
                        Case " "
                            ' Escaped space - treat as literal space
                            result.AddNode ntLiteral, " "
                            'Debug.Print "Added escaped space as literal"
                        Case "t"
                            ' Escaped tab
                            result.AddNode ntLiteral, vbTab
                            'Debug.Print "Added escaped tab as literal"
                        Case "r"
                            ' Escaped carriage return
                            result.AddNode ntLiteral, vbCr
                            'Debug.Print "Added escaped CR as literal"
                        Case "n"
                            ' Escaped newline
                            result.AddNode ntLiteral, vbLf
                            'Debug.Print "Added escaped LF as literal"
                        Case "."
                            ' Escaped dot - treat as literal dot
                            result.AddNode ntLiteral, "."
                            'Debug.Print "Added escaped dot as literal"
                        Case "\"
                            ' Escaped backslash - treat as literal backslash
                            result.AddNode ntLiteral, "\"
                            'Debug.Print "Added escaped backslash as literal"
                        Case "^", "$", "*", "+", "?", "{", "}", "(", ")", "[", "]", "|"
                            ' Escaped regex metacharacters - treat as literals
                            result.AddNode ntLiteral, nextChar
                            'Debug.Print "Added escaped metacharacter as literal: '" & nextChar & "'"
                        Case Else
                            ' Any other escaped character - treat as literal
                            result.AddNode ntLiteral, nextChar
                            'Debug.Print "Added escaped literal: '" & nextChar & "'"
                    End Select
                Else
                    result.AddNode ntLiteral, char
                    'Debug.Print "Added literal: '" & char & "'"
                End If
                
            Case "|"
                ' Handle alternation
                result.AddNode ntAlternation, "|", 0, 0  ' Alternation nodes don't consume characters
                'Debug.Print "Added alternation node at position " & i
                
            Case Else
                result.AddNode ntLiteral, char
                'Debug.Print "Added literal: '" & char & "'"
                
        End Select
        
        i = i + 1
    Loop
    
    'Debug.Print "=== COMPILATION COMPLETE - " & result.nodes.Count & " nodes ==="
    
    ' Debug: Show the compiled structure
    For i = 1 To result.nodes.Count
        Dim node As RegexNode
        Set node = result.nodes(i)
        'Debug.Print "Final Node " & i & ": type=" & node.NodeType & " value='" & node.Value & "' min=" & node.QuantifierMin & " max=" & node.QuantifierMax
    Next i
    
    Set Compile = result
    Exit Function
    
errTrap:
    Set Compile = New RegexPattern
End Function

' Check if a group contains alternation
Private Function ContainsAlternation(pattern As String, groupStart As Long) As Boolean
    Dim i As Long
    Dim depth As Long
    
    depth = 0
    For i = groupStart + 1 To Len(pattern)
        Dim char As String
        char = Mid(pattern, i, 1)
        
        If char = "(" Then
            depth = depth + 1
        ElseIf char = ")" Then
            If depth = 0 Then
                Exit For ' End of this group
            Else
                depth = depth - 1
            End If
        ElseIf char = "|" And depth = 0 Then
            ContainsAlternation = True
            Exit Function
        End If
    Next i
    
    ContainsAlternation = False
End Function

' Find end of character class
Private Function FindClassEnd(pattern As String, startPos As Long) As Long
    Dim i As Long
    Dim inEscape As Boolean
    
    i = startPos + 1
    inEscape = False
    
    Do While i <= Len(pattern)
        Dim char As String
        char = Mid(pattern, i, 1)
        
        If inEscape Then
            inEscape = False
        ElseIf char = "\" Then
            inEscape = True
        ElseIf char = "]" Then
            FindClassEnd = i
            Exit Function
        End If
        
        i = i + 1
    Loop
    
    FindClassEnd = startPos ' No closing bracket found
End Function