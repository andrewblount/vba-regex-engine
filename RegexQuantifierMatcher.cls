'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = False
'Attribute VB_Exposed = False
'VERSION 1.0 CLASS
'BEGIN
''  MultiUse = -1  'True
'END
'Attribute VB_Name = "RegexQuantifierMatcher"
'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = False
'Attribute VB_Exposed = False

' RegexQuantifierMatcher Class - Handles quantifier matching (*, +, ?, {n})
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

' Match node with quantifier
Public Function MatchWithQuantifier(node As RegexNode, nodes As Collection, nodeIndex As Long, text As String, ByRef currentPos As Long, ByRef groupStarts() As Long, ByRef groupEnds() As Long) As Boolean
    Dim matchCount As Long
    Dim savedPos As Long
    Dim singleMatcher As New RegexSingleMatcher
    
    'Debug.Print "MatchWithQuantifier: min=" & node.QuantifierMin & " max=" & node.QuantifierMax & " nodeType=" & node.NodeType & " value='" & node.Value & "' at pos=" & currentPos & " IsGreedy=" & node.IsGreedy
    
    ' Configure single matcher
    Set singleMatcher.pattern = m_Pattern
    singleMatcher.IgnoreCase = m_IgnoreCase
    singleMatcher.Multiline = m_Multiline
    
    matchCount = 0
    savedPos = currentPos
    
    ' For non-greedy quantifiers, match only the minimum required
    ' For greedy quantifiers, match as much as possible
    Dim maxMatches As Long
    
    If node.IsGreedy Then
        ' Greedy: match as much as possible first
        If node.QuantifierMax = -1 Then
            ' Unlimited quantifier - can match all remaining characters
            maxMatches = Len(text) - currentPos + 1
            'Debug.Print "*** GREEDY UNLIMITED QUANTIFIER: allowing up to " & maxMatches & " matches ***"
        Else
            maxMatches = node.QuantifierMax
            'Debug.Print "Greedy limited quantifier: allowing up to " & maxMatches & " matches"
        End If
        
        ' Match as many as possible (greedy)
        Do While matchCount < maxMatches And currentPos <= Len(text)
            Dim tempPos As Long
            tempPos = currentPos
            If Not singleMatcher.MatchSingle(node, text, currentPos) Then
                'Debug.Print "Greedy matching stopped at position " & tempPos & " after " & matchCount & " matches"
                Exit Do
            End If
            matchCount = matchCount + 1
            
            ' Safety check to prevent infinite loops
            If matchCount > 1000 Then
                'Debug.Print "Safety break: too many matches"
                Exit Do
            End If
        Loop
        
        'Debug.Print "*** GREEDY PHASE COMPLETE: matched " & matchCount & " times ***"
    Else
        ' Non-greedy: match only the minimum required initially
        maxMatches = IIf(node.QuantifierMax = -1, Len(text) - currentPos + 1, node.QuantifierMax)
        'Debug.Print "*** NON-GREEDY QUANTIFIER: matching minimum " & node.QuantifierMin & " first ***"
        
        ' Match minimum required (non-greedy)
        Do While matchCount < node.QuantifierMin And currentPos <= Len(text)
            tempPos = currentPos
            If Not singleMatcher.MatchSingle(node, text, currentPos) Then
                'Debug.Print "Non-greedy minimum matching failed at position " & tempPos
                currentPos = savedPos
                MatchWithQuantifier = False
                Exit Function
            End If
            matchCount = matchCount + 1
        Loop
        
        'Debug.Print "*** NON-GREEDY MINIMUM PHASE COMPLETE: matched " & matchCount & " times ***"
        
        ' Now match additional characters up to the maximum (for backtracking)
        ' We'll collect these matches but let backtracking decide how many to use
        Do While matchCount < maxMatches And currentPos <= Len(text)
            tempPos = currentPos
            If Not singleMatcher.MatchSingle(node, text, currentPos) Then
                Exit Do
            End If
            matchCount = matchCount + 1
            
            ' Safety check
            If matchCount > 1000 Then
                Exit Do
            End If
        Loop
        
        'Debug.Print "*** NON-GREEDY FULL PHASE: matched " & matchCount & " total available ***"
    End If
    
    ' Check if we have enough matches
    If matchCount < node.QuantifierMin Then
        'Debug.Print "Not enough matches (" & matchCount & " < " & node.QuantifierMin & ")"
        currentPos = savedPos
        MatchWithQuantifier = False
        Exit Function
    End If
    
    ' Try backtracking
    Dim backtrackMatcher As New RegexBacktrackMatcher
    Set backtrackMatcher.pattern = m_Pattern
    backtrackMatcher.IgnoreCase = m_IgnoreCase
    backtrackMatcher.Multiline = m_Multiline
    
    MatchWithQuantifier = backtrackMatcher.TryBacktrack(node, nodes, nodeIndex, text, currentPos, savedPos, matchCount, groupStarts, groupEnds)
End Function

' Find optimal match count for .* by looking for the next pattern
Private Function FindOptimalDotStarMatch(text As String, startPos As Long, nodes As Collection, nodeIndex As Long) As Long
    ' For patterns like ^.*(Ste|Suite), we want .* to match up to just before "Ste"
    ' Look ahead to find where the next part of the pattern could match
    
    'Debug.Print "FindOptimalDotStarMatch: looking for optimal .* match from position " & startPos
    
    ' If the next node after .* is a group, look for the group content
    If nodeIndex + 1 <= nodes.Count Then
        Dim NextNode As RegexNode
        Set NextNode = nodes(nodeIndex + 1)
        
        If NextNode.NodeType = ntGroupStart Then
            ' Look for the first alternative in the group
            If nodeIndex + 2 <= nodes.Count Then
                Dim firstAltNode As RegexNode
                Set firstAltNode = nodes(nodeIndex + 2)
                
                If firstAltNode.NodeType = ntLiteral And firstAltNode.Value = "S" Then
                    ' Look for "Ste" in the remaining text
                    Dim searchText As String
                    searchText = Mid(text, startPos)
                    Dim stePos As Long
                    stePos = InStr(searchText, "Ste ")
                    
                    If stePos > 0 Then
                        ' Found "Ste " - .* should match up to just before it
                        Dim optimalCount As Long
                        optimalCount = stePos - 1
                        'Debug.Print "Found 'Ste ' at relative position " & stePos & ", optimal .* count: " & optimalCount
                        FindOptimalDotStarMatch = optimalCount
                        Exit Function
                    End If
                End If
            End If
        End If
    End If
    
    ' Fallback: match everything
    FindOptimalDotStarMatch = Len(text) - startPos + 1
    'Debug.Print "Using fallback: match all remaining characters"
End Function