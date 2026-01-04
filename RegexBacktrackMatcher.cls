'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = False
'Attribute VB_Exposed = False
'VERSION 1.0 CLASS
'BEGIN
''  MultiUse = -1  'True
'END
'Attribute VB_Name = "RegexBacktrackMatcher"
'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = False
'Attribute VB_Exposed = False

' RegexBacktrackMatcher Class - Handles backtracking for quantifiers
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

' Try backtracking from maximum matches down to minimum
Public Function TryBacktrack(node As RegexNode, nodes As Collection, nodeIndex As Long, text As String, ByRef currentPos As Long, savedPos As Long, matchCount As Long, ByRef groupStarts() As Long, ByRef groupEnds() As Long) As Boolean
    Dim tryCount As Long
    Dim tryPos As Long
    Dim nodeMatcher As New RegexNodeMatcher
    
    ' Configure node matcher for recursive calls
    Set nodeMatcher.pattern = m_Pattern
    nodeMatcher.IgnoreCase = m_IgnoreCase
    nodeMatcher.Multiline = m_Multiline
    
    'Debug.Print "TryBacktrack: savedPos=" & savedPos & " matchCount=" & matchCount & " nodeIndex=" & nodeIndex & " IsGreedy=" & node.IsGreedy
    
    ' For non-greedy quantifiers, try from minimum to maximum
    ' For greedy quantifiers, try from maximum to minimum
    Dim startCount As Long, endCount As Long, stepValue As Long
    
    If node.IsGreedy Then
        ' Greedy: try maximum matches first, backtrack down to minimum
        startCount = matchCount
        endCount = node.QuantifierMin
        stepValue = -1
        'Debug.Print "Greedy backtracking: from " & startCount & " down to " & endCount
    Else
        ' Non-greedy: try minimum matches first, expand up to maximum
        startCount = node.QuantifierMin
        endCount = matchCount
        stepValue = 1
        'Debug.Print "Non-greedy backtracking: from " & startCount & " up to " & endCount
    End If
    
    ' Try different match counts
    For tryCount = startCount To endCount Step stepValue
        'Debug.Print "Backtracking: trying " & tryCount & " matches"
        
        ' Calculate position after tryCount matches
        tryPos = savedPos
        Dim i As Long
        For i = 1 To tryCount
            If tryPos > Len(text) Then Exit For
            
            Dim singleMatcher As New RegexSingleMatcher
            Set singleMatcher.pattern = m_Pattern
            singleMatcher.IgnoreCase = m_IgnoreCase
            singleMatcher.Multiline = m_Multiline
            
            If Not singleMatcher.MatchSingle(node, text, tryPos) Then
                Exit For
            End If
        Next i
        
        ' Try to match remaining pattern
        currentPos = tryPos
        'Debug.Print "Trying remaining pattern from position " & currentPos & " (after " & tryCount & " matches)"
        If nodeMatcher.MatchNodes(nodes, nodeIndex + 1, text, currentPos, groupStarts, groupEnds) Then
            'Debug.Print "Backtracking successful with " & tryCount & " matches"
            TryBacktrack = True
            Exit Function
        End If
        'Debug.Print "Remaining pattern failed at position " & currentPos
    Next tryCount
    
    'Debug.Print "Backtracking failed"
    currentPos = savedPos
    TryBacktrack = False
End Function