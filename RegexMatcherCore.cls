'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = False
'Attribute VB_Exposed = False
'VERSION 1.0 CLASS
'BEGIN
'  MultiUse = -1  'True
'END
'Attribute VB_Name = "RegexMatcherCore"
'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = False
'Attribute VB_Exposed = False

' RegexMatcherCore Class - Core pattern matching logic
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

' Group tracking
Private m_GroupStarts() As Long
Private m_GroupEnds() As Long
Private m_MaxGroups As Long

' Set pattern
Public Property Set pattern(Value As RegexPattern)
    Set m_Pattern = Value
    InitializeGroupTracking
End Property

Public Property Let IgnoreCase(Value As Boolean)
    m_IgnoreCase = Value
End Property

Public Property Let Multiline(Value As Boolean)
    m_Multiline = Value
End Property

' Find match starting from position
Public Function FindMatch(text As String, startPos As Long) As RegexMatch
    Dim searchStartPos As Long
    Dim bestMatch As RegexMatch
    
    'Debug.Print "  FindMatch called: startPos=" & startPos & " textLen=" & Len(text)
    'Debug.Print "  Pattern has " & m_Pattern.nodes.Count & " nodes"
    
    ' Handle start anchor
    If HasStartAnchor() Then
        'Debug.Print "  *** START ANCHOR DETECTED - trying match only at pos " & startPos & " ***"
        searchStartPos = startPos
        Set bestMatch = MatchAtPosition(text, searchStartPos)
        'Debug.Print "  Start anchor match result: " & (Not bestMatch Is Nothing)
        Set FindMatch = bestMatch
        Exit Function
    End If
    
    'Debug.Print "  No start anchor - trying all positions from " & startPos & " to " & Len(text)
    
    ' Try matching at each position
    For searchStartPos = startPos To Len(text)
        'Debug.Print "    Trying position " & searchStartPos & " (char='" & Mid(text, searchStartPos, 1) & "')"
        
        Set bestMatch = MatchAtPosition(text, searchStartPos)
        
        If Not bestMatch Is Nothing Then
            'Debug.Print "    *** SUCCESS: Match found at " & searchStartPos & ": '" & bestMatch.Value & "' ***"
            Set FindMatch = bestMatch
            Exit Function
        End If
        'Debug.Print "    No match at position " & searchStartPos
    Next searchStartPos
    
    'Debug.Print "  *** FAILED: No match found anywhere in text ***"
    Set FindMatch = Nothing
End Function

' Match pattern at specific position
Private Function MatchAtPosition(text As String, startPos As Long) As RegexMatch
    Dim currentPos As Long
    Dim match As RegexMatch
    
    'Debug.Print "      MatchAtPosition: pos=" & startPos & " nodes=" & m_Pattern.nodes.Count
    currentPos = startPos
    
    ' Reset group tracking
    ResetGroupTracking
    
    ' Try to match the entire pattern starting at this position
    'Debug.Print "      Calling MatchNodes(nodeIndex=1, currentPos=" & currentPos & ")"
    If MatchNodes(m_Pattern.nodes, 1, text, currentPos) Then
        'Debug.Print "      *** MatchNodes SUCCESS: final pos=" & currentPos & " ***"
        Set match = New RegexMatch
        match.Index = startPos
        match.Length = currentPos - startPos
        match.Value = Mid(text, startPos, match.Length)
        'Debug.Print "      Created match: '" & match.Value & "' at " & match.Index & " len=" & match.Length
        
        ' Add captured groups as submatches
        AddCapturedGroups match, text
        
        Set MatchAtPosition = match
    Else
        'Debug.Print "      MatchNodes FAILED at pos " & startPos
        Set MatchAtPosition = Nothing
    End If
End Function

' Match a sequence of nodes starting at nodeIndex
Private Function MatchNodes(nodes As Collection, nodeIndex As Long, text As String, ByRef currentPos As Long) As Boolean
    Dim nodeMatcher As New RegexNodeMatcher
    
    ' Configure node matcher
    Set nodeMatcher.pattern = m_Pattern
    nodeMatcher.IgnoreCase = m_IgnoreCase
    nodeMatcher.Multiline = m_Multiline
    
    ' Delegate to specialized node matcher
    MatchNodes = nodeMatcher.MatchNodes(nodes, nodeIndex, text, currentPos, m_GroupStarts, m_GroupEnds)
End Function

' Helper methods
Private Function HasStartAnchor() As Boolean
    If m_Pattern.nodes.Count > 0 Then
        Dim firstNode As RegexNode
        Set firstNode = m_Pattern.nodes(1)
        HasStartAnchor = (firstNode.NodeType = ntAnchor And firstNode.AnchorType = atStart)
    Else
        HasStartAnchor = False
    End If
End Function

Private Sub InitializeGroupTracking()
    m_MaxGroups = 10
    ReDim m_GroupStarts(1 To m_MaxGroups)
    ReDim m_GroupEnds(1 To m_MaxGroups)
    ResetGroupTracking
End Sub

Private Sub ResetGroupTracking()
    Dim i As Long
    For i = 1 To m_MaxGroups
        m_GroupStarts(i) = 0
        m_GroupEnds(i) = 0
    Next i
End Sub

Private Sub AddCapturedGroups(match As RegexMatch, text As String)
    Dim i As Long
    'Debug.Print "AddCapturedGroups called with " & UBound(m_GroupStarts) & " possible groups"
    For i = 1 To UBound(m_GroupStarts)
        If m_GroupStarts(i) > 0 And m_GroupEnds(i) >= m_GroupStarts(i) Then
            Dim groupValue As String
            groupValue = Mid(text, m_GroupStarts(i), m_GroupEnds(i) - m_GroupStarts(i) + 1)
            'Debug.Print "Capturing group " & i & ": '" & groupValue & "' (start=" & m_GroupStarts(i) & " end=" & m_GroupEnds(i) & ")"
            match.AddSubMatch groupValue
        Else
            'Debug.Print "Group " & i & " not captured (start=" & m_GroupStarts(i) & " end=" & m_GroupEnds(i) & ")"
        End If
    Next i
End Sub