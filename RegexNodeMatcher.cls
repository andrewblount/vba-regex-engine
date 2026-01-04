'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = False
'Attribute VB_Exposed = False
'VERSION 1.0 CLASS
'BEGIN
'  MultiUse = -1  'True
'END
'Attribute VB_Name = "RegexNodeMatcher"
'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = False
'Attribute VB_Exposed = False

' RegexNodeMatcher Class - Handles individual node matching and quantifiers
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

' === Group-capture state helpers ===
Private Sub CloneGroups(ByRef srcStarts() As Long, ByRef srcEnds() As Long, _
                        ByRef dstStarts() As Long, ByRef dstEnds() As Long)
    Dim i As Long
    On Error GoTo ArrayError
    ReDim dstStarts(LBound(srcStarts) To UBound(srcStarts))
    ReDim dstEnds(LBound(srcEnds) To UBound(srcEnds))
    For i = LBound(srcStarts) To UBound(srcStarts): dstStarts(i) = srcStarts(i): Next i
    For i = LBound(srcEnds) To UBound(srcEnds): dstEnds(i) = srcEnds(i): Next i
    Exit Sub
ArrayError:
    ' Handle array bounds errors gracefully
    ReDim dstStarts(1 To 10)
    ReDim dstEnds(1 To 10)
End Sub

Private Sub CommitGroups(ByRef dstStarts() As Long, ByRef dstEnds() As Long, _
                         ByRef srcStarts() As Long, ByRef srcEnds() As Long)
    Dim i As Long
    On Error GoTo ArrayError
    For i = LBound(dstStarts) To UBound(dstStarts): dstStarts(i) = srcStarts(i): Next i
    For i = LBound(dstEnds) To UBound(dstEnds): dstEnds(i) = srcEnds(i): Next i
    Exit Sub
ArrayError:
    ' Handle array bounds errors gracefully
End Sub

Private Function InBoundsGroup(ByVal idx As Long, ByRef arr() As Long) As Boolean
    On Error GoTo OutOfBounds
    InBoundsGroup = (idx >= LBound(arr) And idx <= UBound(arr))
    Exit Function
OutOfBounds:
    InBoundsGroup = False
End Function

' Match a sequence of nodes
Public Function MatchNodes(nodes As Collection, nodeIndex As Long, text As String, ByRef currentPos As Long, ByRef groupStarts() As Long, ByRef groupEnds() As Long) As Boolean
    Dim i As Long
    Dim node As RegexNode
    
    On Error GoTo ErrorHandler
    
    ' Minimal debug output
    'If nodeIndex = 1 Then 'Debug.Print "MatchNodes: start nodeIndex=" & nodeIndex & " pos=" & currentPos
    
    'Debug.Print "MatchNodes: Checking bounds - nodeIndex=" & nodeIndex & " nodes.Count=" & nodes.Count
    
    ' Base case: all nodes matched
    If nodeIndex > nodes.Count Then
        'Debug.Print "MatchNodes: All nodes matched successfully"
        MatchNodes = True
        Exit Function
    End If
    
    'Debug.Print "MatchNodes: Getting node at index " & nodeIndex
    Set node = nodes(nodeIndex)
    'Debug.Print "MatchNodes: Got node - type=" & node.NodeType & " value='" & node.Value & "'"
    
    ' Handle alternation nodes directly
    If node.NodeType = ntAlternation Then
        'Debug.Print "MatchNodes: Handling alternation"
        Dim alternationHandler As New RegexAlternationHandler
        Set alternationHandler.pattern = m_Pattern
        alternationHandler.IgnoreCase = m_IgnoreCase
        alternationHandler.Multiline = m_Multiline
        
        MatchNodes = alternationHandler.HandleAlternation(nodes, nodeIndex, text, currentPos, groupStarts, groupEnds)
        Exit Function
    End If
    
    ' Handle group start markers with transactional capture
    If node.NodeType = ntGroupStart Then
        'Debug.Print "MatchNodes: Handling group start"
        Dim groupNum As Long
        groupNum = CLng(node.Value)
        'Debug.Print "MatchNodes: Group number=" & groupNum
        
        Dim sSnap() As Long, eSnap() As Long, posSnap As Long
        posSnap = currentPos
        'Debug.Print "MatchNodes: About to clone groups"
        CloneGroups groupStarts, groupEnds, sSnap, eSnap
        'Debug.Print "MatchNodes: Groups cloned successfully"

        If InBoundsGroup(groupNum, sSnap) Then
            sSnap(groupNum) = posSnap
            'Debug.Print "MatchNodes: Set group " & groupNum & " start to " & posSnap
        End If

        ' Check if this group contains alternation
        If GroupContainsAlternation(nodes, nodeIndex) Then
            'Debug.Print "MatchNodes: Group contains alternation"
            Set alternationHandler.pattern = m_Pattern
            alternationHandler.IgnoreCase = m_IgnoreCase
            alternationHandler.Multiline = m_Multiline
            
            If alternationHandler.HandleGroupAlternation(nodes, nodeIndex, text, posSnap, sSnap, eSnap) Then
                currentPos = posSnap
                CommitGroups groupStarts, groupEnds, sSnap, eSnap
                MatchNodes = True
                Exit Function
            End If
        End If
        
        ' Continue with regular group processing
        'Debug.Print "MatchNodes: Continuing with regular group processing"
        If MatchNodes(nodes, nodeIndex + 1, text, posSnap, sSnap, eSnap) Then
            currentPos = posSnap
            CommitGroups groupStarts, groupEnds, sSnap, eSnap
            MatchNodes = True
        Else
            MatchNodes = False
        End If
        Exit Function
    End If
    
    ' Handle group end markers
    If node.NodeType = ntGroupEnd Then
        'Debug.Print "MatchNodes: Handling group end"
        groupNum = CLng(node.Value)
        If InBoundsGroup(groupNum, groupEnds) Then
            ' Store the end position - it's one before currentPos since currentPos
            ' has already moved past the last matched character
            groupEnds(groupNum) = currentPos - 1
        End If
        MatchNodes = MatchNodes(nodes, nodeIndex + 1, text, currentPos, groupStarts, groupEnds)
        Exit Function
    End If
    
    ' Handle anchor nodes
    If node.NodeType = ntAnchor Then
        'Debug.Print "MatchNodes: Handling anchor"
        'Debug.Print "MatchNodes: Anchor type=" & node.AnchorType & " value='" & node.Value & "'"
        Dim anchorMatcher As New RegexAnchorMatcher
        Set anchorMatcher.pattern = m_Pattern
        anchorMatcher.IgnoreCase = m_IgnoreCase
        anchorMatcher.Multiline = m_Multiline
        
        Dim anchorResult As Boolean
        anchorResult = anchorMatcher.MatchAnchor(node, text, currentPos)
        
        If anchorResult Then
            'Debug.Print "MatchNodes: Anchor matched successfully"
            MatchNodes = MatchNodes(nodes, nodeIndex + 1, text, currentPos, groupStarts, groupEnds)
        Else
            'Debug.Print "MatchNodes: Anchor failed to match"
            MatchNodes = False
        End If
        Exit Function
    End If
    
    ' Handle regular nodes with quantifiers
    'Debug.Print "MatchNodes: Handling regular node"
    If MatchRegularNode(node, nodes, nodeIndex, text, currentPos, groupStarts, groupEnds) Then
        MatchNodes = MatchNodes(nodes, nodeIndex + 1, text, currentPos, groupStarts, groupEnds)
    Else
        MatchNodes = False
    End If
    Exit Function
    
ErrorHandler:
    'Debug.Print "*** ERROR in MatchNodes: " & err.Description & " at line " & Erl
    'Debug.Print "*** nodeIndex=" & nodeIndex & " currentPos=" & currentPos
    'Debug.Print "*** nodes.Count=" & nodes.Count
    If Not node Is Nothing Then
        'Debug.Print "*** node.NodeType=" & node.NodeType & " node.Value='" & node.Value & "'"
    End If
    MatchNodes = False
End Function

' Match a regular node with quantifiers
Private Function MatchRegularNode(node As RegexNode, nodes As Collection, nodeIndex As Long, text As String, ByRef currentPos As Long, ByRef groupStarts() As Long, ByRef groupEnds() As Long) As Boolean
    Dim savedPos As Long
    
    savedPos = currentPos

    If node.QuantifierMin <> 1 Or node.QuantifierMax <> 1 Then
        ' Node has quantifiers - handle with backtracking
        MatchRegularNode = MatchWithBacktracking(node, nodes, nodeIndex, text, currentPos, groupStarts, groupEnds)
    Else
        ' Simple single match
        Dim singleMatcher As New RegexSingleMatcher
        Set singleMatcher.pattern = m_Pattern
        singleMatcher.IgnoreCase = m_IgnoreCase
        singleMatcher.Multiline = m_Multiline
        
        MatchRegularNode = singleMatcher.MatchSingle(node, text, currentPos)
    End If
End Function

' Match node with backtracking for quantifiers (FIXED VERSION)
Private Function MatchWithBacktracking(node As RegexNode, nodes As Collection, nodeIndex As Long, text As String, ByRef currentPos As Long, ByRef groupStarts() As Long, ByRef groupEnds() As Long) As Boolean
    Dim matchCount As Long
    Dim savedPos As Long
    Dim singleMatcher As New RegexSingleMatcher
    Dim i As Long
    Dim tempPos As Long
    
    On Error GoTo ErrorHandler
    
    ' Configure single matcher
    Set singleMatcher.pattern = m_Pattern
    singleMatcher.IgnoreCase = m_IgnoreCase
    singleMatcher.Multiline = m_Multiline
    
    savedPos = currentPos
    matchCount = 0
    
    ' Calculate maximum possible matches
    Dim maxMatches As Long
    If node.QuantifierMax = -1 Then
        ' Unlimited quantifier - can match all remaining characters
        maxMatches = Len(text) - savedPos + 1
        If maxMatches < 0 Then maxMatches = 0
    Else
        maxMatches = node.QuantifierMax
    End If
    
    ' Match phase: for greedy, match as many as possible; for non-greedy, match minimum first
    If node.IsGreedy Then
        ' GREEDY: Match as many as possible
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
    Else
        ' NON-GREEDY: Match minimum first
        Do While matchCount < node.QuantifierMin And currentPos <= Len(text)
            tempPos = currentPos
            If Not singleMatcher.MatchSingle(node, text, currentPos) Then
                ' Failed to match minimum
                currentPos = savedPos
                MatchWithBacktracking = False
                Exit Function
            End If
            matchCount = matchCount + 1
        Loop
        
        ' For non-greedy, also collect additional possible matches (for backtracking)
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
    End If
    
    ' Check minimum requirement
    If matchCount < node.QuantifierMin Then
        currentPos = savedPos
        MatchWithBacktracking = False
        Exit Function
    End If
    
    ' BACKTRACKING PHASE
    Dim tryCount As Long
    Dim startCount As Long, endCount As Long, stepValue As Long
    
    If node.IsGreedy Then
        ' Greedy: try from maximum down to minimum
        startCount = matchCount
        endCount = node.QuantifierMin
        stepValue = -1
    Else
        ' Non-greedy: try from minimum up to maximum
        startCount = node.QuantifierMin
        endCount = matchCount
        stepValue = 1
    End If
    
    ' Try different match counts
    For tryCount = startCount To endCount Step stepValue
        If TrySpecificMatchCount(node, nodes, nodeIndex, text, savedPos, tryCount, groupStarts, groupEnds) Then
            ' Success - update position to where this node should end
            currentPos = savedPos
            For i = 1 To tryCount
                If currentPos > Len(text) Then Exit For
                If Not singleMatcher.MatchSingle(node, text, currentPos) Then Exit For
            Next i
            MatchWithBacktracking = True
            Exit Function
        End If
    Next tryCount
    
    currentPos = savedPos
    MatchWithBacktracking = False
    Exit Function
    
ErrorHandler:
    currentPos = savedPos
    MatchWithBacktracking = False
End Function

' Find a smart backtrack point for .* quantifiers
Private Function FindSmartBacktrackPoint(text As String, startPos As Long, maxCount As Long, nodes As Collection, nodeIndex As Long) As Long
    ' Look for common delimiters that .* should probably not consume
    Dim searchText As String
    Dim commaPos As Long, spacePos As Long
    Dim bestPos As Long
    
    searchText = Mid(text, startPos, maxCount)
    
    ' Look for comma followed by space - common delimiter pattern
    commaPos = InStrRev(searchText, ", ")
    If commaPos > 0 Then
        ' Found ", " - try stopping just before it
        bestPos = commaPos - 1
        If bestPos >= 0 Then
            FindSmartBacktrackPoint = bestPos
            Exit Function
        End If
    End If
    
    ' Look for just comma
    commaPos = InStrRev(searchText, ",")
    If commaPos > 0 Then
        bestPos = commaPos - 1
        If bestPos >= 0 Then
            FindSmartBacktrackPoint = bestPos
            Exit Function
        End If
    End If
    
    ' Default: try 80% of maximum matches
    FindSmartBacktrackPoint = CLng(maxCount * 0.8)
End Function
' Try a specific match count for backtracking (FIXED VERSION)
Private Function TrySpecificMatchCount(node As RegexNode, nodes As Collection, nodeIndex As Long, _
                                       text As String, savedPos As Long, tryCount As Long, _
                                       ByRef groupStarts() As Long, ByRef groupEnds() As Long) As Boolean
    Dim singleMatcher As New RegexSingleMatcher
    Set singleMatcher.pattern = m_Pattern
    singleMatcher.IgnoreCase = m_IgnoreCase
    singleMatcher.Multiline = m_Multiline


    ' Advance tryPos by exactly tryCount repetitions; fail if fewer are possible.
    Dim tryPos As Long, actual As Long, i As Long
    tryPos = savedPos
    actual = 0
    For i = 1 To tryCount
        If tryPos > Len(text) Then Exit For
        If Not singleMatcher.MatchSingle(node, text, tryPos) Then
            Exit For
        End If
        actual = actual + 1
    Next i

    If actual <> tryCount Then
        TrySpecificMatchCount = False
        Exit Function
    End If

    ' Test remainder on a snapshot of capture state.
    Dim nextPos As Long
    nextPos = tryPos

    Dim sSnap() As Long, eSnap() As Long
    CloneGroups groupStarts, groupEnds, sSnap, eSnap

    If nodeIndex + 1 <= nodes.Count Then
        If MatchNodes(nodes, nodeIndex + 1, text, nextPos, sSnap, eSnap) Then
            CommitGroups groupStarts, groupEnds, sSnap, eSnap
            TrySpecificMatchCount = True
        Else
            TrySpecificMatchCount = False
        End If
    Else
        TrySpecificMatchCount = True
    End If
End Function

' Check if a group contains alternation
Private Function GroupContainsAlternation(nodes As Collection, groupStartIndex As Long) As Boolean
    Dim i As Long
    Dim depth As Long
    Dim node As RegexNode
    
    depth = 0
    For i = groupStartIndex + 1 To nodes.Count
        Set node = nodes(i)
        
        If node.NodeType = ntGroupStart Then
            depth = depth + 1
        ElseIf node.NodeType = ntGroupEnd Then
            If depth = 0 Then
                Exit For ' End of this group
            Else
                depth = depth - 1
            End If
        ElseIf node.NodeType = ntAlternation And depth = 0 Then
            GroupContainsAlternation = True
            Exit Function
        End If
    Next i
    
    GroupContainsAlternation = False
End Function

' Find the first alternation node within a group
Private Function FindFirstAlternationInGroup(nodes As Collection, groupStartIndex As Long) As Long
    Dim i As Long
    Dim depth As Long
    Dim node As RegexNode
    
    depth = 0
    For i = groupStartIndex + 1 To nodes.Count
        Set node = nodes(i)
        
        If node.NodeType = ntGroupStart Then
            depth = depth + 1
        ElseIf node.NodeType = ntGroupEnd Then
            If depth = 0 Then
                Exit For ' End of this group
            Else
                depth = depth - 1
            End If
        ElseIf node.NodeType = ntAlternation And depth = 0 Then
            FindFirstAlternationInGroup = i
            Exit Function
        End If
    Next i
    
    FindFirstAlternationInGroup = 0
End Function