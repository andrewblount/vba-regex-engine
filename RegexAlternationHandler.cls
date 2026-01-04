'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = False
'Attribute VB_Exposed = False
'VERSION 1.0 CLASS
'BEGIN
''  MultiUse = -1  'True
'END
'Attribute VB_Name = "RegexAlternationHandler"
'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = False
'Attribute VB_Exposed = False

' RegexAlternationHandler Class - Handles alternation (|) patterns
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

' Handle alternation pattern
Public Function HandleAlternation(nodes As Collection, nodeIndex As Long, text As String, ByRef currentPos As Long, ByRef groupStarts() As Long, ByRef groupEnds() As Long) As Boolean
    ' When we hit an alternation node, we need to backtrack and try the alternative
    ' The current branch has failed, so try the next branch
    
    ' Find the start of the current branch (after the last group start or alternation)
    Dim branchStart As Long
    branchStart = FindBranchStart(nodes, nodeIndex)
    
    ' Find the next alternation or group end
    Dim nextBranch As Long
    nextBranch = FindNextBranch(nodes, nodeIndex)
    
    If nextBranch = 0 Then
        HandleAlternation = False
        Exit Function
    End If
    
    ' Try the next branch
    Dim nodeMatcher As New RegexNodeMatcher
    Set nodeMatcher.pattern = m_Pattern
    nodeMatcher.IgnoreCase = m_IgnoreCase
    nodeMatcher.Multiline = m_Multiline
    
    HandleAlternation = nodeMatcher.MatchNodes(nodes, nextBranch, text, currentPos, groupStarts, groupEnds)
End Function

' Find the start of the current branch
Private Function FindBranchStart(nodes As Collection, alternationIndex As Long) As Long
    Dim i As Long
    
    For i = alternationIndex To 1 Step -1
        Dim node As RegexNode
        Set node = nodes(i)
        
        If node.NodeType = ntGroupStart Or node.NodeType = ntAlternation Then
            FindBranchStart = i + 1
            Exit Function
        End If
    Next i
    
    FindBranchStart = 1 ' Start of pattern
End Function

' Find the next branch (next alternation or group end)
Private Function FindNextBranch(nodes As Collection, alternationIndex As Long) As Long
    Dim i As Long
    
    For i = alternationIndex + 1 To nodes.Count
        Dim node As RegexNode
        Set node = nodes(i)
        
        If node.NodeType = ntAlternation Then
            FindNextBranch = i + 1
            Exit Function
        ElseIf node.NodeType = ntGroupEnd Then
            ' No more alternations in this group
            FindNextBranch = 0
            Exit Function
        End If
    Next i
    
    FindNextBranch = 0 ' Not found
End Function

' Find the end of a group starting from a given position
Private Function FindGroupEnd(nodes As Collection, startIndex As Long) As Long
    Dim i As Long
    Dim depth As Long
    Dim node As RegexNode
    
    depth = 0
    For i = startIndex To nodes.Count
        Set node = nodes(i)
        
        If node.NodeType = ntGroupStart Then
            depth = depth + 1
        ElseIf node.NodeType = ntGroupEnd Then
            depth = depth - 1
            If depth = 0 Then
                FindGroupEnd = i + 1 ' Continue after the group end
                Exit Function
            End If
        End If
    Next i
    
    FindGroupEnd = nodes.Count + 1 ' End of pattern
End Function

' Add group state helpers to alternation handler
Private Sub CloneGroups(ByRef srcStarts() As Long, ByRef srcEnds() As Long, _
    ByRef dstStarts() As Long, ByRef dstEnds() As Long)
    Dim i As Long
    ReDim dstStarts(LBound(srcStarts) To UBound(srcStarts))
    ReDim dstEnds(LBound(srcEnds) To UBound(srcEnds))
    For i = LBound(srcStarts) To UBound(srcStarts): dstStarts(i) = srcStarts(i): Next i
    For i = LBound(srcEnds) To UBound(srcEnds): dstEnds(i) = srcEnds(i): Next i
End Sub

Private Sub CommitGroups(ByRef dstStarts() As Long, ByRef dstEnds() As Long, _
    ByRef srcStarts() As Long, ByRef srcEnds() As Long)
    Dim i As Long
    For i = LBound(dstStarts) To UBound(dstStarts): dstStarts(i) = srcStarts(i): Next i
    For i = LBound(dstEnds) To UBound(dstEnds): dstEnds(i) = srcEnds(i): Next i
End Sub

Private Function InBoundsGroup(ByVal idx As Long, ByRef arr() As Long) As Boolean
    InBoundsGroup = (idx >= LBound(arr) And idx <= UBound(arr))
End Function

' Handle alternation within a group
Public Function HandleGroupAlternation(nodes As Collection, groupStartIndex As Long, text As String, ByRef currentPos As Long, ByRef groupStarts() As Long, ByRef groupEnds() As Long) As Boolean
    
    ' Find all alternation branches within this group
    Dim branches As New Collection
    Dim currentBranchStart As Long
    Dim i As Long
    Dim depth As Long
    Dim node As RegexNode
    
    currentBranchStart = groupStartIndex + 1 ' Start after group start marker
    depth = 0
    
    For i = groupStartIndex + 1 To nodes.Count
        Set node = nodes(i)
        
        If node.NodeType = ntGroupStart Then
            depth = depth + 1
        ElseIf node.NodeType = ntGroupEnd Then
            If depth = 0 Then
                ' End of this group - add the final branch
                branches.Add Array(currentBranchStart, i - 1)
                Exit For
            Else
                depth = depth - 1
            End If
        ElseIf node.NodeType = ntAlternation And depth = 0 Then
            ' Found alternation at this group level
            branches.Add Array(currentBranchStart, i - 1)
            currentBranchStart = i + 1 ' Start after alternation marker
        End If
    Next i
    
    ' Try each branch
    For i = 1 To branches.Count
        Dim branchInfo As Variant
        branchInfo = branches(i)
        Dim branchStart As Long, branchEnd As Long
        branchStart = branchInfo(0)
        branchEnd = branchInfo(1)
        
        ' Create snapshots for this branch attempt
        Dim branchPos As Long
        Dim sSnap() As Long, eSnap() As Long
        branchPos = currentPos
        CloneGroups groupStarts, groupEnds, sSnap, eSnap
        
        ' Try to match this branch
        If TryBranch(nodes, branchStart, branchEnd, text, branchPos, sSnap, eSnap) Then
            
            ' Find the group end and continue from there
            Dim groupEndIndex As Long
            groupEndIndex = FindGroupEnd(nodes, groupStartIndex)
            
            ' Try to match the rest of the pattern after the group
            Dim nodeMatcher As New RegexNodeMatcher
            Set nodeMatcher.pattern = m_Pattern
            nodeMatcher.IgnoreCase = m_IgnoreCase
            nodeMatcher.Multiline = m_Multiline
            
            ' Find the actual group end node to continue after
            Dim actualGroupEndIndex As Long
            actualGroupEndIndex = FindActualGroupEnd(nodes, groupStartIndex)
            
            If nodeMatcher.MatchNodes(nodes, actualGroupEndIndex + 1, text, branchPos, sSnap, eSnap) Then
                currentPos = branchPos
                CommitGroups groupStarts, groupEnds, sSnap, eSnap
                HandleGroupAlternation = True
                Exit Function
            End If
        End If
    Next i
    
    HandleGroupAlternation = False
End Function

' Find the actual group end node index
Private Function FindActualGroupEnd(nodes As Collection, groupStartIndex As Long) As Long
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
                FindActualGroupEnd = i
                Exit Function
            Else
                depth = depth - 1
            End If
        End If
    Next i
    
    FindActualGroupEnd = nodes.Count
End Function

' Try to match a branch of the alternation
Private Function TryBranch(nodes As Collection, startIndex As Long, endIndex As Long, text As String, ByRef currentPos As Long, ByRef groupStarts() As Long, ByRef groupEnds() As Long) As Boolean
    If startIndex > endIndex Then
        TryBranch = True
        Exit Function
    End If
    
    ' Use the main MatchNodes function to match this branch
    Dim nodeMatcher As New RegexNodeMatcher
    Set nodeMatcher.pattern = m_Pattern
    nodeMatcher.IgnoreCase = m_IgnoreCase
    nodeMatcher.Multiline = m_Multiline
    
    ' Create a temporary collection with just the branch nodes
    Dim branchNodes As New Collection
    Dim i As Long
    For i = startIndex To endIndex
        If i <= nodes.Count Then
            branchNodes.Add nodes(i)
        End If
    Next i
    
    ' Match the branch nodes
    TryBranch = nodeMatcher.MatchNodes(branchNodes, 1, text, currentPos, groupStarts, groupEnds)
End Function

' Find what node to continue with after alternation succeeds
Private Function FindAlternationGroupEnd(nodes As Collection, innerGroupStart As Long) As Long
    ' After alternation succeeds, we need to continue with the nodes that come after the alternation group
    ' In our case: after group 3 ends at node 34, we should continue with node 35 (space after "Ste")
    
    Dim innerGroupEnd As Long
    innerGroupEnd = FindGroupEnd(nodes, innerGroupStart + 1)
    
    ' Continue with the node immediately after the inner group end
    FindAlternationGroupEnd = innerGroupEnd
End Function