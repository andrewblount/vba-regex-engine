'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = False
'Attribute VB_Exposed = False
Option Compare Database
Option Explicit

' RegexPattern Class - Pattern structure and nodes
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

' Pattern node types
Public Enum NodeType
    ntLiteral = 1
    ntCharClass = 2
    ntQuantifier = 3
    ntGroupStart = 4
    ntAlternation = 5
    ntAnchor = 6
    ntDot = 7
    ntGroupEnd = 8
End Enum

' Anchor types
Public Enum AnchorType
    atStart = 1
    atEnd = 2
    atWordBoundary = 3
End Enum

' Pattern nodes collection
Public nodes As Collection

' Groups collection for capture groups
Public groups As Collection

' Initialize
Private Sub Class_Initialize()
    Set nodes = New Collection
    Set groups = New Collection
End Sub

' Add node to pattern
Public Sub AddNode(NodeType As NodeType, Value As String, Optional quantMin As Long = 1, Optional quantMax As Long = 1, Optional AnchorType As AnchorType = 0, Optional IsGreedy As Boolean = True)
    Dim node As New RegexNode
    
    node.NodeType = NodeType
    node.Value = Value
    node.QuantifierMin = quantMin
    node.QuantifierMax = quantMax
    node.AnchorType = AnchorType
    node.IsGreedy = IsGreedy
    
    nodes.Add node
End Sub

' Add group
Public Sub AddGroup(GroupID As Long)
    groups.Add GroupID
End Sub