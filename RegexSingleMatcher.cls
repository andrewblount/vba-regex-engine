'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = False
'Attribute VB_Exposed = False
'VERSION 1.0 CLASS
'BEGIN
''  MultiUse = -1  'True
'END
'Attribute VB_Name = "RegexSingleMatcher"
'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = False
'Attribute VB_Exposed = False

' RegexSingleMatcher Class - Matches single characters against nodes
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

' Match single character against node
Public Function MatchSingle(node As RegexNode, text As String, ByRef currentPos As Long) As Boolean
    Dim char As String
    Dim anchorMatcher As New RegexAnchorMatcher
    
    ' Handle anchors
    If node.NodeType = ntAnchor Then
        Set anchorMatcher.pattern = m_Pattern
        anchorMatcher.IgnoreCase = m_IgnoreCase
        anchorMatcher.Multiline = m_Multiline
        
        MatchSingle = anchorMatcher.MatchAnchor(node, text, currentPos)
        Exit Function
    End If
    
    ' Check bounds
    If currentPos > Len(text) Then
        MatchSingle = False
        Exit Function
    End If
    
    char = Mid(text, currentPos, 1)
    
    ' Match character against node
    If node.matches(char, currentPos, text, m_IgnoreCase) Then
        currentPos = currentPos + 1
        MatchSingle = True
    Else
        MatchSingle = False
    End If
End Function