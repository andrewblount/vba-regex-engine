'Attribute VB_Name = "RegexEngine"

' VBA Regex Engine - Main Module
' Provides regex functionality without VBScript dependency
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
' PUBLIC API FUNCTIONS
' =========================================================================
' This module provides the main public interface for regex operations.
' These are the functions you'll use in your VBA code.
' =========================================================================

' =========================================================================
' Function: regexEscape
' Purpose:  Escapes special regex characters so they can be used as literals
' =========================================================================
' Description:
'   Takes a string and adds backslashes before any regex special characters,
'   allowing the string to be used as a literal match in a regex pattern.
'   
' Parameters:
'   strChar - The string to escape
'   
' Returns:
'   String - The escaped string with backslashes before special characters
'   
' Example:
'   escaped = regexEscape("file.txt")
'   ' Returns: "file\.txt"
'   
'   escaped = regexEscape("price: $50")
'   ' Returns: "price: \$50"
'   
' Special characters escaped:
'   . * + ? ^ = ! : $ { } ( ) | [ ] / \
' =========================================================================
Public Function regexEscape(strChar As String) As String
    ' Define the list of special regex metacharacters that need escaping
    Const specialChars As String = ".*+?^=!:${}()|[]/\"
    Dim strResult As String
    Dim i As Long
    Dim strCurrentChar As String
        
    ' Initialize result string
    strResult = ""
        
    ' Process each character in the input string
    For i = 1 To Len(strChar)
        strCurrentChar = Mid(strChar, i, 1)
        
        ' Check if current character is a special regex metacharacter
        If InStr(specialChars, strCurrentChar) > 0 Then
            ' Escape the special character by prepending a backslash
            strResult = strResult & "\" & strCurrentChar
        Else
            ' Regular character - add as-is
            strResult = strResult & strCurrentChar
        End If
    Next i
        
    ' Return the escaped string
    regexEscape = strResult
End Function

' =========================================================================
' Function: replaceRegex
' Purpose:  Replaces ALL occurrences of a regex pattern in text (global replace)
' =========================================================================
' Description:
'   Searches for all matches of a regex pattern and replaces them with the
'   specified replacement string. Supports backreferences ($0, $1, $2, etc.)
'   and Perl-style case conversion (\U, \L, \u, \l).
'   
'   This function ALWAYS performs a global replacement (replaces all matches).
'   
' Parameters:
'   strText            - The text to search and replace in
'   strSearch          - The regex pattern to search for
'   strReplace         - (Optional) The replacement string (default: "")
'                        Can include backreferences: $0, $1, $2, etc.
'                        Can include case conversion: \U, \L, \u, \l, \E
'   bolCaseInsensitive - (Optional) True for case-insensitive (default: False)
'   
' Returns:
'   String - The text with all matches replaced
'   
' Backreferences:
'   $0 - The entire matched text
'   $1 - First capture group (...)
'   $2 - Second capture group
'   etc.
'   
' Case Conversion:
'   \u - Uppercase next character
'   \l - Lowercase next character
'   \U - Uppercase until \E
'   \L - Lowercase until \E
'   \E - End case conversion
'   
' Examples:
'   ' Simple replacement
'   result = replaceRegex("Hello World", "World", "VBA")
'   ' Returns: "Hello VBA"
'   
'   ' Swap words using backreferences
'   result = replaceRegex("John Doe", "(\w+) (\w+)", "$2, $1")
'   ' Returns: "Doe, John"
'   
'   ' Case conversion
'   result = replaceRegex("hello world", "(\w+)", "\u$1")
'   ' Returns: "Hello World"
'   
'   ' Replace all digits
'   result = replaceRegex("abc123def456", "\d+", "X")
'   ' Returns: "abcXdefX"
' =========================================================================
Function replaceRegex(ByVal strText As String, ByVal strSearch As String, Optional ByVal strReplace As String = "", Optional bolCaseInsensitive As Boolean = False) As String
    Dim regex As New RegexMatcher
    
    On Error GoTo errTrap
    
    ' Configure regex options for global replacement
    regex.RegexGlobal = True              ' Replace ALL occurrences
    regex.IgnoreCase = bolCaseInsensitive ' Case sensitivity
    regex.Multiline = (InStr(1, strText, Chr$(13)) > 0)  ' Auto-detect multiline mode
    regex.pattern = strSearch             ' Set the search pattern
    
    ' Perform the replacement using the RegexMatcher engine
    replaceRegex = regex.Replace(strText, strReplace)
    
    Exit Function
    
errTrap:
    ' On error, return original text unchanged
    replaceRegex = strText
End Function

' =========================================================================
' Function: searchRegex
' Purpose:  Searches for the FIRST match of a regex pattern and extracts text
' =========================================================================
' Description:
'   Finds the first occurrence of a regex pattern and returns extracted text
'   based on capture groups or formatting. Unlike replaceRegex, this only
'   finds the FIRST match, not all matches.
'   
'   Return behavior (in priority order):
'   1. If strFormatPattern is provided: returns formatted result using $1, $2, etc.
'   2. If capture groups exist: returns first capture group ($1)
'   3. Otherwise: returns the entire matched text
'   
' Parameters:
'   strText            - The text to search in
'   strPattern         - The regex pattern to search for
'   strFormatPattern   - (Optional) Format string with $1, $2, etc. for extraction
'   bolCaseInsensitive - (Optional) True for case-insensitive (default: False)
'   
' Returns:
'   String - The extracted text, or empty string if no match found
'   
' Examples:
'   ' Basic search - returns matched text
'   result = searchRegex("Hello World", "World", "")
'   ' Returns: "World"
'   
'   ' Extract first capture group
'   result = searchRegex("John Doe", "(\w+) (\w+)", "")
'   ' Returns: "John" (first capture group)
'   
'   ' Format with multiple capture groups
'   result = searchRegex("John Doe", "(\w+) (\w+)", "$2, $1")
'   ' Returns: "Doe, John"
'   
'   ' Extract filename without extension
'   result = searchRegex("document.xlsx", "^(.*)\.", "$1")
'   ' Returns: "document"
'   
'   ' Extract file extension
'   result = searchRegex("report.pdf", "\.([A-Za-z]{1,5})$", "$1")
'   ' Returns: "pdf"
'   
'   ' Non-greedy extraction
'   result = searchRegex("Andrew ", "^(.*?) ", "$1")
'   ' Returns: "Andrew"
'   
'   ' Case insensitive
'   result = searchRegex("Hello WORLD", "world", "", True)
'   ' Returns: "WORLD"
' =========================================================================
Public Function searchRegex(ByVal strText As String, ByVal strPattern As String, Optional ByVal strFormatPattern As String = "", Optional bolCaseInsensitive As Boolean = False) As String
    Dim regex As New RegexMatcher
    Dim matches As Collection
    Dim match As RegexMatch
    Dim strResult As String
    
    On Error GoTo errTrap
    
    ' Configure regex options for single match search
    regex.RegexGlobal = False             ' Only find FIRST match
    regex.Multiline = True                ' Allow ^ and $ to match line boundaries
    regex.IgnoreCase = bolCaseInsensitive ' Case sensitivity
    regex.pattern = strPattern            ' Set the search pattern
    
    ' Execute the search
    Set matches = regex.Execute(strText)
    
    ' Process the first match if found
    If matches.Count > 0 Then
        Set match = matches(1)
        
        ' Determine what to return based on format pattern and capture groups
        If strFormatPattern <> "" Then
            ' Format pattern provided - apply it to the matched text
            ' This allows extraction and reformatting using $1, $2, etc.
            Dim tempRegex As New RegexMatcher
            tempRegex.pattern = strPattern
            tempRegex.RegexGlobal = False
            tempRegex.IgnoreCase = bolCaseInsensitive
            tempRegex.Multiline = True
            
            ' Apply the format pattern to the matched portion
            strResult = tempRegex.Replace(match.Value, strFormatPattern)
            searchRegex = strResult
            
        ElseIf match.SubMatches.Count > 0 Then
            ' No format pattern, but capture groups exist
            ' Return first capture group (most common use case for extraction)
            strResult = match.SubMatches(1)
            searchRegex = strResult
            
        Else
            ' No format pattern and no capture groups
            ' Return the entire matched text
            searchRegex = match.Value
        End If
    Else
        ' No match found - return empty string
        searchRegex = ""
    End If
    
    Exit Function
    
errTrap:
    ' On error, return empty string
    searchRegex = ""
End Function