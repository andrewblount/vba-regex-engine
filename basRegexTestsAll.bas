'Attribute VB_Name = "basRegexTestsAll"
Option Compare Database
Option Explicit

' =========================================================================
' STREAMLINED REGEX ENGINE TEST SUITE
' =========================================================================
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
' =========================================================================
' Data-driven test framework using arrays for easy test maintenance
' All tests are defined in arrays and executed by a single test runner
' =========================================================================

' Test result tracking
Private m_TotalTests As Long
Private m_PassedTests As Long
Private m_FailedTests As Long

' =========================================================================
' MASTER TEST RUNNER
' =========================================================================

Public Sub RunAllRegexTests()
    Debug.Print "========================================================================="
    Debug.Print "REGEX ENGINE TEST SUITE - Data-Driven Framework"
    Debug.Print "========================================================================="
    Debug.Print ""
    
    ' Reset counters
    m_TotalTests = 0
    m_PassedTests = 0
    m_FailedTests = 0
    
    ' Run all test categories
    RunReplacementTests
    RunSearchTests
    RunCaseConversionTests
    RunComplexPatternTests
    RunQuickTests
    
    ' Print summary
    Debug.Print ""
    Debug.Print "========================================================================="
    Debug.Print "TEST SUMMARY"
    Debug.Print "========================================================================="
    Debug.Print "Total Tests:  " & m_TotalTests
    Debug.Print "Passed:       " & m_PassedTests
    Debug.Print "Failed:       " & m_FailedTests
    Debug.Print "Success Rate: " & Format(m_PassedTests / m_TotalTests * 100, "0.0") & "%"
    Debug.Print "========================================================================="
    
    If m_FailedTests = 0 Then
        Debug.Print "ALL TESTS PASSED!"
    Else
        Debug.Print "SOME TESTS FAILED - REVIEW ABOVE"
    End If
    
    Debug.Print "========================================================================="
End Sub

' =========================================================================
' TEST RUNNER FUNCTION
' =========================================================================

Private Sub RunTestArray(testCategory As String, tests As Variant)
    Debug.Print ""
    Debug.Print "=========================================="
    Debug.Print testCategory
    Debug.Print "=========================================="
    Debug.Print ""
    
    Dim i As Long
    Dim testName As String
    Dim inputText As String
    Dim pattern As String
    Dim replacement As String
    Dim expected As String
    Dim result As String
    Dim testType As String
    Dim ignoreCase As Boolean
    Dim passed As Boolean
    Dim currentTest As Variant
    
    For i = LBound(tests) To UBound(tests)
        ' Get the current test array
        currentTest = tests(i)
        
        ' Extract test data from the inner array
        testName = currentTest(0)
        inputText = currentTest(1)
        pattern = currentTest(2)
        replacement = currentTest(3)
        expected = currentTest(4)
        testType = currentTest(5) ' "replace" or "search"
        
        ' Check for optional ignoreCase flag (element 6)
        If UBound(currentTest) >= 6 Then
            ignoreCase = CBool(currentTest(6))
        Else
            ignoreCase = False
        End If
        
        ' Execute test based on type
        If testType = "replace" Then
            result = replaceRegex(inputText, pattern, replacement, ignoreCase)
        ElseIf testType = "search" Then
            result = searchRegex(inputText, pattern, replacement, ignoreCase)
        Else
            result = "[UNKNOWN TEST TYPE]"
        End If
        
        ' Check result
        passed = (result = expected)
        m_TotalTests = m_TotalTests + 1
        
        If passed Then
            m_PassedTests = m_PassedTests + 1
            Debug.Print "PASS Test " & (i - LBound(tests) + 1) & ": " & testName
        Else
            m_FailedTests = m_FailedTests + 1
            Debug.Print "FAIL Test " & (i - LBound(tests) + 1) & ": " & testName
            Debug.Print "  Input:    '" & Left(inputText, 60) & IIf(Len(inputText) > 60, "...", "") & "'"
            Debug.Print "  Pattern:  '" & pattern & "'"
            Debug.Print "  Replace:  '" & replacement & "'"
            Debug.Print "  Expected: '" & expected & "'"
            Debug.Print "  Got:      '" & result & "'"
        End If
    Next i
    
    Debug.Print ""
End Sub

' =========================================================================
' REPLACEMENT TESTS
' =========================================================================

Private Sub RunReplacementTests()
    ' Array structure: testName, inputText, pattern, replacement, expected, testType, [ignoreCase]
    Dim tests As Variant
    tests = Array( _
        Array("Basic replacement", "Hello World", "World", "VBA", "Hello VBA", "replace"), _
        Array("Global replacement", "a,b,c", ",", ";", "a;b;c", "replace"), _
        Array("Case insensitive", "Hello WORLD", "world", "VBA", "Hello VBA", "replace", True), _
        Array("Single backreference", "Hello World", "(Hello) (World)", "$1", "Hello", "replace"), _
        Array("Swap with backreferences", "John Doe", "(\w+) (\w+)", "$2, $1", "Doe, John", "replace"), _
        Array("Backreference with text", "abc", "(abc)", "[$1]", "[abc]", "replace"), _
        Array("Three backreferences", "a-b-c", "(\w)-(\w)-(\w)", "$3$2$1", "cba", "replace"), _
        Array("Repeated backreference", "test", "(test)", "$1-$1", "test-test", "replace"), _
        Array("Email format", "test@example.com", "(\w+)@(\w+)\.(\w+)", "$1 at $2 $3", "test at example com", "replace"), _
        Array("Digit class", "abc123def", "\d+", "XXX", "abcXXXdef", "replace"), _
        Array("Word class", "hello-world", "\w+", "X", "X-X", "replace"), _
        Array("Space class", "a b c", "\s", "_", "a_b_c", "replace"), _
        Array("Zero or more", "aaabbb", "a+", "X", "Xbbb", "replace"), _
        Array("One or more", "aaabbb", "a+", "X", "Xbbb", "replace"), _
        Array("Zero or one", "color colour", "colou?r", "COLOR", "COLOR COLOR", "replace"), _
        Array("At sign", "test@example.com", "@", " at ", "test at example.com", "replace") _
    )
    
    RunTestArray "REPLACEMENT TESTS", tests
End Sub

' =========================================================================
' SEARCH TESTS
' =========================================================================

Private Sub RunSearchTests()
    Dim tests As Variant
    tests = Array( _
        Array("Basic search", "Hello World", "World", "", "World", "search"), _
        Array("Case insensitive search", "Hello WORLD", "world", "", "WORLD", "search", True), _
        Array("Extract filename", "Export for Email Blast.xlsx", "^(.*)\.", "$1", "Export for Email Blast", "search"), _
        Array("Extract extension", "document.pdf", "\.([A-Za-z]{1,5})$", "$1", "pdf", "search"), _
        Array("Non-greedy search", "Andrew ", "^(.*?) ", "$1", "Andrew", "search"), _
        Array("Start anchor", "Hello World", "^Hello", "", "Hello", "search") _
    )
    
    RunTestArray "SEARCH TESTS", tests
End Sub

' =========================================================================
' CASE CONVERSION TESTS
' =========================================================================

Private Sub RunCaseConversionTests()
    Dim tests As Variant
    tests = Array( _
        Array("\u - Uppercase next char", "hello world", "(hello) (world)", "\u$1 \u$2", "Hello World", "replace"), _
        Array("\l - Lowercase next char", "HELLO WORLD", "(HELLO) (WORLD)", "\l$1 \l$2", "hELLO wORLD", "replace"), _
        Array("\U...\E - Uppercase until \E", "hello world", "(hello) (world)", "\U$1\E $2", "HELLO world", "replace"), _
        Array("\L...\E - Lowercase until \E", "HELLO WORLD", "(HELLO) (WORLD)", "\L$1\E $2", "hello WORLD", "replace"), _
        Array("\U without \E - Uppercase to end", "hello world", "(hello) (world)", "\U$1 $2", "HELLO WORLD", "replace"), _
        Array("\L without \E - Lowercase to end", "HELLO WORLD", "(HELLO) (WORLD)", "\L$1 $2", "hello world", "replace"), _
        Array("Combined \u and \U", "hello world test", "(\w+) (\w+) (\w+)", "\u$1 \u$2 \U$3\E", "Hello World TEST", "replace"), _
        Array("Title case", "the quick brown fox", "(\w+)", "\u$1", "The quick brown fox", "replace"), _
        Array("Email uppercase username", "john@example.com", "(\w+)@(\w+)\.(\w+)", "\U$1\E@$2 $3", "JOHN@example com", "replace"), _
        Array("Multiple conversions", "John Doe", "(\w+) (\w+)", "\U$1\E-\L$2\E", "JOHN-doe", "replace"), _
        Array("With literal text", "test", "(test)", "Result: \U$1\E!", "Result: TEST!", "replace"), _
        Array("Nested conversions", "test", "(test)", "\U\L$1\E\E", "test", "replace") _
    )
    
    RunTestArray "CASE CONVERSION TESTS (Perl-style)", tests
End Sub

' =========================================================================
' NON-GREEDY QUANTIFIER TESTS
' =========================================================================

Private Sub RunComplexPatternTests()
    Dim tests As Variant
    tests = Array( _
        Array("User issue - Non-greedy", "UPDATE License INNER JOIN (PingComputerDateMax INNER JOIN PingComputer ON (PingComputerDateMax.PingDateMax = PingComputer.PingDate) AND (PingComputerDateMax.LicenseNo = PingComputer.LicenseNo)) ON License.LicenseNo = PingComputer.LicenseNo SET License.ComputerID = [PingComputer].[ComputerID];", "(UPDATE.*?) INNER JOIN", "$1", "UPDATE License", "search"), _
        Array("Non-greedy vs greedy", "abc INNER JOIN def", "(.*?) INNER", "$1", "abc", "search"), _
        Array("Greedy match", "abc INNER JOIN def", "(.*) INNER", "$1", "abc", "search"), _
        Array("Multiple keywords", "test INNER", "(.*?) INNER", "$1", "test", "search"), _
        Array("Non-greedy plus", "xxx STOP yyy STOP", "(.+?) STOP", "$1", "xxx", "search"), _
        Array("Non-greedy optional", "ab", "(a.??)b", "$1", "a", "search"), _
        Array("Nested groups non-greedy", "start (nested (deep)) end", "start (\(.*?\))", "$1", "(nested (deep)", "search"), _
        Array("Address pattern", "7000 E Stetson Dr Ste 444", "^(.*),* ((Ste|Suite|Unit|Fl|Floor|[#]) [0-9-]+) *$", "$2", "Ste 444", "replace"), _
        Array("Alternation cat", "I have a cat", "(cat|dog)", "$0", "I have a cat", "replace"), _
        Array("Alternation dog", "I have a dog", "(cat|dog)", "$0", "I have a dog", "replace"), _
        Array("Email pattern", "Contact: john@example.com for info", "\w+@\w+\.\w+", "$0", "Contact: john@example.com for info", "replace"), _
        Array("Phone pattern", "Call 555-123-4567 today", "\d\d\d-\d\d\d-\d\d\d\d", "$0", "Call 555-123-4567 today", "replace"), _
        Array("File path - remove path", "https://www.realhoundfiles.com/download/update365/rh365.accde", "^.*/", "", "rh365.accde", "replace"), _
        Array("Address before comma", "3300 E Camelback Rd, Ste 900", "^([^,]+), (.+)$", "$1", "3300 E Camelback Rd", "replace"), _
        Array("Insert comma before suite", "3300 E Camelback Rd Ste 900", "^([^,]+) (Ste .+)$", "$1, $2", "3300 E Camelback Rd, Ste 900", "replace") _
    )
    
    RunTestArray "COMPLEX PATTERN TESTS (Non-Greedy, Alternation, Address)", tests
End Sub

' =========================================================================
' QUICK VERIFICATION TESTS
' =========================================================================

Private Sub RunQuickTests()
    Dim tests As Variant
    tests = Array( _
        Array("Quick - Basic replace", "Hello World", "World", "VBA", "Hello VBA", "replace"), _
        Array("Quick - Backreferences", "test@example.com", "(\w+)@(\w+)\.(\w+)", "$1 at $2 $3", "test at example com", "replace"), _
        Array("Quick - Non-greedy", "abc def ghi", "(.*?) def", "$1", "abc", "search"), _
        Array("Quick - Character class", "123-456-7890", "\d", "X", "XXX-XXX-XXXX", "replace"), _
        Array("Quick - Start anchor", "Hello World", "^Hello", "", "Hello", "search") _
    )
    
    RunTestArray "QUICK VERIFICATION TESTS", tests
End Sub

' =========================================================================
' UTILITY FUNCTIONS FOR ADDING NEW TESTS
' =========================================================================

' Example of how to add a new test:
' Just add a new Array() line to any test category above:
'
' Array("Test name", "input text", "pattern", "replacement", "expected", "replace"),
' Array("Test name", "input text", "pattern", "replacement", "expected", "search"),
' Array("Test name", "input text", "pattern", "replacement", "expected", "replace", True),  ' case insensitive
'
' That's it! The test runner will automatically pick it up.

' =========================================================================
' INDIVIDUAL TEST CATEGORY RUNNERS (for targeted testing)
' =========================================================================

Public Sub TestReplacements()
    m_TotalTests = 0
    m_PassedTests = 0
    m_FailedTests = 0
    RunReplacementTests
    PrintSummary
End Sub

Public Sub TestSearches()
    m_TotalTests = 0
    m_PassedTests = 0
    m_FailedTests = 0
    RunSearchTests
    PrintSummary
End Sub

Public Sub TestCaseConversion()
    m_TotalTests = 0
    m_PassedTests = 0
    m_FailedTests = 0
    RunCaseConversionTests
    PrintSummary
End Sub

Public Sub TestComplexPatterns()
    m_TotalTests = 0
    m_PassedTests = 0
    m_FailedTests = 0
    RunComplexPatternTests
    PrintSummary
End Sub

Public Sub TestQuick()
    m_TotalTests = 0
    m_PassedTests = 0
    m_FailedTests = 0
    RunQuickTests
    PrintSummary
End Sub

Private Sub PrintSummary()
    Debug.Print "Summary: " & m_PassedTests & "/" & m_TotalTests & " passed"
    If m_FailedTests > 0 Then
        Debug.Print "WARNING: " & m_FailedTests & " test(s) failed"
    Else
        Debug.Print "All tests passed!"
    End If
End Sub

' =========================================================================
' ADD YOUR OWN TESTS HERE
' =========================================================================

' To add a new test category, follow this pattern:
'
' Private Sub RunMyNewTests()
'     Dim tests As Variant
'     tests = Array( _
'         Array("Test 1", "input", "pattern", "replace", "expected", "replace"), _
'         Array("Test 2", "input", "pattern", "replace", "expected", "search") _
'     )
'     RunTestArray "MY NEW TEST CATEGORY", tests
' End Sub
'
' Then call it from RunAllRegexTests() above!

' =========================================================================
' END OF TEST SUITE
' =========================================================================
