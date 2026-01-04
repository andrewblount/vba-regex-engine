---
name: Bug report
about: Create a report to help us improve
title: '[BUG] '
labels: bug
assignees: ''

---

## Describe the bug
A clear and concise description of what the bug is.

## To Reproduce
Steps to reproduce the behavior:
1. Pattern used: `...`
2. Input text: `...`
3. Function called: `searchRegex()` or `replaceRegex()`
4. Expected result: `...`
5. Actual result: `...`

## Code Example
```vba
' Paste your VBA code here
result = replaceRegex("test input", "\d+", "X")
```

## Expected behavior
A clear and concise description of what you expected to happen.

## Environment
- **VBA Host Application:** [e.g., Excel 2019, Access 365, VB6]
- **Windows Version:** [e.g., Windows 10, Windows 11]
- **VBA Version:** [e.g., 7.1]
- **32-bit or 64-bit:** [e.g., 64-bit]

## Additional context
Add any other context about the problem here. Include any error messages or unexpected results.

## Test Case
If possible, provide a test case in the format used by `basRegexTestsAll.bas`:
```vba
Array("Bug description", "input text", "pattern", "replacement", "expected output", "replace")
```

