# VBA Regex Engine

A native, pure VBA/VB6 regular expression engine that requires **no external dependencies**. Perfect for MS Office (Excel, Access, Word) and VB6 projects where you need regex functionality without relying on VBScript.RegExp or other COM objects.

**Created by Andrew Blount, [Realhound.com](http://www.realhound.com)**

## Why This Exists

This regex engine was developed in response to critical issues affecting the Microsoft Access and VBA developer community:

1. **Microsoft announced the removal of access to the VBScript.RegExp engine** from Office applications
2. **A subsequent bug was introduced into the Windows scripting engine** that broke the built-in regex functionality
3. **The need for more advanced Perl-style regex features** not available in the native Windows implementation, particularly case conversion in substitutions (`\U`, `\L`, `\u`, `\l`)

This project provides the VBA/Access community with a reliable, feature-rich regex solution that will continue to work regardless of Microsoft's policy changes or scripting engine issues.

## Why Use This?

- ✅ **Pure VBA/VB6** - No VBScript or external dependencies
- ✅ **MS Office Compatible** - Works in Excel, Access, Word, and VB6
- ✅ **Feature-Rich** - Supports capture groups, backreferences, quantifiers, character classes, and more
- ✅ **Case Conversion** - Perl-style case conversion in replacements (`\U`, `\L`, `\u`, `\l`)
- ✅ **Greedy & Non-Greedy** - Full support for lazy quantifiers (`*?`, `+?`, `.+?`)
- ✅ **Easy to Use** - Simple API with `searchRegex()` and `replaceRegex()` functions

## Quick Start

### Installation

1. Import all `.bas` and `.cls` files into your VBA/VB6 project
2. Start using the `searchRegex()` and `replaceRegex()` functions immediately

### Basic Usage

```vba
' Simple text replacement
result = replaceRegex("Hello World", "World", "VBA")
' Returns: "Hello VBA"

' Search and extract with a capture group
result = searchRegex("Email: test@example.com", "(\w+)@(\w+)\.(\w+)", "$1")
' Returns: "test"

' Global replacement with regex pattern
result = replaceRegex("abc123def456", "\d+", "X")
' Returns: "abcXdefX"
```

## Core Functions

### `searchRegex()` - Search and Extract

Searches for the **first match** of a pattern and returns extracted text.

**Syntax:**
```vba
searchRegex(text, pattern, [formatPattern], [caseInsensitive])
```

**Parameters:**
- `text` - The string to search in
- `pattern` - The regex pattern to search for
- `formatPattern` (optional) - A replacement pattern using `$1`, `$2`, etc. for capture groups
- `caseInsensitive` (optional) - Boolean, default is `False`

**Returns:**
- If `formatPattern` is provided: the formatted result
- If capture groups exist: the first capture group (`$1`)
- Otherwise: the matched text

**Examples:**

```vba
' Basic search - returns matched text
result = searchRegex("Hello World", "World", "")
' Returns: "World"

' Extract first capture group
result = searchRegex("John Doe", "(\w+) (\w+)", "")
' Returns: "John"

' Format with multiple capture groups
result = searchRegex("John Doe", "(\w+) (\w+)", "$2, $1")
' Returns: "Doe, John"

' Extract file extension
result = searchRegex("document.pdf", "\.([A-Za-z]{1,5})$", "$1")
' Returns: "pdf"

' Extract filename without extension
result = searchRegex("Export for Email Blast.xlsx", "^(.*)\.", "$1")
' Returns: "Export for Email Blast"

' Case insensitive search
result = searchRegex("Hello WORLD", "world", "", True)
' Returns: "WORLD"

' Non-greedy extraction
result = searchRegex("Andrew ", "^(.*?) ", "$1")
' Returns: "Andrew"
```

### `replaceRegex()` - Replace with Pattern

Replaces **all occurrences** of a pattern in the text.

**Syntax:**
```vba
replaceRegex(text, pattern, [replacement], [caseInsensitive])
```

**Parameters:**
- `text` - The string to perform replacements on
- `pattern` - The regex pattern to match
- `replacement` (optional) - The replacement string, can use `$0`, `$1`, `$2`, etc.
- `caseInsensitive` (optional) - Boolean, default is `False`

**Returns:**
- The modified string with all matches replaced

**Backreferences:**
- `$0` - The entire match
- `$1`, `$2`, `$3`, ... - Capture groups 1, 2, 3, etc.

**Examples:**

```vba
' Simple replacement
result = replaceRegex("Hello World", "World", "VBA")
' Returns: "Hello VBA"

' Global replacement
result = replaceRegex("a,b,c", ",", ";")
' Returns: "a;b;c"

' Swap words using backreferences
result = replaceRegex("John Doe", "(\w+) (\w+)", "$2, $1")
' Returns: "Doe, John"

' Replace digits
result = replaceRegex("abc123def", "\d+", "XXX")
' Returns: "abcXXXdef"

' Reformat email
result = replaceRegex("test@example.com", "(\w+)@(\w+)\.(\w+)", "$1 at $2 $3")
' Returns: "test at example com"

' Use $0 for entire match
result = replaceRegex("I have a cat", "(cat|dog)", "[$0]")
' Returns: "I have a [cat]"

' Case insensitive replacement
result = replaceRegex("Hello WORLD", "world", "VBA", True)
' Returns: "Hello VBA"
```

## Advanced Features

### Case Conversion in Replacements

Perl-style case conversion directives are supported in replacement strings:

| Directive | Effect |
|-----------|--------|
| `\u` | Uppercase the next character |
| `\l` | Lowercase the next character |
| `\U` | Uppercase all following characters until `\E` |
| `\L` | Lowercase all following characters until `\E` |
| `\E` | End case conversion (optional if converting to end of string) |

**Examples:**

```vba
' Uppercase first letter of each word
result = replaceRegex("hello world", "(hello) (world)", "\u$1 \u$2")
' Returns: "Hello World"

' Lowercase first letter only
result = replaceRegex("HELLO WORLD", "(HELLO) (WORLD)", "\l$1 \l$2")
' Returns: "hELLO wORLD"

' Uppercase entire capture group
result = replaceRegex("hello world", "(hello) (world)", "\U$1\E $2")
' Returns: "HELLO world"

' Lowercase entire capture group
result = replaceRegex("HELLO WORLD", "(HELLO) (WORLD)", "\L$1\E $2")
' Returns: "hello WORLD"

' Combined case conversion
result = replaceRegex("hello world test", "(\w+) (\w+) (\w+)", "\u$1 \u$2 \U$3\E")
' Returns: "Hello World TEST"

' Uppercase username in email
result = replaceRegex("john@example.com", "(\w+)@(\w+)\.(\w+)", "\U$1\E@$2 $3")
' Returns: "JOHN@example com"

' Title case conversion
result = replaceRegex("the quick brown fox", "(\w+)", "\u$1")
' Returns: "The quick brown fox" (first match only)
```

### Character Classes

| Class | Matches |
|-------|---------|
| `\d` | Any digit (0-9) |
| `\D` | Any non-digit |
| `\w` | Word character (A-Z, a-z, 0-9, _) |
| `\W` | Non-word character |
| `\s` | Whitespace (space, tab, CR, LF) |
| `\S` | Non-whitespace |
| `.` | Any single character (except newline by default) |
| `[abc]` | Any character in the set |
| `[^abc]` | Any character NOT in the set |
| `[a-z]` | Character range |
| `[A-Za-z0-9]` | Multiple ranges |

**Examples:**

```vba
' Match digits
result = replaceRegex("Phone: 555-1234", "\d", "X")
' Returns: "Phone: XXX-XXXX"

' Match word characters
result = replaceRegex("hello-world", "\w+", "X")
' Returns: "X-X"

' Match whitespace
result = replaceRegex("a b c", "\s", "_")
' Returns: "a_b_c"

' Custom character class
result = replaceRegex("abc123def", "[aeiou]", "X")
' Returns: "Xbc123dXf"
```

### Quantifiers

| Quantifier | Meaning | Greedy |
|------------|---------|--------|
| `*` | Zero or more | Yes |
| `+` | One or more | Yes |
| `?` | Zero or one | Yes |
| `{n}` | Exactly n times | Yes |
| `{n,m}` | Between n and m times | Yes |
| `*?` | Zero or more | **No (lazy)** |
| `+?` | One or more | **No (lazy)** |
| `.+?` | One or more (any char) | **No (lazy)** |
| `.*?` | Zero or more (any char) | **No (lazy)** |

**Examples:**

```vba
' Greedy matching
result = searchRegex("abc INNER JOIN def", "(.*) INNER", "$1")
' Returns: "abc"

' Non-greedy matching (lazy)
result = searchRegex("abc INNER JOIN def", "(.*?) INNER", "$1")
' Returns: "abc"

' Non-greedy plus
result = searchRegex("xxx STOP yyy STOP", "(.+?) STOP", "$1")
' Returns: "xxx"

' Exact repetition
result = replaceRegex("aaa", "a{3}", "X")
' Returns: "X"

' Range repetition
result = replaceRegex("aaaa", "a{2,3}", "X")
' Returns: "Xa"
```

### Anchors

| Anchor | Matches |
|--------|---------|
| `^` | Start of string (or line in multiline mode) |
| `$` | End of string (or line in multiline mode) |
| `\b` | Word boundary |

**Examples:**

```vba
' Match at start
result = searchRegex("Hello World", "^Hello", "")
' Returns: "Hello"

' Match at end
result = searchRegex("document.txt", "\.txt$", "")
' Returns: ".txt"

' Word boundary
result = replaceRegex("cat category", "\bcat\b", "dog")
' Returns: "dog category"
```

### Alternation

Use the pipe `|` character for alternation (OR logic).

**Examples:**

```vba
' Match cat or dog
result = replaceRegex("I have a cat", "(cat|dog)", "[$0]")
' Returns: "I have a [cat]"

result = replaceRegex("I have a dog", "(cat|dog)", "[$0]")
' Returns: "I have a [dog]"

' Extract suite info from address
result = replaceRegex("7000 E Stetson Dr Ste 444", "^(.*) ((Ste|Suite|Unit|Fl|Floor|[#]) [0-9-]+) *$", "$2")
' Returns: "Ste 444"
```

## Real-World Examples

### Email Processing

```vba
' Extract username from email
username = searchRegex("john.doe@example.com", "(\w+\.?\w+)@", "$1")
' Returns: "john.doe"

' Reformat email
formatted = replaceRegex("john@example.com", "(\w+)@(\w+)\.(\w+)", "$1 [at] $2 [dot] $3")
' Returns: "john [at] example [dot] com"

' Uppercase domain
formatted = replaceRegex("support@company.com", "(\w+)@(\w+)\.(\w+)", "$1@\U$2\E.$3")
' Returns: "support@COMPANY.com"
```

### File Path Manipulation

```vba
' Extract filename from URL
filename = replaceRegex("https://www.example.com/download/update365/file.accde", "^.*/", "")
' Returns: "file.accde"

' Get file extension
ext = searchRegex("document.xlsx", "\.([A-Za-z]{1,5})$", "$1")
' Returns: "xlsx"

' Remove extension
basename = searchRegex("Export for Email Blast.xlsx", "^(.*)\.", "$1")
' Returns: "Export for Email Blast"
```

### Address Formatting

```vba
' Extract address before comma
street = replaceRegex("3300 E Camelback Rd, Ste 900", "^([^,]+), (.+)$", "$1")
' Returns: "3300 E Camelback Rd"

' Insert comma before suite
formatted = replaceRegex("3300 E Camelback Rd Ste 900", "^([^,]+) (Ste .+)$", "$1, $2")
' Returns: "3300 E Camelback Rd, Ste 900"

' Extract suite number
suite = replaceRegex("7000 E Stetson Dr Ste 444", "^(.*),* ((Ste|Suite|Unit|Fl|Floor|[#]) [0-9-]+) *$", "$2")
' Returns: "Ste 444"
```

### SQL Query Processing

```vba
' Extract UPDATE clause before INNER JOIN (non-greedy)
updateClause = searchRegex("UPDATE License INNER JOIN (PingComputerDateMax INNER JOIN...", _
                           "(UPDATE.*?) INNER JOIN", "$1")
' Returns: "UPDATE License"
```

### Phone Number Formatting

```vba
' Match phone number pattern
hasPhone = (searchRegex("Call 555-123-4567 today", "\d\d\d-\d\d\d-\d\d\d\d", "") <> "")
' Returns: True (match found)

' Reformat phone number
formatted = replaceRegex("5551234567", "(\d{3})(\d{3})(\d{4})", "($1) $2-$3")
' Returns: "(555) 123-4567"
```

### Name Formatting

```vba
' Swap first and last name
swapped = replaceRegex("John Doe", "(\w+) (\w+)", "$2, $1")
' Returns: "Doe, John"

' Title case names
proper = replaceRegex("john doe", "(\w+)", "\u$1")
' Returns: "John doe" (first match only)

' For all words, need global replace with \u
' (Note: replaceRegex is global by default)
proper = replaceRegex("john doe", "(\w+)", "\u$1")
' Returns: "John Doe" (because global=True by default)
```

## Advanced Class Usage

For more control, you can use the `RegexMatcher` class directly:

```vba
Dim regex As New RegexMatcher
Dim matches As Collection
Dim match As RegexMatch

' Configure the regex
regex.pattern = "(\w+)@(\w+)\.(\w+)"
regex.IgnoreCase = True
regex.RegexGlobal = True
regex.Multiline = True

' Execute and get all matches
Set matches = regex.Execute("Emails: john@test.com, jane@example.org")

' Loop through matches
Dim i As Long
For i = 1 To matches.Count
    Set match = matches(i)
    Debug.Print "Match: " & match.Value
    Debug.Print "Index: " & match.Index
    Debug.Print "Length: " & match.Length
    
    ' Access capture groups
    Dim j As Long
    For j = 1 To match.SubMatches.Count
        Debug.Print "Group " & j & ": " & match.SubMatches(j)
    Next j
Next i

' Use Replace method
result = regex.Replace("john@test.com", "$1 at $2 dot $3")
```

## Supported Regex Features

### ✅ Fully Supported

- **Literals** - Normal characters
- **Character classes** - `\d`, `\w`, `\s`, `\D`, `\W`, `\S`, `.`, `[...]`, `[^...]`
- **Quantifiers** - `*`, `+`, `?`, `{n}`, `{n,m}`
- **Lazy quantifiers** - `*?`, `+?`, `{n,m}?`, `.*?`, `.+?`
- **Anchors** - `^`, `$`, `\b`
- **Groups** - `(...)` with capture
- **Backreferences** - `$0`, `$1`, `$2`, etc. in replacements
- **Alternation** - `|`
- **Case conversion** - `\u`, `\l`, `\U`, `\L`, `\E`
- **Escaped characters** - `\.`, `\*`, `\\`, `\(`, `\)`, etc.
- **Special escapes** - `\t`, `\r`, `\n`

### ❌ Not Yet Supported

- Lookahead/lookbehind assertions - `(?=...)`, `(?!...)`, `(?<=...)`, `(?<!...)`
- Non-capturing groups - `(?:...)`
- Named capture groups - `(?<name>...)`
- Backreferences in patterns - `\1`, `\2` (only `$1`, `$2` in replacements)
- Unicode categories - `\p{...}`, `\P{...}`
- Inline modifiers - `(?i)`, `(?m)`

## Testing

The engine includes a comprehensive test suite in `basRegexTestsAll.bas`:

```vba
' Run all tests
RunAllRegexTests

' Run specific test categories
TestReplacements
TestSearches
TestCaseConversion
TestComplexPatterns
TestQuick
```

The test suite includes:
- ✅ 50+ test cases
- ✅ Replacement tests
- ✅ Search/extract tests
- ✅ Case conversion tests
- ✅ Non-greedy quantifier tests
- ✅ Complex pattern tests
- ✅ Real-world use cases

## Utility Functions

Additional helper functions are available in `basRegexUtilities.bas`:

```vba
' Escape special regex characters for literal matching
escaped = escapeRegex("file.txt")
' Returns: "file\.txt"

' Test if a pattern is valid
isValid = isValidPattern("(\w+)@(\w+)")
' Returns: True

' Extract all matches as a collection
Set allMatches = extractAllMatches("test@email.com, user@site.org", "\w+@\w+\.\w+")

' Simple pattern matching (returns Boolean)
hasMatch = SimpleMatch("Hello World", "world", True)  ' case insensitive
' Returns: True
```

## Performance Considerations

- ✅ **Greedy vs Non-Greedy**: Use lazy quantifiers (`*?`, `+?`) when you want to match as little as possible
- ✅ **Anchors**: Use `^` and `$` to anchor patterns for faster matching
- ✅ **Specific Character Classes**: Use `\d` instead of `[0-9]` when possible
- ⚠️ **Complex Patterns**: Very complex patterns with nested groups and alternation may be slower than VBScript.RegExp

## Compatibility

- ✅ **Excel VBA** (all versions)
- ✅ **Access VBA** (all versions)
- ✅ **Word VBA** (all versions)
- ✅ **Outlook VBA** (all versions)
- ✅ **VB6**
- ✅ **VBA 32-bit and 64-bit**

## License

MIT License

Copyright (c) 2026 Andrew Blount, Realhound.com

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.

See the `LICENSE` file for the complete license text.

## Contributing

Contributions are welcome! If you find bugs or want to add features, please submit issues or pull requests.

## Author

**Andrew Blount**
- GitHub: [https://github.com/andrewblount](https://github.com/andrewblount)
- Website: [Realhound.com](http://www.realhound.com)
- Twitter: [@mayorblount](https://twitter.com/mayorblount)

*Lifetime creator. Invented first AI for PC in 1980 open sourced in Rainbow Magazine. Lead 4000+ engineers at public company.*

## Purpose

This project was created to serve the Microsoft Access and VBA developer community by providing a reliable, pure-VBA regex engine that:

- Works independently of Microsoft's VBScript policy changes
- Provides a workaround for bugs in the Windows scripting engine
- Delivers advanced Perl-style features (especially case conversion) not available in native implementations
- Remains free and open source for the entire development community

The engine is released under the MIT License to ensure maximum usability and to give back to the community that has supported innovative development for decades.

---

**Need Help?** Check the test suite (`basRegexTestsAll.bas`) for more examples, or examine the inline code comments for implementation details.

