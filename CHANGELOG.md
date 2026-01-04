# Changelog

All notable changes to the VBA Regex Engine will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [1.0.0] - 2026-01-04

### Initial Release

This is the first public release of the VBA Regex Engine, created to serve the Microsoft Access and VBA developer community.

#### Added

**Core Functions:**
- `searchRegex()` - Search and extract text with regex patterns
- `replaceRegex()` - Replace text globally with regex patterns
- `regexEscape()` - Escape special regex characters for literal matching

**Regex Features:**
- **Literals** - Standard character matching
- **Character classes** - `\d`, `\w`, `\s`, `\D`, `\W`, `\S`, `.`, `[...]`, `[^...]`
- **Quantifiers** - `*`, `+`, `?`, `{n}`, `{n,m}`
- **Lazy quantifiers** - `*?`, `+?`, `{n,m}?`, `.*?`, `.+?`
- **Anchors** - `^`, `$`, `\b`
- **Groups** - `(...)` with capture
- **Backreferences** - `$0`, `$1`, `$2`, etc. in replacements
- **Alternation** - `|` for OR logic
- **Escaped characters** - `\.`, `\*`, `\\`, `\(`, `\)`, `\t`, `\r`, `\n`, etc.

**Case Conversion (Perl-style):**
- `\u` - Uppercase next character
- `\l` - Lowercase next character
- `\U` - Uppercase until `\E`
- `\L` - Lowercase until `\E`
- `\E` - End case conversion

**Testing:**
- Comprehensive test suite with 50+ test cases
- Data-driven test framework
- Test categories: replacements, searches, case conversion, complex patterns, non-greedy quantifiers

**Utility Functions:**
- `escapeRegex()` - Escape special characters
- `isValidPattern()` - Validate regex patterns
- `extractAllMatches()` - Get all matches as collection
- `SimpleMatch()` - Boolean pattern matching

**Architecture:**
- Modular class-based design
- Support for backtracking
- Efficient pattern compilation
- Group capture tracking

#### Why This Release

This regex engine was created in response to:
1. Microsoft's announcement of removing VBScript.RegExp access from Office
2. Bugs introduced into the Windows scripting engine affecting regex functionality
3. The need for advanced Perl-style features (especially case conversion) not available in native implementations

The goal is to provide the VBA/Access community with a reliable, pure-VBA solution that will continue to work regardless of Microsoft's policy changes.

#### Compatibility

- ✅ Excel VBA (all versions)
- ✅ Access VBA (all versions)
- ✅ Word VBA (all versions)
- ✅ Outlook VBA (all versions)
- ✅ VB6
- ✅ VBA 32-bit and 64-bit

#### Known Limitations

Not yet supported (future enhancements):
- Lookahead/lookbehind assertions
- Non-capturing groups `(?:...)`
- Named capture groups
- Backreferences in patterns (only in replacements)
- Unicode categories
- Inline modifiers

---

## Future Plans

Potential features for future releases:
- Lookahead/lookbehind support
- Named capture groups
- Additional Perl-compatible features
- Performance optimizations
- More comprehensive Unicode support

---

**Author:** Andrew Blount, Realhound.com
**License:** MIT
**Repository:** https://github.com/andrewblount

