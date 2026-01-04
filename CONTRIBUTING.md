# Contributing to VBA Regex Engine

First off, thank you for considering contributing to the VBA Regex Engine! This project was created to serve the Microsoft Access and VBA developer community, and community contributions are what make open source projects thrive.

## How Can I Contribute?

### Reporting Bugs

Before creating bug reports, please check the existing issues to avoid duplicates. When you create a bug report, include as many details as possible:

- **Use a clear and descriptive title**
- **Describe the exact steps to reproduce the problem**
- **Provide specific examples** - Include the regex pattern, input text, and expected vs. actual output
- **Describe the behavior you observed** and why you consider it a bug
- **Include your environment details**: VBA version, Office version (Excel/Access/Word), Windows version

### Suggesting Enhancements

Enhancement suggestions are tracked as GitHub issues. When creating an enhancement suggestion, include:

- **Use a clear and descriptive title**
- **Provide a detailed description** of the suggested enhancement
- **Provide specific examples** of how the enhancement would be used
- **Explain why this enhancement would be useful** to the VBA community

### Pull Requests

1. Fork the repository
2. Create a new branch from `main` (`git checkout -b feature/your-feature-name`)
3. Make your changes
4. Add or update tests as appropriate
5. Ensure all tests pass by running `RunAllRegexTests` in VBA
6. Update documentation (README.md, code comments) as needed
7. Commit your changes with clear, descriptive commit messages
8. Push to your fork
9. Submit a pull request

#### Pull Request Guidelines

- Follow the existing code style and conventions
- Include comments for complex logic
- Add test cases for new features or bug fixes
- Update README.md if you're adding new features
- Keep pull requests focused - one feature or fix per PR

## Code Style Guidelines

### VBA Conventions

- Use descriptive variable names (e.g., `strPattern` instead of `p`)
- Use Hungarian notation for VBA variables:
  - `str` for String
  - `bol` or `b` for Boolean
  - `lng` or `l` for Long
  - `obj` for Object
  - `col` for Collection
- Include comments for non-obvious logic
- Use proper indentation (4 spaces or 1 tab)
- Add `Option Explicit` at the top of each module
- Include error handling with `On Error GoTo errTrap` pattern

### Naming Conventions

- **Functions/Subs**: Use camelCase starting with lowercase (e.g., `searchRegex`)
- **Classes**: Use PascalCase (e.g., `RegexMatcher`)
- **Public functions**: Use descriptive names that clearly indicate purpose
- **Private functions**: Prefix with module/class context when helpful

## Testing

All code changes should include appropriate tests:

1. Add test cases to `basRegexTestsAll.bas`
2. Follow the existing test array format
3. Include both positive and negative test cases
4. Test edge cases (empty strings, special characters, etc.)
5. Run `RunAllRegexTests` to ensure all tests pass

Example test format:
```vba
Array("Test description", "input text", "pattern", "replacement", "expected result", "replace")
```

## Documentation

- Update README.md for new features or significant changes
- Add inline comments for complex algorithms
- Include usage examples for new public functions
- Update the "Supported Features" section if adding new regex capabilities

## Community

- Be respectful and constructive in all interactions
- Help others who are learning or contributing
- Share knowledge and best practices
- Remember that this project serves the VBA/Access developer community

## Questions?

If you have questions about contributing, feel free to:
- Open an issue with the "question" label
- Review existing issues and discussions
- Check the README.md for usage examples

## License

By contributing to this project, you agree that your contributions will be licensed under the MIT License.

---

Thank you for helping make VBA Regex Engine better for the entire developer community!

**Andrew Blount, Realhound.com**

