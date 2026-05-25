# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Build Commands
- Build project: `dotnet build`
- Run project: `dotnet run --project src`
- Clean project: `dotnet clean`

## Code Style Guidelines

### C#
- Use camelCase for method parameters 
- Use PascalCase for method names and class names
- Handle file paths with spaces properly
- Implement comprehensive error handling with specific exception messages
- Use `using` blocks for disposable resources
- Follow .NET naming conventions
- Use async/await for I/O operations where appropriate

## Documentation
- Document function parameters with descriptive comments
- Include error handling instructions in complex functions
- Use XML documentation comments for public APIs

Use office-open-xml.txt for reference wherever possible

## Planned Features - TODO

### High Priority
- **Image Replacement Functionality**: Replace images by placeholder or by matching existing images
- **Rich Text Insertion**: Support HTML-like formatting in text placeholders

### Medium Priority  
- **Enhanced Formatting Options**: Apply styles beyond plain text replacement
- **Table Insertion**: Add InsertTable method for inserting tables into slides

### Lower Priority
- **Chart Insertion**: Add InsertChart method for inserting charts into slides

## Implementation Notes
- Use OpenXmlPowerTools capabilities for advanced document manipulation
- Leverage OpenXmlMemoryStreamDocument for in-memory operations
- Maintain document relationships and formatting integrity
- Follow existing patterns in PowerToolsOperations.cs for new features