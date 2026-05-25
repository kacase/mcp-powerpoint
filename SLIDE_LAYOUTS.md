# PowerPoint Slide Layout Features

This document describes the slide layout features added to the mcp-powerpoint tool.

## Overview

Slide layouts in PowerPoint define the positioning and formatting of content placeholders on a slide. The default implementation only supported adding slides with a basic title and content, with no way to choose different layouts or apply layouts to existing slides.

These new features allow you to:

1. Retrieve a list of all available slide layouts in a presentation
2. Create new slides with a specific layout
3. Apply a different layout to an existing slide

## API Reference

### Getting Available Layouts

To retrieve all available layouts in a presentation:

```csharp
// C# usage
var layouts = await GetSlideLayouts("/path/to/presentation.pptx");
```

This returns an array of layout objects with the following properties:
- `name`: The name of the layout (e.g., "Title and Content", "Title Only", etc.)
- `type`: The type/category of the layout
- `id`: A unique identifier for the layout (e.g., "rId1", "rId2", etc.)

### Creating a Slide with a Specific Layout

When adding a new slide, you can now specify a layout by its ID:

```csharp
// C# usage
var result = await AddSlide(
  filePath: "/path/to/presentation.pptx",
  title: "Slide Title",
  content: "Slide Content",
  position: 1, // Optional: position to insert (0-based index)
  layoutId: "rId1" // Optional: ID of layout to apply
);
```

If `layoutId` is not provided, the default layout is used.

### Applying a Layout to an Existing Slide

To change the layout of an existing slide:

```csharp
// C# usage
var result = await ApplySlideLayout(
  filePath: "/path/to/presentation.pptx",
  slideIndex: 0, // Zero-based index of the slide to modify
  layoutId: "rId1" // ID of the layout to apply
);
```

This preserves the slide's existing content (title and body text) while applying the new layout.

## Working with Layout IDs

Layout IDs are more reliable than names because:
1. They are unique within a presentation
2. They are not affected by language or localization settings
3. They provide direct access to the layout without string matching

The workflow to apply layouts is:

1. First use `GetSlideLayouts` to get a list of all available layouts:
```csharp
var layouts = await GetSlideLayouts("/path/to/presentation.pptx");
Console.WriteLine(layouts);
```

2. Choose a layout ID from the returned list:
```
[
  {
    "name": "Title Slide",
    "type": "Title and Content",
    "id": "rId1"
  },
  {
    "name": "Section Header",
    "type": "Title Only",
    "id": "rId2"
  },
  ...
]
```

3. Use the ID to apply the layout:
```csharp
var result = await ApplySlideLayout(
  filePath: "/path/to/presentation.pptx",
  slideIndex: 0,
  layoutId: "rId2" // Using the Section Header layout
);
```

## Error Handling

If you specify a layout ID that doesn't exist in the presentation, you'll receive an error. Always use the `GetSlideLayouts` function first to see what layouts are available in your specific presentation.

## Implementation Notes

- The layout features work by manipulating the relationships between slide parts and slide layout parts in the OpenXML package.
- When applying a new layout to an existing slide, the function extracts the current content, removes the old layout relationship, adds the new one, and then restores the content.
- Layout IDs are case-sensitive and must be used exactly as returned by the `GetSlideLayouts` function.