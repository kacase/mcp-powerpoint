using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using Drawing = DocumentFormat.OpenXml.Drawing;

namespace PowerPointHelper
{
    public static class TextExtractor
    {
        public static string ExtractTextFromSlide(SlidePart slidePart)
        {
            if (slidePart == null || slidePart.Slide == null)
                return string.Empty;

            // Get all text elements
            var paragraphs = slidePart.Slide.Descendants<Drawing.Text>();
            
            // Concatenate all text
            return string.Join(" ", paragraphs.Select(t => t.Text));
        }
        
        public static void FillSlidePlaceholders(SlidePart slidePart, Dictionary<string, string> placeholderContents)
        {
            if (slidePart == null || slidePart.Slide == null)
                return;
            
            // Get the layout part to find placeholder information
            SlideLayoutPart layoutPart = slidePart.SlideLayoutPart;
            if (layoutPart == null || layoutPart.SlideLayout == null)
                return;

            // First find existing placeholder shapes on the slide
            var existingShapes = slidePart.Slide.Descendants<Shape>().ToList();
            
            // Dictionary to track which placeholder types we've found and updated
            var updatedPlaceholders = new Dictionary<string, bool>();
            
            // 1. First try to update existing placeholder shapes
            foreach (var shape in existingShapes)
            {
                var nvProps = shape.NonVisualShapeProperties;
                if (nvProps == null) continue;
                
                var placeholderShape = nvProps.ApplicationNonVisualDrawingProperties?.PlaceholderShape;
                if (placeholderShape == null) continue;
                
                // Get the placeholder type
                string type = "Unknown";
                
                // Diagnostic information about the placeholder types
                Console.Error.WriteLine($"Examining placeholder with type enum: {placeholderShape.Type?.Value}");
                
                // Convert to string types for matching
                if (placeholderShape.Type != null && placeholderShape.Type.HasValue)
                {
                    PlaceholderValues typeValue = placeholderShape.Type.Value;
                    type = typeValue.ToString();
                    
                    Console.Error.WriteLine($"Found placeholder of type: {type}");
                    
                    // Special handling for centered title (shows up as "Title" in some cases)
                    if (typeValue == PlaceholderValues.CenteredTitle)
                    {
                        Console.Error.WriteLine("Found CenteredTitle placeholder");
                    }
                    else if (typeValue == PlaceholderValues.Title)
                    {
                        Console.Error.WriteLine("Found regular Title placeholder");
                    }
                }
                
                // Try various ways to find matching content
                string content = null;
                
                // Debug what's in the contents
                Console.Error.WriteLine($"Available placeholder content keys: {string.Join(", ", placeholderContents.Keys)}");
                
                // First try exact type match
                if (placeholderContents.TryGetValue(type, out string exactContent) && !string.IsNullOrEmpty(exactContent))
                {
                    content = exactContent;
                    Console.Error.WriteLine($"Matched content for {type}");
                }
                // Then try lowercase and various format matches
                else if (placeholderContents.TryGetValue(type.ToLower(), out string lowerContent) && !string.IsNullOrEmpty(lowerContent))
                {
                    content = lowerContent;
                    Console.Error.WriteLine($"Matched content for {type.ToLower()}");
                }
                // Handle special placeholder types based on naming patterns
                else
                {
                    // Check each key for pattern matches
                    foreach (var key in placeholderContents.Keys)
                    {
                        bool matched = false;
                        
                        // Case insensitive title matching
                        if (type.IndexOf("title", StringComparison.OrdinalIgnoreCase) >= 0 && 
                            key.IndexOf("title", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            content = placeholderContents[key];
                            Console.Error.WriteLine($"Title pattern match: {type} with {key}");
                            matched = true;
                        }
                        // Body/Content matching
                        else if ((type.IndexOf("body", StringComparison.OrdinalIgnoreCase) >= 0 || 
                                  type.IndexOf("content", StringComparison.OrdinalIgnoreCase) >= 0) &&
                                 (key.IndexOf("body", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                  key.IndexOf("content", StringComparison.OrdinalIgnoreCase) >= 0))
                        {
                            content = placeholderContents[key];
                            Console.Error.WriteLine($"Body/Content pattern match: {type} with {key}");
                            matched = true;
                        }
                        // Subtitle matching
                        else if (type.IndexOf("subtitle", StringComparison.OrdinalIgnoreCase) >= 0 && 
                                 key.IndexOf("subtitle", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            content = placeholderContents[key];
                            Console.Error.WriteLine($"Subtitle pattern match: {type} with {key}");
                            matched = true;
                        }
                        
                        if (matched) break;
                    }
                }
                
                // If still no content but we have specific placeholder types, try more direct matches
                if (content == null && placeholderShape.Type != null && placeholderShape.Type.HasValue)
                {
                    try 
                    {
                        var typeValue = placeholderShape.Type.Value;
                        
                        // Check for specific placeholder types
                        if (typeValue == PlaceholderValues.Title || typeValue == PlaceholderValues.CenteredTitle)
                        {
                            // Try various title keys
                            foreach (var titleKey in new[] { "Title", "CenteredTitle", "title", "centeredtitle" })
                            {
                                if (placeholderContents.TryGetValue(titleKey, out string titleContent) && !string.IsNullOrEmpty(titleContent))
                                {
                                    content = titleContent;
                                    Console.Error.WriteLine($"Matched title content with key: {titleKey}");
                                    break;
                                }
                            }
                        }
                        else if (typeValue == PlaceholderValues.Body)
                        {
                            // Try various body keys
                            foreach (var bodyKey in new[] { "Body", "Content", "body", "content" })
                            {
                                if (placeholderContents.TryGetValue(bodyKey, out string bodyContent) && !string.IsNullOrEmpty(bodyContent))
                                {
                                    content = bodyContent;
                                    Console.Error.WriteLine($"Matched body content with key: {bodyKey}");
                                    break;
                                }
                            }
                        }
                        else if (typeValue == PlaceholderValues.SubTitle)
                        {
                            // Try various subtitle keys
                            foreach (var subtitleKey in new[] { "Subtitle", "SubTitle", "subtitle", "subtitles" })
                            {
                                if (placeholderContents.TryGetValue(subtitleKey, out string subtitleContent) && !string.IsNullOrEmpty(subtitleContent))
                                {
                                    content = subtitleContent;
                                    Console.Error.WriteLine($"Matched subtitle content with key: {subtitleKey}");
                                    break;
                                }
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.Error.WriteLine($"Error in placeholder content matching: {ex.Message}");
                    }
                }
                
                // If we found content to use, update the placeholder
                if (content != null)
                {
                    // Found content for this placeholder, update it
                    var textBody = shape.Descendants<TextBody>().FirstOrDefault();
                    if (textBody != null)
                    {
                        // Clear existing paragraphs
                        var existingParagraphs = textBody.Elements<Drawing.Paragraph>().ToList();
                        foreach (var paragraph in existingParagraphs)
                        {
                            textBody.RemoveChild(paragraph);
                        }
                        
                        // Add new paragraph with the content
                        textBody.AppendChild(
                            new Drawing.Paragraph(
                                new Drawing.Run(
                                    new Drawing.Text() { Text = content }
                                )
                            )
                        );
                        
                        // Mark this placeholder type as updated
                        updatedPlaceholders[type] = true;
                        
                        Console.Error.WriteLine($"Updated existing placeholder: {type} with content: {content}");
                    }
                }
                else
                {
                    Console.Error.WriteLine($"No content found for placeholder type: {type}");
                    
                    // Debug what content keys we're looking for
                    Console.Error.WriteLine($"Available content keys: {string.Join(", ", placeholderContents.Keys)}");
                }
            }
            
            // 2. For placeholders that weren't found on the slide yet, we need to create them based on the layout
            var layoutPlaceholders = LayoutOperations.GetLayoutPlaceholders(layoutPart.SlideLayout);
            
            foreach (var placeholder in layoutPlaceholders)
            {
                // C# dynamic object handling
                JsonElement placeholderElement = JsonSerializer.SerializeToElement(placeholder);
                string type = placeholderElement.GetProperty("type").GetString() ?? "Unknown";
                string index = placeholderElement.TryGetProperty("index", out var indexElement) ? indexElement.ToString() : "0";
                string name = placeholderElement.TryGetProperty("name", out var nameElement) ? nameElement.GetString() ?? "" : "";
                
                // Skip if we already updated this placeholder type
                if (updatedPlaceholders.ContainsKey(type)) continue;
                
                // Check if we have content for this placeholder
                string content = "";
                if (placeholderContents.ContainsKey(type) || placeholderContents.ContainsKey(name))
                {
                    // Try to get content by type or name
                    content = placeholderContents.ContainsKey(type) ? 
                        placeholderContents[type] : placeholderContents[name];
                }
                
                // If no content provided, skip this placeholder
                if (string.IsNullOrEmpty(content))
                    continue;
                
                // Need to create a new shape for this placeholder
                uint shapeId = 0;
                // Find the highest shape ID so far
                var shapes = slidePart.Slide.Descendants<Shape>();
                if (shapes.Any())
                {
                    shapeId = shapes
                        .Select(s => s.NonVisualShapeProperties?.NonVisualDrawingProperties?.Id?.Value ?? 0)
                        .Max() + 1;
                }
                else
                {
                    shapeId = 2; // Start with 2 (1 is used by the shape tree)
                }
                
                // Create a placeholder shape for different types
                PlaceholderShape placeholderShape = new PlaceholderShape();
                
                // Set placeholder type if valid - use direct enum assignment
                if (type.Equals("CenteredTitle", StringComparison.OrdinalIgnoreCase))
                {
                    placeholderShape.Type = new EnumValue<PlaceholderValues>(PlaceholderValues.CenteredTitle);
                }
                else if (type.Equals("Title", StringComparison.OrdinalIgnoreCase))
                {
                    placeholderShape.Type = new EnumValue<PlaceholderValues>(PlaceholderValues.Title);
                }
                else if (type.Equals("Subtitle", StringComparison.OrdinalIgnoreCase))
                {
                    placeholderShape.Type = new EnumValue<PlaceholderValues>(PlaceholderValues.SubTitle);
                }
                else if (type.Equals("Body", StringComparison.OrdinalIgnoreCase))
                {
                    placeholderShape.Type = new EnumValue<PlaceholderValues>(PlaceholderValues.Body);
                }
                else if (Enum.TryParse<PlaceholderValues>(type, out var placeholderType))
                {
                    // Create a new EnumValue with the parsed enum
                    placeholderShape.Type = new EnumValue<PlaceholderValues>(placeholderType);
                }
                else
                {
                    // Default to Body if all else fails
                    placeholderShape.Type = new EnumValue<PlaceholderValues>(PlaceholderValues.Body);
                }
                
                // Handle placeholder index with direct value assignment
                if (uint.TryParse(index, out uint placeholderIndex))
                {
                    placeholderShape.Index = placeholderIndex;
                }
                
                // Create a shape for this placeholder
                var shape = new Shape(
                    new NonVisualShapeProperties(
                        new NonVisualDrawingProperties() { Id = shapeId, Name = name },
                        new NonVisualShapeDrawingProperties(new Drawing.ShapeLocks() { NoGrouping = true }),
                        new ApplicationNonVisualDrawingProperties(placeholderShape)),
                    new ShapeProperties(),
                    new TextBody(
                        new Drawing.BodyProperties(),
                        new Drawing.ListStyle(),
                        new Drawing.Paragraph(new Drawing.Run(new Drawing.Text() { Text = content })))
                );
                    
                // Add the shape to the slide
                var shapeTree = slidePart.Slide.Descendants<ShapeTree>().FirstOrDefault();
                if (shapeTree != null)
                {
                    shapeTree.AppendChild(shape);
                    Console.Error.WriteLine($"Created new placeholder: {type} with content: {content}");
                }
            }
        }
        
        public static string ExtractTitle(SlidePart slidePart)
        {
            if (slidePart == null || slidePart.Slide == null)
                return string.Empty;
                
            // Find title shape
            var titleShape = slidePart.Slide.Descendants<Shape>()
                .FirstOrDefault(s => s.NonVisualShapeProperties?.ApplicationNonVisualDrawingProperties?.PlaceholderShape?.Type == PlaceholderValues.Title);
                
            if (titleShape != null)
            {
                var textElement = titleShape.Descendants<Drawing.Text>().FirstOrDefault();
                return textElement?.Text ?? string.Empty;
            }
            
            return string.Empty;
        }
        
        public static string ExtractBodyContent(SlidePart slidePart)
        {
            if (slidePart == null || slidePart.Slide == null)
                return string.Empty;
                
            // Find body shape
            var bodyShape = slidePart.Slide.Descendants<Shape>()
                .FirstOrDefault(s => s.NonVisualShapeProperties?.ApplicationNonVisualDrawingProperties?.PlaceholderShape?.Type == PlaceholderValues.Body);
                
            if (bodyShape != null)
            {
                return string.Join(" ", bodyShape.Descendants<Drawing.Text>().Select(t => t.Text));
            }
            
            return string.Empty;
        }
        
        public static void UpdateSlideTitle(SlidePart slidePart, string title)
        {
            if (slidePart == null || slidePart.Slide == null)
                return;
                
            // Find title shape
            var titleShape = slidePart.Slide.Descendants<Shape>()
                .FirstOrDefault(s => s.NonVisualShapeProperties?.ApplicationNonVisualDrawingProperties?.PlaceholderShape?.Type == PlaceholderValues.Title);
                
            if (titleShape != null)
            {
                var textRun = titleShape.Descendants<Drawing.Run>().FirstOrDefault();
                if (textRun != null)
                {
                    var textElement = textRun.GetFirstChild<Drawing.Text>();
                    if (textElement != null)
                    {
                        textElement.Text = title;
                    }
                    else
                    {
                        textRun.AppendChild(new Drawing.Text { Text = title });
                    }
                }
                else
                {
                    // If no text run exists, create one
                    var textBody = titleShape.Descendants<TextBody>().FirstOrDefault();
                    if (textBody != null)
                    {
                        var paragraph = textBody.Elements<Drawing.Paragraph>().FirstOrDefault();
                        if (paragraph != null)
                        {
                            paragraph.AppendChild(new Drawing.Run(new Drawing.Text { Text = title }));
                        }
                    }
                }
            }
        }
        
        public static void UpdateSlideContent(SlidePart slidePart, string content)
        {
            if (slidePart == null || slidePart.Slide == null)
                return;
                
            // Find body shape
            var bodyShape = slidePart.Slide.Descendants<Shape>()
                .FirstOrDefault(s => s.NonVisualShapeProperties?.ApplicationNonVisualDrawingProperties?.PlaceholderShape?.Type == PlaceholderValues.Body);
                
            if (bodyShape != null)
            {
                var textRun = bodyShape.Descendants<Drawing.Run>().FirstOrDefault();
                if (textRun != null)
                {
                    var textElement = textRun.GetFirstChild<Drawing.Text>();
                    if (textElement != null)
                    {
                        textElement.Text = content;
                    }
                    else
                    {
                        textRun.AppendChild(new Drawing.Text { Text = content });
                    }
                }
                else
                {
                    // If no text run exists, create one
                    var textBody = bodyShape.Descendants<TextBody>().FirstOrDefault();
                    if (textBody != null)
                    {
                        var paragraph = textBody.Elements<Drawing.Paragraph>().FirstOrDefault();
                        if (paragraph != null)
                        {
                            paragraph.AppendChild(new Drawing.Run(new Drawing.Text { Text = content }));
                        }
                    }
                }
            }
        }
    }
}