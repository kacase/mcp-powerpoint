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
    public static class SlideOperations
    {
        public static void GetSlideCount(string filePath)
        {
            using (PresentationDocument presentationDocument = PresentationDocument.Open(filePath, false))
            {
                int count = CountSlides(presentationDocument);
                Console.WriteLine(JsonSerializer.Serialize(new { slideCount = count }));
            }
        }

        public static int CountSlides(PresentationDocument presentationDocument)
        {
            // Get the presentation part of the presentation document
            PresentationPart presentationPart = presentationDocument.PresentationPart;
            if (presentationPart != null)
            {
                // Get the number of slides
                return presentationPart.SlideParts.Count();
            }
            return 0;
        }

        public static void GetAllSlideContent(string filePath)
        {
            using (PresentationDocument presentationDocument = PresentationDocument.Open(filePath, false))
            {
                var slidesContent = new List<object>();
                PresentationPart presentationPart = presentationDocument.PresentationPart;
                
                if (presentationPart != null && presentationPart.Presentation != null)
                {
                    // Get the Presentation part from the presentation document
                    Presentation presentation = presentationPart.Presentation;
                    
                    // If the slide ID list exists
                    if (presentation.SlideIdList != null)
                    {
                        // Get the slide IDs
                        var slideIds = presentation.SlideIdList.ChildElements;
                        
                        // Iterate through each slide ID
                        for (int i = 0; i < slideIds.Count; i++)
                        {
                            string slideId = ((SlideId)slideIds[i]).RelationshipId;
                            
                            // Get the slide part from the relationship ID
                            SlidePart slidePart = (SlidePart)presentationPart.GetPartById(slideId);
                            
                            // Build the text content
                            string textContent = TextExtractor.ExtractTextFromSlide(slidePart);
                            
                            slidesContent.Add(new
                            {
                                index = i,
                                id = slideId,
                                text = textContent
                            });
                        }
                    }
                }
                
                Console.WriteLine(JsonSerializer.Serialize(slidesContent));
            }
        }

        public static void GetSlideContent(string filePath, int slideIndex)
        {
            using (PresentationDocument presentationDocument = PresentationDocument.Open(filePath, false))
            {
                PresentationPart presentationPart = presentationDocument.PresentationPart;
                
                if (presentationPart != null && presentationPart.Presentation != null)
                {
                    // Get the Presentation part
                    Presentation presentation = presentationPart.Presentation;
                    
                    // If the slide ID list exists and the index is valid
                    if (presentation.SlideIdList != null && slideIndex < presentation.SlideIdList.ChildElements.Count)
                    {
                        var slideIds = presentation.SlideIdList.ChildElements;
                        string slideId = ((SlideId)slideIds[slideIndex]).RelationshipId;
                        
                        // Get the slide part from the relationship ID
                        SlidePart slidePart = (SlidePart)presentationPart.GetPartById(slideId);
                        
                        // Build the text content
                        string textContent = TextExtractor.ExtractTextFromSlide(slidePart);
                        
                        var result = new
                        {
                            index = slideIndex,
                            id = slideId,
                            text = textContent
                        };
                        
                        Console.WriteLine(JsonSerializer.Serialize(result));
                    }
                    else
                    {
                        throw new ArgumentException($"Slide index {slideIndex} is out of range");
                    }
                }
            }
        }

        public static void AddSlide(string filePath, string title, string content, int? position, string? layoutId = null)
        {
            using (PresentationDocument presentationDocument = PresentationDocument.Open(filePath, true))
            {
                PresentationPart presentationPart = presentationDocument.PresentationPart;
                
                // Insert a new slide at the specified position
                SlidePart slidePart = InsertNewSlide(presentationPart, title, content, position, layoutId);
                
                // Return success with the new slide position
                int actualPosition = position ?? CountSlides(presentationDocument) - 1;
                Console.WriteLine(JsonSerializer.Serialize(new { success = true, position = actualPosition }));
            }
        }
        
        public static void AddSlideWithPlaceholders(string filePath, string layoutId, Dictionary<string, string> placeholderContents, int? position)
        {
            using (PresentationDocument presentationDocument = PresentationDocument.Open(filePath, true))
            {
                PresentationPart presentationPart = presentationDocument.PresentationPart;
                
                // Create a new slide part
                SlidePart slidePart = presentationPart.AddNewPart<SlidePart>();
                
                // Get the specified layout
                SlideLayoutPart layoutPart = null;
                
                // Find the requested layout by ID
                foreach (SlideMasterPart masterPart in presentationPart.SlideMasterParts)
                {
                    foreach (SlideLayoutPart potentialLayoutPart in masterPart.SlideLayoutParts)
                    {
                        string relId = masterPart.GetIdOfPart(potentialLayoutPart);
                        if (relId == layoutId)
                        {
                            layoutPart = potentialLayoutPart;
                            break;
                        }
                    }
                    
                    if (layoutPart != null)
                        break;
                }
                
                if (layoutPart == null)
                {
                    throw new ArgumentException($"Layout with ID '{layoutId}' not found");
                }
                
                // Apply the layout to the slide - this creates the relationship
                slidePart.AddPart(layoutPart);
                
                // Now create the slide structure properly with placeholders
                // We'll clone the important parts from the layout to make sure we have all placeholders
                
                // First, create basic slide structure
                slidePart.Slide = new Slide();
                slidePart.Slide.Append(new ColorMapOverride(new Drawing.MasterColorMapping()));
                
                // Create CommonSlideData with ShapeTree that will hold our shapes
                ShapeTree shapeTree = new ShapeTree(
                    new NonVisualGroupShapeProperties(
                        new NonVisualDrawingProperties() { Id = 1, Name = "" },
                        new NonVisualGroupShapeDrawingProperties(),
                        new ApplicationNonVisualDrawingProperties()),
                    new GroupShapeProperties(new Drawing.TransformGroup())
                );
                
                CommonSlideData commonSlideData = new CommonSlideData(shapeTree);
                slidePart.Slide.Append(commonSlideData);
                
                // Add layout placeholders to the slide
                // This step is crucial - we must adapt placeholder shapes from the layout to the slide
                uint nextShapeId = 2; // Start with 2 (1 is used by the shape tree)
                
                if (layoutPart.SlideLayout != null && layoutPart.SlideLayout.CommonSlideData != null)
                {
                    var layoutShapeTree = layoutPart.SlideLayout.CommonSlideData.Descendants<ShapeTree>().FirstOrDefault();
                    if (layoutShapeTree != null)
                    {
                        // Find all placeholder shapes in the layout
                        var layoutPlaceholderShapes = layoutShapeTree.Descendants<Shape>()
                            .Where(s => s.NonVisualShapeProperties?.ApplicationNonVisualDrawingProperties?.PlaceholderShape != null)
                            .ToList();
                        
                        foreach (var layoutShape in layoutPlaceholderShapes)
                        {
                            // Get placeholder information
                            var layoutPlaceholder = layoutShape.NonVisualShapeProperties.ApplicationNonVisualDrawingProperties.PlaceholderShape;
                            
                            // More detailed placeholder type diagnostic
                            string type = "Unknown";
                            uint index = layoutPlaceholder.Index?.Value ?? 0;
                            
                            // Create a new shape for this placeholder on the slide
                            var newPlaceholderShape = new PlaceholderShape();
                            
                            // Safer handling of placeholder values
                            if (layoutPlaceholder.Type != null)
                            {
                                try 
                                {
                                    // Get placeholder type safely
                                    PlaceholderValues placeholderType = layoutPlaceholder.Type.Value;
                                    type = placeholderType.ToString();
                                    
                                    Console.Error.WriteLine($"Found layout placeholder type: {type} (index: {index})");
                                    
                                    // Create a new EnumValue with the enum
                                    newPlaceholderShape.Type = new EnumValue<PlaceholderValues>(placeholderType);
                                    Console.Error.WriteLine($"Setting placeholder to {type} type");
                                    
                                    // Special case handling for specific types if needed for logging
                                    if (placeholderType == PlaceholderValues.Title)
                                    {
                                        Console.Error.WriteLine("Handling special case: Title placeholder");
                                    }
                                    else if (placeholderType == PlaceholderValues.CenteredTitle)
                                    {
                                        Console.Error.WriteLine("Handling special case: CenteredTitle placeholder");
                                    }
                                    else if (placeholderType == PlaceholderValues.SubTitle)
                                    {
                                        Console.Error.WriteLine("Handling special case: SubTitle placeholder");
                                    }
                                    else if (placeholderType == PlaceholderValues.Body)
                                    {
                                        Console.Error.WriteLine("Handling special case: Body placeholder");
                                    }
                                }
                                catch (Exception ex)
                                {
                                    Console.Error.WriteLine($"Error handling placeholder type: {ex.Message}");
                                    
                                    // If any error occurs with the placeholder type, default to Body or Title based on type name
                                    try
                                    {
                                        // Use proper EnumValue constructors
                                        if (type.Contains("Title"))
                                        {
                                            // For title placeholders - use EnumValue constructor
                                            newPlaceholderShape.Type = new EnumValue<PlaceholderValues>(PlaceholderValues.Title);
                                            Console.Error.WriteLine("Defaulting to Title placeholder type based on name");
                                        }
                                        else if (type.Contains("Body") || type.Contains("Content"))
                                        {
                                            // For body/content placeholders
                                            newPlaceholderShape.Type = new EnumValue<PlaceholderValues>(PlaceholderValues.Body);
                                            Console.Error.WriteLine("Defaulting to Body placeholder type based on name");
                                        }
                                        else if (type.Contains("Subtitle") || type.Contains("Sub"))
                                        {
                                            // For subtitle placeholders
                                            newPlaceholderShape.Type = new EnumValue<PlaceholderValues>(PlaceholderValues.SubTitle);
                                            Console.Error.WriteLine("Defaulting to SubTitle placeholder type based on name");
                                        }
                                        else
                                        {
                                            // Otherwise default to Body
                                            newPlaceholderShape.Type = new EnumValue<PlaceholderValues>(PlaceholderValues.Body);
                                            Console.Error.WriteLine("Defaulting to Body placeholder type as fallback");
                                        }
                                    }
                                    catch (Exception innerEx)
                                    {
                                        Console.Error.WriteLine($"Failed to set default placeholder type: {innerEx.Message}");
                                    }
                                }
                            }
                            else
                            {
                                Console.Error.WriteLine($"Found layout placeholder with no type (index: {index})");
                            }
                            
                            // Safely handle index
                            if (layoutPlaceholder.Index != null && layoutPlaceholder.Index.HasValue)
                            {
                                newPlaceholderShape.Index = layoutPlaceholder.Index.Value;
                            }
                            
                            // Get shape name
                            string shapeName = layoutShape.NonVisualShapeProperties.NonVisualDrawingProperties.Name?.Value ?? type;
                            
                            try 
                            {
                                // Create shape with placeholder
                                var newShape = new Shape(
                                    new NonVisualShapeProperties(
                                        new NonVisualDrawingProperties() { Id = nextShapeId++, Name = shapeName },
                                        new NonVisualShapeDrawingProperties(new Drawing.ShapeLocks() { NoGrouping = true }),
                                        new ApplicationNonVisualDrawingProperties(newPlaceholderShape)),
                                    new ShapeProperties(),
                                    new TextBody(
                                        new Drawing.BodyProperties(),
                                        new Drawing.ListStyle(),
                                        new Drawing.Paragraph())
                                );
                                
                                // Copy shape properties from layout if needed
                                if (layoutShape.ShapeProperties != null)
                                {
                                    // We'd want to clone transformation and other relevant properties
                                    // For simplicity, we'll just use defaults for now
                                }
                                
                                // Add the shape to our slide's shape tree
                                shapeTree.AppendChild(newShape);
                                Console.Error.WriteLine($"Added placeholder shape: {type} to slide");
                            }
                            catch (Exception ex)
                            {
                                Console.Error.WriteLine($"Error creating placeholder shape: {ex.Message}");
                                
                                // Try a simpler approach with explicit placeholder types 
                                try
                                {
                                    if (type.Contains("Title"))
                                    {
                                        var titlePlaceholder = new PlaceholderShape();
                                        titlePlaceholder.Type = new EnumValue<PlaceholderValues>(PlaceholderValues.Title);
                                        
                                        var simpleShape = new Shape(
                                            new NonVisualShapeProperties(
                                                new NonVisualDrawingProperties() { Id = nextShapeId++, Name = "Title" },
                                                new NonVisualShapeDrawingProperties(new Drawing.ShapeLocks() { NoGrouping = true }),
                                                new ApplicationNonVisualDrawingProperties(titlePlaceholder)),
                                            new ShapeProperties(),
                                            new TextBody(
                                                new Drawing.BodyProperties(),
                                                new Drawing.ListStyle(),
                                                new Drawing.Paragraph())
                                        );
                                        
                                        shapeTree.AppendChild(simpleShape);
                                        Console.Error.WriteLine("Added fallback Title placeholder");
                                    }
                                    else if (type.Contains("Body") || type.Contains("Content"))
                                    {
                                        var bodyPlaceholder = new PlaceholderShape();
                                        bodyPlaceholder.Type = new EnumValue<PlaceholderValues>(PlaceholderValues.Body);
                                        
                                        var simpleShape = new Shape(
                                            new NonVisualShapeProperties(
                                                new NonVisualDrawingProperties() { Id = nextShapeId++, Name = "Content" },
                                                new NonVisualShapeDrawingProperties(new Drawing.ShapeLocks() { NoGrouping = true }),
                                                new ApplicationNonVisualDrawingProperties(bodyPlaceholder)),
                                            new ShapeProperties(),
                                            new TextBody(
                                                new Drawing.BodyProperties(),
                                                new Drawing.ListStyle(),
                                                new Drawing.Paragraph())
                                        );
                                        
                                        shapeTree.AppendChild(simpleShape);
                                        Console.Error.WriteLine("Added fallback Body placeholder");
                                    }
                                    else
                                    {
                                        // Generic shape - just a text box without PlaceholderShape
                                        var simpleShape = new Shape(
                                            new NonVisualShapeProperties(
                                                new NonVisualDrawingProperties() { Id = nextShapeId++, Name = shapeName },
                                                new NonVisualShapeDrawingProperties(),
                                                new ApplicationNonVisualDrawingProperties()),
                                            new ShapeProperties(),
                                            new TextBody(
                                                new Drawing.BodyProperties(),
                                                new Drawing.ListStyle(),
                                                new Drawing.Paragraph())
                                        );
                                        
                                        shapeTree.AppendChild(simpleShape);
                                        Console.Error.WriteLine("Added generic shape placeholder");
                                    }
                                }
                                catch (Exception ex2)
                                {
                                    Console.Error.WriteLine($"Error creating fallback placeholder: {ex2.Message}");
                                }
                            }
                        }
                    }
                }
                
                // Set up slide ID list
                Presentation presentation = presentationPart.Presentation;
                SlideIdList slideIdList = presentation.SlideIdList;
                
                // Find the highest slide ID
                uint maxSlideId = 1;
                SlideId prevSlideId = null;
                
                if (slideIdList != null)
                {
                    var slideIds = slideIdList.ChildElements.OfType<SlideId>();
                    
                    if (slideIds.Any())
                    {
                        maxSlideId = slideIds.Max(s => s.Id.Value) + 1;
                        
                        // If position is specified, find the previous slide
                        if (position.HasValue)
                        {
                            int count = slideIds.Count();
                            int actualPosition = Math.Min(position.Value, count);
                            
                            if (actualPosition > 0)
                            {
                                prevSlideId = slideIds.ElementAt(actualPosition - 1);
                            }
                        }
                        else
                        {
                            // If no position specified, insert at the end
                            prevSlideId = slideIds.Last();
                        }
                    }
                }
                else
                {
                    // Create a new slide ID list if none exists
                    slideIdList = new SlideIdList();
                    presentation.SlideIdList = slideIdList;
                }
                
                // Create a new slide ID and add it to the slide ID list
                SlideId newSlideId = new SlideId();
                newSlideId.Id = maxSlideId;
                newSlideId.RelationshipId = presentationPart.GetIdOfPart(slidePart);
                
                // Insert the new slide in the correct position
                if (prevSlideId != null)
                {
                    slideIdList.InsertAfter(newSlideId, prevSlideId);
                }
                else
                {
                    slideIdList.Append(newSlideId);
                }
                
                // Save the slide before filling placeholders to ensure the structure is persisted
                slidePart.Slide.Save();
                
                // Now fill placeholders with content
                // This will now update the existing placeholder shapes we just created
                TextExtractor.FillSlidePlaceholders(slidePart, placeholderContents);
                
                // Return success with the new slide position
                int finalPosition = position ?? CountSlides(presentationDocument) - 1;
                Console.WriteLine(JsonSerializer.Serialize(new { success = true, position = finalPosition }));
            }
        }

        public static SlidePart InsertNewSlide(PresentationPart presentationPart, string title, string bodyText, int? position, string? layoutId = null)
        {
            // Get the presentation
            Presentation presentation = presentationPart.Presentation;
            SlideIdList slideIdList = presentation.SlideIdList;
            
            // Find the highest slide ID
            uint maxSlideId = 1;
            SlideId prevSlideId = null;
            
            if (slideIdList != null)
            {
                var slideIds = slideIdList.ChildElements.OfType<SlideId>();
                
                if (slideIds.Any())
                {
                    maxSlideId = slideIds.Max(s => s.Id.Value) + 1;
                    
                    // If position is specified, find the previous slide
                    if (position.HasValue)
                    {
                        int count = slideIds.Count();
                        int actualPosition = Math.Min(position.Value, count);
                        
                        if (actualPosition > 0)
                        {
                            prevSlideId = slideIds.ElementAt(actualPosition - 1);
                        }
                    }
                    else
                    {
                        // If no position specified, insert at the end
                        prevSlideId = slideIds.Last();
                    }
                }
            }
            else
            {
                // Create a new slide ID list if none exists
                slideIdList = new SlideIdList();
                presentation.SlideIdList = slideIdList;
            }
            
            // Create a new slide part
            SlidePart slidePart = presentationPart.AddNewPart<SlidePart>();
            
            // Create the slide with title and content
            slidePart.Slide = CreateSlideWithContent(title, bodyText);
            
            // Find and apply the specified layout or use default
            SlideLayoutPart slideLayoutPart = null;
            
            // Get the slide master part to use its layout
            if (presentationPart.SlideMasterParts.Any())
            {
                var slideMasterPart = presentationPart.SlideMasterParts.First();
                
                if (slideMasterPart.SlideLayoutParts.Any())
                {
                    if (!string.IsNullOrEmpty(layoutId))
                    {
                        // Try to find the requested layout by ID
                        foreach (SlideLayoutPart layoutPart in slideMasterPart.SlideLayoutParts)
                        {
                            string relId = slideMasterPart.GetIdOfPart(layoutPart);
                            if (relId == layoutId)
                            {
                                slideLayoutPart = layoutPart;
                                break;
                            }
                        }
                    }
                    
                    // If no layout found by ID or no ID specified, use the first layout (Title and Content usually)
                    if (slideLayoutPart == null)
                    {
                        slideLayoutPart = slideMasterPart.SlideLayoutParts.First();
                    }
                    
                    // Apply the layout to the slide
                    slidePart.AddPart(slideLayoutPart);
                }
            }
            
            // Create a new slide ID and add it to the slide ID list
            SlideId newSlideId = new SlideId();
            newSlideId.Id = maxSlideId;
            newSlideId.RelationshipId = presentationPart.GetIdOfPart(slidePart);
            
            // Insert the new slide in the correct position
            if (prevSlideId != null)
            {
                slideIdList.InsertAfter(newSlideId, prevSlideId);
            }
            else
            {
                slideIdList.Append(newSlideId);
            }
            
            return slidePart;
        }

        public static Slide CreateSlideWithContent(string title, string bodyText)
        {
            // Create placeholders with proper EnumValue constructors
            var titlePlaceholder = new PlaceholderShape();
            titlePlaceholder.Type = new EnumValue<PlaceholderValues>(PlaceholderValues.Title);
            
            var bodyPlaceholder = new PlaceholderShape();
            bodyPlaceholder.Type = new EnumValue<PlaceholderValues>(PlaceholderValues.Body);
            bodyPlaceholder.Index = 1;
            
            Slide slide = new Slide(
                new CommonSlideData(
                    new ShapeTree(
                        new NonVisualGroupShapeProperties(
                            new NonVisualDrawingProperties() { Id = 1, Name = "" },
                            new NonVisualGroupShapeDrawingProperties(),
                            new ApplicationNonVisualDrawingProperties()),
                        new GroupShapeProperties(new Drawing.TransformGroup()),
                        // Title shape
                        new Shape(
                            new NonVisualShapeProperties(
                                new NonVisualDrawingProperties() { Id = 2, Name = "Title" },
                                new NonVisualShapeDrawingProperties(new Drawing.ShapeLocks() { NoGrouping = true }),
                                new ApplicationNonVisualDrawingProperties(titlePlaceholder)),
                            new ShapeProperties(),
                            new TextBody(
                                new Drawing.BodyProperties(),
                                new Drawing.ListStyle(),
                                new Drawing.Paragraph(new Drawing.Run(new Drawing.Text() { Text = title })))),
                        // Content shape
                        new Shape(
                            new NonVisualShapeProperties(
                                new NonVisualDrawingProperties() { Id = 3, Name = "Content" },
                                new NonVisualShapeDrawingProperties(new Drawing.ShapeLocks() { NoGrouping = true }),
                                new ApplicationNonVisualDrawingProperties(bodyPlaceholder)),
                            new ShapeProperties(),
                            new TextBody(
                                new Drawing.BodyProperties(),
                                new Drawing.ListStyle(),
                                new Drawing.Paragraph(new Drawing.Run(new Drawing.Text() { Text = bodyText }))))
                    )
                ),
                new ColorMapOverride(new Drawing.MasterColorMapping())
            );
            
            return slide;
        }

        public static void UpdateSlide(string filePath, int slideIndex, string title, string content)
        {
            using (PresentationDocument presentationDocument = PresentationDocument.Open(filePath, true))
            {
                PresentationPart presentationPart = presentationDocument.PresentationPart;
                
                if (presentationPart != null && presentationPart.Presentation != null)
                {
                    Presentation presentation = presentationPart.Presentation;
                    
                    if (presentation.SlideIdList != null && slideIndex < presentation.SlideIdList.ChildElements.Count)
                    {
                        var slideIds = presentation.SlideIdList.ChildElements;
                        string slideId = ((SlideId)slideIds[slideIndex]).RelationshipId;
                        
                        // Get the slide part from the relationship ID
                        SlidePart slidePart = (SlidePart)presentationPart.GetPartById(slideId);
                        
                        // Update the slide content
                        if (slidePart != null && slidePart.Slide != null)
                        {
                            // Update title if provided
                            if (title != null)
                            {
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
                                            textRun.AppendChild(new Drawing.Text() { Text = title });
                                        }
                                    }
                                }
                            }
                            
                            // Update content if provided
                            if (content != null)
                            {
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
                                            textRun.AppendChild(new Drawing.Text() { Text = content });
                                        }
                                    }
                                }
                            }
                            
                            Console.WriteLine(JsonSerializer.Serialize(new { success = true }));
                        }
                        else
                        {
                            throw new InvalidOperationException("Could not find slide part or slide");
                        }
                    }
                    else
                    {
                        throw new ArgumentException($"Slide index {slideIndex} is out of range");
                    }
                }
            }
        }

        public static void DeleteSlide(string filePath, int slideIndex)
        {
            using (PresentationDocument presentationDocument = PresentationDocument.Open(filePath, true))
            {
                PresentationPart presentationPart = presentationDocument.PresentationPart;
                
                if (presentationPart != null && presentationPart.Presentation != null)
                {
                    Presentation presentation = presentationPart.Presentation;
                    
                    if (presentation.SlideIdList != null && slideIndex < presentation.SlideIdList.ChildElements.Count)
                    {
                        // Get the slide ID
                        SlideId slideId = (SlideId)presentation.SlideIdList.ChildElements[slideIndex];
                        string relationshipId = slideId.RelationshipId;
                        
                        // Get the slide part
                        SlidePart slidePart = (SlidePart)presentationPart.GetPartById(relationshipId);
                        
                        // Remove the slide ID from the slide ID list
                        presentation.SlideIdList.RemoveChild(slideId);
                        
                        // Remove the slide part from the presentation part
                        presentationPart.DeletePart(slidePart);
                        
                        Console.WriteLine(JsonSerializer.Serialize(new { success = true }));
                    }
                    else
                    {
                        throw new ArgumentException($"Slide index {slideIndex} is out of range");
                    }
                }
            }
        }
        // MCP Server methods that return objects instead of writing to Console

        public static object GetSlideCountObject(string filePath)
        {
            using (PresentationDocument presentationDocument = PresentationDocument.Open(filePath, false))
            {
                int count = CountSlides(presentationDocument);
                return new { slideCount = count };
            }
        }

        public static object GetAllSlideContentObject(string filePath)
        {
            using (PresentationDocument presentationDocument = PresentationDocument.Open(filePath, false))
            {
                var slidesContent = new List<object>();
                PresentationPart presentationPart = presentationDocument.PresentationPart;
                
                if (presentationPart != null && presentationPart.Presentation != null)
                {
                    Presentation presentation = presentationPart.Presentation;
                    
                    if (presentation.SlideIdList != null)
                    {
                        var slideIds = presentation.SlideIdList.ChildElements;
                        
                        for (int i = 0; i < slideIds.Count; i++)
                        {
                            string slideId = ((SlideId)slideIds[i]).RelationshipId;
                            SlidePart slidePart = (SlidePart)presentationPart.GetPartById(slideId);
                            string textContent = TextExtractor.ExtractTextFromSlide(slidePart);
                            
                            slidesContent.Add(new
                            {
                                index = i,
                                id = slideId,
                                text = textContent
                            });
                        }
                    }
                }
                
                return slidesContent;
            }
        }

        public static object GetSlideContentObject(string filePath, int slideIndex)
        {
            using (PresentationDocument presentationDocument = PresentationDocument.Open(filePath, false))
            {
                PresentationPart presentationPart = presentationDocument.PresentationPart;
                
                if (presentationPart != null && presentationPart.Presentation != null)
                {
                    Presentation presentation = presentationPart.Presentation;
                    
                    if (presentation.SlideIdList != null && slideIndex < presentation.SlideIdList.ChildElements.Count)
                    {
                        var slideIds = presentation.SlideIdList.ChildElements;
                        string slideId = ((SlideId)slideIds[slideIndex]).RelationshipId;
                        SlidePart slidePart = (SlidePart)presentationPart.GetPartById(slideId);
                        string textContent = TextExtractor.ExtractTextFromSlide(slidePart);
                        
                        return new
                        {
                            index = slideIndex,
                            id = slideId,
                            text = textContent
                        };
                    }
                    else
                    {
                        throw new ArgumentException($"Slide index {slideIndex} is out of range");
                    }
                }
                
                throw new InvalidOperationException("Could not access presentation");
            }
        }

        public static object AddSlideObject(string filePath, string title, string content, int? position, string? layoutId = null)
        {
            using (PresentationDocument presentationDocument = PresentationDocument.Open(filePath, true))
            {
                PresentationPart presentationPart = presentationDocument.PresentationPart;
                SlidePart slidePart = InsertNewSlide(presentationPart, title, content, position, layoutId);
                int actualPosition = position ?? CountSlides(presentationDocument) - 1;
                return new { success = true, position = actualPosition };
            }
        }

        public static object AddSlideWithPlaceholdersObject(string filePath, string layoutId, Dictionary<string, string> placeholderContents, int? position)
        {
            using (PresentationDocument presentationDocument = PresentationDocument.Open(filePath, true))
            {
                PresentationPart presentationPart = presentationDocument.PresentationPart;
                
                // Create a new slide part
                SlidePart slidePart = presentationPart.AddNewPart<SlidePart>();
                
                // Get the specified layout
                SlideLayoutPart layoutPart = null;
                
                // Find the requested layout by ID
                foreach (SlideMasterPart masterPart in presentationPart.SlideMasterParts)
                {
                    foreach (SlideLayoutPart potentialLayoutPart in masterPart.SlideLayoutParts)
                    {
                        string relId = masterPart.GetIdOfPart(potentialLayoutPart);
                        if (relId == layoutId)
                        {
                            layoutPart = potentialLayoutPart;
                            break;
                        }
                    }
                    
                    if (layoutPart != null)
                        break;
                }
                
                if (layoutPart == null)
                {
                    throw new ArgumentException($"Layout with ID '{layoutId}' not found");
                }
                
                // Apply the layout to the slide
                slidePart.AddPart(layoutPart);
                
                // Create slide structure with placeholders (same logic as existing method)
                slidePart.Slide = new Slide();
                slidePart.Slide.Append(new ColorMapOverride(new Drawing.MasterColorMapping()));
                
                ShapeTree shapeTree = new ShapeTree(
                    new NonVisualGroupShapeProperties(
                        new NonVisualDrawingProperties() { Id = 1, Name = "" },
                        new NonVisualGroupShapeDrawingProperties(),
                        new ApplicationNonVisualDrawingProperties()),
                    new GroupShapeProperties(new Drawing.TransformGroup())
                );
                
                CommonSlideData commonSlideData = new CommonSlideData(shapeTree);
                slidePart.Slide.Append(commonSlideData);
                
                // Add layout placeholders to the slide (simplified version of existing logic)
                uint nextShapeId = 2;
                
                if (layoutPart.SlideLayout != null && layoutPart.SlideLayout.CommonSlideData != null)
                {
                    var layoutShapeTree = layoutPart.SlideLayout.CommonSlideData.Descendants<ShapeTree>().FirstOrDefault();
                    if (layoutShapeTree != null)
                    {
                        var layoutPlaceholderShapes = layoutShapeTree.Descendants<Shape>()
                            .Where(s => s.NonVisualShapeProperties?.ApplicationNonVisualDrawingProperties?.PlaceholderShape != null)
                            .ToList();
                        
                        foreach (var layoutShape in layoutPlaceholderShapes)
                        {
                            var layoutPlaceholder = layoutShape.NonVisualShapeProperties.ApplicationNonVisualDrawingProperties.PlaceholderShape;
                            
                            var newPlaceholderShape = new PlaceholderShape();
                            
                            if (layoutPlaceholder.Type != null)
                            {
                                try 
                                {
                                    PlaceholderValues placeholderType = layoutPlaceholder.Type.Value;
                                    newPlaceholderShape.Type = new EnumValue<PlaceholderValues>(placeholderType);
                                }
                                catch (Exception)
                                {
                                    newPlaceholderShape.Type = new EnumValue<PlaceholderValues>(PlaceholderValues.Body);
                                }
                            }
                            
                            if (layoutPlaceholder.Index != null && layoutPlaceholder.Index.HasValue)
                            {
                                newPlaceholderShape.Index = layoutPlaceholder.Index.Value;
                            }
                            
                            string shapeName = layoutShape.NonVisualShapeProperties.NonVisualDrawingProperties.Name?.Value ?? "Placeholder";
                            
                            var newShape = new Shape(
                                new NonVisualShapeProperties(
                                    new NonVisualDrawingProperties() { Id = nextShapeId++, Name = shapeName },
                                    new NonVisualShapeDrawingProperties(new Drawing.ShapeLocks() { NoGrouping = true }),
                                    new ApplicationNonVisualDrawingProperties(newPlaceholderShape)),
                                new ShapeProperties(),
                                new TextBody(
                                    new Drawing.BodyProperties(),
                                    new Drawing.ListStyle(),
                                    new Drawing.Paragraph())
                            );
                            
                            shapeTree.AppendChild(newShape);
                        }
                    }
                }
                
                // Set up slide ID list (same logic as existing method)
                Presentation presentation = presentationPart.Presentation;
                SlideIdList slideIdList = presentation.SlideIdList;
                
                uint maxSlideId = 1;
                SlideId prevSlideId = null;
                
                if (slideIdList != null)
                {
                    var slideIds = slideIdList.ChildElements.OfType<SlideId>();
                    
                    if (slideIds.Any())
                    {
                        maxSlideId = slideIds.Max(s => s.Id.Value) + 1;
                        
                        if (position.HasValue)
                        {
                            int count = slideIds.Count();
                            int actualPosition = Math.Min(position.Value, count);
                            
                            if (actualPosition > 0)
                            {
                                prevSlideId = slideIds.ElementAt(actualPosition - 1);
                            }
                        }
                        else
                        {
                            prevSlideId = slideIds.Last();
                        }
                    }
                }
                else
                {
                    slideIdList = new SlideIdList();
                    presentation.SlideIdList = slideIdList;
                }
                
                SlideId newSlideId = new SlideId();
                newSlideId.Id = maxSlideId;
                newSlideId.RelationshipId = presentationPart.GetIdOfPart(slidePart);
                
                if (prevSlideId != null)
                {
                    slideIdList.InsertAfter(newSlideId, prevSlideId);
                }
                else
                {
                    slideIdList.Append(newSlideId);
                }
                
                slidePart.Slide.Save();
                
                // Fill placeholders with content
                TextExtractor.FillSlidePlaceholders(slidePart, placeholderContents);
                
                int finalPosition = position ?? CountSlides(presentationDocument) - 1;
                return new { success = true, position = finalPosition };
            }
        }

        public static object UpdateSlideObject(string filePath, int slideIndex, string? title, string? content)
        {
            using (PresentationDocument presentationDocument = PresentationDocument.Open(filePath, true))
            {
                PresentationPart presentationPart = presentationDocument.PresentationPart;
                
                if (presentationPart != null && presentationPart.Presentation != null)
                {
                    Presentation presentation = presentationPart.Presentation;
                    
                    if (presentation.SlideIdList != null && slideIndex < presentation.SlideIdList.ChildElements.Count)
                    {
                        var slideIds = presentation.SlideIdList.ChildElements;
                        string slideId = ((SlideId)slideIds[slideIndex]).RelationshipId;
                        SlidePart slidePart = (SlidePart)presentationPart.GetPartById(slideId);
                        
                        if (slidePart != null && slidePart.Slide != null)
                        {
                            // Update title if provided
                            if (title != null)
                            {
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
                                            textRun.AppendChild(new Drawing.Text() { Text = title });
                                        }
                                    }
                                }
                            }
                            
                            // Update content if provided
                            if (content != null)
                            {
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
                                            textRun.AppendChild(new Drawing.Text() { Text = content });
                                        }
                                    }
                                }
                            }
                            
                            return new { success = true };
                        }
                        else
                        {
                            throw new InvalidOperationException("Could not find slide part or slide");
                        }
                    }
                    else
                    {
                        throw new ArgumentException($"Slide index {slideIndex} is out of range");
                    }
                }
                
                throw new InvalidOperationException("Could not access presentation");
            }
        }

        public static object DeleteSlideObject(string filePath, int slideIndex)
        {
            using (PresentationDocument presentationDocument = PresentationDocument.Open(filePath, true))
            {
                PresentationPart presentationPart = presentationDocument.PresentationPart;
                
                if (presentationPart != null && presentationPart.Presentation != null)
                {
                    Presentation presentation = presentationPart.Presentation;
                    
                    if (presentation.SlideIdList != null && slideIndex < presentation.SlideIdList.ChildElements.Count)
                    {
                        SlideId slideId = (SlideId)presentation.SlideIdList.ChildElements[slideIndex];
                        string relationshipId = slideId.RelationshipId;
                        SlidePart slidePart = (SlidePart)presentationPart.GetPartById(relationshipId);
                        
                        presentation.SlideIdList.RemoveChild(slideId);
                        presentationPart.DeletePart(slidePart);
                        
                        return new { success = true };
                    }
                    else
                    {
                        throw new ArgumentException($"Slide index {slideIndex} is out of range");
                    }
                }
                
                throw new InvalidOperationException("Could not access presentation");
            }
        }
    }
}