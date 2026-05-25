using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using A = DocumentFormat.OpenXml.Drawing;
using Drawing = DocumentFormat.OpenXml.Drawing;

namespace PowerPointHelper
{
    public static class LayoutOperations
    {
        public static void ApplySlideLayout(string filePath, int slideIndex, string layoutId)
        {
            using (PresentationDocument presentationDocument = PresentationDocument.Open(filePath, true))
            {
                PresentationPart presentationPart = presentationDocument.PresentationPart;
                if (presentationPart == null)
                {
                    throw new InvalidOperationException("Presentation part not found.");
                }

                // Get the slide
                SlidePart slidePart = GetSlidePartByIndex(presentationPart, slideIndex);
                if (slidePart == null)
                {
                    throw new InvalidOperationException($"Slide at index {slideIndex} not found.");
                }

                // Find the layout with the given ID
                SlideLayoutPart layoutPart = null;
                foreach (SlideMasterPart masterPart in presentationPart.SlideMasterParts)
                {
                    foreach (SlideLayoutPart masterLayoutPart in masterPart.SlideLayoutParts)
                    {
                        string relationshipId = masterPart.GetIdOfPart(masterLayoutPart);
                        if (relationshipId == layoutId)
                        {
                            layoutPart = masterLayoutPart;
                            break;
                        }
                    }
                    if (layoutPart != null) break;
                }

                if (layoutPart == null)
                {
                    throw new InvalidOperationException($"Layout with ID {layoutId} not found.");
                }

                // Get existing layout relationship ID if it exists
                string existingLayoutId = null;
                if (slidePart.SlideLayoutPart != null)
                {
                    existingLayoutId = slidePart.GetIdOfPart(slidePart.SlideLayoutPart);
                    if (!string.IsNullOrEmpty(existingLayoutId))
                    {
                        // Delete the existing relationship by ID
                        slidePart.DeleteReferenceRelationship(existingLayoutId);
                    }
                }

                // Add the layout part as a reference
                slidePart.AddPart(layoutPart);

                // Save changes
                slidePart.Slide.Save();
                presentationPart.Presentation.Save();
            }
        }

        private static SlidePart GetSlidePartByIndex(PresentationPart presentationPart, int slideIndex)
        {
            // Get presentation
            Presentation presentation = presentationPart.Presentation;
            
            // Get slide IDs in order
            var slideIds = presentation.SlideIdList.ChildElements
                .Where(child => child is SlideId)
                .Cast<SlideId>()
                .ToList();
                
            // Verify slide index is valid
            if (slideIndex < 0 || slideIndex >= slideIds.Count)
            {
                return null;
            }
            
            // Get slide ID at specified index
            SlideId slideId = slideIds[slideIndex];
            
            // Get the relationship ID
            string relationshipId = slideId.RelationshipId;
            
            // Get the slide part
            return presentationPart.GetPartById(relationshipId) as SlidePart;
        }
        public static void GetSlideLayouts(string filePath)
        {
            using (PresentationDocument presentationDocument = PresentationDocument.Open(filePath, false))
            {
                PresentationPart presentationPart = presentationDocument.PresentationPart;
                
                if (presentationPart != null)
                {
                    var layouts = new List<object>();
                    
                    // Iterate through each slide master
                    foreach (SlideMasterPart masterPart in presentationPart.SlideMasterParts)
                    {
                        // For each slide master, get its layouts
                        foreach (SlideLayoutPart layoutPart in masterPart.SlideLayoutParts)
                        {
                            if (layoutPart.SlideLayout != null)
                            {
                                // Extract layout information
                                string layoutName = layoutPart.SlideLayout.CommonSlideData?.Name?.Value ?? "Unnamed Layout";
                                string layoutType = GetLayoutType(layoutPart.SlideLayout);
                                string relationshipId = masterPart.GetIdOfPart(layoutPart);
                                
                                // Get detailed placeholder information
                                var placeholders = GetLayoutPlaceholders(layoutPart.SlideLayout);
                                
                                layouts.Add(new
                                {
                                    name = layoutName,
                                    type = layoutType,
                                    id = relationshipId,
                                    placeholders = placeholders
                                });
                            }
                        }
                    }
                    
                    Console.WriteLine(JsonSerializer.Serialize(layouts));
                }
                else
                {
                    Console.WriteLine(JsonSerializer.Serialize(new List<object>()));
                }
            }
        }
        
        public static string GetLayoutType(SlideLayout slideLayout)
        {
            // Try to determine the layout type from the slide layout's type attribute
            if (slideLayout.Type != null)
            {
                return slideLayout.Type.Value.ToString();
            }
            
            // If no type is specified, try to determine from the content
            if (slideLayout.CommonSlideData != null)
            {
                var shapeTree = slideLayout.CommonSlideData.Elements<ShapeTree>().FirstOrDefault();
                if (shapeTree != null)
                {
                    // Count placeholders by type
                    var titleCount = shapeTree.Descendants<PlaceholderShape>()
                        .Where(p => p.Type != null && p.Type.Value == PlaceholderValues.Title)
                        .Count();
                        
                    var bodyCount = shapeTree.Descendants<PlaceholderShape>()
                        .Where(p => p.Type != null && p.Type.Value == PlaceholderValues.Body)
                        .Count();
                    
                    // Determine likely layout type from placeholder counts
                    if (titleCount == 1 && bodyCount == 1)
                        return "Title and Content";
                    else if (titleCount == 1 && bodyCount == 0)
                        return "Title Only";
                    else if (titleCount == 0 && bodyCount == 0)
                        return "Blank";
                    else if (titleCount == 1 && bodyCount > 1)
                        return "Title and Multiple Content";
                }
            }
            
            // Default if we can't determine
            return "Unknown";
        }
        
        public static List<object> GetLayoutPlaceholders(SlideLayout slideLayout)
        {
            var placeholders = new List<object>();
            
            if (slideLayout.CommonSlideData != null)
            {
                var shapeTree = slideLayout.CommonSlideData.Elements<ShapeTree>().FirstOrDefault();
                if (shapeTree != null)
                {
                    // Find all placeholder shapes
                    var placeholderShapes = shapeTree.Descendants<PlaceholderShape>().ToList();
                    
                    foreach (var placeholder in placeholderShapes)
                    {
                        // Get placeholder type as a friendly string
                        string placeholderType = "Unknown";
                        if (placeholder.Type != null)
                        {
                            // Convert the enum to a friendlier string
                            var typeValue = placeholder.Type.Value;
                            if (typeValue == PlaceholderValues.Title)
                                placeholderType = "Title";
                            else if (typeValue == PlaceholderValues.Body)
                                placeholderType = "Body";
                            else if (typeValue == PlaceholderValues.CenteredTitle)
                                placeholderType = "CenteredTitle";
                            else if (typeValue == PlaceholderValues.SubTitle)
                                placeholderType = "Subtitle";
                            else if (typeValue == PlaceholderValues.DateAndTime)
                                placeholderType = "DateAndTime";
                            else if (typeValue == PlaceholderValues.SlideNumber)
                                placeholderType = "SlideNumber";
                            else if (typeValue == PlaceholderValues.Footer)
                                placeholderType = "Footer";
                            else if (typeValue == PlaceholderValues.Header)
                                placeholderType = "Header";
                            else if (typeValue == PlaceholderValues.Object)
                                placeholderType = "Object";
                            else if (typeValue == PlaceholderValues.Chart)
                                placeholderType = "Chart";
                            else if (typeValue == PlaceholderValues.Table)
                                placeholderType = "Table";
                            else if (typeValue == PlaceholderValues.ClipArt)
                                placeholderType = "ClipArt";
                            else if (typeValue == PlaceholderValues.Diagram)
                                placeholderType = "Diagram";
                            else if (typeValue == PlaceholderValues.Media)
                                placeholderType = "Media";
                            else if (typeValue == PlaceholderValues.SlideImage)
                                placeholderType = "SlideImage";
                            else if (typeValue == PlaceholderValues.Picture)
                                placeholderType = "Picture";
                            else
                                placeholderType = typeValue.ToString();
                            
                            // Get placeholder index or assign default
                            uint index = placeholder.Index?.Value ?? 0;
                            
                            // Add to the list of placeholders
                            placeholders.Add(new
                            {
                                type = placeholderType,
                                index = index
                            });
                        }
                    }
                }
            }
            
            return placeholders;
        }
        // MCP Server methods that return objects instead of writing to Console

        public static object GetSlideLayoutsObject(string filePath)
        {
            using (PresentationDocument presentationDocument = PresentationDocument.Open(filePath, false))
            {
                PresentationPart presentationPart = presentationDocument.PresentationPart;
                
                if (presentationPart != null)
                {
                    var layouts = new List<object>();
                    
                    foreach (SlideMasterPart masterPart in presentationPart.SlideMasterParts)
                    {
                        foreach (SlideLayoutPart layoutPart in masterPart.SlideLayoutParts)
                        {
                            if (layoutPart.SlideLayout != null)
                            {
                                string layoutName = layoutPart.SlideLayout.CommonSlideData?.Name?.Value ?? "Unnamed Layout";
                                string layoutType = GetLayoutType(layoutPart.SlideLayout);
                                string relationshipId = masterPart.GetIdOfPart(layoutPart);
                                var placeholders = GetLayoutPlaceholders(layoutPart.SlideLayout);
                                
                                layouts.Add(new
                                {
                                    name = layoutName,
                                    type = layoutType,
                                    id = relationshipId,
                                    placeholders = placeholders
                                });
                            }
                        }
                    }
                    
                    return layouts;
                }
                else
                {
                    return new List<object>();
                }
            }
        }

        public static object ApplySlideLayoutObject(string filePath, int slideIndex, string layoutId)
        {
            using (PresentationDocument presentationDocument = PresentationDocument.Open(filePath, true))
            {
                PresentationPart presentationPart = presentationDocument.PresentationPart;
                if (presentationPart == null)
                {
                    throw new InvalidOperationException("Presentation part not found.");
                }

                SlidePart slidePart = GetSlidePartByIndex(presentationPart, slideIndex);
                if (slidePart == null)
                {
                    throw new InvalidOperationException($"Slide at index {slideIndex} not found.");
                }

                SlideLayoutPart layoutPart = null;
                foreach (SlideMasterPart masterPart in presentationPart.SlideMasterParts)
                {
                    foreach (SlideLayoutPart masterLayoutPart in masterPart.SlideLayoutParts)
                    {
                        string relationshipId = masterPart.GetIdOfPart(masterLayoutPart);
                        if (relationshipId == layoutId)
                        {
                            layoutPart = masterLayoutPart;
                            break;
                        }
                    }
                    if (layoutPart != null) break;
                }

                if (layoutPart == null)
                {
                    throw new InvalidOperationException($"Layout with ID {layoutId} not found.");
                }

                string existingLayoutId = null;
                if (slidePart.SlideLayoutPart != null)
                {
                    existingLayoutId = slidePart.GetIdOfPart(slidePart.SlideLayoutPart);
                    if (!string.IsNullOrEmpty(existingLayoutId))
                    {
                        slidePart.DeleteReferenceRelationship(existingLayoutId);
                    }
                }

                slidePart.AddPart(layoutPart);
                slidePart.Slide.Save();
                presentationPart.Presentation.Save();
                
                return new { success = true };
            }
        }
    }
}