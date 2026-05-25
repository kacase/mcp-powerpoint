using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using OpenXmlPowerTools;

namespace PowerPointHelper
{
    public static class PowerToolsOperations
    {
        public static object CombinePresentationsObject(string[] filePaths, string outputPath)
        {
            try
            {
                if (filePaths == null || filePaths.Length == 0)
                {
                    throw new ArgumentException("At least one file path must be provided");
                }

                var sources = new List<SlideSource>();

                foreach (string filePath in filePaths)
                {
                    if (!File.Exists(filePath))
                    {
                        throw new FileNotFoundException($"File not found: {filePath}");
                    }

                    var pmlDocument = new PmlDocument(filePath);
                    sources.Add(new SlideSource(pmlDocument, true)); // Include all slides
                }

                PresentationBuilder.BuildPresentation(sources, outputPath);
                return new 
                { 
                    success = true, 
                    outputPath = outputPath,
                    filesProcessed = filePaths.Length,
                    message = $"Successfully combined {filePaths.Length} presentations into {outputPath}"
                };
            }
            catch (Exception ex)
            {
                return new 
                { 
                    success = false, 
                    error = ex.Message 
                };
            }
        }

        public static object SplitPresentationObject(string filePath, string outputDirectory, string? fileNamePattern = null)
        {
            try
            {
                if (!File.Exists(filePath))
                {
                    throw new FileNotFoundException($"File not found: {filePath}");
                }

                if (!Directory.Exists(outputDirectory))
                {
                    Directory.CreateDirectory(outputDirectory);
                }

                fileNamePattern ??= "slide_{0}.pptx";

                var splitFiles = new List<string>();

                using (var presentation = PresentationDocument.Open(filePath, false))
                {
                    var presentationPart = presentation.PresentationPart;
                    if (presentationPart?.Presentation?.SlideIdList == null)
                    {
                        throw new InvalidOperationException("No slides found in presentation");
                    }

                    var slideIds = presentationPart.Presentation.SlideIdList.Elements<DocumentFormat.OpenXml.Presentation.SlideId>().ToList();

                    for (int i = 0; i < slideIds.Count; i++)
                    {
                        string outputFileName = string.Format(fileNamePattern, i + 1);
                        string outputFilePath = Path.Combine(outputDirectory, outputFileName);

                        var pmlDocument = new PmlDocument(filePath);
                        PresentationBuilder.BuildPresentation(new List<SlideSource>
                        {
                            new SlideSource(pmlDocument, i, 1, false)
                        }, outputFilePath);

                        // File is saved by BuildPresentation method
                        splitFiles.Add(outputFilePath);
                    }
                }

                return new 
                { 
                    success = true,
                    slideCount = splitFiles.Count,
                    outputDirectory = outputDirectory,
                    splitFiles = splitFiles,
                    message = $"Successfully split presentation into {splitFiles.Count} files"
                };
            }
            catch (Exception ex)
            {
                return new 
                { 
                    success = false, 
                    error = ex.Message 
                };
            }
        }

        public static object SearchAndReplaceObject(string filePath, string searchPattern, string replacement, bool ignoreCase)
        {
            try
            {
                if (!File.Exists(filePath))
                {
                    throw new FileNotFoundException($"File not found: {filePath}");
                }

                var pmlDocument = new PmlDocument(filePath);
                
                using (var streamDoc = new OpenXmlMemoryStreamDocument(pmlDocument))
                {
                    using (var document = streamDoc.GetPresentationDocument())
                    {
                        var presentationPart = document.PresentationPart;
                        int totalReplacements = 0;
                        
                        foreach (var slidePart in presentationPart.SlideParts)
                        {
                            var slideXDoc = slidePart.GetXDocument();
                            var regexOptions = ignoreCase ? RegexOptions.IgnoreCase : RegexOptions.None;
                            var regex = new Regex(searchPattern, regexOptions);
                            
                            // Get all text elements and perform replacement
                            var textElements = slideXDoc.Descendants().Where(e => e.Name.LocalName == "t");
                            
                            foreach (var textElement in textElements.ToList())
                            {
                                if (textElement.Value != null)
                                {
                                    var originalValue = textElement.Value;
                                    var newValue = regex.Replace(originalValue, replacement);
                                    if (originalValue != newValue)
                                    {
                                        textElement.Value = newValue;
                                        totalReplacements += regex.Matches(originalValue).Count;
                                    }
                                }
                            }
                            
                            slidePart.PutXDocument(slideXDoc);
                        }
                    }
                    
                    var modifiedDocument = streamDoc.GetModifiedPmlDocument();
                    modifiedDocument.SaveAs(filePath);
                }

                return new 
                { 
                    success = true,
                    searchPattern = searchPattern,
                    replacement = replacement,
                    message = $"Search and replace completed for pattern '{searchPattern}'"
                };
            }
            catch (Exception ex)
            {
                return new 
                { 
                    success = false, 
                    error = ex.Message 
                };
            }
        }

        public static object GetPresentationMetricsObject(string filePath)
        {
            try
            {
                if (!File.Exists(filePath))
                {
                    throw new FileNotFoundException($"File not found: {filePath}");
                }

                using (var presentation = PresentationDocument.Open(filePath, false))
                {
                    var presentationPart = presentation.PresentationPart;
                    if (presentationPart?.Presentation == null)
                    {
                        throw new InvalidOperationException("Invalid presentation file");
                    }

                    var metrics = new
                    {
                        slideCount = presentationPart.SlideParts.Count(),
                        slideMasterCount = presentationPart.SlideMasterParts.Count(),
                        slideLayoutCount = presentationPart.SlideMasterParts.SelectMany(sm => sm.SlideLayoutParts).Count(),
                        noteSlideCount = presentationPart.NotesMasterPart != null ? 1 : 0,
                        hasImages = presentation.Parts.Any(p => p.OpenXmlPart.ContentType.Contains("image")),
                        imageCount = presentation.Parts.Count(p => p.OpenXmlPart.ContentType.Contains("image")),
                        presentationProperties = GetPresentationProperties(presentationPart),
                        themes = GetThemeInfo(presentationPart)
                    };

                    return new 
                    { 
                        success = true,
                        filePath = filePath,
                        metrics = metrics
                    };
                }
            }
            catch (Exception ex)
            {
                return new 
                { 
                    success = false, 
                    error = ex.Message 
                };
            }
        }

        private static object GetPresentationProperties(PresentationPart presentationPart)
        {
            try
            {
                var props = presentationPart.PresentationPropertiesPart?.PresentationProperties;
                if (props == null)
                {
                    return new { hasProperties = false };
                }

                return new
                {
                    hasProperties = true
                };
            }
            catch
            {
                return new { hasProperties = false, error = "Could not read presentation properties" };
            }
        }

        private static object GetThemeInfo(PresentationPart presentationPart)
        {
            try
            {
                var themes = new List<object>();

                foreach (var masterPart in presentationPart.SlideMasterParts)
                foreach (var themePart in masterPart.ThemePart != null ? new[] { masterPart.ThemePart } : new ThemePart[0])
                {
                    var theme = themePart.Theme;
                    if (theme != null)
                    {
                        themes.Add(new
                        {
                            name = theme.Name?.Value ?? "Unnamed Theme",
                            hasColorScheme = theme.ThemeElements?.ColorScheme != null,
                            hasFontScheme = theme.ThemeElements?.FontScheme != null,
                            hasFormatScheme = theme.ThemeElements?.FormatScheme != null
                        });
                    }
                }

                return new
                {
                    themeCount = themes.Count,
                    themes = themes
                };
            }
            catch
            {
                return new { themeCount = 0, error = "Could not read theme information" };
            }
        }
    }
}