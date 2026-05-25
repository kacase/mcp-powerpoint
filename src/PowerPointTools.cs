using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;
using OpenXmlPowerTools;

namespace PowerPointHelper
{
    [McpServerToolType]
    public static class PowerPointTools
    {
        [McpServerTool, Description("Retrieves the number of slides in a presentation")]
        public static object GetSlideCount(
            [Description("Path to the PowerPoint file")] string filePath)
        {
            return SlideOperations.GetSlideCountObject(filePath);
        }

        [McpServerTool, Description("Gets the content of all slides in the presentation")]
        public static object GetAllSlideContent(
            [Description("Path to the PowerPoint file")] string filePath)
        {
            return SlideOperations.GetAllSlideContentObject(filePath);
        }

        [McpServerTool, Description("Gets the content of a specific slide in the presentation")]
        public static object GetSlideContent(
            [Description("Path to the PowerPoint file")] string filePath,
            [Description("Zero-based index of the slide")] int slideIndex)
        {
            return SlideOperations.GetSlideContentObject(filePath, slideIndex);
        }

        [McpServerTool, Description("Adds a new slide to the presentation")]
        public static object AddSlide(
            [Description("Path to the PowerPoint file")] string filePath,
            [Description("Title of the new slide")] string title,
            [Description("Content/body text for the new slide")] string content,
            [Description("Position to insert the slide (0-based index). If not specified, adds to the end.")] int? position = null,
            [Description("ID of the slide layout to apply (e.g., 'rId1'). If not specified, uses the default layout.")] string? layoutId = null)
        {
            return SlideOperations.AddSlideObject(filePath, title, content, position, layoutId);
        }

        [McpServerTool, Description("Adds a new slide with specified content in multiple placeholder boxes. This should always be preferred over addSlide. Use GetSlideLayouts to get the layoutId.")]
        public static object AddSlideWithPlaceholders(
            [Description("Path to the PowerPoint file")] string filePath,
            [Description("ID of the slide layout to apply (e.g., 'rId1')")] string layoutId,
            [Description("Map of placeholder names/types to content")] Dictionary<string, string> placeholderContents,
            [Description("Position to insert the slide (0-based index). If not specified, adds to the end.")] int? position = null)
        {
            return SlideOperations.AddSlideWithPlaceholdersObject(filePath, layoutId, placeholderContents, position);
        }

        [McpServerTool, Description("Updates the content of an existing slide")]
        public static object UpdateSlide(
            [Description("Path to the PowerPoint file")] string filePath,
            [Description("Zero-based index of the slide to update")] int slideIndex,
            [Description("New title for the slide")] string? title = null,
            [Description("New content/body text for the slide")] string? content = null)
        {
            return SlideOperations.UpdateSlideObject(filePath, slideIndex, title, content);
        }

        [McpServerTool, Description("Deletes a slide from the presentation")]
        public static object DeleteSlide(
            [Description("Path to the PowerPoint file")] string filePath,
            [Description("Zero-based index of the slide to delete")] int slideIndex)
        {
            return SlideOperations.DeleteSlideObject(filePath, slideIndex);
        }

        [McpServerTool, Description("Gets all available slide layouts in the presentation")]
        public static object GetSlideLayouts(
            [Description("Absolute Path to the PowerPoint file. This is required.")] string filePath)
        {
            return LayoutOperations.GetSlideLayoutsObject(filePath);
        }

        [McpServerTool, Description("Applies a specific layout to a slide")]
        public static object ApplySlideLayout(
            [Description("Path to the PowerPoint file")] string filePath,
            [Description("Zero-based index of the slide to modify")] int slideIndex,
            [Description("ID of the layout to apply (e.g., 'rId1')")] string layoutId)
        {
            return LayoutOperations.ApplySlideLayoutObject(filePath, slideIndex, layoutId);
        }

        [McpServerTool, Description("Combines multiple PowerPoint presentations into a single presentation")]
        public static object CombinePresentations(
            [Description("Array of file paths to PowerPoint files to combine")] string[] filePaths,
            [Description("Path where the combined presentation will be saved")] string outputPath)
        {
            return PowerToolsOperations.CombinePresentationsObject(filePaths, outputPath);
        }

        [McpServerTool, Description("Splits a PowerPoint presentation into multiple files, one slide per file")]
        public static object SplitPresentation(
            [Description("Path to the PowerPoint file to split")] string filePath,
            [Description("Directory where split files will be saved")] string outputDirectory,
            [Description("Optional naming pattern for split files (default: 'slide_{0}.pptx')")] string? fileNamePattern = null)
        {
            return PowerToolsOperations.SplitPresentationObject(filePath, outputDirectory, fileNamePattern);
        }

        [McpServerTool, Description("Searches and replaces text in a PowerPoint presentation using regular expressions")]
        public static object SearchAndReplace(
            [Description("Path to the PowerPoint file")] string filePath,
            [Description("Regular expression pattern to search for")] string searchPattern,
            [Description("Replacement text")] string replacement,
            [Description("Optional: Use case-insensitive matching (default: false)")] bool ignoreCase = false)
        {
            return PowerToolsOperations.SearchAndReplaceObject(filePath, searchPattern, replacement, ignoreCase);
        }

        [McpServerTool, Description("Extracts detailed metrics from a PowerPoint presentation")]
        public static object GetPresentationMetrics(
            [Description("Path to the PowerPoint file")] string filePath)
        {
            return PowerToolsOperations.GetPresentationMetricsObject(filePath);
        }
    }
}